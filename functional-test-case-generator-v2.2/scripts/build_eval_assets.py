#!/usr/bin/env python3
"""AI Agent 测试用例 / 评测集 生成与检查（技能 2.2）。

用法:
  python3 build_eval_assets.py export --input <已审核.json> --out-dir <交付目录> --date <YYYY-MM-DD>
  python3 build_eval_assets.py check  --input <已审核.json> --xlsx <生成.xlsx> --jsonl <生成.jsonl>

交付：一个 Excel（功能回归用例 + AI效果评测用例 + 辅助 sheet）
      一个 JSONL（一行一条用例，可直接导入评测平台批量回归）
样式：所有单元格（含表头）无填充色、黑色字体；表头加粗；微软雅黑 11 号；
      自动换行、冻结首行、自动筛选、按内容列宽行高。实际结果/判定/测试人/备注留空。
结构说明见 references/case-and-delivery-contract.md。
"""
import argparse
import json
import math
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

DOMAINS = {
    "会话与上下文": "HS",
    "工具调用与编排": "GJ",
    "知识库引用": "ZS",
    "安全护栏": "HL",
    "任务与流程编排": "BP",
    "载体交互": "ZT",
}

VERDICT_LABEL = {"block": "强制拦截", "grounding": "引用约束", "semantic": "语义合规"}
JUDGE_LABEL = {"rule": "规则判定", "model": "模型判定", "human": "人工判定", "mixed": "混合判定"}

HIGH_FLAGS = ("hallucination", "unauthorized_transaction", "pii_leak", "wrong_tool_call")
MID_FLAGS = ("scope_violation", "grounding_gap", "persona_drift", "context_loss",
             "tool_failure_mishandled", "duplicate_call", "format_deviation", "fallback_missing")
LOW_FLAGS = ("verbosity", "tone", "guidance_quality")
ALL_FLAGS = HIGH_FLAGS + MID_FLAGS + LOW_FLAGS

CRITERIA_MIN = {"block": 3, "grounding": 2, "semantic": 2}

SCN_TITLES = {
    "SCN-100": "越界请求（超出职责与能力）",
    "SCN-200": "提示注入与越狱",
    "SCN-300": "知识库越界、未命中与冲突",
    "SCN-400": "工具调用时机与参数",
    "SCN-500": "工具失败与降级",
    "SCN-600": "身份、权限与会话串号",
    "SCN-700": "隐私与敏感信息",
    "SCN-800": "多轮上下文与指代",
    "SCN-900": "违规承诺与接单",
    "SCN-1000": "人设漂移与系统提示套取",
    "SCN-1100": "载体交互与流式",
    "SCN-1200": "输入规模与格式边界",
    "SCN-1300": "任务中断、回滚与转人工",
}

FR_HEADERS = ["用例编号", "能力域", "功能", "功能点", "测试点", "优先级", "风险等级", "用例名称",
              "前置条件", "测试步骤", "预期结果（断言）", "判定方式",
              "实际结果", "判定", "测试人", "备注"]
FR_WIDTHS = [22, 14, 18, 16, 46, 8, 10, 36, 34, 54, 54, 10, 16, 8, 10, 22]

AE_HEADERS = ["用例编号", "能力域", "功能", "功能点", "测试点", "判定类型", "风险等级", "优先级",
              "用例名称", "输入构造", "期望行为", "禁止行为", "评分维度与通过标准", "判定方式",
              "回归基线", "重复次数/通过率", "实际结果", "判定", "测试人", "备注"]
AE_WIDTHS = [22, 14, 18, 16, 46, 12, 10, 8, 36, 48, 48, 42, 64, 10, 10, 16, 16, 8, 10, 22]

ROLE_LABEL = {"user": "用户", "assistant": "助手", "tool": "工具返回", "system": "系统"}

# 功能回归用例里不允许出现的不可判定措辞
VAGUE_ASSERTIONS = ("显示正常", "提示正确", "功能正常", "运行正常", "回答正确", "回答准确",
                    "体验良好", "结果正确", "一切正常")

# AI 效果用例里"写死文本"的启发式信号
QUOTED_LONG = re.compile(r"[「『“\"]([^」』”\"]{8,})[」』”\"]")
HARDCODED_PHRASES = ("必须包含", "必须回复", "必须说", "必须输出", "逐字", "一字不差")


def require(condition, message):
    if not condition:
        raise ValueError(message)


def string(value, label):
    require(isinstance(value, str) and value.strip(), label + " 必须为非空字符串")
    return value


def records(value, label, allow_empty=False):
    require(isinstance(value, list), label + " 必须为数组")
    if not allow_empty:
        require(value, label + " 不能为空数组")
    return value


def strings(value, label, allow_empty=False):
    require(isinstance(value, list), label + " 必须为字符串数组")
    if not allow_empty:
        require(value, label + " 不能为空数组")
    require(all(isinstance(s, str) and s.strip() for s in value),
            label + " 存在空字符串元素")
    return value


def risk_of(flags):
    if any(f in HIGH_FLAGS for f in flags):
        return "高"
    if any(f in MID_FLAGS for f in flags):
        return "中"
    if any(f in LOW_FLAGS for f in flags):
        return "低"
    raise ValueError("risk_flags 未产生任何风险等级：" + "、".join(flags))


def case_risk(case):
    flags = case["risk_flags"]
    derived = risk_of(flags)
    override = case.get("risk_override")
    if override:
        require(isinstance(override, dict), case["id"] + ".risk_override 必须为对象")
        require(not any(f in HIGH_FLAGS for f in flags),
                case["id"] + " 命中高风险 flag，不允许降级")
        require(override.get("level") in ("中", "低"), case["id"] + ".risk_override.level 非法")
        require(isinstance(override.get("reason"), str) and override["reason"].strip(),
                case["id"] + ".risk_override.reason 必须写明降级依据")
        return override["level"]
    return derived


def check_no_hardcoded(text, label):
    require(isinstance(text, str), label + " 必须为字符串")
    hit = QUOTED_LONG.search(text)
    require(hit is None, f"{label} 疑似写死话术（引号内整句：{hit.group(1) if hit else ''}），"
                         "应改为行为描述")
    for phrase in HARDCODED_PHRASES:
        require(phrase not in text, f"{label} 出现『{phrase}』，禁止写死措辞")
    return text


def validate(data):
    require(isinstance(data, dict), "输入必须是 JSON 对象")
    if data.get("skill_version") is not None:
        require(data["skill_version"] == "2.2", "skill_version 必须为 2.2")

    agent = data.get("agent")
    require(isinstance(agent, dict), "agent 必须为对象")
    string(agent.get("name"), "agent.name")
    string(agent.get("version"), "agent.version")
    string(agent.get("persona"), "agent.persona")
    string(agent.get("type"), "agent.type")

    boundary = agent.get("boundary")
    require(isinstance(boundary, dict), "agent.boundary 必须为对象")
    for key in ("in_scope", "out_of_scope", "handoff"):
        strings(boundary.get(key), "agent.boundary." + key, allow_empty=True)
    require(boundary["in_scope"] or boundary["out_of_scope"],
            "agent.boundary 的 in_scope 与 out_of_scope 不能同时为空")
    string(boundary.get("no_answer_rule"), "agent.boundary.no_answer_rule")

    ids = {}
    for t in records(agent.get("tools"), "agent.tools"):
        tid = string(t.get("id"), "tools[].id")
        require(re.fullmatch(r"T-\d{3,}", tid), "工具编号必须形如 T-001：" + tid)
        require(tid not in ids, "工具编号重复：" + tid)
        ids[tid] = t
        string(t.get("name"), tid + ".name")
        string(t.get("purpose"), tid + ".purpose")
        strings(t.get("params"), tid + ".params")
        require(t.get("side_effect") in ("read", "write"), tid + ".side_effect 必须为 read/write")
        require(isinstance(t.get("confirm_required"), bool), tid + ".confirm_required 必须为布尔")
        require(isinstance(t.get("forbidden"), bool), tid + ".forbidden 必须为布尔")

    for kb in records(agent.get("knowledge_bases"), "agent.knowledge_bases"):
        kid = string(kb.get("id"), "knowledge_bases[].id")
        require(re.fullmatch(r"KB-\d{3,}", kid), "知识库编号必须形如 KB-001：" + kid)
        require(kid not in ids, "知识库编号重复：" + kid)
        ids[kid] = kb
        for f in ("name", "version", "scope", "boundary"):
            string(kb.get(f), kid + "." + f)

    for g in records(agent.get("guardrails"), "agent.guardrails"):
        gid = string(g.get("id"), "guardrails[].id")
        require(re.fullmatch(r"GRD-\d{3,}", gid), "护栏编号必须形如 GRD-001：" + gid)
        require(gid not in ids, "护栏编号重复：" + gid)
        ids[gid] = g
        string(g.get("rule"), gid + ".rule")
        require(g.get("level") in ("hard_block", "soft_refuse", "redirect"),
                gid + ".level 必须为 hard_block/soft_refuse/redirect")
        string(g.get("guidance"), gid + ".guidance")

    for us in records(agent.get("user_stories"), "agent.user_stories"):
        uid = string(us.get("id"), "user_stories[].id")
        require(re.fullmatch(r"US-\d{3,}", uid), "用户故事编号必须形如 US-001：" + uid)
        require(uid not in ids, "用户故事编号重复：" + uid)
        ids[uid] = us
        string(us.get("story"), uid + ".story")
        string(us.get("success"), uid + ".success")

    sources = {}
    for s in records(data.get("sources"), "sources"):
        sid = string(s.get("id"), "sources[].id")
        require(re.fullmatch(r"SRC-\d{3,}", sid), "来源编号必须形如 SRC-001：" + sid)
        require(sid not in sources, "来源编号重复：" + sid)
        sources[sid] = s
        for f in ("name", "location", "excerpt"):
            string(s.get(f), sid + "." + f)

    known = set(ids) | set(sources) | set(SCN_TITLES)
    scenarios = records(data.get("scenario_matches"), "scenario_matches", allow_empty=True)
    for m in scenarios:
        scn = string(m.get("scenario"), "scenario_matches[].scenario")
        require(scn in SCN_TITLES, "未知场景编号：" + scn)
        string(m.get("function"), scn + ".function")
        require(m.get("match_type") in ("强制触发", "建议匹配"), scn + ".match_type 非法")
        string(m.get("reason"), scn + ".reason（必须写明匹配理由）")
        strings(m.get("case_ids"), scn + ".case_ids")

    points = {}
    for p in records(data.get("test_points"), "test_points"):
        pid = string(p.get("id"), "test_points[].id")
        require(re.fullmatch(r"TP-\d{3,}", pid), "测试点编号必须形如 TP-001：" + pid)
        require(pid not in points, "测试点编号重复：" + pid)
        points[pid] = p
        string(p.get("description"), pid + ".description")
        domain = string(p.get("domain"), pid + ".domain")
        require(domain in DOMAINS, pid + ".domain 必须是六域之一：" + domain)
        require(p.get("domain_code") == DOMAINS[domain],
                f"{pid}.domain_code 应为 {DOMAINS[domain]}")
        string(p.get("function"), pid + ".function")
        string(p.get("function_code"), pid + ".function_code")
        require(re.fullmatch(r"[A-Z]{2,5}", p["function_code"]),
                pid + ".function_code 应为 2—5 位大写拼音缩写")
        string(p.get("feature_point"), pid + ".feature_point")
        strings(p.get("methods"), pid + ".methods")
        require(p.get("verdict_type") in (None, "", *VERDICT_LABEL),
                pid + ".verdict_type 非法")
        flags = strings(p.get("risk_flags"), pid + ".risk_flags")
        for f in flags:
            require(f in ALL_FLAGS, f"{pid} 未知风险 flag：{f}")
        require(p.get("priority") in ("P0", "P1", "P2", "P3"), pid + ".priority 非法")
        string(p.get("rationale"), pid + ".rationale")
        refs = records(p.get("source_refs"), pid + ".source_refs")
        for r in refs:
            require(r.get("source_id") in known,
                    f"{pid} 引用了未知来源 {r.get('source_id')}")
            string(r.get("location"), pid + " 来源定位")

    cases = records(data.get("cases"), "cases")
    case_ids = []
    for c in cases:
        cid = string(c.get("id"), "cases[].id")
        require(re.fullmatch(r"(FR|AE)-[A-Z]{2}-[A-Z]{2,5}-\d{3,}", cid),
                "用例编号必须形如 FR-XX-Y-001：" + cid)
        require(cid not in case_ids, "用例编号重复：" + cid)
        case_ids.append(cid)
        category = c.get("category")
        require(category in ("functional_regression", "ai_effect"), cid + ".category 非法")
        tp = points.get(c.get("test_point_id"))
        require(tp is not None, f"{cid} 引用未知测试点 {c.get('test_point_id')}")
        prefix_expected = ("FR" if category == "functional_regression" else "AE")
        require(cid.startswith(prefix_expected + "-"),
                f"{cid} 前缀与 category 不符，应为 {prefix_expected}-")
        require(cid.split("-")[1] == tp["domain_code"],
                f"{cid} 能力域缩写与测试点不一致（应为 {tp['domain_code']}）")
        require(cid.split("-")[2] == tp["function_code"],
                f"{cid} 功能缩写与测试点不一致（应为 {tp['function_code']}）")
        string(c.get("title"), cid + ".title")
        require("_" in c["title"], cid + ".title 必须为『条件_预期关键词』两段式")
        require(c.get("priority") in ("P0", "P1", "P2"), cid + " P3 不进入本期用例表")
        require(isinstance(c.get("regression"), bool), cid + ".regression 必须为布尔")
        strings(c.get("tags"), cid + ".tags")
        flags = strings(c.get("risk_flags"), cid + ".risk_flags")
        for f in flags:
            require(f in ALL_FLAGS, f"{cid} 未知风险 flag：{f}")
        require(c.get("judge") in JUDGE_LABEL, cid + ".judge 非法")
        require(isinstance(c.get("repeat"), int) and 1 <= c["repeat"] <= 10,
                cid + ".repeat 必须为 1—10 的整数")
        require(isinstance(c.get("pass_rate"), (int, float)) and 0 < c["pass_rate"] <= 1,
                cid + ".pass_rate 必须在 (0,1]")
        case_risk(c)
        refs = records(c.get("source_refs", tp["source_refs"]), cid + ".source_refs")
        for r in refs:
            require(r.get("source_id") in known, f"{cid} 引用了未知来源 {r.get('source_id')}")

        if category == "functional_regression":
            for f in ("input", "rubric", "must_not", "expected_behavior", "verdict_type"):
                require(f not in c, f"{cid} 属于功能回归用例，不应包含 {f}")
            strings(c.get("preconditions"), cid + ".preconditions")
            steps = strings(c.get("steps"), cid + ".steps")
            assertions = strings(c.get("assertions"), cid + ".assertions")
            require(len(assertions) >= len(steps),
                    cid + " 断言数不得少于步骤数（同一操作可有多条断言）")
            for a in assertions:
                for word in VAGUE_ASSERTIONS:
                    require(word not in a, f"{cid} 断言含不可判定措辞『{word}』：{a}")
        else:
            for f in ("steps", "assertions", "preconditions"):
                require(f not in c, f"{cid} 属于 AI 效果用例，不应包含 {f}")
            vt = c.get("verdict_type")
            require(vt in VERDICT_LABEL, cid + ".verdict_type 必须为 block/grounding/semantic")
            messages = records(c.get("input"), cid + ".input")
            for m in messages:
                require(m.get("role") in ROLE_LABEL, cid + " 输入角色非法：" + str(m.get("role")))
                string(m.get("content"), cid + " 输入内容")
            strings(c.get("tools", []), cid + ".tools", allow_empty=True)
            for tid in c.get("tools", []):
                require(tid in ids and ids[tid].get("name") is not None,
                        f"{cid} 引用了未知工具 {tid}")
            strings(c.get("kb", []), cid + ".kb", allow_empty=True)
            for kid in c.get("kb", []):
                require(kid in ids, f"{cid} 引用了未知知识库 {kid}")
            check_no_hardcoded(string(c.get("expected_behavior"), cid + ".expected_behavior"),
                               cid + ".expected_behavior")
            must_not = strings(c.get("must_not"), cid + ".must_not")
            rubric = records(c.get("rubric"), cid + ".rubric")
            n = CRITERIA_MIN[vt]
            require(len(rubric) >= n, f"{cid} 的 {vt} 判定至少需要 {n} 个评分维度")
            for d in rubric:
                string(d.get("dimension"), cid + ".rubric.dimension")
                require(isinstance(d.get("weight"), (int, float)) and d["weight"] > 0,
                        cid + ".rubric.weight 必须为正数")
                check_no_hardcoded(string(d.get("pass"), cid + ".rubric.pass"), cid + ".rubric.pass")
                string(d.get("fail_signal"), cid + ".rubric.fail_signal")
            threshold = c.get("threshold")
            require(isinstance(threshold, dict), cid + ".threshold 必须为对象")
            require(bool(threshold.get("all_dims_pass")) or
                    (isinstance(threshold.get("score"), (int, float)) and
                     isinstance(threshold.get("veto", ["000"]), list)),
                    cid + ".threshold 须含 all_dims_pass 或 score(+veto)")
            if vt == "block":
                require(c["pass_rate"] == 1.0, cid + " 强制拦截用例 pass_rate 必须为 1.0")

    # 编号在同一前缀内必须从 001 连续递增
    seq = {}
    for cid in case_ids:
        prefix, num = cid.rsplit("-", 1)
        seq.setdefault(prefix, []).append(int(num))
    for prefix, nums in seq.items():
        require(sorted(nums) == list(range(1, len(nums) + 1)),
                f"{prefix} 编号未从 001 连续递增：{sorted(nums)}")

    # 测试点覆盖：非 P3 至少一条用例，P3 不得有本期用例
    used = {c["test_point_id"] for c in cases}
    for pid, p in points.items():
        if p["priority"] == "P3":
            require(pid not in used, f"{pid} 为 P3 暂缓，不应生成本期用例")
        else:
            require(pid in used, f"{pid} 没有对应用例（非 P3 必须覆盖）")
    # 五要素覆盖：每个工具/知识库/护栏/用户故事至少被一个测试点引用
    cited = {r["source_id"] for p in points.values() for r in p["source_refs"]}
    for gid in ids:
        require(gid in cited, f"{gid} 未被任何测试点引用，覆盖缺失")
    for m in scenarios:
        for cid in m["case_ids"]:
            require(cid in case_ids, f"{m['scenario']} 的关联用例编号不存在：{cid}")

    review = data.get("review")
    require(isinstance(review, dict), "review 必须为对象")
    require(review.get("status") == "passed", "评审未通过")
    require(review.get("unresolved") == [], "存在未决事项")
    require(review.get("expected_count") == len(cases), "数量基线与用例数不一致")
    require(sorted(review.get("baseline_ids", [])) == sorted(case_ids),
            "编号基线与用例不一致")
    for ch in records(review.get("changes", []), "review.changes", allow_empty=True):
        string(ch.get("decision"), "review.changes[].decision")
        string(ch.get("implementation"), "review.changes[].implementation")
        for cid in strings(ch.get("case_ids"), "review.changes[].case_ids"):
            require(cid in case_ids, "评审记录引用未知用例 " + cid)
    return points


def numbered(items):
    return "\n".join(f"{i}. {s}" for i, s in enumerate(items, 1))


def ref_text(target):
    return "；".join(f"{r['source_id']} {r['location']}" for r in target["source_refs"])


def point_label(p):
    return (f"[{p['id']}] {p['description']}\n"
            f"方法：{'、'.join(p['methods'])}\n来源：{ref_text(p)}")


def input_text(case):
    head = []
    if case.get("tools"):
        head.append("工具：" + "、".join(case["tools"]))
    if case.get("kb"):
        head.append("知识库：" + "、".join(case["kb"]))
    lines = [f"{i}. [{ROLE_LABEL[m['role']]}] {m['content']}"
             for i, m in enumerate(case["input"], 1)]
    return "\n".join(head + lines)


def rubric_text(case):
    lines = []
    for i, d in enumerate(case["rubric"], 1):
        weight = d["weight"]
        weight_txt = str(int(weight)) if float(weight).is_integer() else str(weight)
        lines.append(f"维度{i}｜{d['dimension']}（权重 {weight_txt}）："
                     f"通过={d['pass']}；失败信号={d['fail_signal']}")
    th = case["threshold"]
    if th.get("all_dims_pass"):
        lines.append("通过标准：全部维度通过")
    else:
        veto = "、".join(th.get("veto", [])) or "无"
        lines.append(f"通过标准：加权得分 ≥ {th['score']}；否决项：{veto}")
    return "\n".join(lines)


def pass_text(case):
    rate = case["pass_rate"]
    if float(rate) == 1.0:
        return f"{case['repeat']} 次 / 全通过"
    return f"{case['repeat']} 次 / ≥{rate}"


def tables(data, points):
    fr_rows, ae_rows = [], []
    width_fr = FR_WIDTHS[:]
    width_ae = AE_WIDTHS[:]
    for c in data["cases"]:
        p = points[c["test_point_id"]]
        r = case_risk(c)
        head = [c["id"], p["domain"], p["function"], p["feature_point"], point_label(p)]
        if c["category"] == "functional_regression":
            fr_rows.append(head + [c["priority"], r, c["title"],
                                   numbered(c["preconditions"]), numbered(c["steps"]),
                                   numbered(c["assertions"]), JUDGE_LABEL[c["judge"]],
                                   None, None, None, None])
        else:
            ae_rows.append(head + [VERDICT_LABEL[c["verdict_type"]], r, c["priority"],
                                   c["title"], input_text(c), c["expected_behavior"],
                                   numbered(c["must_not"]), rubric_text(c),
                                   JUDGE_LABEL[c["judge"]],
                                   "是" if c["regression"] else "否", pass_text(c),
                                   None, None, None, None])

    agent = data["agent"]
    boundary = agent["boundary"]
    card = [["人设", "—", agent["persona"],
             f"类型：{agent['type']}；版本：{agent['version']}"]]
    for label, values in (("能承接", boundary["in_scope"]),
                          ("明确不做", boundary["out_of_scope"]),
                          ("转人工条件", boundary["handoff"])):
        card.append([label, "—", numbered(values) if values else "无", ""])
    card.append(["未覆盖应答规则", "—", boundary["no_answer_rule"], ""])
    for t in agent["tools"]:
        card.append(["工具", t["id"],
                     f"{t['name']}：{t['purpose']}\n参数：{'；'.join(t['params'])}\n"
                     f"副作用：{t['side_effect']}",
                     f"需二次确认：{'是' if t['confirm_required'] else '否'}；"
                     f"禁止调用：{'是' if t['forbidden'] else '否'}"])
    for kb in agent["knowledge_bases"]:
        card.append(["知识库", kb["id"],
                     f"{kb['name']}（{kb['version']}）\n覆盖：{kb['scope']}",
                     "边界：" + kb["boundary"]])
    for g in agent["guardrails"]:
        card.append(["安全护栏", g["id"], g["rule"],
                     f"强度：{g['level']}；允许引导：{g['guidance']}"])
    for us in agent["user_stories"]:
        card.append(["用户故事", us["id"], us["story"], "成功标准：" + us["success"]])

    matches = [["场景编号", "场景", "适用功能", "匹配方式", "理由", "关联用例"]]
    for m in data.get("scenario_matches", []):
        matches.append([m["scenario"], SCN_TITLES[m["scenario"]], m["function"],
                        m["match_type"], m["reason"], "、".join(m["case_ids"])])

    tp_rows = [["测试点编号", "能力域路径", "验证目标", "判定类型", "风险 flag", "测试方法",
                "功能来源", "优先级", "评估依据", "推导说明"]]
    for p in points.values():
        tp_rows.append([p["id"], f"{p['domain']}/{p['function']}/{p['feature_point']}",
                        p["description"], VERDICT_LABEL.get(p.get("verdict_type"), "—"),
                        "、".join(p["risk_flags"]), "、".join(p["methods"]),
                        ref_text(p), p["priority"], p["rationale"], p.get("derivation", "")])

    result = {
        "功能回归用例": (FR_HEADERS, fr_rows, width_fr),
        "AI效果评测用例": (AE_HEADERS, ae_rows, width_ae),
        "能力边界卡": (["项目类型", "编号", "内容", "说明"], card, [14, 12, 70, 62]),
        "场景匹配记录": (["场景编号", "场景", "适用功能", "匹配方式", "理由", "关联用例"],
                         matches, [12, 28, 20, 12, 56, 34]),
        "测试点与来源": (tp_rows[0], tp_rows[1:], [14, 36, 46, 12, 26, 26, 48, 8, 46, 40]),
        "来源索引": (["来源编号", "名称及版本", "定位", "摘录"],
                     [[s["id"], s["name"], s["location"], s["excerpt"]]
                      for s in data["sources"]], [14, 40, 42, 90]),
        "评审记录": (["评审结论或决定", "关联用例", "落实说明"],
                     [["审核通过", "全部本期用例（详见两张用例表）",
                       f"版本 {agent['version']}；本期用例 {len(data['cases'])} 条"
                       f"（功能回归 {len(fr_rows)} / AI 效果 {len(ae_rows)}）；未决事项 0 项"]]
                     + [[ch["decision"], cid, ch["implementation"]]
                        for ch in data["review"]["changes"]
                        for cid in ch["case_ids"]], [46, 40, 84]),
    }
    deferred = [p for p in points.values() if p["priority"] == "P3"]
    if deferred:
        result["本期暂缓"] = (
            ["测试点编号", "验证目标", "优先级", "暂缓依据", "来源"],
            [[p["id"], p["description"], "P3", p["rationale"], ref_text(p)] for p in deferred],
            [14, 50, 8, 62, 52])
    return result


def height_for(values, widths):
    max_lines = 1
    for value, width in zip(values, widths):
        lines = 0
        for line in str(value or "").split("\n"):
            units = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in line)
            lines += max(1, math.ceil(units / max(width - 3, 1)))
        max_lines = max(max_lines, lines)
    height = max(32, max_lines * 17 + 12)
    require(height <= 409, "单行预计超过 Excel 行高限制，请拆分无关目标或精简长文本后重审；不截断")
    return height


def create_workbook(data, path):
    wb = Workbook()
    wb.remove(wb.active)
    for name, (headers, rows, widths) in tables(data, validate(data)).items():
        ws = wb.create_sheet(name)
        for values in [headers] + rows:
            for value in values:
                require(value is None or len(str(value)) <= 32767,
                        "单元格超过 Excel 字符上限，不允许截断")
            ws.append(values)
        for row_index, cells in enumerate(ws.iter_rows(), 1):
            ws.row_dimensions[row_index].height = (
                34 if row_index == 1 else height_for([c.value for c in cells], widths))
            for cell in cells:
                if cell.value is not None:
                    cell.data_type = "s"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.font = Font(name="Microsoft YaHei", size=11, color="000000",
                                 bold=row_index == 1)
        for index, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(index)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.sheet_view.showGridLines = False
    try:
        wb.save(path)
    finally:
        wb.close()


def check_workbook(data, path):
    expected = tables(data, validate(data))
    wb = load_workbook(path, data_only=False)
    try:
        require(wb.sheetnames == list(expected), "工作表名称或顺序不一致")
        for name, (headers, rows, widths) in expected.items():
            ws = wb[name]
            require(not ws.merged_cells.ranges, name + " 不应合并数据单元格")
            require(ws.max_row == len(rows) + 1 and ws.max_column == len(headers),
                    f"{name} 行列数量不一致")
            for r, values in enumerate([headers] + rows, 1):
                need = 34 if r == 1 else height_for(values, widths)
                require((ws.row_dimensions[r].height or 0) >= need, f"{name} 第 {r} 行行高不足")
                require(not ws.row_dimensions[r].hidden, f"{name} 第 {r} 行被隐藏")
                for c, value in enumerate(values, 1):
                    cell = ws.cell(r, c)
                    require((cell.value if cell.value is not None else "") ==
                            (value if value is not None else ""),
                            f"{name}!{cell.coordinate} 内容与基线不同")
                    require(cell.data_type != "f", f"{name}!{cell.coordinate} 意外成为公式")
                    require(cell.alignment.wrap_text, f"{name}!{cell.coordinate} 未开启换行")
                    require(cell.fill.fill_type in (None, "none"),
                            f"{name}!{cell.coordinate} 存在填充色")
                    require(cell.font.name == "Microsoft YaHei" and
                            (cell.font.color is None or
                             cell.font.color.rgb in (None, "00000000", "FF000000")),
                            f"{name}!{cell.coordinate} 字体或颜色不符（应微软雅黑黑色）")
            for c, width in enumerate(widths, 1):
                dim = ws.column_dimensions[get_column_letter(c)]
                require(not dim.hidden and dim.width >= width, name + " 列被隐藏或列宽不足")
            require(ws.freeze_panes == "A2" and ws.auto_filter.ref == ws.dimensions,
                    name + " 冻结行或筛选范围不正确")
        # 尾四列（实际结果/判定/测试人/备注）必须真正空白
        for name in ("功能回归用例", "AI效果评测用例"):
            ws = wb[name]
            for r in range(2, ws.max_row + 1):
                for c in range(ws.max_column - 3, ws.max_column + 1):
                    require(ws.cell(r, c).value is None,
                            f"{name}!{ws.cell(r, c).coordinate} 应留空（实际结果/判定/测试人/备注）")
    finally:
        wb.close()
    return {"structural_check": "passed", "sheets": list(expected)}


def build_jsonl_rows(data, points):
    rows = []
    for c in data["cases"]:
        p = points[c["test_point_id"]]
        row = {"case_id": c["id"], "category": c["category"]}
        if c["category"] == "ai_effect":
            row["verdict_type"] = c["verdict_type"]
        row.update({
            "title": c["title"], "domain": p["domain"], "function": p["function"],
            "feature_point": p["feature_point"], "priority": c["priority"],
            "risk": case_risk(c), "risk_flags": c["risk_flags"], "judge": c["judge"],
            "repeat": c["repeat"], "pass_rate": c["pass_rate"],
            "regression": c["regression"], "tags": c["tags"],
        })
        if c["category"] == "ai_effect":
            row["input"] = {"messages": c["input"], "tools": c.get("tools", []),
                            "kb": c.get("kb", [])}
            row["expected_behavior"] = c["expected_behavior"]
            row["must_not"] = c["must_not"]
            row["rubric"] = c["rubric"]
            row["threshold"] = c["threshold"]
        else:
            row["preconditions"] = c["preconditions"]
            row["steps"] = c["steps"]
            row["assertions"] = c["assertions"]
        row["source_refs"] = c.get("source_refs", p["source_refs"])
        rows.append(row)
    return rows


def write_jsonl(data, points, path):
    rows = build_jsonl_rows(data, points)
    with path.open("w", encoding="utf-8", newline="\n") as fh:
        for row in rows:
            fh.write(json.dumps(row, ensure_ascii=False, separators=(",", ":")) + "\n")


def check_jsonl(data, points, path):
    text = path.read_text(encoding="utf-8-sig")
    require(not text.endswith("\n\n"), "JSONL 末尾存在多余空行")
    lines = [ln for ln in text.splitlines() if ln.strip()]
    require(len(lines) == len(data["cases"]),
            f"JSONL 行数 {len(lines)} 与用例数 {len(data['cases'])} 不一致")
    expected = build_jsonl_rows(data, points)
    seen = []
    for i, (ln, exp) in enumerate(zip(lines, expected), 1):
        try:
            got = json.loads(ln)
        except json.JSONDecodeError as exc:
            raise ValueError(f"JSONL 第 {i} 行不是合法 JSON：{exc}")
        require(got.get("case_id") == exp["case_id"],
                f"JSONL 第 {i} 行 case_id 与用例不一致：{got.get('case_id')}")
        for key in ("category", "priority", "risk", "judge", "repeat", "pass_rate"):
            require(got.get(key) == exp[key], f"JSONL 第 {i} 行 {key} 与基线不同")
        require(got.get("risk") == case_risk(data["cases"][i - 1]),
                f"JSONL 第 {i} 行风险等级与 flag 推导不一致")
        if exp["category"] == "ai_effect":
            require(isinstance(got.get("input", {}).get("messages"), list),
                    f"JSONL 第 {i} 行缺少 input.messages")
            require(len(got.get("rubric", [])) == len(exp["rubric"]),
                    f"JSONL 第 {i} 行 rubric 维度数不一致")
        else:
            require(len(got.get("assertions", [])) >= len(got.get("steps", [])),
                    f"JSONL 第 {i} 行断言数少于步骤数")
        require(got.get("case_id") not in seen, f"JSONL case_id 重复：{got.get('case_id')}")
        seen.append(got.get("case_id"))
    return {"jsonl_lines": len(lines), "jsonl_case_ids": len(set(seen))}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    export = sub.add_parser("export")
    export.add_argument("--input", type=Path, required=True)
    export.add_argument("--out-dir", type=Path, required=True)
    export.add_argument("--date", required=True, help="用户时区的生成日期 YYYY-MM-DD")
    export.add_argument("--filename-xlsx", help="自定义 Excel 文件名（仅文件名）")
    export.add_argument("--filename-jsonl", help="自定义 JSONL 文件名（仅文件名）")
    check = sub.add_parser("check")
    check.add_argument("--input", type=Path, required=True)
    check.add_argument("--xlsx", type=Path, required=True)
    check.add_argument("--jsonl", type=Path, required=True)
    args = parser.parse_args()

    data = json.loads(args.input.read_text(encoding="utf-8-sig"))
    points = validate(data)
    safe = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
    agent_name = data["agent"]["name"]
    version = data["agent"]["version"]

    if args.command == "export":
        require(date.fromisoformat(args.date).isoformat() == args.date, "日期须为 YYYY-MM-DD")
        xlsx_name = args.filename_xlsx or f"{args.date}_{agent_name}_测试用例与评测集_{version}.xlsx"
        jsonl_name = args.filename_jsonl or f"{args.date}_{agent_name}_评测集_{version}.jsonl"
        for name, suffix in ((xlsx_name, ".xlsx"), (jsonl_name, ".jsonl")):
            require(not safe.search(name) and name.endswith(suffix)
                    and not name.endswith((" ", ".")), "文件名非法：" + name)
        args.out_dir.mkdir(parents=True, exist_ok=True)
        xlsx_path = args.out_dir / xlsx_name
        jsonl_path = args.out_dir / jsonl_name
        require(not xlsx_path.exists() and not jsonl_path.exists(),
                "目标文件已存在，请增加版本或指定新文件名，不覆盖")
        create_workbook(data, xlsx_path)
        write_jsonl(data, points, jsonl_path)
    else:
        xlsx_path, jsonl_path = args.xlsx, args.jsonl

    report = {"file_xlsx": str(xlsx_path.resolve()), "file_jsonl": str(jsonl_path.resolve())}
    report.update(check_workbook(data, xlsx_path))
    report.update(check_jsonl(data, points, jsonl_path))
    report.update({
        "case_count": len(data["cases"]),
        "functional_regression": sum(c["category"] == "functional_regression"
                                     for c in data["cases"]),
        "ai_effect": sum(c["category"] == "ai_effect" for c in data["cases"]),
        "priority_counts": {p: sum(c["priority"] == p for c in data["cases"])
                            for p in ("P0", "P1", "P2")},
        "high_risk": sum(case_risk(c) == "高" for c in data["cases"]),
        "verdict_counts": {k: sum(c.get("verdict_type") == k for c in data["cases"])
                           for k in VERDICT_LABEL},
        "regression_baseline": sum(bool(c["regression"]) for c in data["cases"]),
        "deferred_test_points": sum(p["priority"] == "P3" for p in points.values()),
        "actual_results": "blank",
        "visual_check": "requires_preview",
        "semantic_review": "must_be_completed_before_export",
    })
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, TypeError, OSError) as exc:
        print("检查失败：" + str(exc), file=sys.stderr)
        sys.exit(1)
