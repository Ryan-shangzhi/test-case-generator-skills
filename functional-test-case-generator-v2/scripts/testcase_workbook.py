#!/usr/bin/env python3
"""功能测试用例 Excel 生成与检查（2.0：按产品端分层、单文件多 sheet、无填充色黑字）。

用法:
  python3 testcase_workbook.py export --input <已审核.json> --out-dir <交付目录> --date <YYYY-MM-DD> [--filename 自定义.xlsx]
  python3 testcase_workbook.py check --input <已审核.json> --workbook <生成.xlsx>

输入 JSON 结构见 references/case-and-delivery-contract.md 第 3 节。
样式约定：所有单元格（含表头）无填充色、字体黑色；表头加粗；微软雅黑 11 号；
自动换行、冻结首行、自动筛选、按内容列宽行高。实际结果/判定/测试人/备注留空。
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

CASE_HEADERS = {
    "web": ["用例编号", "子系统", "模块", "功能", "功能点", "测试点", "优先级",
            "用例名称", "前置条件", "测试步骤", "预期结果", "实际结果", "判定", "测试人", "备注"],
    "app": ["用例编号", "一级模块", "二级模块", "功能", "功能点", "测试点", "优先级",
            "用例名称", "前置条件", "测试步骤", "预期结果", "实际结果", "判定", "测试人", "备注"],
    "hmi": ["用例编号", "一级模块", "二级模块", "功能", "功能点", "测试点", "优先级",
            "用例名称", "前置条件", "测试步骤", "预期结果", "实际结果", "判定", "测试人", "备注"],
    "remote_driving": ["用例编号", "模块（监控舱、驾驶舱）", "功能", "功能点", "测试点", "优先级",
                       "用例名称", "前置条件", "测试步骤", "预期结果", "实际结果", "判定", "测试人", "备注"],
}

# 各端层级列对应的 hierarchy 键（与表头第 2~4 列对齐）
HIERARCHY_KEYS = {
    "web": ["subsystem", "module", "function"],
    "app": ["level1_module", "level2_module", "function"],
    "hmi": ["level1_module", "level2_module", "function"],
    "remote_driving": ["module", "function"],
}

CASE_WIDTHS = {
    "web": [20, 18, 16, 18, 18, 42, 8, 40, 36, 52, 52, 24, 8, 10, 24],
    "app": [20, 18, 16, 18, 18, 42, 8, 40, 36, 52, 52, 24, 8, 10, 24],
    "hmi": [20, 18, 16, 18, 18, 42, 8, 40, 36, 52, 52, 24, 8, 10, 24],
    "remote_driving": [20, 22, 18, 18, 42, 8, 40, 36, 52, 52, 24, 8, 10, 24],
}

EMPTY_TAIL = {"web": 4, "app": 4, "hmi": 4, "remote_driving": 4}  # 实际结果/判定/测试人/备注
PRIORITIES = ("P0", "P1", "P2", "P3")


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


def strings(value, label):
    require(isinstance(value, list) and value and all(isinstance(s, str) and s.strip() for s in value),
            label + " 必须为非空字符串数组")
    return value


def validate(data):
    require(isinstance(data, dict), "输入必须是 JSON 对象")
    platform = string(data.get("platform"), "platform")
    require(platform in CASE_HEADERS, "platform 必须为 web / app / hmi / remote_driving")
    string(data.get("product_name"), "product_name")
    string(data.get("version"), "version")
    require(data.get("priority_assessment") == "completed", "优先级评估未完成")

    groups = records(data.get("groups"), "groups")
    sheet_names = []
    for g in groups:
        name = string(g.get("sheet_name"), "groups[].sheet_name")
        if platform == "remote_driving":
            require(name in ("监控舱", "驾驶舱"), "远程驾驶系统 sheet 只能为 监控舱 / 驾驶舱")
        sheet_names.append(name)
    require(len(sheet_names) == len(set(sheet_names)), "sheet 名称重复")

    sources = {s["id"]: s for s in records(data.get("sources"), "sources")}
    points = {}
    for p in records(data.get("test_points"), "test_points"):
        pid = string(p.get("id"), "test_points[].id")
        require(pid not in points, "测试点编号重复: " + pid)
        string(p.get("description"), pid + ".description")
        strings(p.get("methods"), pid + ".methods")
        refs = records(p.get("source_refs"), pid + ".source_refs")
        for r in refs:
            require(r.get("source_id") in sources, pid + " 引用未知来源 " + str(r.get("source_id")))
            string(r.get("location"), pid + " 来源定位")
        require(p.get("priority") in PRIORITIES, pid + " 优先级非法")
        string(p.get("rationale"), pid + " 评估依据")
        points[pid] = p

    cases = records(data.get("cases"), "cases")
    ids = []
    for c in cases:
        cid = string(c.get("id"), "cases[].id")
        require(cid not in ids, "用例编号重复: " + cid)
        ids.append(cid)
        sheet = string(c.get("sheet"), cid + ".sheet")
        require(sheet in sheet_names, cid + " 所属 sheet 未在 groups 中定义: " + sheet)
        h = c.get("hierarchy")
        require(isinstance(h, dict), cid + ".hierarchy 必须为对象")
        for key in HIERARCHY_KEYS[platform]:
            string(h.get(key), f"{cid}.hierarchy.{key}")
        string(c.get("feature_point"), cid + ".feature_point")
        require(c.get("test_point_id") in points, cid + " 引用未知测试点")
        require(points[c["test_point_id"]]["priority"] == c.get("priority"),
                cid + " 优先级与测试点不一致")
        string(c.get("title"), cid + ".title")
        require(c.get("priority") in ("P0", "P1", "P2"), cid + " P3 不进入本期用例表")
        strings(c.get("preconditions"), cid + ".preconditions")
        steps = strings(c.get("steps"), cid + ".steps")
        expected = strings(c.get("expected"), cid + ".expected")
        require(len(steps) == len(expected), cid + " 步骤与预期条数不一致")
        for f in ("actual_result", "verdict", "tester", "remarks"):
            require(c.get(f) in (None, ""), cid + "." + f + " 必须留空，由执行人填写")
    require(len(ids) == len(set(ids)), "用例编号必须全局唯一")

    review = data.get("review")
    require(isinstance(review, dict), "review 必须为对象")
    require(review.get("status") == "passed", "评审未通过")
    require(review.get("unresolved") == [], "存在未决事项")
    require(review.get("expected_count") == len(cases), "数量基线与用例数不一致")
    require(sorted(review.get("baseline_ids", [])) == sorted(ids), "编号基线与用例不一致")
    for ch in records(review.get("changes", []), "review.changes", allow_empty=True):
        string(ch.get("decision"), "review.changes[].decision")
        string(ch.get("implementation"), "review.changes[].implementation")
        for cid in records(ch.get("case_ids"), "review.changes[].case_ids"):
            require(cid in ids, "评审记录引用未知用例 " + str(cid))
    return points


def numbered(items):
    return "\n".join(f"{i}. {s}" for i, s in enumerate(items, 1))


def ref_text(point):
    return "；".join(f"{r['source_id']} {r['location']}" for r in point["source_refs"])


def hierarchy_values(platform, case):
    return [case["hierarchy"][k] for k in HIERARCHY_KEYS[platform]]


def tables(data):
    platform = data["platform"]
    points = validate(data)
    headers = CASE_HEADERS[platform]
    widths = CASE_WIDTHS[platform]
    result = {}

    for g in data["groups"]:
        name = g["sheet_name"]
        rows = []
        for case in data["cases"]:
            if case["sheet"] != name:
                continue
            point = points[case["test_point_id"]]
            label = (f"[{point['id']}] {point['description']}\n"
                     f"方法：{'、'.join(point['methods'])}\n来源：{ref_text(point)}")
            rows.append(
                [case["id"], *hierarchy_values(platform, case), case["feature_point"], label,
                 case["priority"], case["title"], numbered(case["preconditions"]),
                 numbered(case["steps"]), numbered(case["expected"]), None, None, None, None])
        result[name] = (headers, rows, widths)

    h_cols = "、".join(CASE_HEADERS[platform][1:len(HIERARCHY_KEYS[platform]) + 1] + ["功能"])
    result["测试点与来源"] = (
        ["测试点编号", "层级路径", "测试点", "测试方法", "功能来源", "优先级", "评估依据", "推导说明"],
        [[p["id"], "", p["description"], "、".join(p["methods"]), ref_text(p), p["priority"],
          p["rationale"], p.get("derivation", "")] for p in points.values()],
        [20, 30, 48, 28, 50, 12, 48, 48])
    result["来源索引"] = (
        ["来源编号", "来源名称及版本", "定位", "摘录"],
        [[s["id"], s["name"], s["location"], s["excerpt"]] for s in data["sources"]],
        [20, 36, 44, 90])
    result["评审记录"] = (
        ["评审结论或决定", "关联用例", "落实说明"],
        [["审核通过", "全部本期用例（详见各用例表）",
          f"版本 {data['version']}；本期用例 {len(data['cases'])} 条；未决事项 0 项"]]
        + [[c["decision"], case_id, c["implementation"]]
           for c in data["review"]["changes"] for case_id in c["case_ids"]], [46, 40, 80])

    deferred = [p for p in points.values() if p["priority"] == "P3"]
    if deferred:
        result["本期暂缓"] = (["测试点编号", "测试点", "优先级", "暂缓依据", "来源"],
                             [[p["id"], p["description"], "P3", p["rationale"], ref_text(p)]
                              for p in deferred], [20, 50, 12, 60, 60])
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
    require(height <= 409, "单行预计超过 Excel 行高限制，请调整内容排版或拆分无关目标后重审；不截断文本")
    return height


def create_workbook(data, path):
    wb = Workbook()
    wb.remove(wb.active)
    for name, (headers, rows, widths) in tables(data).items():
        ws = wb.create_sheet(name)
        for values in [headers] + rows:
            for value in values:
                require(value is None or len(str(value)) <= 32767,
                        "单元格超过 Excel 字符限制，不允许截断")
            ws.append(values)
        for row_index, cells in enumerate(ws.iter_rows(), 1):
            ws.row_dimensions[row_index].height = 34 if row_index == 1 else height_for(
                [c.value for c in cells], widths)
            for cell in cells:
                if cell.value is not None:
                    cell.data_type = "s"  # Treat =, +, @, and other requirement text literally.
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                # 无填充色、字体统一黑色；表头加粗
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
    platform = data["platform"]
    expected = tables(data)
    n_case_cols = len(CASE_HEADERS[platform])
    wb = load_workbook(path, data_only=False)
    try:
        require(wb.sheetnames == list(expected), "工作表名称或顺序不一致")
        for name, (headers, rows, widths) in expected.items():
            ws = wb[name]
            require(not ws.merged_cells.ranges, name + "不应合并数据单元格")
            require(ws.max_row == len(rows) + 1 and ws.max_column == len(headers),
                    name + "行列数量不一致")
            for r, values in enumerate([headers] + rows, 1):
                required_height = 34 if r == 1 else height_for(values, widths)
                require((ws.row_dimensions[r].height or 0) >= required_height,
                        f"{name} 第 {r} 行行高不足")
                require(not ws.row_dimensions[r].hidden, f"{name} 第 {r} 行被隐藏")
                for c, value in enumerate(values, 1):
                    cell = ws.cell(r, c)
                    # Excel round-trips empty strings to None.
                    require((cell.value if cell.value is not None else "") ==
                            (value if value is not None else ""), f"{name}!{cell.coordinate} 内容与基线不同")
                    require(cell.data_type != "f", f"{name}!{cell.coordinate} 意外成为公式")
                    require(cell.alignment.wrap_text, f"{name}!{cell.coordinate} 未开启换行")
                    # 样式：无填充色、黑色字体
                    require(cell.fill.fill_type in (None, "none"),
                            f"{name}!{cell.coordinate} 存在填充色，应为无填充")
                    require(cell.font.name == "Microsoft YaHei" and
                            (cell.font.color is None or cell.font.color.rgb in (None, "00000000", "FF000000")),
                            f"{name}!{cell.coordinate} 字体或颜色不符（应微软雅黑黑色）")
            for c, width in enumerate(widths, 1):
                dim = ws.column_dimensions[get_column_letter(c)]
                require(not dim.hidden and dim.width >= width, name + "列被隐藏或列宽不足")
            require(ws.freeze_panes == "A2" and ws.auto_filter.ref == ws.dimensions,
                    name + "冻结行或筛选范围不正确")
        # 用例 sheet 的末尾四列（实际结果/判定/测试人/备注）必须真正空白
        for g in data["groups"]:
            ws = wb[g["sheet_name"]]
            n_rows = sum(1 for c in data["cases"] if c["sheet"] == g["sheet_name"]) + 1
            for r in range(2, n_rows + 1):
                for c in range(n_case_cols - 3, n_case_cols + 1):
                    require(ws.cell(r, c).value is None,
                            f"{g['sheet_name']}!{ws.cell(r, c).coordinate} 应留空（实际结果/判定/测试人/备注）")
    finally:
        wb.close()
    counts = {p: sum(c["priority"] == p for c in data["cases"]) for p in ("P0", "P1", "P2")}
    return {"structural_check": "passed", "platform": platform,
            "sheets": wb.sheetnames if not wb.sheetnames else list(expected),
            "case_count": len(data["cases"]),
            "priority_counts": counts, "actual_results": "blank",
            "deferred_test_points": sum(p["priority"] == "P3" for p in data["test_points"]),
            "visual_check": "requires_preview", "semantic_review": "must_be_completed_before_export"}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    export = sub.add_parser("export")
    export.add_argument("--input", type=Path, required=True)
    export.add_argument("--out-dir", type=Path, required=True)
    export.add_argument("--date", required=True, help="用户时区的生成日期 YYYY-MM-DD")
    export.add_argument("--filename", help="用户自定义文件名，仅文件名，必须为 .xlsx")
    check = sub.add_parser("check")
    check.add_argument("--input", type=Path, required=True)
    check.add_argument("--workbook", type=Path, required=True)
    args = parser.parse_args()
    data = json.loads(args.input.read_text(encoding="utf-8-sig"))
    validate(data)
    if args.command == "export":
        require(date.fromisoformat(args.date).isoformat() == args.date, "日期须为 YYYY-MM-DD")
        name = args.filename or (f"{args.date}_{data['product_name']}_"
                                 f"功能测试用例_{data['version']}.xlsx")
        require(not re.search(r'[<>:"/\\|?*\x00-\x1f]', name) and name.endswith(".xlsx")
                and not name.endswith((" ", ".")), "文件名非法；涉及名称替换时先确认命名")
        path = args.out_dir / name
        require(not path.exists(), "文件已存在，请增加版本或指定新文件名，不覆盖")
        args.out_dir.mkdir(parents=True, exist_ok=True)
        create_workbook(data, path)
    else:
        path = args.workbook
    report = check_workbook(data, path)
    report["file"] = str(path.resolve())
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, TypeError, OSError) as exc:
        print("检查失败：" + str(exc), file=sys.stderr)
        sys.exit(1)
