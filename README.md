# 测试用例生成 Skills

![License: MIT](https://img.shields.io/badge/license-MIT-blue) ![Python](https://img.shields.io/badge/python-3.x-green) ![Skills](https://img.shields.io/badge/skills-2-orange)

把「写测试用例」这件事拆成可执行、可追溯、可交付的工作流，封装成两个可直接安装使用的 Skill。

两个 Skill 面向不同代际的被测对象：**传统软件功能** 与 **AI Agent**。后者不是给按钮表单写用例，而是给"会调工具、会查知识库、有安全护栏的智能体"写回归用例与效果评测集。

## 包含什么

| 目录 | 名称 | 被测对象 | 主要交付 |
| --- | --- | --- | --- |
| `functional-test-case-generator-v2/` | 功能测试用例生成 2.1 | Web / App·小程序 / 车载屏 HMI / 远程驾驶系统 | 单 Excel（多 sheet，按端拆分） |
| `functional-test-case-generator-v2.2/` | AI Agent 测试用例生成 2.2 | 具备 Persona、工具、知识库、护栏、用户故事的 AI Agent | Excel 用例表 + JSONL 评测集 |

## 快速开始

每个目录都是一个独立的 Skill，把整个目录放到支持 SKILL.md 的 Agent 环境中即可被识别调用。触发方式见各自的 `SKILL.md` frontmatter：

- v2.1 —— 当用户要求「生成测试用例」「写测试用例」「把需求转成用例」「导出用例 Excel」时使用。
- v2.2 —— 当用户要求「给 Agent 出测试用例」「写评测用例」「做评测集」「Agent 回归用例」「智能体测试用例」时使用。

脚本依赖（仅导出 Excel / JSONL 时需要）：

```bash
pip install openpyxl
```

v2.1 导出示例：

```bash
python functional-test-case-generator-v2/scripts/testcase_workbook.py export \
  --input <已审核.json> --out-dir <交付目录> --date YYYY-MM-DD
python functional-test-case-generator-v2/scripts/testcase_workbook.py check \
  --input <已审核.json> --workbook <生成.xlsx>
```

v2.2 导出示例：

```bash
cd functional-test-case-generator-v2.2/examples
python ../scripts/build_eval_assets.py export \
  --input sample_agent_case_input.json --out-dir ./out --date YYYY-MM-DD
```

## 设计取舍（为什么这样做）

这些是这个 Skill 里真正花心思的地方，也是理解它的入口：

1. **先确认边界，再动手写用例。** v2.1 强制先识别产品端与归属层级并经用户确认（门禁不可跳过）；v2.2 强制先输出「Agent 能力边界卡」再生成用例。原因：层级判断错了，后面所有编号、sheet 拆分、命名全错。
2. **每条用例都要可追溯。** 来源编号（`SRC-001`）、测试点编号（`TP-001`）、能力编号（`T/KB/GRD/US`）贯穿始终，区分"来源明确 / 用户确认 / 待确认 / 不适用"，不把经验猜测写成产品规则。
3. **AI 用例的预期不写死文本。** 模型输出天然多样，所以 v2.2 把判定拆成三类——强制拦截 / 引用约束 / 语义合规，预期写成可观测的行为判定，而不是逐字断言。
4. **两条用例线分开。** v2.2 区分「功能回归用例（FR）」与「AI 效果评测用例（AE）」：前者测确定性行为，可程序断言；后者测输出质量，允许用模型判定与阈值。混在一条里就无法自动化评测。
5. **异常与恢复成对出现。** 异常流程必须配恢复流程，不能只测"出错"不测"怎么回到正常"。
6. **交付即检查。** 导出脚本会回读 Excel、核对数量基线、检查编号连续唯一、确认无填充色黑字体、结果列留空；脚本替代不了需求审核，但能拦住低级错误。

## 目录结构

```
functional-test-case-generator-v2/
├── SKILL.md                  # 六步工作流与交付约定
├── agents/openai.yaml        # 平台展示信息
├── references/               # 按需加载的方法库（不一次性塞进上下文）
│   ├── 功能细化.md / 产品功能清单.md / 异常场景库.md
│   ├── black-box-methods.md / method-selection.md
│   ├── case-and-delivery-contract.md / review-checklist.md
└── scripts/testcase_workbook.py

functional-test-case-generator-v2.2/
├── SKILL.md
├── agents/openai.yaml
├── examples/                 # 虚构的 Agent 规格样例，用于验证脚本可运行
├── references/               # Agent 规格采集 / 场景库 / 评测分类 / 判定合同 等
└── scripts/build_eval_assets.py
```

`references/` 按需加载而不是全部写进 `SKILL.md`，是为了控制上下文长度——只有在某一步真正需要时才读取对应方法库。

## 许可

MIT，详见 [LICENSE](LICENSE)。
