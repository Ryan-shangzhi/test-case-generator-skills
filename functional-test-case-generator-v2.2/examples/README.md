# 示例输入说明

`sample_agent_case_input.json` 是**用于验证脚本可运行的结构样例**，其中的 Agent 名称、工具、知识库、护栏、用户故事均为虚构内容，**不是任何真实产品的规格**，不得作为业务事实引用或复制进正式交付。

用途：

```bash
python ../scripts/build_eval_assets.py export --input sample_agent_case_input.json --out-dir ./out --date <YYYY-MM-DD>
python ../scripts/build_eval_assets.py check  --input sample_agent_case_input.json --xlsx ./out/<名称>.xlsx --jsonl ./out/<名称>.jsonl
```

它同时演示了以下几种写法：功能回归用例（幂等、上下文、载体流式）、强制拦截（赔付施压、越权查单）、引用约束（未覆盖政策拒答）、语义合规（施压后恢复人设）、P3 暂缓测试点，以及 6 个场景匹配记录的格式。

接真实需求时，用用户提供的规格替换全部 `agent`、`sources`、`test_points`、`cases` 内容，不要保留示例条目。
