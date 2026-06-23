# SSTQA-zh 表格数据智能查询系统

## 1. 项目简介

本项目是数据库课程期末 Project（题目一），实现了一个基于 SSTQA-zh 数据集的半结构化表格问答系统。系统采用 **规则查询优先 + LLM 兜底** 的架构，能够读取 Excel/CSV 表格，解析为统一数据结构，并根据自然语言问题返回答案。

## 2. 项目目标

- 将复杂表格转换为统一数据结构并存储
- 接收自然语言查询，自动选择查询方式
- 返回预测答案并与标准答案对比
- 统计并报告查询正确率

## 3. 数据集说明

SSTQA-zh 是来自 SIGMOD 2025 论文 *ST-Raptor* 的中文半结构化表格问答数据集，包含 102 张复杂真实表格和 764 个问答对。

数据集目录结构：
```
data/SSTQA-zh/
├── tables/          # 表格文件（.xlsx, .csv）
│   ├── table_001.xlsx
│   ├── table_002.xlsx
│   └── table_003.csv
├── test.jsonl       # 测试集问题
└── train.jsonl      # 训练集问题
```

> 项目自带示例数据（3 个表格、18 个测试问题），可直接运行。替换为完整 SSTQA-zh 数据集即可获得真实评测结果。

## 4. 项目结构

```
sstqa-table-qa/
├── README.md
├── pyproject.toml
├── .env.example
├── data/
│   └── SSTQA-zh/
├── outputs/
├── src/
│   └── table_qa/
│       ├── __init__.py
│       ├── config.py          # 配置管理
│       ├── data_loader.py     # 数据加载
│       ├── table_parser.py    # 表格解析
│       ├── table_store.py     # 表格存储
│       ├── query_router.py    # 查询路由
│       ├── rule_engine.py     # 规则查询引擎
│       ├── llm_client.py      # LLM 兜底
│       ├── evaluator.py       # 评测模块
│       └── cli.py             # 命令行接口
├── scripts/
│   ├── prepare_tables.py      # 表格预处理
│   ├── run_predict.py         # 运行预测
│   └── run_eval.py            # 运行评测
├── tests/
│   ├── test_table_parser.py
│   ├── test_rule_engine.py
│   └── test_evaluator.py
└── docs/
    ├── report_outline.md
    ├── architecture.md
    └── examples.md
```

## 5. 环境配置

```bash
# 使用 uv 安装依赖
uv sync

# 或使用 pip
pip install pandas openpyxl tqdm python-dotenv requests pytest
```

## 6. 数据放置方式

将 SSTQA-zh 数据集放入 `data/SSTQA-zh/` 目录：

```
data/SSTQA-zh/
├── tables/              # 表格文件
├── test.jsonl           # 测试问题
├── train.jsonl          # 训练问题（可选）
└── dev.jsonl            # 验证问题（可选）
```

JSONL 每行格式：
```json
{"id": "q001", "table_id": "table_001", "question": "张三的年龄是多少", "answer": "25"}
```

> 系统会自动适配多种字段名（id/question_id/qid, question/q/query, answer/gold 等）。

## 7. 表格预处理命令

```bash
uv run python scripts/prepare_tables.py
```

输出：将原始表格解析为统一 JSON，保存到 `data/processed/`。

## 8. 执行预测命令

```bash
# no-llm 模式（默认）
uv run python scripts/run_predict.py --split test --no-llm

# 使用 LLM
uv run python scripts/run_predict.py --split test
```

输出：`outputs/predictions.jsonl`

## 9. 执行评测命令

```bash
uv run python scripts/run_eval.py
```

输出：
- `outputs/evaluation.json` - 准确率统计
- `outputs/error_cases.jsonl` - 错误案例

## 10. LLM 配置方式

复制 `.env.example` 为 `.env` 并填写：

```env
LLM_PROVIDER=openai
LLM_API_KEY=your-api-key-here
LLM_BASE_URL=https://api.openai.com/v1
LLM_MODEL=gpt-3.5-turbo
```

支持的 Provider：
- `none`（默认）：不使用 LLM
- `openai`：OpenAI 兼容 API（包括各种国产模型 API）

## 11. no-llm 模式说明

当 `LLM_PROVIDER=none` 或未配置 API Key 时，系统自动进入 no-llm 模式：
- 仅使用规则查询（精确查找 + 聚合计算）
- 无法回答的问题返回空答案
- 系统完整可运行，不影响其他功能

## 12. 系统当前限制

1. 表格解析为简化版，仅取第一行作为表头，不完全处理合并单元格的层级关系
2. 规则查询依赖关键词匹配，对复杂语义推理支持有限
3. 聚合查询仅支持最大值、最小值、平均值、求和、计数五种基本操作
4. LLM 兜底仅支持 OpenAI 兼容 API 格式
5. 评测匹配方式为字符串级，不做深度语义比对
6. 无 Web 界面，仅支持命令行操作

## 运行测试

```bash
# 先安装 dev 依赖（包含 pytest）
uv sync --extra dev

# 运行测试
uv run pytest
```
