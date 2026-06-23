# 系统架构

## 总体架构图

```mermaid
graph TB
    subgraph 数据层
        DS[SSTQA-zh 数据集]
        TB[Excel/CSV 表格]
        QF[JSONL 问题文件]
    end

    subgraph 预处理层
        TP[表格解析器<br/>table_parser.py]
        TS[表格存储<br/>table_store.py]
    end

    subgraph 查询层
        QR[查询路由<br/>query_router.py]
        RE[规则查询引擎<br/>rule_engine.py]
        LLM[LLM 兜底<br/>llm_client.py]
    end

    subgraph 评测层
        EV[评测模块<br/>evaluator.py]
    end

    subgraph 输出层
        PRED[predictions.jsonl]
        EVAL[evaluation.json]
        ERR[error_cases.jsonl]
    end

    DS --> TB
    DS --> QF
    TB --> TP
    TP --> TS
    QF --> QR
    TS --> RE
    QR --> RE
    RE -->|有答案| PRED
    RE -->|无答案| LLM
    LLM --> PRED
    PRED --> EV
    EV --> EVAL
    EV --> ERR
```

## 查询流程图

```mermaid
flowchart TD
    START([用户问题]) --> LOAD[加载对应表格]
    LOAD --> ROUTE{查询路由}

    ROUTE -->|包含 最大/最高/最多| AGG[聚合查询]
    ROUTE -->|包含 最小/最低/最少| AGG
    ROUTE -->|包含 平均/均值| AGG
    ROUTE -->|包含 总和/合计| AGG
    ROUTE -->|包含 多少个/数量| AGG
    ROUTE -->|其他| EXACT[精确查找]

    AGG --> HAS_A{有答案?}
    EXACT --> HAS_E{有答案?}

    HAS_A -->|是| OUTPUT[输出答案]
    HAS_A -->|否| LLM_CHK{LLM 启用?}

    HAS_E -->|是| OUTPUT
    HAS_E -->|否| LLM_CHK

    LLM_CHK -->|是| LLM_CALL[调用 LLM]
    LLM_CHK -->|否| NO_ANS[返回空]

    LLM_CALL --> HAS_LLM{有答案?}
    HAS_LLM -->|是| OUTPUT
    HAS_LLM -->|否| NO_ANS

    OUTPUT --> SAVE[保存预测]
    NO_ANS --> SAVE
    SAVE --> END([结束])
```

## 模块依赖关系

```mermaid
graph LR
    config --> data_loader
    config --> table_parser
    config --> table_store
    config --> llm_client
    config --> evaluator

    table_parser --> table_store
    data_loader --> table_store
    query_router --> rule_engine
    table_store --> rule_engine
    rule_engine --> llm_client
```

## 技术选型

| 组件 | 方案 | 说明 |
|------|------|------|
| 表格解析 | openpyxl + csv | 支持 Excel 和 CSV |
| 数据存储 | JSON 文件 + 内存字典 | 轻量级，无需数据库 |
| 查询路由 | 关键词规则 | 简单高效 |
| 聚合计算 | Python 内置函数 | max/min/sum/len |
| LLM 接口 | OpenAI 兼容 API | 支持 DeepSeek、GPT 等 |
| 评测 | 字符串匹配 | exact + contains + normalized |
