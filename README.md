# 电商三智能体协作项目

基于 **Python + crewAI** 框架开发的电商保温杯品类三智能体协作系统，通过三个串行执行的 Agent 完成「市场调研 → 文案生成 → 数据统计」全流程，自动输出三份结构化 Excel 报表。

## 项目架构

```
┌─────────────────┐     ┌─────────────────┐     ┌─────────────────┐
│  市场调研 Agent   │ ──→ │  文案生成 Agent   │ ──→ │  数据统计 Agent   │
│  采集保温杯竞品   │     │  读取竞品数据     │     │  读取两份表格     │
│  输出竞品 Excel   │     │  生成标题/关键词  │     │  计算均价/区间    │
│                  │     │  输出文案 Excel   │     │  输出分析报表     │
└─────────────────┘     └─────────────────┘     └─────────────────┘
   output/market_          output/copywriting/     output/data_
   research/                                        analysis/
```

## 目录结构

```
agent/
├── main.py                         # 主入口：编排三个 Agent 串行执行
├── config.py                       # LLM 配置（本地/云端，多供应商支持）
├── requirements.txt                # Python 依赖
├── .env.example                    # 环境变量模板（含详细注释）
├── .env                            # 环境变量（当前为演示模式）
├── README.md                       # 本文档
│
├── agents/                         # 智能体定义
│   ├── market_research_agent.py    #   市场调研 Agent
│   ├── copywriting_agent.py        #   文案生成 Agent
│   └── data_analysis_agent.py      #   数据统计 Agent
│
├── tools/                          # 自定义工具（crewAI Tool）
│   └── excel_tools.py              #   Excel 读写工具（5 个工具）
│
├── utils/                          # 工具函数
│   └── output_manager.py           #   输出目录管理与文件追踪
│
└── output/                         # 输出目录（自动创建）
    ├── market_research/            #   竞品调研 Excel
    ├── copywriting/                #   文案生成 Excel
    └── data_analysis/              #   数据分析报表 Excel
```

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 运行项目

**演示模式（默认，无需 API 密钥）：**

直接运行即可，使用预置数据生成三份 Excel：

```bash
python main.py
```

**智能体模式（使用真实 LLM）：**

编辑 `.env` 文件，设置 `LLM_PROVIDER` 及对应参数（参考 `.env.example`），然后运行：

```bash
python main.py
```

## LLM 配置说明

在 `.env` 文件中配置 `LLM_PROVIDER`，支持以下五种模式：

| Provider | 说明 | 需要的配置项 | 适用场景 |
|----------|------|-------------|---------|
| `demo` | 演示模式，无需 LLM | 无 | 快速验证、功能演示 |
| `openai` | OpenAI 官方 API | `OPENAI_API_KEY`, `OPENAI_MODEL` | 生产环境、效果最佳 |
| `deepseek` | DeepSeek API | `DEEPSEEK_API_KEY` | 国产高性价比模型 |
| `ollama` | 本地 Ollama | `OLLAMA_MODEL`, `OLLAMA_BASE_URL` | 完全离线、免费 |
| `custom` | 自定义兼容 API | `LLM_API_KEY`, `LLM_MODEL`, `LLM_BASE_URL` | 通义千问/GLM 等 |

### Ollama 本地模型配置示例

```bash
# 1. 安装 Ollama: https://ollama.com
# 2. 拉取模型
ollama pull qwen2.5:7b

# 3. 配置 .env
LLM_PROVIDER=ollama
OLLAMA_MODEL=qwen2.5:7b
OLLAMA_BASE_URL=http://localhost:11434
```

### DeepSeek 配置示例

```bash
LLM_PROVIDER=deepseek
DEEPSEEK_API_KEY=sk-xxxxxxxxxxxxxxxx
DEEPSEEK_MODEL=deepseek-chat
```

## 三个 Agent 说明

### Agent 1：市场调研分析师

- **职责**：模拟采集保温杯竞品数据
- **输入**：无（自主生成）
- **输出**：竞品 Excel（品牌、产品名称、售价、容量、材质、功能、月销量、评分、平台）
- **工具**：`save_competitor_excel`

### Agent 2：电商文案策划专家

- **职责**：读取竞品数据，生成商品文案
- **输入**：竞品 Excel（通过 `read_competitor_excel` 读取）
- **输出**：文案 Excel（商品标题、关键词、建议售价、核心卖点、目标人群）
- **工具**：`read_competitor_excel`, `save_copywriting_excel`

### Agent 3：电商数据分析师

- **职责**：读取前两份数据，计算统计指标
- **输入**：竞品 Excel + 文案 Excel
- **输出**：分析报表 Excel（3 个 Sheet：市场概况、价格分段统计、市场洞察）
- **工具**：`read_competitor_excel`, `read_copywriting_excel`, `save_analysis_excel`

## 输出文件说明

每次运行后，在 `output/` 目录下按时间戳生成三份 Excel：

### 1. 竞品调研 Excel（`output/market_research/`）

| 序号 | 品牌 | 产品名称 | 售价(元) | 容量 | 材质 | 主要功能 | 月销量 | 评分 | 销售平台 |
|------|------|---------|---------|------|------|---------|-------|------|---------|

### 2. 文案 Excel（`output/copywriting/`）

| 序号 | 商品标题 | 关键词 | 建议售价(元) | 核心卖点 | 目标人群 |
|------|---------|--------|------------|---------|---------|

### 3. 分析报表 Excel（`output/data_analysis/`）

包含 3 个 Sheet：

- **Sheet 1 - 市场概况**：竞品总数、市场均价、最低/最高价、价格区间、平均评分
- **Sheet 2 - 价格分段统计**：低端/中端/高端区间的竞品数量、占比、区间均价
- **Sheet 3 - 市场洞察**：200+ 字的市场分析文字

## 技术栈

| 组件 | 说明 |
|------|------|
| Python ≥ 3.10 | 运行环境 |
| crewAI ≥ 0.80 | 多智能体协作框架 |
| openpyxl ≥ 3.1 | Excel 文件读写 |
| python-dotenv ≥ 1.0 | 环境变量管理 |

## 常见问题

**Q: 演示模式和智能体模式有什么区别？**

演示模式使用代码中预置的竞品数据和文案数据，直接调用 Excel 工具生成文件，不需要联网或 API 密钥，适合快速验证项目结构。智能体模式通过 crewAI 框架调用 LLM，由 AI 自主生成数据并调用工具，每次运行结果不同，更贴近真实业务场景。

**Q: 运行智能体模式时报错 "KeyError" 或 LLM 相关错误？**

请检查 `.env` 文件中的 API 密钥是否正确填写，网络是否能访问对应的 API 端点。使用 Ollama 时需先启动 Ollama 服务。

**Q: 如何更换商品品类？**

修改 `agents/market_research_agent.py` 中任务描述的品类关键词（如将"保温杯"改为"充电宝"），并相应调整竞品数据的字段和预置数据。
