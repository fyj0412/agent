"""
文案生成 Agent 模块
==========================================
职责：读取竞品调研数据，生成商品标题、关键词、建议售价等文案表格。

流程：
  Agent 接收任务 → 调用 read_competitor_excel 读取竞品数据 →
  LLM 分析并生成文案 → 调用 save_copywriting_excel 工具 → 写入 Excel
"""
from crewai import Agent, Task
from tools.excel_tools import read_competitor_excel, save_copywriting_excel


def create_copywriting_agent(llm) -> Agent:
    """
    创建文案生成 Agent。

    该 Agent 读取竞品调研数据，基于市场分析生成电商商品文案。

    Args:
        llm: crewAI LLM 实例
    Returns:
        配置好的 Agent 实例
    """
    return Agent(
        role="电商文案策划专家",
        goal="基于竞品调研数据，生成高转化率的商品标题、关键词和定价建议",
        backstory=(
            "你是一位资深电商文案策划专家，擅长为品牌打造爆款商品文案。"
            "你深谙搜索引擎优化（SEO）和消费者心理，能够精准提炼产品卖点。"
            "你的文案风格简洁有力，标题吸睛，关键词覆盖全面，定价策略科学合理。"
        ),
        tools=[read_competitor_excel, save_copywriting_excel],
        llm=llm,
        verbose=True,
        allow_delegation=False,
    )


def create_copywriting_task(agent: Agent) -> Task:
    """
    创建文案生成任务。

    任务要求 Agent 读取竞品 Excel，生成商品文案并保存为 Excel。

    Args:
        agent: 文案生成 Agent 实例
    Returns:
        配置好的 Task 实例
    """
    description = """
你是电商文案策划专家，请基于竞品调研数据生成商品文案。

【任务步骤】
1. 首先调用 read_competitor_excel 工具读取竞品调研数据
2. 分析竞品的品牌、价格、功能特点和市场定位
3. 基于竞品分析，生成至少 5 款商品的文案方案，每款包含：
   - product_title: 商品标题（30字以内，包含核心卖点和搜索关键词）
   - keywords: 搜索关键词（5-8个，逗号分隔，覆盖品牌词、功能词、场景词、材质词等）
   - suggested_price: 建议售价（基于竞品价格区间合理定价，保留1位小数）
   - selling_points: 核心卖点（2-3个，分号分隔，突出差异化优势）
   - target_audience: 目标人群（如：上班族、学生、户外爱好者、母婴人群等）

4. 文案应体现差异化定位，避免与竞品同质化
5. 将文案数据组装为 JSON 格式，调用 save_copywriting_excel 工具保存

【输出格式】
{
    "products": [
        {
            "product_title": "316不锈钢保温杯大容量500ml男女通用便携商务水杯",
            "keywords": "保温杯,316不锈钢,大容量,便携,商务水杯,男女通用,保温水壶",
            "suggested_price": 89.0,
            "selling_points": "316不锈钢内胆更安全；24小时长效保温；一键开盖防漏设计",
            "target_audience": "上班族、商务人士"
        }
    ]
}

请确保标题具有搜索吸引力，关键词覆盖全面，定价合理有竞争力。
"""

    return Task(
        description=description,
        agent=agent,
        expected_output=(
            "一份包含至少 5 款商品文案的 Excel 文件，"
            "保存在 output/copywriting/ 目录下"
        ),
        verbose=True,
    )
