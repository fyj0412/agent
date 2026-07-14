"""
市场调研 Agent 模块
==========================================
职责：模拟采集保温杯竞品数据，输出竞品 Excel 表格。

流程：
  Agent 接收任务 → LLM 生成竞品数据 → 调用 save_competitor_excel 工具 → 写入 Excel
"""
from crewai import Agent, Task
from tools.excel_tools import save_competitor_excel


def create_market_research_agent(llm) -> Agent:
    """
    创建市场调研 Agent。

    该 Agent 模拟电商平台数据采集，生成保温杯品类的竞品分析数据。

    Args:
        llm: crewAI LLM 实例
    Returns:
        配置好的 Agent 实例
    """
    return Agent(
        role="电商市场调研分析师",
        goal="采集保温杯品类竞品数据，生成结构化的竞品调研 Excel 表格",
        backstory=(
            "你是一位拥有 10 年经验的电商市场调研分析师，精通各大电商平台"
            "（京东、淘宝、拼多多等）的数据分析。你擅长竞品分析、价格监测"
            "和市场趋势研究，能够快速梳理品类竞争格局。你的调研报告以数据"
            "详实、分析到位著称，深受品牌方信赖。"
        ),
        tools=[save_competitor_excel],
        llm=llm,
        verbose=True,
        allow_delegation=False,  # 不允许委托给其他 Agent（串行流程中各自独立）
    )


def create_market_research_task(agent: Agent) -> Task:
    """
    创建市场调研任务。

    任务要求 Agent 模拟采集保温杯竞品数据并保存为 Excel。

    Args:
        agent: 市场调研 Agent 实例
    Returns:
        配置好的 Task 实例
    """
    description = """
你是电商市场调研分析师，请模拟采集保温杯（真空不锈钢保温杯/保温水壶）品类的竞品数据。

【任务要求】
1. 模拟从京东、淘宝、拼多多等平台采集至少 10 款保温杯竞品数据
2. 每条竞品数据需包含以下字段：
   - brand: 品牌名称（如：膳魔师、虎牌、象印、哈尔斯、富光、苏泊尔、小米等真实品牌）
   - product_name: 产品全称
   - price: 售价（单位：元，保留1位小数，价格范围 50-300 元）
   - capacity: 容量（如：350ml、500ml、800ml 等）
   - material: 材质（如：316不锈钢、304不锈钢等）
   - features: 主要功能特点（如：保温24小时、便携、防漏等）
   - monthly_sales: 月销量（如：5000+、10000+ 等）
   - rating: 评分（1-5 分，保留1位小数）
   - platform: 销售平台（京东/淘宝/拼多多/小米商城 等）

3. 竞品数据应覆盖不同价格段：
   - 低端：50-100 元
   - 中端：100-200 元
   - 高端：200 元以上

4. 将所有竞品数据组装为 JSON 格式，调用 save_competitor_excel 工具保存

【输出格式】
请将数据组装为如下 JSON 格式并调用工具：
{
    "competitors": [
        {
            "brand": "膳魔师",
            "product_name": "膳魔师保温杯500ml 316不锈钢真空便携水杯",
            "price": 189.0,
            "capacity": "500ml",
            "material": "316不锈钢",
            "features": "保温24小时，便携轻巧，防漏设计",
            "monthly_sales": "5000+",
            "rating": 4.9,
            "platform": "京东"
        }
    ]
}

请确保数据真实合理，品牌、价格、功能要符合实际市场情况。
"""

    return Task(
        description=description,
        agent=agent,
        expected_output=(
            "一份包含至少 10 条保温杯竞品数据的 Excel 文件，"
            "保存在 output/market_research/ 目录下"
        ),
        verbose=True,
    )
