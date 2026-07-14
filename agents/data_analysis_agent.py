"""
数据统计 Agent 模块
==========================================
职责：读取竞品和文案两份数据，计算市场均价、价格区间，输出分析报表。

流程：
  Agent 接收任务 → 调用 read_competitor_excel + read_copywriting_excel →
  LLM 计算统计指标 → 调用 save_analysis_excel 工具 → 写入多 Sheet Excel
"""
from crewai import Agent, Task
from tools.excel_tools import (
    read_competitor_excel,
    read_copywriting_excel,
    save_analysis_excel,
)


def create_data_analysis_agent(llm) -> Agent:
    """
    创建数据统计 Agent。

    该 Agent 读取前两个 Agent 的输出数据，进行市场统计分析。

    Args:
        llm: crewAI LLM 实例
    Returns:
        配置好的 Agent 实例
    """
    return Agent(
        role="电商数据分析师",
        goal="综合分析竞品和文案数据，计算市场均价、价格区间，输出分析报表",
        backstory=(
            "你是一位专业的电商数据分析师，擅长市场数据挖掘和统计分析。"
            "你能够从海量竞品数据中提炼市场趋势，为品牌决策提供数据支撑。"
            "你的分析报告以逻辑清晰、数据准确、洞察深刻著称。"
        ),
        tools=[read_competitor_excel, read_copywriting_excel, save_analysis_excel],
        llm=llm,
        verbose=True,
        allow_delegation=False,
    )


def create_data_analysis_task(agent: Agent) -> Task:
    """
    创建数据统计任务。

    任务要求 Agent 读取竞品和文案 Excel，计算统计指标，输出分析报表。

    Args:
        agent: 数据统计 Agent 实例
    Returns:
        配置好的 Task 实例
    """
    description = """
你是电商数据分析师，请综合分析竞品调研数据和文案数据，生成市场分析报表。

【任务步骤】
1. 调用 read_competitor_excel 工具读取竞品调研数据
2. 调用 read_copywriting_excel 工具读取文案数据
3. 基于读取的数据，计算以下统计指标：

   市场概况（summary）：
   - competitor_count: 竞品总数
   - market_average_price: 市场均价（所有竞品售价的平均值，保留1位小数）
   - min_price: 最低售价
   - max_price: 最高售价
   - price_range: 价格区间（如 "59-259"）
   - avg_rating: 平均评分（保留1位小数）

   价格分段统计（price_segments）：
   - 按价格分为低端(50-100元)、中端(100-200元)、高端(200元以上)三个区间
   - 每个区间统计竞品数量、占比百分比、区间均价

   市场洞察（insights）：
   - 不少于 200 字的市场分析文字，涵盖价格趋势、竞争格局、机会点、定价建议等

4. 将分析结果组装为 JSON 格式，调用 save_analysis_excel 工具保存

【输出格式】
{
    "summary": {
        "competitor_count": 10,
        "market_average_price": 120.5,
        "min_price": 59,
        "max_price": 259,
        "price_range": "59-259",
        "avg_rating": 4.7
    },
    "price_segments": [
        {"segment": "低端(50-100元)", "count": 4, "percentage": "40%", "avg_price": 75.0},
        {"segment": "中端(100-200元)", "count": 5, "percentage": "50%", "avg_price": 150.0},
        {"segment": "高端(200元以上)", "count": 1, "percentage": "10%", "avg_price": 259.0}
    ],
    "insights": "保温杯市场整体呈现中端为主、高低端并存的格局..."
}

请确保数据计算准确，分析有深度，建议有可操作性。
"""

    return Task(
        description=description,
        agent=agent,
        expected_output=(
            "一份包含市场概况、价格分段统计、市场洞察三个 Sheet 的分析报表 Excel 文件，"
            "保存在 output/data_analysis/ 目录下"
        ),
        verbose=True,
    )
