"""
电商三智能体协作项目 - 主入口
==========================================
基于 crewAI 框架，实现三个智能体串行协作：

  ┌─────────────┐     ┌─────────────┐     ┌─────────────┐
  │ 市场调研Agent │ ──→ │ 文案生成Agent │ ──→ │ 数据统计Agent │
  │ 采集竞品数据  │     │ 生成商品文案  │     │ 计算市场均价  │
  │ 输出竞品Excel │     │ 输出文案Excel │     │ 输出分析报表  │
  └─────────────┘     └─────────────┘     └─────────────┘

运行方式：
  1. 配置 .env 文件（参考 .env.example）
  2. 运行: python main.py

两种模式：
  - 演示模式（LLM_PROVIDER=demo）：无需API密钥，使用预置数据直接生成Excel
  - 智能体模式（LLM_PROVIDER=openai/deepseek/ollama/custom）：调用真实LLM生成数据
"""
import argparse
import os
import sys

# 确保项目根目录在 Python 搜索路径中
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import json

from config import get_llm
from utils.output_manager import (
    init_run,
    OUTPUT_DIR,
    MARKET_RESEARCH_DIR,
    COPYWRITING_DIR,
    DATA_ANALYSIS_DIR,
)
from tools.excel_tools import (
    _save_competitor_data,
    _save_copywriting_data,
    _save_analysis_data,
)


# ==================================================================
# 智能体模式：使用 crewAI + LLM 运行完整三智能体协作流程
# ==================================================================

def run_with_llm(llm):
    """
    使用 LLM 运行三智能体协作流程。

    流程：市场调研 → 文案生成 → 数据统计（串行执行）
    """
    # 延迟导入，避免演示模式下未安装 crewAI 报错
    from crewai import Crew, Process
    from agents.market_research_agent import (
        create_market_research_agent,
        create_market_research_task,
    )
    from agents.copywriting_agent import (
        create_copywriting_agent,
        create_copywriting_task,
    )
    from agents.data_analysis_agent import (
        create_data_analysis_agent,
        create_data_analysis_task,
    )

    # 初始化输出目录
    init_run()

    print("\n" + "=" * 60)
    print("  电商三智能体协作项目 - 启动（智能体模式）")
    print("  流程：市场调研 -> 文案生成 -> 数据统计")
    print("=" * 60 + "\n")

    # ========== Step 1: 创建三个 Agent ==========
    print("[1/4] 创建智能体...")
    market_agent = create_market_research_agent(llm)
    copywriting_agent = create_copywriting_agent(llm)
    analysis_agent = create_data_analysis_agent(llm)
    print("  [OK] 市场调研 Agent（电商市场调研分析师）")
    print("  [OK] 文案生成 Agent（电商文案策划专家）")
    print("  [OK] 数据统计 Agent（电商数据分析师）")

    # ========== Step 2: 创建三个任务 ==========
    print("\n[2/4] 创建任务...")
    market_task = create_market_research_task(market_agent)
    copywriting_task = create_copywriting_task(copywriting_agent)
    analysis_task = create_data_analysis_task(analysis_agent)
    print("  [OK] 市场调研任务：采集保温杯竞品数据")
    print("  [OK] 文案生成任务：生成商品标题/关键词/售价")
    print("  [OK] 数据统计任务：计算市场均价/价格区间/报表")

    # ========== Step 3: 组建 Crew（串行流程） ==========
    print("\n[3/4] 组建智能体团队（串行执行）...")
    crew = Crew(
        agents=[market_agent, copywriting_agent, analysis_agent],
        tasks=[market_task, copywriting_task, analysis_task],
        process=Process.sequential,  # 串行执行：前一个任务的输出作为后一个任务的上下文
        verbose=True,
    )
    print("  [OK] Crew 组建完成，共 3 个 Agent、3 个任务")

    # ========== Step 4: 启动执行 ==========
    print("\n[4/4] 启动智能体协作...\n")
    result = crew.kickoff()

    # ========== 输出结果 ==========
    print("\n" + "=" * 60)
    print("  执行完成！")
    print("=" * 60)
    print(f"\n最终结果摘要：\n{result}")
    _print_output_summary()


# ==================================================================
# 演示模式：无需 LLM，直接使用预置数据生成 Excel
# ==================================================================

def run_demo():
    """
    演示模式：使用预置的竞品数据、文案数据和分析数据，
    直接调用核心函数生成三份 Excel 文件。

    适用于：
      - 快速验证项目结构和 Excel 输出格式
      - 无 API 密钥时的功能演示
      - 理解三个 Agent 的工作流程
    """
    # 初始化输出目录
    init_run()

    print("\n" + "=" * 60)
    print("  电商三智能体协作项目 - 演示模式")
    print("  （无需 LLM，使用预置数据直接生成 Excel）")
    print("=" * 60 + "\n")

    # ========== Step 1: 市场调研 - 竞品数据 ==========
    print("[1/3] 市场调研 Agent - 生成竞品数据...")
    competitor_data = {
        "competitors": [
            {
                "brand": "膳魔师", "product_name": "膳魔师保温杯500ml 316不锈钢真空便携水杯",
                "price": 189.0, "capacity": "500ml", "material": "316不锈钢",
                "features": "保温24小时，便携轻巧，防漏设计", "monthly_sales": "5000+",
                "rating": 4.9, "platform": "京东",
            },
            {
                "brand": "虎牌", "product_name": "虎牌保温杯500ml真空不锈钢水杯",
                "price": 259.0, "capacity": "500ml", "material": "304不锈钢",
                "features": "保温24小时，一键开盖，儿童安全锁", "monthly_sales": "3000+",
                "rating": 4.8, "platform": "京东",
            },
            {
                "brand": "象印", "product_name": "象印保温杯480ml真空不锈钢水杯",
                "price": 219.0, "capacity": "480ml", "material": "304不锈钢",
                "features": "保温12小时，超轻设计，广口易清洗", "monthly_sales": "4000+",
                "rating": 4.8, "platform": "淘宝",
            },
            {
                "brand": "哈尔斯", "product_name": "哈尔斯保温杯500ml 316不锈钢大容量水杯",
                "price": 99.0, "capacity": "500ml", "material": "316不锈钢",
                "features": "保温12小时，弹盖设计，防滑底座", "monthly_sales": "10000+",
                "rating": 4.7, "platform": "京东",
            },
            {
                "brand": "富光", "product_name": "富光保温杯350ml不锈钢学生水杯",
                "price": 59.0, "capacity": "350ml", "material": "304不锈钢",
                "features": "保温6小时，轻便小巧，卡通设计", "monthly_sales": "20000+",
                "rating": 4.6, "platform": "拼多多",
            },
            {
                "brand": "苏泊尔", "product_name": "苏泊尔保温杯500ml 316不锈钢商务水杯",
                "price": 129.0, "capacity": "500ml", "material": "316不锈钢",
                "features": "保温24小时，磨砂质感，茶隔设计", "monthly_sales": "8000+",
                "rating": 4.7, "platform": "京东",
            },
            {
                "brand": "小米", "product_name": "米家保温杯500ml 316不锈钢水杯",
                "price": 89.0, "capacity": "500ml", "material": "316不锈钢",
                "features": "保温6小时，极简设计，轻量化", "monthly_sales": "15000+",
                "rating": 4.8, "platform": "小米商城",
            },
            {
                "brand": "雄泰", "product_name": "雄泰保温杯800ml大容量不锈钢水壶",
                "price": 79.0, "capacity": "800ml", "material": "304不锈钢",
                "features": "保温12小时，大容量，提手设计", "monthly_sales": "6000+",
                "rating": 4.5, "platform": "淘宝",
            },
            {
                "brand": "乐扣乐扣", "product_name": "乐扣保温杯500ml 316不锈钢水杯",
                "price": 119.0, "capacity": "500ml", "material": "316不锈钢",
                "features": "保温12小时，一键开盖，防烫杯盖", "monthly_sales": "7000+",
                "rating": 4.7, "platform": "京东",
            },
            {
                "brand": "九阳", "product_name": "九阳保温杯600ml 304不锈钢水杯",
                "price": 69.0, "capacity": "600ml", "material": "304不锈钢",
                "features": "保温8小时，大口径，带滤网", "monthly_sales": "12000+",
                "rating": 4.6, "platform": "拼多多",
            },
        ]
    }
    result1 = _save_competitor_data(json.dumps(competitor_data, ensure_ascii=False))
    print(f"  [OK] {result1}\n")

    # ========== Step 2: 文案生成 ==========
    print("[2/3] 文案生成 Agent - 生成商品文案...")
    copywriting_data = {
        "products": [
            {
                "product_title": "316不锈钢保温杯大容量500ml男女通用便携商务水杯",
                "keywords": "保温杯,316不锈钢,大容量,便携,商务水杯,男女通用,保温水壶",
                "suggested_price": 89.0,
                "selling_points": "316不锈钢内胆更安全；24小时长效保温；一键开盖防漏设计",
                "target_audience": "上班族、商务人士",
            },
            {
                "product_title": "保温杯学生儿童便携水杯316不锈钢防漏小巧轻便",
                "keywords": "保温杯,学生水杯,儿童水杯,316不锈钢,便携,防漏,轻便",
                "suggested_price": 69.0,
                "selling_points": "食品级316不锈钢；轻量化设计仅200g；防漏密封不易洒",
                "target_audience": "学生、儿童家长",
            },
            {
                "product_title": "大容量保温壶800ml户外旅行不锈钢水壶长效保温",
                "keywords": "保温壶,大容量,户外水壶,旅行保温杯,800ml,不锈钢,长效保温",
                "suggested_price": 99.0,
                "selling_points": "800ml大容量满足全天饮水；12小时长效保温；便携提手设计",
                "target_audience": "户外爱好者、旅行者",
            },
            {
                "product_title": "高端商务保温杯316不锈钢磨砂质感礼品水杯",
                "keywords": "商务保温杯,316不锈钢,磨砂水杯,礼品水杯,高端保温杯,质感",
                "suggested_price": 159.0,
                "selling_points": "磨砂质感彰显品味；24小时超长保温；精美礼盒包装",
                "target_audience": "高端商务人群、礼品市场",
            },
            {
                "product_title": "茶水分离保温杯带滤网304不锈钢泡茶水杯便携",
                "keywords": "茶水分离杯,保温杯,带滤网,泡茶水杯,304不锈钢,便携,茶隔",
                "suggested_price": 79.0,
                "selling_points": "茶水分离设计泡茶更方便；304不锈钢耐用安全；可拆卸滤网易清洗",
                "target_audience": "茶饮爱好者、中老年人群",
            },
        ]
    }
    result2 = _save_copywriting_data(json.dumps(copywriting_data, ensure_ascii=False))
    print(f"  [OK] {result2}\n")

    # ========== Step 3: 数据统计 ==========
    print("[3/3] 数据统计 Agent - 生成分析报表...")

    # 基于竞品数据计算统计指标
    prices = [c["price"] for c in competitor_data["competitors"]]
    ratings = [c["rating"] for c in competitor_data["competitors"]]
    total = len(prices)
    avg_price = round(sum(prices) / total, 1)
    avg_rating = round(sum(ratings) / total, 1)

    # 价格分段统计
    low = [p for p in prices if p < 100]
    mid = [p for p in prices if 100 <= p < 200]
    high = [p for p in prices if p >= 200]

    def _seg(prices_list):
        """计算分段统计"""
        if not prices_list:
            return {"count": 0, "percentage": "0%", "avg_price": 0}
        return {
            "count": len(prices_list),
            "percentage": f"{len(prices_list) * 100 // total}%",
            "avg_price": round(sum(prices_list) / len(prices_list), 1),
        }

    analysis_data = {
        "summary": {
            "competitor_count": total,
            "market_average_price": avg_price,
            "min_price": int(min(prices)),
            "max_price": int(max(prices)),
            "price_range": f"{int(min(prices))}-{int(max(prices))}",
            "avg_rating": avg_rating,
        },
        "price_segments": [
            {"segment": "低端(50-100元)", **_seg(low)},
            {"segment": "中端(100-200元)", **_seg(mid)},
            {"segment": "高端(200元以上)", **_seg(high)},
        ],
        "insights": (
            f"保温杯市场共采集 {total} 款竞品，市场均价 {avg_price} 元，"
            f"价格区间 {int(min(prices))}-{int(max(prices))} 元。\n"
            f"整体市场呈现「中端为主、低端为辅、高端补充」的格局："
            f"中端(100-200元)产品占比 {len(mid) * 100 // total}%，"
            f"是市场竞争最激烈的区间；低端(50-100元)产品占比 {len(low) * 100 // total}%，"
            f"以国产品牌为主，主打性价比和高销量；"
            f"高端(200元以上)产品占比 {len(high) * 100 // total}%，"
            f"以日系品牌（膳魔师、虎牌、象印）为主，定位品质消费。\n"
            f"建议新品定价在 89-129 元区间，采用 316 不锈钢材质，"
            f"主打「高性价比+品质感」差异化定位，兼顾利润空间和市场竞争力。\n"
            f"平均评分 {avg_rating} 分说明消费者对保温杯品质整体满意度较高，"
            f"产品差异化需在保温时长、便携设计和材质升级上发力。"
        ),
    }
    result3 = _save_analysis_data(json.dumps(analysis_data, ensure_ascii=False))
    print(f"  [OK] {result3}\n")

    print("=" * 60)
    print("  演示模式执行完成！")
    print("=" * 60)
    _print_output_summary()
    print(
        "\n[提示] 配置 .env 文件中的 LLM（LLM_PROVIDER=openai/ollama/deepseek）\n"
        "   即可使用真实大模型驱动智能体协作生成数据。"
    )


# ==================================================================
# 辅助函数
# ==================================================================

def _print_output_summary():
    """打印输出目录结构摘要"""
    print(f"\n📁 输出目录：{OUTPUT_DIR}")
    print(f"  - output/market_research/  -> 竞品调研 Excel")
    print(f"  - output/copywriting/      -> 文案生成 Excel")
    print(f"  - output/data_analysis/    -> 数据分析报表 Excel")


# ==================================================================
# 主函数
# ==================================================================

def parse_args():
    parser = argparse.ArgumentParser(description="运行电商三智能体协作项目")
    parser.add_argument(
        "--provider",
        choices=["demo", "openai", "deepseek", "ollama", "custom"],
        help="指定 LLM 提供商，优先级高于 .env 中的配置",
    )
    parser.add_argument(
        "--show-output",
        action="store_true",
        help="显示输出文件路径和结果摘要",
    )
    return parser.parse_args()


def main():
    """主入口：根据命令行参数或 .env 配置选择运行模式"""
    args = parse_args()

    if args.provider:
        os.environ["LLM_PROVIDER"] = args.provider

    llm = get_llm()

    if llm is None:
        # 演示模式：无需 LLM，直接使用预置数据
        run_demo()
    else:
        # 智能体模式：使用 crewAI + LLM 协作
        run_with_llm(llm)


if __name__ == "__main__":
    main()
