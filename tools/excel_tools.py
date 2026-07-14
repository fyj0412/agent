"""
Excel 读写工具模块
==========================================
为 crewAI Agent 提供 Excel 文件的读写能力。

包含 5 个 crewAI 工具：
  - save_competitor_excel:   保存竞品数据到 Excel
  - read_competitor_excel:    读取竞品 Excel 数据
  - save_copywriting_excel:   保存文案数据到 Excel
  - read_copywriting_excel:   读取文案 Excel 数据
  - save_analysis_excel:      保存分析报表到 Excel（多 Sheet）

设计说明：
  每个工具分为两层——
    1. 核心函数（如 _save_competitor_data）：纯 Python 逻辑，可被演示模式直接调用
    2. @tool 装饰器包装：供 crewAI Agent 通过 LLM 调用
"""
import json
import os
from typing import Optional

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# 尝试导入 crewAI 的 @tool 装饰器
# 演示模式（demo）下无需安装 crewAI，使用空装饰器作为 fallback
try:
    from crewai.tools import tool
except ImportError:
    def tool(name_or_func=None, *args, **kwargs):
        """crewAI 未安装时的 fallback 空装饰器（仅演示模式使用）"""
        if callable(name_or_func):
            return name_or_func
        def decorator(func):
            return func
        return decorator

from utils.output_manager import (
    get_competitor_excel_path,
    get_copywriting_excel_path,
    get_analysis_excel_path,
    get_registered_file,
    get_latest_excel,
    register_file,
    MARKET_RESEARCH_DIR,
    COPYWRITING_DIR,
    DATA_ANALYSIS_DIR,
)


# ==================================================================
# 公共样式定义（统一 Excel 视觉风格）
# ==================================================================

# 表头样式：深蓝底白字加粗
HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

# 数据样式：常规字体居中
DATA_FONT = Font(name="微软雅黑", size=10)
DATA_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

# 细边框
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


# ==================================================================
# 样式辅助函数
# ==================================================================

def _apply_header_style(ws, headers: list) -> None:
    """为工作表第一行写入表头并应用表头样式"""
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = HEADER_ALIGN
        cell.border = THIN_BORDER


def _apply_data_style(ws, row_count: int, col_count: int) -> None:
    """为数据区域（第2行起）应用统一样式"""
    for row in range(2, row_count + 2):
        for col in range(1, col_count + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = DATA_FONT
            cell.alignment = DATA_ALIGN
            cell.border = THIN_BORDER


def _auto_column_width(ws, headers: list) -> None:
    """根据内容自动调整每列宽度"""
    for col_idx, header in enumerate(headers, 1):
        max_length = len(str(header))
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            for cell in row:
                if cell.value:
                    # 中文字符约占2个单位宽度
                    max_length = max(max_length, len(str(cell.value)))
        col_letter = get_column_letter(col_idx)
        # 限制最大宽度 40，避免过宽
        ws.column_dimensions[col_letter].width = min(max_length * 1.8 + 4, 40)


# ==================================================================
# 核心函数：竞品数据 —— 保存
# ==================================================================

def _save_competitor_data(competitor_data_json: str) -> str:
    """
    将竞品调研数据保存为格式化的 Excel 文件（核心逻辑）。

    Args:
        competitor_data_json: JSON 字符串，格式见工具文档字符串
    Returns:
        操作结果信息
    """
    try:
        data = json.loads(competitor_data_json)
        competitors = data.get("competitors", [])

        if not competitors:
            return "错误：竞品数据为空，请提供至少 8 条竞品数据。"

        filepath = get_competitor_excel_path()
        wb = Workbook()
        ws = wb.active
        ws.title = "竞品调研数据"

        # 定义表头
        headers = [
            "序号", "品牌", "产品名称", "售价(元)", "容量",
            "材质", "主要功能", "月销量", "评分", "销售平台",
        ]
        _apply_header_style(ws, headers)

        # 写入数据行
        for idx, comp in enumerate(competitors, 1):
            ws.cell(row=idx + 1, column=1, value=idx)
            ws.cell(row=idx + 1, column=2, value=comp.get("brand", ""))
            ws.cell(row=idx + 1, column=3, value=comp.get("product_name", ""))
            ws.cell(row=idx + 1, column=4, value=comp.get("price", 0))
            ws.cell(row=idx + 1, column=5, value=comp.get("capacity", ""))
            ws.cell(row=idx + 1, column=6, value=comp.get("material", ""))
            ws.cell(row=idx + 1, column=7, value=comp.get("features", ""))
            ws.cell(row=idx + 1, column=8, value=comp.get("monthly_sales", ""))
            ws.cell(row=idx + 1, column=9, value=comp.get("rating", 0))
            ws.cell(row=idx + 1, column=10, value=comp.get("platform", ""))

        # 应用样式
        _apply_data_style(ws, len(competitors), len(headers))
        _auto_column_width(ws, headers)

        wb.save(filepath)
        register_file("competitor", filepath)

        return f"成功保存竞品数据到：{filepath}（共 {len(competitors)} 条记录）"

    except json.JSONDecodeError as e:
        return f"错误：JSON 格式不正确 - {e}。请确保传入有效的 JSON 字符串。"
    except Exception as e:
        return f"错误：保存竞品 Excel 失败 - {e}"


@tool("保存竞品数据Excel")
def save_competitor_excel(competitor_data_json: str) -> str:
    """
    将竞品调研数据保存为格式化的 Excel 文件。

    参数:
        competitor_data_json: JSON 格式的竞品数据字符串，格式如下：
        {
            "competitors": [
                {
                    "brand": "品牌名称",
                    "product_name": "产品全称",
                    "price": 189.0,
                    "capacity": "500ml",
                    "material": "316不锈钢",
                    "features": "保温24小时，便携轻巧",
                    "monthly_sales": "5000+",
                    "rating": 4.9,
                    "platform": "京东"
                }
            ]
        }
        请确保包含至少 8 条竞品数据，覆盖低端、中端、高端不同价格段。

    返回:
        保存结果信息，包含文件路径和记录数。
    """
    return _save_competitor_data(competitor_data_json)


# ==================================================================
# 核心函数：竞品数据 —— 读取
# ==================================================================

def _read_competitor_data() -> str:
    """
    读取最新的竞品 Excel 文件，返回数据文本摘要（核心逻辑）。

    Returns:
        竞品数据的文本摘要
    """
    # 优先使用注册的文件路径，兜底用目录中最新的文件
    filepath = get_registered_file("competitor") or get_latest_excel(MARKET_RESEARCH_DIR)

    if not filepath or not os.path.exists(filepath):
        return "错误：未找到竞品 Excel 文件。请先运行市场调研 Agent 生成竞品数据。"

    try:
        wb = load_workbook(filepath)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))

        if len(rows) < 2:
            return "错误：竞品 Excel 文件中没有数据。"

        headers = rows[0]
        data_rows = rows[1:]

        result = f"竞品数据（共 {len(data_rows)} 条）：\n"
        result += " | ".join(str(h) for h in headers) + "\n"
        result += "-" * 100 + "\n"
        for row in data_rows:
            result += " | ".join(str(v) if v is not None else "" for v in row) + "\n"
        return result

    except Exception as e:
        return f"错误：读取竞品 Excel 失败 - {e}"


@tool("读取竞品数据Excel")
def read_competitor_excel() -> str:
    """
    读取最新的竞品调研 Excel 文件，返回其中的数据内容。
    不需要参数，会自动找到最新的竞品 Excel 文件。

    返回:
        竞品数据的文本摘要，包含所有竞品的品牌、价格、功能等关键信息。
    """
    return _read_competitor_data()


# ==================================================================
# 核心函数：文案数据 —— 保存
# ==================================================================

def _save_copywriting_data(copywriting_data_json: str) -> str:
    """
    将商品文案数据保存为格式化的 Excel 文件（核心逻辑）。
    """
    try:
        data = json.loads(copywriting_data_json)
        products = data.get("products", [])

        if not products:
            return "错误：文案数据为空，请提供至少 5 条文案数据。"

        filepath = get_copywriting_excel_path()
        wb = Workbook()
        ws = wb.active
        ws.title = "商品文案数据"

        headers = ["序号", "商品标题", "关键词", "建议售价(元)", "核心卖点", "目标人群"]
        _apply_header_style(ws, headers)

        for idx, prod in enumerate(products, 1):
            ws.cell(row=idx + 1, column=1, value=idx)
            ws.cell(row=idx + 1, column=2, value=prod.get("product_title", ""))
            ws.cell(row=idx + 1, column=3, value=prod.get("keywords", ""))
            ws.cell(row=idx + 1, column=4, value=prod.get("suggested_price", 0))
            ws.cell(row=idx + 1, column=5, value=prod.get("selling_points", ""))
            ws.cell(row=idx + 1, column=6, value=prod.get("target_audience", ""))

        _apply_data_style(ws, len(products), len(headers))
        _auto_column_width(ws, headers)

        wb.save(filepath)
        register_file("copywriting", filepath)

        return f"成功保存文案数据到：{filepath}（共 {len(products)} 条记录）"

    except json.JSONDecodeError as e:
        return f"错误：JSON 格式不正确 - {e}。请确保传入有效的 JSON 字符串。"
    except Exception as e:
        return f"错误：保存文案 Excel 失败 - {e}"


@tool("保存文案数据Excel")
def save_copywriting_excel(copywriting_data_json: str) -> str:
    """
    将商品文案数据保存为格式化的 Excel 文件。

    参数:
        copywriting_data_json: JSON 格式的文案数据字符串，格式如下：
        {
            "products": [
                {
                    "product_title": "商品标题（30字以内）",
                    "keywords": "关键词1,关键词2,关键词3",
                    "suggested_price": 89.0,
                    "selling_points": "核心卖点1；核心卖点2",
                    "target_audience": "目标人群描述"
                }
            ]
        }
        请确保包含至少 5 条文案数据，每条应体现差异化定位。

    返回:
        保存结果信息，包含文件路径和记录数。
    """
    return _save_copywriting_data(copywriting_data_json)


# ==================================================================
# 核心函数：文案数据 —— 读取
# ==================================================================

def _read_copywriting_data() -> str:
    """读取最新的文案 Excel 文件，返回数据文本摘要（核心逻辑）。"""
    filepath = get_registered_file("copywriting") or get_latest_excel(COPYWRITING_DIR)

    if not filepath or not os.path.exists(filepath):
        return "错误：未找到文案 Excel 文件。请先运行文案生成 Agent 生成文案数据。"

    try:
        wb = load_workbook(filepath)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))

        if len(rows) < 2:
            return "错误：文案 Excel 文件中没有数据。"

        headers = rows[0]
        data_rows = rows[1:]

        result = f"文案数据（共 {len(data_rows)} 条）：\n"
        result += " | ".join(str(h) for h in headers) + "\n"
        result += "-" * 100 + "\n"
        for row in data_rows:
            result += " | ".join(str(v) if v is not None else "" for v in row) + "\n"
        return result

    except Exception as e:
        return f"错误：读取文案 Excel 失败 - {e}"


@tool("读取文案数据Excel")
def read_copywriting_excel() -> str:
    """
    读取最新的商品文案 Excel 文件，返回其中的数据内容。
    不需要参数，会自动找到最新的文案 Excel 文件。

    返回:
        文案数据的文本摘要，包含所有商品的标题、关键词、建议售价等信息。
    """
    return _read_copywriting_data()


# ==================================================================
# 核心函数：分析报表 —— 保存（多 Sheet）
# ==================================================================

def _save_analysis_data(analysis_data_json: str) -> str:
    """
    将市场数据分析报表保存为多 Sheet 的 Excel 文件（核心逻辑）。

    生成 3 个 Sheet：
      1. 市场概况      — 关键统计指标
      2. 价格分段统计  — 低/中/高端区间分布
      3. 市场洞察      — 文字分析
    """
    try:
        data = json.loads(analysis_data_json)

        filepath = get_analysis_excel_path()
        wb = Workbook()

        # ------------------------------------------------------------------
        # Sheet 1: 市场概况
        # ------------------------------------------------------------------
        ws1 = wb.active
        ws1.title = "市场概况"

        summary = data.get("summary", {})
        summary_rows = [
            ("指标", "数值"),
            ("竞品总数", summary.get("competitor_count", 0)),
            ("市场均价(元)", summary.get("market_average_price", 0)),
            ("最低价(元)", summary.get("min_price", 0)),
            ("最高价(元)", summary.get("max_price", 0)),
            ("价格区间", summary.get("price_range", "")),
            ("平均评分", summary.get("avg_rating", 0)),
        ]

        for row_idx, (label, value) in enumerate(summary_rows, 1):
            ws1.cell(row=row_idx, column=1, value=label)
            ws1.cell(row=row_idx, column=2, value=value)
            if row_idx == 1:
                # 表头行应用表头样式
                for col in [1, 2]:
                    cell = ws1.cell(row=row_idx, column=col)
                    cell.font = HEADER_FONT
                    cell.fill = HEADER_FILL
                    cell.alignment = HEADER_ALIGN
                    cell.border = THIN_BORDER
            else:
                # 数据行应用数据样式
                for col in [1, 2]:
                    cell = ws1.cell(row=row_idx, column=col)
                    cell.font = DATA_FONT
                    cell.alignment = DATA_ALIGN
                    cell.border = THIN_BORDER

        ws1.column_dimensions["A"].width = 20
        ws1.column_dimensions["B"].width = 25

        # ------------------------------------------------------------------
        # Sheet 2: 价格分段统计
        # ------------------------------------------------------------------
        ws2 = wb.create_sheet("价格分段统计")

        segments = data.get("price_segments", [])
        seg_headers = ["价格区间", "竞品数量", "占比", "区间均价(元)"]
        _apply_header_style(ws2, seg_headers)

        for idx, seg in enumerate(segments, 1):
            ws2.cell(row=idx + 1, column=1, value=seg.get("segment", ""))
            ws2.cell(row=idx + 1, column=2, value=seg.get("count", 0))
            ws2.cell(row=idx + 1, column=3, value=seg.get("percentage", ""))
            ws2.cell(row=idx + 1, column=4, value=seg.get("avg_price", 0))

        _apply_data_style(ws2, len(segments), len(seg_headers))
        _auto_column_width(ws2, seg_headers)

        # ------------------------------------------------------------------
        # Sheet 3: 市场洞察
        # ------------------------------------------------------------------
        ws3 = wb.create_sheet("市场洞察")

        # 标题行
        ws3.cell(row=1, column=1, value="市场分析洞察")
        ws3.cell(row=1, column=1).font = HEADER_FONT
        ws3.cell(row=1, column=1).fill = HEADER_FILL
        ws3.cell(row=1, column=1).alignment = HEADER_ALIGN
        ws3.cell(row=1, column=1).border = THIN_BORDER

        # 洞察正文
        insights = data.get("insights", "")
        ws3.cell(row=2, column=1, value=insights)
        ws3.cell(row=2, column=1).font = DATA_FONT
        ws3.cell(row=2, column=1).alignment = Alignment(
            horizontal="left", vertical="top", wrap_text=True
        )
        ws3.column_dimensions["A"].width = 80
        ws3.row_dimensions[2].height = 200

        # 保存文件
        wb.save(filepath)
        register_file("analysis", filepath)

        return (
            f"成功保存分析报表到：{filepath}"
            f"（包含 3 个 Sheet：市场概况、价格分段统计、市场洞察）"
        )

    except json.JSONDecodeError as e:
        return f"错误：JSON 格式不正确 - {e}。请确保传入有效的 JSON 字符串。"
    except Exception as e:
        return f"错误：保存分析报表失败 - {e}"


@tool("保存分析报表Excel")
def save_analysis_excel(analysis_data_json: str) -> str:
    """
    将市场数据分析报表保存为多 Sheet 的 Excel 文件。

    参数:
        analysis_data_json: JSON 格式的分析数据字符串，格式如下：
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
            "insights": "市场整体分析洞察文字描述，不少于200字..."
        }

    返回:
        保存结果信息，包含文件路径和 Sheet 列表。
    """
    return _save_analysis_data(analysis_data_json)
