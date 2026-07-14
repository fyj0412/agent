"""
输出目录管理模块
==========================================
负责：
  1. 自动创建 output/ 下的三个分类子目录
  2. 生成带时间戳的文件名（同一次运行共享时间戳，便于关联）
  3. 注册并追踪各阶段生成的文件路径（供后续Agent读取）

目录结构：
  output/
    ├── market_research/   竞品调研 Excel
    ├── copywriting/       文案生成 Excel
    └── data_analysis/     数据分析报表 Excel
"""
import os
from datetime import datetime
from typing import Optional

# ------------------------------------------------------------------
# 路径常量
# ------------------------------------------------------------------

# 项目根目录（本文件在 utils/ 下，上溯一层即为根目录）
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 输出根目录
OUTPUT_DIR = os.path.join(PROJECT_ROOT, "output")

# 三个分类子目录
MARKET_RESEARCH_DIR = os.path.join(OUTPUT_DIR, "market_research")
COPYWRITING_DIR = os.path.join(OUTPUT_DIR, "copywriting")
DATA_ANALYSIS_DIR = os.path.join(OUTPUT_DIR, "data_analysis")


# ------------------------------------------------------------------
# 运行状态（模块级全局变量，单次运行内共享）
# ------------------------------------------------------------------

# 本次运行的时间戳（所有文件共享，便于关联同一批输出）
_run_timestamp: Optional[str] = None

# 文件路径注册表：{ "competitor": "/path/to/file.xlsx", ... }
# 记录本次运行中各阶段生成的文件，供后续阶段的工具读取
_file_registry: dict = {}


# ------------------------------------------------------------------
# 初始化与路径生成
# ------------------------------------------------------------------

def init_run() -> str:
    """
    初始化本次运行：
      - 生成统一时间戳
      - 创建所有输出子目录
    
    Returns:
        本次运行的时间戳字符串，格式 YYYYMMDD_HHMMSS
    """
    global _run_timestamp
    _run_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    # 确保所有输出目录存在
    for dir_path in [MARKET_RESEARCH_DIR, COPYWRITING_DIR, DATA_ANALYSIS_DIR]:
        os.makedirs(dir_path, exist_ok=True)

    print(f"[输出] 初始化完成，时间戳: {_run_timestamp}")
    print(f"[输出] 输出根目录: {OUTPUT_DIR}")
    return _run_timestamp


def get_timestamp() -> str:
    """获取本次运行的时间戳（若未初始化则自动初始化）"""
    if _run_timestamp is None:
        return init_run()
    return _run_timestamp


# ------------------------------------------------------------------
# 文件注册与查找
# ------------------------------------------------------------------

def register_file(category: str, filepath: str) -> None:
    """
    注册文件路径，供后续Agent的工具读取。

    Args:
        category: 文件类别，可选值 "competitor" | "copywriting" | "analysis"
        filepath: 文件的绝对路径
    """
    _file_registry[category] = filepath


def get_registered_file(category: str) -> Optional[str]:
    """
    获取已注册的文件路径。

    Args:
        category: 文件类别
    Returns:
        文件路径；若未注册则返回 None
    """
    return _file_registry.get(category)


def get_latest_excel(directory: str) -> Optional[str]:
    """
    在指定目录中查找最新的 Excel 文件（按修改时间排序）。
    作为 get_registered_file 的兜底方案。

    Args:
        directory: 要搜索的目录路径
    Returns:
        最新 Excel 文件的完整路径；若目录不存在或无文件则返回 None
    """
    if not os.path.exists(directory):
        return None
    files = [f for f in os.listdir(directory) if f.endswith((".xlsx", ".xls"))]
    if not files:
        return None
    # 按修改时间降序排列，取第一个（最新）
    files.sort(
        key=lambda x: os.path.getmtime(os.path.join(directory, x)),
        reverse=True,
    )
    return os.path.join(directory, files[0])


# ------------------------------------------------------------------
# 各阶段文件路径生成
# ------------------------------------------------------------------

def get_competitor_excel_path() -> str:
    """生成竞品调研 Excel 文件路径"""
    filename = f"竞品调研_{get_timestamp()}.xlsx"
    return os.path.join(MARKET_RESEARCH_DIR, filename)


def get_copywriting_excel_path() -> str:
    """生成文案 Excel 文件路径"""
    filename = f"商品文案_{get_timestamp()}.xlsx"
    return os.path.join(COPYWRITING_DIR, filename)


def get_analysis_excel_path() -> str:
    """生成分析报表 Excel 文件路径"""
    filename = f"数据分析报表_{get_timestamp()}.xlsx"
    return os.path.join(DATA_ANALYSIS_DIR, filename)
