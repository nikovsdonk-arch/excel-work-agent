"""
数据加载模块 —— 读取多个 Excel 文件并返回结构化数据。
"""
import pandas as pd
from pathlib import Path
import logging

logger = logging.getLogger(__name__)

def load_excel_files(input_dir: str | Path, patterns: list[str] = None) -> dict[str, pd.DataFrame]:
    """
    从输入目录读取所有匹配的 Excel 文件。

    Args:
        input_dir: 输入文件夹路径
        patterns: 文件匹配模式列表，默认 ["*.xlsx"]

    Returns:
        dict[str, pd.DataFrame]: 文件名(不含后缀) -> DataFrame 的映射
    """
    if patterns is None:
        patterns = ["*.xlsx", "*.xls"]

    input_path = Path(input_dir)
    if not input_path.exists():
        logger.warning(f"输入目录不存在: {input_dir}")
        return {}

    data_frames = {}
    for pattern in patterns:
        for file_path in sorted(input_path.glob(pattern)):
            stem = file_path.stem  # 不含后缀的文件名
            logger.info(f"正在读取: {file_path.name}")
            try:
                df = pd.read_excel(file_path, sheet_name=None)
                # 如果只有一个 sheet，直接取该 sheet
                if isinstance(df, dict) and len(df) == 1:
                    key = list(df.keys())[0]
                    df = df[key]
                data_frames[stem] = df
            except Exception as e:
                logger.error(f"读取文件失败 {file_path.name}: {e}")

    logger.info(f"共加载 {len(data_frames)} 个文件")
    return data_frames


def load_specific_sheets(
    input_dir: str | Path,
    sheet_mapping: dict[str, str]
) -> dict[str, pd.DataFrame]:
    """
    从 Excel 文件加载指定的工作表。

    Args:
        input_dir: 输入文件夹路径
        sheet_mapping: 文件名(不含后缀) -> 工作表名的映射

    Returns:
        dict[str, pd.DataFrame]
    """
    input_path = Path(input_dir)
    result = {}
    for filename, sheet_name in sheet_mapping.items():
        file_path = input_path / f"{filename}.xlsx"
        if not file_path.exists():
            logger.warning(f"文件不存在: {file_path}")
            continue
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name)
            result[filename] = df
            logger.info(f"已读取 {file_path.name} -> sheet: {sheet_name}")
        except Exception as e:
            logger.error(f"读取 {file_path.name} 失败: {e}")
    return result
