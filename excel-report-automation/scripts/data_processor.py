"""
数据处理模块 —— 数据清洗、透视与合并。
"""
import pandas as pd
import numpy as np
from pathlib import Path
import logging

logger = logging.getLogger(__name__)


def clean_dataframe(df: pd.DataFrame, date_column: str = None) -> pd.DataFrame:
    """
    清洗 DataFrame：去除空行、去除全空列、标准化列名、处理缺失值。

    Args:
        df: 原始 DataFrame
        date_column: 如果有日期列，尝试转换格式

    Returns:
        清洗后的 DataFrame
    """
    if df is None or df.empty:
        return pd.DataFrame()

    df = df.copy()

    # 1. 移除完全为空的行和列
    df = df.dropna(how="all").dropna(axis=1, how="all")

    # 2. 标准化列名：去除首尾空格
    df.columns = df.columns.astype(str).str.strip()

    # 3. 字符串列去除首尾空格
    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].astype(str).str.strip()

    # 4. 日期列转换
    if date_column and date_column in df.columns:
        df[date_column] = pd.to_datetime(df[date_column], errors="coerce")

    # 5. 数值列转换（尝试将数字字符串转为数值）
    for col in df.columns:
        if col == date_column:
            continue
        try:
            df[col] = pd.to_numeric(df[col], errors="ignore")
        except (ValueError, TypeError):
            continue

    # 6. 填充关键数值列的缺失值（用 0 填充）
    numeric_cols = df.select_dtypes(include=np.number).columns
    df[numeric_cols] = df[numeric_cols].fillna(0)

    logger.info(f"清洗后: {df.shape[0]} 行 x {df.shape[1]} 列")
    return df


def merge_dataframes(
    data_dict: dict[str, pd.DataFrame],
    merge_key: str = None,
    how: str = "outer"
) -> pd.DataFrame:
    """
    合并多个 DataFrame。

    如果提供了 merge_key，按该列合并；否则按行索引纵向拼接。

    Args:
        data_dict: 文件名 -> DataFrame 的字典
        merge_key: 合并键列名（可选）
        how: 合并方式 ("inner", "outer", "left", "right")

    Returns:
        合并后的 DataFrame
    """
    if not data_dict:
        return pd.DataFrame()

    cleaned = {}
    for name, df in data_dict.items():
        cleaned_df = clean_dataframe(df)
        if not cleaned_df.empty:
            cleaned[name] = cleaned_df

    if not cleaned:
        return pd.DataFrame()

    if merge_key and all(merge_key in df.columns for df in cleaned.values()):
        # 按主键合并（横向合并）
        merged = None
        for name, df in cleaned.items():
            if merged is None:
                merged = df
            else:
                # 给非主键列添加前缀避免冲突
                suffix = f"_{name}"
                merged = pd.merge(
                    merged, df, on=merge_key, how=how,
                    suffixes=("", suffix)
                )
        logger.info(f"按 '{merge_key}' 合并后: {merged.shape}")
        return merged
    else:
        # 纵向拼接
        merged = pd.concat(cleaned.values(), ignore_index=True, sort=False)
        logger.info(f"纵向拼接后: {merged.shape}")
        return merged


def pivot_summary(
    df: pd.DataFrame,
    index_col: str,
    values_col: str,
    columns_col: str = None,
    agg_func: str = "sum"
) -> pd.DataFrame:
    """
    生成透视汇总表。

    Args:
        df: 源数据
        index_col: 行标签列
        values_col: 值列
        columns_col: 列标签列（可选）
        agg_func: 聚合函数

    Returns:
        透视表
    """
    if columns_col:
        pivot = df.pivot_table(
            index=index_col,
            columns=columns_col,
            values=values_col,
            aggfunc=agg_func,
            fill_value=0
        )
    else:
        pivot = df.groupby(index_col)[values_col].agg(agg_func).reset_index()
    return pivot


def compute_statistics(df: pd.DataFrame, group_col: str = None) -> pd.DataFrame:
    """
    计算关键统计指标。

    Args:
        df: 数据
        group_col: 分组列

    Returns:
        统计结果 DataFrame
    """
    numeric_cols = df.select_dtypes(include=np.number).columns
    if group_col and group_col in df.columns:
        stats = df.groupby(group_col)[numeric_cols].agg([
            "count", "sum", "mean", "max", "min"
        ])
    else:
        stats = df[numeric_cols].agg([
            "count", "sum", "mean", "max", "min"
        ]).T
    return stats
