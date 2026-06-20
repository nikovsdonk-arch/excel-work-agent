"""
报告生成模块 —— 将处理后的数据写入带格式的模板 Excel 文件。
"""
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
import logging

logger = logging.getLogger(__name__)

THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="微软雅黑", bold=True, size=14, color="1F4E79")
DATA_FONT = Font(name="微软雅黑", size=10)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)


def write_dataframe(
    ws, df, start_row: int = 1, start_col: int = 1,
    write_header: bool = True, header_fill=None, header_font=None
):
    """
    将 DataFrame 写入工作表。

    Args:
        ws: OpenPyXL 工作表
        df: pandas DataFrame
        start_row: 起始行号（1-indexed）
        start_col: 起始列号（1-indexed）
        write_header: 是否写入表头
        header_fill: 表头背景填充
        header_font: 表头字体
    """
    if header_fill is None:
        header_fill = HEADER_FILL
    if header_font is None:
        header_font = HEADER_FONT

    if write_header:
        for col_idx, col_name in enumerate(df.columns, start=start_col):
            cell = ws.cell(row=start_row, column=col_idx, value=str(col_name))
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = CENTER_ALIGN
            cell.border = THIN_BORDER

    for row_idx, (_, row) in enumerate(df.iterrows(), start=start_row + (1 if write_header else 0)):
        for col_idx, value in enumerate(row, start=start_col):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = DATA_FONT
            cell.alignment = CENTER_ALIGN
            cell.border = THIN_BORDER

            # 数值格式化
            if isinstance(value, float):
                cell.number_format = "#,##0.00"
            elif isinstance(value, int):
                cell.number_format = "#,##0"


def auto_fit_columns(ws, min_width: int = 8, max_width: int = 40):
    """自动调整列宽。"""
    for col_cells in ws.columns:
        max_len = min_width
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            if cell.value:
                length = len(str(cell.value))
                # 中文字符按 2 倍宽度计算
                cjk_count = sum(1 for c in str(cell.value) if "\u4e00" <= c <= "\u9fff")
                length += cjk_count
                if length > max_len:
                    max_len = length
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def apply_title(ws, title: str, row: int = 1, col: int = 1):
    """在工作表顶部写入标题。"""
    cell = ws.cell(row=row, column=col, value=title)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")


def generate_report(
    template_path: str | Path,
    output_path: str | Path,
    summary_data: dict,
):
    """
    加载模板，写入数据，生成最终报告。

    Args:
        template_path: 模板文件路径
        output_path: 输出文件路径
        summary_data: 包含各工作表数据的字典，结构：
            {
                "summary": pd.DataFrame,        # 汇总表
                "details": pd.DataFrame,        # 明细表
                "statistics": pd.DataFrame,      # 统计表
                "title": str,                    # 报告标题
            }
    """
    wb = load_workbook(template_path) if Path(template_path).exists() else None

    if wb is None:
        from openpyxl import Workbook
        wb = Workbook()

    # 写入汇总表
    if "summary" in summary_data:
        ws_name = summary_data.get("summary_sheet", "汇总统计")
        ws = wb[ws_name] if ws_name in wb.sheetnames else wb.create_sheet(ws_name)
        ws.delete_rows(1, ws.max_row)
        apply_title(ws, summary_data.get("title", "周报汇总"), row=1)
        write_dataframe(ws, summary_data["summary"], start_row=3)
        auto_fit_columns(ws)

    # 写入明细表
    if "details" in summary_data:
        ws_name = summary_data.get("details_sheet", "数据明细")
        ws = wb[ws_name] if ws_name in wb.sheetnames else wb.create_sheet(ws_name)
        ws.delete_rows(1, ws.max_row)
        write_dataframe(ws, summary_data["details"], start_row=1)
        auto_fit_columns(ws)

    # 写入统计表
    if "statistics" in summary_data:
        ws_name = summary_data.get("stats_sheet", "统计分析")
        ws = wb[ws_name] if ws_name in wb.sheetnames else wb.create_sheet(ws_name)
        ws.delete_rows(1, ws.max_row)
        apply_title(ws, "关键统计指标", row=1)
        write_dataframe(ws, summary_data["statistics"], start_row=3)
        auto_fit_columns(ws)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    logger.info(f"报告已生成: {output_path}")
    return output_path
