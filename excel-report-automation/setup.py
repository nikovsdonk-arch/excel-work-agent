"""
项目初始化脚本 —— 生成示例模板和测试数据。
运行: python setup.py
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pandas as pd
import random
from datetime import datetime, timedelta

BASE_DIR = Path(__file__).parent
INPUT_DIR = BASE_DIR / "input"
TEMPLATE_DIR = BASE_DIR / "templates"


def create_template():
    """创建周报模板文件。"""
    wb = Workbook()

    # 汇总统计表
    ws = wb.active
    ws.title = "汇总统计"
    headers = ["项目", "完成数", "进行中", "未开始", "合计"]
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=11)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

    for col in range(1, 6):
        ws.column_dimensions[chr(64 + col)].width = 16

    # 数据明细表
    ws2 = wb.create_sheet("数据明细")
    for col, h in enumerate(["日期", "项目名称", "负责人", "状态", "备注"], 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

    for col in range(1, 6):
        ws2.column_dimensions[chr(64 + col)].width = 18

    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(TEMPLATE_DIR / "report_template.xlsx")
    print(f"✅ 模板已生成: {TEMPLATE_DIR / 'report_template.xlsx'}")


def create_sample_data():
    """生成示例 Excel 数据文件供测试。"""
    INPUT_DIR.mkdir(parents=True, exist_ok=True)

    now = datetime.now()
    students = ["张三", "李四", "王五", "赵六", "钱七"]
    projects = ["数据分析", "前端开发", "后端接口", "文档编写", "测试验证", "部署运维"]
    statuses = ["已完成", "进行中", "未开始"]

    # 生成两周的示例数据
    records = []
    for day_offset in range(14):
        date = now - timedelta(days=day_offset)
        # 跳过周末
        if date.weekday() >= 5:
            continue
        for _ in range(random.randint(3, 8)):
            records.append({
                "日期": date.strftime("%Y-%m-%d"),
                "项目名称": random.choice(projects),
                "负责人": random.choice(students),
                "状态": random.choice(statuses),
                "工作量(小时)": round(random.uniform(1, 8), 1),
                "备注": f"第{random.randint(1,5)}阶段工作" if random.random() > 0.5 else "",
            })

    df = pd.DataFrame(records).sort_values("日期").reset_index(drop=True)

    # 保存到两个文件模拟多来源数据
    part1 = df.iloc[: len(df) // 2]
    part2 = df.iloc[len(df) // 2 :]

    part1_path = INPUT_DIR / "研发组_数据源.xlsx"
    part1.to_excel(part1_path, sheet_name="原始数据", index=False)
    print(f"✅ 示例数据已生成: {part1_path} ({len(part1)} 行)")

    part2_path = INPUT_DIR / "运营组_数据源.xlsx"
    part2.to_excel(part2_path, sheet_name="原始数据", index=False)
    print(f"✅ 示例数据已生成: {part2_path} ({len(part2)} 行)")

    # 额外生成一个分项目汇总表
    summary = df.groupby("项目名称").agg(
        总工作量=("工作量(小时)", "sum"),
        平均工作量=("工作量(小时)", "mean"),
        任务次数=("项目名称", "count"),
    ).round(2).reset_index()
    summary_path = INPUT_DIR / "项目汇总.xlsx"
    summary.to_excel(summary_path, sheet_name="汇总", index=False)
    print(f"✅ 汇总数据已生成: {summary_path} ({len(summary)} 行)")


if __name__ == "__main__":
    create_template()
    create_sample_data()
    print("\n🎯 初始化完成！运行 python scripts/main.py 生成周报")
