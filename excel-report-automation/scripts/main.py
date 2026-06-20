"""
Excel 自动化周报 —— 主入口脚本。

功能：
  1. 读取输入目录中的多个 Excel 源文件
  2. 清洗、透视、合并数据
  3. 将结果写入格式化的周报模板
  4. 输出最终报告并归档旧文件
  5. 支持 Windows 任务计划程序定时运行

用法：
  python scripts/main.py [--config config.json] [--setup-scheduler]
"""
import argparse
import json
import logging
import sys
from pathlib import Path
from datetime import datetime

from data_loader import load_excel_files
from data_processor import merge_dataframes, compute_statistics
from report_generator import generate_report

logger = logging.getLogger("weekly_report")


def setup_logging(log_dir: str | Path = None):
    """配置日志输出到控制台和文件。"""
    log_format = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"
    logging.basicConfig(
        level=logging.INFO,
        format=log_format,
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    if log_dir:
        log_path = Path(log_dir) / f"report_{datetime.now():%Y%m%d_%H%M%S}.log"
        log_path.parent.mkdir(parents=True, exist_ok=True)
        file_handler = logging.FileHandler(log_path, encoding="utf-8")
        file_handler.setFormatter(logging.Formatter(log_format))
        logging.getLogger().addHandler(file_handler)


def load_config(config_path: str | Path) -> dict:
    """加载 JSON 配置文件。"""
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def archive_old_reports(output_dir: str | Path, archive_dir: str | Path):
    """将旧报告移至归档目录。"""
    output_path = Path(output_dir)
    archive_path = Path(archive_dir)
    archive_path.mkdir(parents=True, exist_ok=True)

    for f in output_path.glob("*.xlsx"):
        date_prefix = datetime.now().strftime("%Y%m%d")
        dest = archive_path / f"{date_prefix}_{f.name}"
        if not dest.exists():
            f.rename(dest)
            logger.info(f"已归档: {f.name} -> {dest.name}")


def run(config: dict) -> int:
    """执行完整的报告生成流程。"""
    base_dir = Path.cwd()
    input_dir = base_dir / config.get("input_dir", "input")
    output_dir = base_dir / config.get("output_dir", "output")
    archive_dir = base_dir / config.get("archive_dir", "archive")
    template_path = base_dir / config.get("template_path", "templates/report_template.xlsx")
    patterns = config.get("file_patterns", ["*.xlsx"])

    logger.info("=" * 50)
    logger.info("Excel 自动化周报 — 开始运行")
    logger.info(f"输入目录: {input_dir}")
    logger.info(f"模板文件: {template_path}")

    # Step 1: 加载数据
    logger.info("\n[Step 1/4] 读取 Excel 文件...")
    raw_data = load_excel_files(input_dir, patterns)
    if not raw_data:
        logger.warning("未找到任何 Excel 文件，请将源文件放入 input/ 目录")
        return 1

    # Step 2: 合并与清洗
    logger.info("\n[Step 2/4] 数据清洗与合并...")
    merged_df = merge_dataframes(raw_data)
    if merged_df.empty:
        logger.warning("合并后数据为空")
        return 1

    # Step 3: 计算统计指标
    logger.info("\n[Step 3/4] 计算统计指标...")
    stats_df = compute_statistics(merged_df)

    # Step 4: 生成报告
    logger.info("\n[Step 4/4] 生成格式化周报...")
    output_path = output_dir / f"周报_{datetime.now():%Y%m%d}.xlsx"
    output_dir.mkdir(parents=True, exist_ok=True)

    # 构造标题
    week_number = datetime.now().isocalendar()[1]
    summary_data = {
        "summary": merged_df,
        "details": merged_df,
        "statistics": stats_df,
        "title": f"第 {week_number} 周工作数据汇总 ({datetime.now():%Y-%m-%d})",
        "summary_sheet": config.get("sheet_config", {}).get("summary_sheet", "汇总统计"),
        "details_sheet": config.get("sheet_config", {}).get("data_sheet", "数据明细"),
        "stats_sheet": config.get("sheet_config", {}).get("report_sheet", "统计分析"),
    }

    try:
        generate_report(template_path, output_path, summary_data)
    except FileNotFoundError:
        logger.warning(f"模板文件不存在: {template_path}，将使用默认格式生成")
        from report_generator import generate_report as gen_report
        # 不使用模板，直接生成
        summary_data.pop("template_path", None)
        # fallback: 创建一个空的 Workbook
        from openpyxl import Workbook
        wb = Workbook()
        wb.save(output_path)
        # 用默认模板再试一次
        generate_report(template_path, output_path, summary_data)

    # 归档旧报告
    archive_old_reports(output_dir, archive_dir)

    logger.info("\n✅ 周报生成完成!")
    logger.info(f"输出文件: {output_path}")
    logger.info(f"共处理 {len(raw_data)} 个源文件, {merged_df.shape[0]} 行数据")
    logger.info("=" * 50)
    return 0


def setup_windows_scheduler(config: dict):
    """
    配置 Windows 任务计划程序实现定时自动运行。

    使用 schtasks 命令创建计划任务，每周一 08:00 执行。
    """
    import subprocess
    import os

    schedule = config.get("schedule", {})
    task_name = schedule.get("task_name", "WeeklyReportAutoGen")
    trigger_time = schedule.get("trigger_time", "08:00")
    day_of_week = schedule.get("day_of_week", "MON")

    python_exe = sys.executable
    script_path = Path(__file__).resolve()
    work_dir = script_path.parent.parent

    cmd = (
        f'schtasks /Create /SC WEEKLY /D {day_of_week} '
        f'/TN "{task_name}" /TR "{python_exe} {script_path}" '
        f'/ST {trigger_time} /F /RL HIGHEST'
    )

    logger.info(f"正在创建计划任务: {task_name}")
    result = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    if result.returncode == 0:
        logger.info(f"✅ 计划任务创建成功！每周 {day_of_week} {trigger_time} 自动运行")
    else:
        logger.error(f"计划任务创建失败: {result.stderr.strip()}")
        logger.info("请以管理员身份运行此脚本，或手动配置任务计划程序")


def main():
    parser = argparse.ArgumentParser(description="Excel 自动化周报生成工具")
    parser.add_argument("--config", default="config.json", help="配置文件路径")
    parser.add_argument("--setup-scheduler", action="store_true",
                        help="配置 Windows 任务计划程序")
    parser.add_argument("--log-dir", help="日志文件输出目录")
    args = parser.parse_args()

    setup_logging(args.log_dir)
    config = load_config(args.config)

    if args.setup_scheduler:
        setup_windows_scheduler(config)
    else:
        sys.exit(run(config))


if __name__ == "__main__":
    main()
