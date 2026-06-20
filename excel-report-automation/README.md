# Excel 自动化周报生成工具

针对社团/课程项目中反复出现的"从多个 Excel 表格汇总数据、清洗计算、生成固定格式周报"的痛点，用 Python 编写了一套自动化脚本，将原本需要 40 分钟的手动操作压缩至 5 分钟内完成。

## 技术要点

- **Pandas** — 读取多个 Excel 文件，进行数据清洗、透视与合并
- **OpenPyXL** — 将结果写入带格式的模板，自动生成排版整齐的周报文件
- **Windows 任务计划程序** — 设置脚本定时运行，实现"免人工触发"的自动化

## 项目结构

```
excel-report-automation/
├── config.json              # 配置文件（输入输出路径、文件匹配规则）
├── requirements.txt         # Python 依赖
├── setup.py                 # 初始化脚本（生成示例数据和模板）
├── scripts/
│   ├── main.py              # 主入口 —— 编排整个流程
│   ├── data_loader.py       # 读取多个 Excel 文件
│   ├── data_processor.py    # 数据清洗、透视、合并、统计
│   └── report_generator.py  # 带格式写入模板，生成最终报告
├── input/                   # 放置原始 Excel 数据文件
├── output/                  # 生成的周报输出目录
├── archive/                 # 旧报告自动归档目录
└── templates/               # Excel 模板文件
```

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 生成示例数据和模板

```bash
python setup.py
```

这会生成：
- `templates/report_template.xlsx` — 格式化的周报模板
- `input/研发组_数据源.xlsx` — 模拟的研发组数据
- `input/运营组_数据源.xlsx` — 模拟的运营组数据

### 3. 生成周报

```bash
python scripts/main.py
```

输出文件在 `output/` 目录，旧文件自动归档到 `archive/`。

### 4. 配置自动运行（可选）

以管理员身份运行：

```bash
python scripts/main.py --setup-scheduler
```

脚本会自动在 Windows 任务计划程序中创建每周定时任务，每周一 08:00 自动生成周报。

## 自定义配置

编辑 `config.json`：

```json
{
  "input_dir": "input",
  "output_dir": "output",
  "template_path": "templates/report_template.xlsx",
  "file_patterns": ["*.xlsx", "*.xls"],
  "schedule": {
    "task_name": "WeeklyReportAutoGen",
    "trigger_time": "08:00",
    "day_of_week": "MON"
  }
}
```

## 核心模块说明

### data_loader.py
- `load_excel_files(dir, patterns)` — 读取目录下所有匹配的 Excel 文件
- 自动识别文件扩展名，支持 `.xlsx` 和 `.xls`

### data_processor.py
- `clean_dataframe(df)` — 去除空行空列、标准化列名、转换数据类型
- `merge_dataframes(dict)` — 按主键合并或纵向拼接多个数据表
- `pivot_summary(df)` — 生成透视汇总表
- `compute_statistics(df)` — 计算分组统计指标

### report_generator.py
- `write_dataframe(ws, df)` — 将 DataFrame 写入工作表，带边框和表头样式
- `auto_fit_columns(ws)` — 根据内容自动调整列宽
- `apply_title(ws, title)` — 添加带格式的标题行
- `generate_report(template, output, data)` — 加载模板、写入数据、保存报告
