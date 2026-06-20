# Excel Work Agent

Excel 自动化周报生成工具 —— 从多个 Excel 表格汇总数据、清洗计算、生成固定格式周报，将 40 分钟的手动操作压缩至 5 秒。

## 项目结构

```
excel-report-automation/     ← 核心项目代码
├── scripts/                 Python 脚本
├── input/                   示例数据源
├── output/                  生成的周报
├── archive/                 归档目录
├── templates/               Excel 模板
├── config.json              配置文件
└── setup.py                 初始化工具
```

## 快速开始

```bash
cd excel-report-automation
pip install -r requirements.txt
python setup.py               # 生成示例数据和模板
python scripts/main.py        # 生成周报
```

详细说明见 [excel-report-automation/README.md](excel-report-automation/README.md)
