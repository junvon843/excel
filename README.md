# excel

> 用 Python 生成每周计划 Excel 模板的 CLI 工具

<p><img src="https://img.shields.io/badge/lang-Python-blue?style=flat-square"/></p>

## 简介
一个基于 openpyxl 的命令行工具，用于自动生成结构化的「每周计划」Excel 模板，包含星期、时间段、工作安排、地点、重要程度、完成状态、备注等列，并内置样式、下拉校验与合并单元格重算。

## 技术栈
Python / openpyxl / argparse（CLI）

## 快速开始
```bash
pip install -r requirements.txt
python build_weekly_template.py --help
```

## 许可
MIT
