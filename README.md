# 风电光伏功率预测准确率统计工具

**中文名：风电光伏功率预测准确率统计工具**  
**English name: Wind and PV Power Forecast Accuracy Statistics Tool**

这是一个面向新能源场站月度考核数据的本地离线 Excel 自动化工具，用于批量读取“两个细则”月度数据文件夹中的“功率预测免考后考核日信息数据”，并按照“风电/光伏功率预测准确率统计（2026模版）”生成按月份命名的统计结果。

This is an offline Excel automation tool for monthly renewable energy assessment data. It reads daily power forecast assessment files from monthly “Two Detailed Rules” data folders and generates month-specific wind/PV power forecast accuracy summary workbooks based on the 2026 template.

## 关键词 / Keywords

风电功率预测、光伏功率预测、功率预测准确率、预测上报率、两个细则、月度考核、Excel 自动化、openpyxl、新能源场站、风电场、光伏电站、Power Forecast, Wind Power, PV Power, Forecast Accuracy, Excel Automation, Renewable Energy.

## 功能介绍

本工具主要解决月度人工汇总“功率预测准确率统计表”的重复工作。

- 自动扫描 `数据源文件/` 下所有月份目录，例如 `两个细则-4月功率预测及数据合格率数据`、`两个细则-5月功率预测及数据合格率数据`。
- 只读取各场站的“功率预测免考后考核日信息数据”或功率预测相关日信息数据。
- 暂不读取“数据合格率考核日信息数据”，避免把无关数据写入统计表。
- 自动识别风电场、光伏电站，并写入模板对应场站行。
- 自动计算月度上报率、上报率不足 100% 的天数、短期预测准确率、超短期预测准确率、中期预测准确率。
- 多个月份同时存在时逐月生成结果文件。
- 已生成过的月份自动跳过，避免覆盖历史结果。
- 模板新增场站但当月源数据缺失时，脚本不会中断；对应行保留空白并写入处理日志。
- 自动添加 Excel 条件格式，对低于考核阈值的数据做醒目标记。
- 支持 macOS 双击 `.command` 运行，也支持 Windows 双击 `.bat` 运行。
- 支持本地离线运行：本地虚拟环境和离线依赖可放在 `程序文件/` 下，不需要每次联网安装。

## What It Does

This tool automates the monthly Excel summary workflow for wind and photovoltaic power forecast assessment.

- Scans all monthly source folders under `数据源文件/`.
- Reads only power forecast daily assessment files.
- Ignores data qualification rate files for the current workflow.
- Maps source station data to the corresponding rows in the template.
- Calculates monthly reporting rate, days below 100% reporting, short-term forecast accuracy, ultra-short-term forecast accuracy, and medium-term forecast accuracy.
- Generates one output workbook per month.
- Skips existing output files to protect previously generated results.
- Keeps missing station rows blank instead of failing when a station exists in the template but not in that month’s source data.
- Adds Excel conditional formatting for values below configured thresholds.
- Runs locally on macOS or Windows.

## 适用场景

- 新能源集控中心月度统计。
- 风电场、光伏电站功率预测考核数据整理。
- “两个细则”考核数据按模板汇总。
- 需要保留 Excel 原模板格式和条件格式的批量填报场景。
- 不希望上传业务数据、要求本地离线处理的办公场景。

## 数据口径

### 上报率

脚本根据以下字段计算月度上报情况：

- `短期预测上报考核电量(MWh)`
- `超短期预测上报率考核电量(MWh)`
- `中期预测上报考核电量(MWh)`

当前沿用原统计思路：分别按日考核电量计算短期、超短期、中期的月度上报率，再取三类上报率平均值，写入模板“上报率”列。

### 上报率不足 100% 的天数

同一天内只要短期、超短期、中期任一上报考核电量大于 0，就计为 1 天。  
如果同一天多个字段都有考核，也只计 1 天。

### 预测准确率

- 短期：该月份 `短期预测准确率(%)` 每日平均值。
- 超短期：该月份 `超短期预测准确率(%)` 每日平均值。
- 中期：该月份 `中期预测准确率(%)` 每日平均值。

## 条件格式标记

生成文件使用 Excel 条件格式自动标记异常值，打开工作簿后条件格式仍可继续生效。

标记样式：

- 单元格底色：猩红，着色 6，浅色 60%
- 字符颜色：深红

标记规则：

- 上报率低于 100%。
- 上报率不足 100% 的天数大于 0。
- 风电短期低于 60%。
- 风电超短期低于 65%。
- 风电中期低于 40%。
- 光伏短期低于 65%。
- 光伏超短期低于 70%。
- 光伏中期低于 45%。

## 目录结构

```text
.
├── README.md
├── requirements.txt
├── 运行脚本.command
├── 运行脚本.bat
├── 使用说明.txt
├── 程序结构说明.txt
├── 数据源文件/              # 本地源数据目录，不提交到 GitHub
├── 生成文件/                # 生成结果目录，不提交到 GitHub
└── 程序文件/
    ├── 生成风电光伏功率预测准确率统计.py
    ├── 风电光伏功率预测准确率统计（示例模版）.xlsx
    └── tests/
```

## 使用说明

### 1. 准备 Python 环境

本工具需要 Python 3 和 `openpyxl`。

联网环境可执行：

```bash
pip install -r requirements.txt
```

本地正式使用时，也可以把虚拟环境和离线依赖放入：

```text
程序文件/.运行环境
程序文件/离线依赖
```

双击运行脚本会优先使用本地运行环境。

### 2. 放入模板

公开仓库只包含脱敏示例模板：

```text
程序文件/风电光伏功率预测准确率统计（示例模版）.xlsx
```

正式使用时，把真实业务模板放入 `程序文件/`，文件名保持为：

```text
风电:光伏功率预测准确率统计（2026模版）.xlsx
```

如果没有真实模板，脚本会使用示例模板，便于测试流程。

### 3. 放入月份源数据

把月度数据文件夹放到：

```text
数据源文件/
```

示例：

```text
数据源文件/两个细则-6月功率预测及数据合格率数据/
数据源文件/两个细则-7月功率预测及数据合格率数据/
```

### 4. 运行脚本

macOS：

```bash
./运行脚本.command
```

也可以直接双击：

```text
运行脚本.command
```

Windows：

```text
运行脚本.bat
```

### 5. 查看生成结果

结果文件生成到：

```text
生成文件/
```

文件名示例：

```text
风电:光伏功率预测准确率统计（2026年6月）.xlsx
风电:光伏功率预测准确率统计（2026年7月）.xlsx
```

处理日志：

```text
生成文件/处理日志.txt
```

## 跳过已生成月份

如果某个月的结果文件已经存在，脚本会自动跳过，不会覆盖旧文件。

例如已经存在：

```text
生成文件/风电:光伏功率预测准确率统计（2026年5月）.xlsx
```

下个月再放入 6 月源数据并运行脚本时，脚本只生成 6 月文件，不会替换 5 月文件。

如果确实需要重新生成某个月，手动删除对应月份的结果文件后再运行脚本。

## 隐私与脱敏说明

本仓库不包含真实业务数据、生成结果、本地运行环境、离线依赖包或真实场站模板。

已通过 `.gitignore` 排除：

- `数据源文件/`
- `生成文件/`
- `程序文件/.运行环境/`
- `程序文件/离线依赖/`
- `程序文件/风电:光伏功率预测准确率统计（2026模版）.xlsx`

仓库内保留的模板为脱敏示例模板，场站名已替换为示例名称。

## Validation

When local generated output files exist, run:

```bash
程序文件/.运行环境/bin/python 程序文件/tests/test_skip_existing_outputs.py
```

In a public clone without private generated files, the test is skipped automatically.

## License

No license has been selected yet. Add a license before third-party redistribution.

## 开发者与联系

- 开发者：杨霖明
- 联系邮箱：[likingsexual@outlook.com](mailto:likingsexual@outlook.com)

## 支持项目

如果本项目对您有所帮助，欢迎通过支付宝口令红包给予自愿赞赏。您可以将红包口令发送至上述联系邮箱。赞赏完全出于自愿，不构成付费服务、技术支持或功能更新承诺。
