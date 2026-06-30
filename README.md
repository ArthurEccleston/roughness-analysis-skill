# 粗糙度数据分析 Skill

处理粗糙度测量 Excel 数据，自动计算每个样品的 Ra/Rz 均值与标准差，剔除异常值。

## 安装

将目录放入 `.claude/skills/roughness-analysis/` 下，Claude Code 自动发现。

## 依赖

- Python 3.x
- openpyxl：`pip install openpyxl`

## 数据格式

- Excel 第 1 行为日期（自动忽略）
- 数据成对排列：偶数行（A 列=样品编号，B 列起=Ra 值），奇数行（A 列为空，B 列起=Rz 值）
- `-` 或空白表示无数值

## 使用方式

> "帮我分析桌面的粗糙度数据"

Skill 自动触发，输出保存到 `Desktop/粗糙度处理/YYYYMMDD_粗糙度处理.xlsx`。

## 输出格式

- **Sheet 1 — 原始数据明细**：每个样品一行，含 Ra/Rz 的测量数、原始值列表、均值、标准差、异常值
- **Sheet 2 — 统计汇总**：一览表，含 Ra 均值±标准差、Rz 均值±标准差、异常值明细

异常值检测：中位数偏差法，单值偏离组内中位数 >30% 时剔除（≥3 个值且最多剔除 1 个）。
