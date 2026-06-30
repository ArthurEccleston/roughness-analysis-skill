---
name: roughness-analysis
description: 粗糙度分析专用 skill。当用户提到"粗糙度分析"、"粗糙度数据"、"粗糙度处理"、"Ra"、"Rz"、"粗糙度统计"、或需要处理粗糙度测量 Excel 数据时，必须使用此 skill。
---

# 粗糙度数据分析

处理粗糙度测量 Excel 数据，计算每个样品的 Ra 和 Rz 均值与标准差，剔除异常值。

## 数据格式要求

- Excel 文件（.xlsx），第 1 行日期忽略
- 数据成对排列：第 m 行（A 列=样品编号，后续列为 Ra 测量值），第 m+1 行（A 列为空，后续列为 Rz 测量值）
- `-` 或空白表示无数值

## 工作流程

### Step 1: 检查依赖

```bash
python -c "import openpyxl"
```

若未安装则 `pip install openpyxl`。

### Step 2: 运行分析脚本

```bash
python <skill-dir>/scripts/analyze_roughness.py "<Excel文件路径>"
```

输出自动保存到 `Desktop/粗糙度处理/` 文件夹，文件名带日期前缀，重复自动加编号。

### Step 3: 输出说明

输出 Excel 包含两个 Sheet：

**Sheet 1 — 原始数据：** 每个样品一行，列出 Ra 和 Rz 的均值、标准差、有效测量数、原始值列表。

**Sheet 2 — 统计汇总：** 所有样品一览表，含 Ra 均值±标准差、Rz 均值±标准差、剔除异常值明细。

异常值检测：中位数偏差法，单值偏离组内中位数超过 30% 且组内 ≥ 3 个值时剔除（最多剔除 1 个）。
