---
name: auto-data-report
description: >-
  Automatically scans CSV, TSV, and XLSX tabular datasets (using a built-in
  zero-dependency OpenXML XLSX parser), performs read-only data quality auditing,
  SHA-256 incremental change detection, generates 300 DPI Chinese publication-grade
  charts (quality overview, distributions, correlation heatmap, key scatter fits,
  single-table group comparisons, and two-table A/B comparison panels), and compiles
  structured Markdown summaries with a master INDEX.md catalog. Use when the user
  wants automated lab data reports, batch chart generation, incremental inbox
  reporting, or A/B batch dataset comparison.
---

# 实验数据自动体检、300 DPI 中文出图与总结报告（auto-data-report）

## 适用场景

- 对单个或多个 `.csv` / `.tsv` / `.xlsx` 实验数据表一键生成质量体检、描述统计、300 DPI 中文科研图与 `summary.md` 总结报告。
- 对收件箱或课题数据目录执行 **SHA-256 增量巡检**（`--only-changed`），只重绘新增或内容有变化的数据表并刷新总览 `INDEX.md`。
- 对新旧两批实验数据执行 **双表 A/B 自动对比**（`--compare`），产出均值±标准差对比图、箱线+散点叠加分布图、相对变化发散条形图与差异报告。

## 运行依赖

- Python 3.12+，以及常规科研绘图库 `pandas`、`numpy`、`matplotlib`（`.xlsx` 读取采用内置标准库 OpenXML 解析器，无需额外安装 `openpyxl`）。

## 标准工作流

### 1. 只读预览扫描清单（推荐第一步）

```powershell
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py --dry-run
```

默认扫描工作区下存在的 `automation/data_inbox/`、`data/raw/`、`data/processed/`；如需指定任意课题目录与自定义标签，使用可重复参数 `--scan-dir`：

```powershell
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --scan-dir "automation/data_inbox=通用收件箱" `
  --scan-dir "data/batch_2026=2026新批次" `
  --only-changed
```

### 2. 指定单表或分组列生成报告

```powershell
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --input path/to/experiment.xlsx `
  --group-by 配方组 `
  --output-dir automation/reports `
  --force
```

> 说明：不加 `--only-changed` 时默认对匹配数据全量生成报告；同时传入 `--only-changed --force` 时，`--force` 会覆盖增量跳过逻辑强制重绘。

产出包括：
- `fig01_data_quality_overview.png`（缺失率与离散度 CV）
- `fig02_numeric_distributions.png`（数值分布直方图 + 均值/中位数）
- `fig03_correlation_heatmap.png`（Pearson 相关性热力图）
- `fig04_key_relationships.png`（强相关指标散点与线性拟合）
- `fig05_group_comparison.png`（单表分组均值 ± 标准差柱状图，识别到分组列或指定 `--group-by` 时生成）
- `summary.md`、`metrics.json` 及输出根目录 `INDEX.md`

### 3. 双表 A/B 对比模式（支持 `--dry-run` 只读预览）

```powershell
# 先只读预览共有指标与变化幅度（不写入图表与报告）
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --compare path/to/baseline.csv path/to/new_batch.csv `
  --labels "历史基线" "新批次验证" `
  --dry-run

# 确认后正式生成 300 DPI 对比图与报告
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --compare path/to/baseline.csv path/to/new_batch.csv `
  --labels "历史基线" "新批次验证" `
  --output-dir automation/reports
```

## 安全与质量底线

- **原始数据严格只读**：脚本永不修改原始 `.csv` / `.tsv` / `.xlsx` 文件，并在测试中通过 SHA-256 前后比对验证。
- **中文无乱码渲染**：自动配置 `Microsoft YaHei` / `SimHei` / `DejaVu Sans` 字体回退与负号正常显示，导出 300 DPI PNG。
- **沙箱兼容缓存**：自动在临时目录配置 `MPLCONFIGDIR`，避免受限环境下 Matplotlib 字体缓存报错。
