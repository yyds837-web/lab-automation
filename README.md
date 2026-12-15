# Lab Automation（Antigravity 科研自动化插件套件）

[![Unit Tests](https://github.com/yyds837-web/lab-automation/actions/workflows/test.yml/badge.svg)](https://github.com/yyds837-web/lab-automation/actions/workflows/test.yml)
[![Python 3.12+](https://img.shields.io/badge/Python-3.12%2B-3776AB)](https://www.python.org/)
[![PDF Organizer: Zero Deps](https://img.shields.io/badge/PDF%20Organizer-Zero%203rd--Party%20Deps-10B981)](#内含技能skills)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](LICENSE)

`lab-automation` 是一个面向实验科研与学术资料管理的 **Antigravity 标准插件套件**，聚焦「批量资料归档」与「周期性实验数据出图汇报」两大高频自动化场景，内置默认只读预览、冲突防覆盖、SHA-256 增量检测与 300 DPI 中文出版级绘图能力。

## 特点

- **安全优先的批处理设计**：PDF 整理默认运行于 `dry-run` 只读预览模式，重名自动追加序号绝不覆盖；数据报表严格只读原始表格文件。
- **内置零依赖解析器**：`pdf-organizer` 100% 仅依赖 Python 3.12+ 标准库；`auto-data-report` 内置标准库 OpenXML 解析器，无需安装 `openpyxl` 即可直读 `.xlsx`。
- **支持周期性增量巡检与双表 A/B 对比**：通过 `.state.json` 记录 SHA-256，增量跳过未变化数据；内置单表分组均值±标准差柱状图（`fig05`）与双表 A/B 批次对比面板。
- **开箱即用与全套单元测试**：遵循标准 Antigravity 插件结构（`plugin.json` + `skills/` + `rules/` + `assets/`），配套 33 项自动化单元测试，支持工作区级与全局级部署。

## 内含技能（Skills）

| Skill 名称 | 核心能力 | 配套脚本 |
| :--- | :--- | :--- |
| `pdf-organizer` | PDF 三级元数据融合（XMP XML → PDF Info 字典含 UTF-16BE 中文 → 文件名启发式）、防覆盖规范重命名与 `INDEX.md` 自动生成（零三方依赖） | `skills/pdf-organizer/scripts/organize_pdfs.py` |
| `auto-data-report` | `.csv` / `.tsv` / `.xlsx` 数据体检、SHA-256 增量巡检、300 DPI 中文科研出图（`fig01`–`fig05`）、双表 A/B 对比及 `summary.md` / `INDEX.md` 自动汇总 | `skills/auto-data-report/scripts/auto_data_report.py` |

## 目录结构

```text
lab-automation/
├── plugin.json                                     # 插件清单（name / displayName / version / repository / logo / suggestedPrompts）
├── README.md                                       # 插件说明文档
├── LICENSE                                         # MIT 开源许可
├── assets/
│   └── logo.svg                                    # 128×128 透明背景高对比度矢量图标
├── rules/
│   └── AGENTS.md                                   # 插件启用时生效的自动化安全与质量规则
├── skills/
│   ├── pdf-organizer/
│   │   ├── SKILL.md
│   │   └── scripts/{organize_pdfs.py, test_organize_pdfs.py}
│   └── auto-data-report/
│       ├── SKILL.md
│       └── scripts/{auto_data_report.py, test_auto_data_report.py}
└── tests/
    ├── run_all_tests.py                            # 一键发现并运行全部单元测试（兼容连字符目录名）
    └── test_plugin_bundle.py                       # 插件清单、结构规范与脱敏自检测试
```

## 安装与使用

### 方式一：作为工作区级插件（推荐，随项目共享）

将本仓库克隆至项目根目录下的 `.agents/plugins/lab-automation/`：

```powershell
git clone https://github.com/yyds837-web/lab-automation.git .agents/plugins/lab-automation
```

### 方式二：作为全局插件（本机所有工作区通用）

```powershell
git clone https://github.com/yyds837-web/lab-automation.git "$HOME/.gemini/config/plugins/lab-automation"
```

### Python 依赖说明

- `pdf-organizer`：仅需 Python 3.12+ 标准库（零第三方依赖）。
- `auto-data-report`：需安装 `pandas`、`numpy`、`matplotlib`（`.xlsx` 读取无需 `openpyxl`）：

```powershell
uv pip install pandas numpy matplotlib
```

## 常用命令行示例

在项目根目录执行（以工作区级路径 `.agents/plugins/lab-automation/` 为准）：

```powershell
# 1. 安全预览 papers/ 目录的 PDF 重命名方案（默认 dry-run，不改动任何文件）
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers

# 2. 仅生成/刷新 papers/INDEX.md，不重命名原文件
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers --index-only

# 3. 正式重命名 PDF 并更新索引
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers --apply

# 4. 增量巡检自定义数据目录并生成 300 DPI 中文科研图与汇总报告
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --scan-dir "automation/data_inbox=数据收件箱" `
  --scan-dir "data/raw=原始实验数据" `
  --only-changed

# 5. 对两份实验表执行双表 A/B 自动对比
python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py `
  --compare data/baseline.csv data/new_batch.csv `
  --labels "历史基线" "新批次验证"
```

## 运行全部单元测试

在插件根目录执行：

```powershell
python tests/run_all_tests.py
```

或在 Antigravity 工作区根目录使用隔离 `.venv` 执行：

```powershell
.\.venv\Scripts\python.exe .agents/plugins/lab-automation/tests/run_all_tests.py
```

## 开源许可

本项目采用 [MIT License](LICENSE) 开源。
