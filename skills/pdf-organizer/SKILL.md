---
name: pdf-organizer
description: >-
  Organizes academic PDF papers and reference documents using a zero-dependency
  Python 3.12 script: extracts metadata via 3-tier fusion (embedded XMP XML,
  PDF Info dictionary with UTF-16BE Chinese support, and filename heuristics),
  safely previews or applies standardized renaming ({year}_{first_author}_{title}.pdf)
  with collision protection, and generates clickable Markdown INDEX.md catalogs.
  Use when the user asks to organize PDF folders, rename downloaded papers,
  build a PDF library index, or audit messy paper filenames.
---

# PDF 文献资料自动整理与目录索引（pdf-organizer）

## 适用场景

- 整理下载散乱的论文或课程资料目录（如 `papers/`、`literature/pdfs/`），按 `{年份}_{第一作者}_{精简标题}.pdf` 规范命名。
- 在**不改原文件名**的前提下，快速为 PDF 目录生成带标题、作者、年份、DOI 与可点击相对链接的 `INDEX.md`。
- 排查期刊 PDF 元数据，识别内嵌插图/书签干扰并提取主文档标题与 DOI。

## 标准工作流

### 1. 默认安全预览（只读 `dry-run`）

始终先以默认只读模式预览重命名方案，确认无误后再决定是否正式改名：

```powershell
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py <target_dir>
```

如需结构化输出供后续分析，可追加 `--format json`；如需递归扫描子目录，可追加 `--recursive`。

### 2. 仅生成/刷新目录索引（不重命名原文件）

当已有笔记或外部文档依赖原始 PDF 文件名时，务必使用 `--index-only` 只生成或刷新 `<target_dir>/INDEX.md`：

```powershell
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py <target_dir> --index-only
```

### 3. 经用户确认后执行规范重命名与索引更新

仅在用户明确要求重命名文件时执行 `--apply`（自动过滤 Windows 非法字符，同名冲突自动追加 `_2`、`_3`，绝不覆盖）：

```powershell
python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py <target_dir> --apply
```

## 安全与工程约束

- **零第三方依赖**：仅依赖 Python 3.12+ 标准库，无需安装 `pypdf`/`fitz`。
- **三级元数据融合**：优先主文档 XMP XML（标题/作者/出版年份/DOI）→ PDF Info 字典（自动忽略书签与内嵌插图对象，支持 UTF-16BE 中文）→ 文件名启发式解析与修改时间兜底。
- **严禁删除与静默覆盖**：脚本仅执行重命名与写入 `INDEX.md`，不删除任何 PDF 文件。
