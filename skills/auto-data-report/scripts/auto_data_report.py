"""通用数据自动体检、300 DPI 中文科研绘图与 Markdown 总结报告工具。

面向 Python 3.12 科研环境（依赖标准库及 pandas、numpy、matplotlib，内置零依赖
OpenXML `.xlsx` 解析器，不依赖 openpyxl），支持：
1. 读取 `.csv`、`.tsv` 与 `.xlsx` 表格数据。
2. 默认只读巡检通用目录（`automation/data_inbox/`、`data/raw/`、`data/processed/`），
   支持通过 `--scan-dir DIR[=LABEL]` 自定义多源巡检目录，或通过 `--input` 手动指定文件/目录。
3. 严格只读原数据，执行数据体检（缺失率、重复行、截尾符号、非数值异常、
   疑似 5 倍数量级异常）并计算核心统计量与相关性。
4. 按 300 DPI 中文出版级绘图规范自动生成多张高清分析图（含单表分组对比 fig05 及双表 A/B 对比）。
5. 输出每个数据集的 `summary.md`、`metrics.json` 及总览索引 `INDEX.md`，
   支持 `--dry-run` 只读预览与 `--only-changed`（SHA-256 增量检测）。

示例：
    python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py --dry-run
    python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py --only-changed
    python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py --scan-dir "data/batch_a=A批次" --only-changed
    python .agents/plugins/lab-automation/skills/auto-data-report/scripts/auto_data_report.py --compare old.csv new.csv --labels "基线" "新批次"
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import os
import posixpath
import re
import statistics
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

# 在受限沙箱或无写入权限的 HOME 目录下自动使用可写临时目录缓存 Matplotlib 字体，避免反复重建缓存与报错
if not os.environ.get("MPLCONFIGDIR"):
    _mpl_dir = Path(tempfile.gettempdir()) / "antigravity_matplotlib_cache"
    _mpl_dir.mkdir(parents=True, exist_ok=True)
    os.environ["MPLCONFIGDIR"] = str(_mpl_dir)

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

SUPPORTED_EXTENSIONS = {".csv", ".tsv", ".xlsx"}
CENSORED_PATTERN = re.compile(r"^\s*(>=|<=|>|<|≥|≤)\s*[+-]?\d+(?:\.\d+)?\s*$")
ID_NAME_HINTS = (
    "id",
    "index",
    "idx",
    "序号",
    "编号",
    "row",
    "sample_no",
    "exp_no",
    "no",
)
PALETTE = ["#2980b9", "#c0392b", "#27ae60", "#8e44ad", "#d35400", "#16a085"]
OUTCOME_COL_HINTS = (
    "compressive",
    "flexural",
    "strength",
    "fluidity",
    "setting",
    "expansion",
    "shrinkage",
    "bleeding",
    "retention",
    "density",
    "porosity",
    "yield",
    "score",
    "rate",
    "抗压",
    "抗折",
    "强度",
    "流动",
    "凝结",
    "保水",
    "泌水",
    "膨胀",
    "收缩",
    "密度",
    "孔隙",
    "收率",
)
IGNORED_GROUP_SUFFIXES = ("_note", "_notes", "_flags", "_flag", "_id", "_path", "_url")

DEFAULT_SCAN_SPECS: tuple[tuple[str, str], ...] = (
    ("automation/data_inbox", "通用数据收件箱"),
    ("data/raw", "原始实验数据"),
    ("data/processed", "清洗后数据"),
)


@dataclass(frozen=True)
class DataSourceItem:
    """待处理的数据文件及其来源标签。"""

    path: Path
    source_label: str
    rel_key: str
    slug: str


def detect_workspace_root() -> Path:
    """自适应推导工作区根目录（优先以调用方当前工作目录为准，兼容全局插件与跨工作区调用）。"""
    cwd = Path.cwd().resolve()
    for candidate in (cwd, *cwd.parents):
        if (
            (candidate / "AGENTS.md").is_file()
            or (candidate / "pyproject.toml").is_file()
            or (candidate / ".git").exists()
        ):
            return candidate
    return cwd


def parse_scan_specs(
    raw_specs: list[str] | None,
    root: Path | None = None,
) -> list[tuple[str, str]] | None:
    """解析命令行 `--scan-dir DIR[=LABEL]` 参数列表（兼容目录名中包含 `=` 的路径）。"""
    if not raw_specs:
        return None
    specs: list[tuple[str, str]] = []

    def _is_existing_dir(path_text: str) -> bool:
        cand = Path(path_text)
        if cand.is_dir():
            return True
        if root is not None and not cand.is_absolute() and (root / cand).is_dir():
            return True
        return False

    for raw in raw_specs:
        text = raw.strip()
        if not text:
            continue
        if "=" in text and not _is_existing_dir(text):
            dir_part, label_part = text.rsplit("=", 1)
            dir_clean = dir_part.strip()
            label_clean = label_part.strip() or Path(dir_clean).name or "自定义目录"
        else:
            dir_clean = text
            label_clean = Path(dir_clean).name or "自定义目录"
        if dir_clean:
            specs.append((dir_clean, label_clean))
    return specs or None


def configure_plot_style() -> None:
    """配置 300 DPI 中文无乱码科研绘图样式。"""
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["axes.linewidth"] = 1.0
    plt.rcParams["grid.alpha"] = 0.28
    plt.rcParams["grid.linestyle"] = "--"


def compute_sha256(file_path: Path) -> str:
    """计算文件内容 SHA-256 摘要，用于增量变更检测。"""
    hasher = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def make_slug(rel_key: str) -> str:
    """将工作区相对路径映射为安全、稳定且可读的输出目录名。"""
    stem = Path(rel_key).stem
    # 仅保留字母、数字、中文、下划线与连字符
    cleaned = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff_-]+", "_", stem).strip("_")
    short_hash = hashlib.md5(rel_key.encode("utf-8")).hexdigest()[:6]
    if len(cleaned) > 48:
        cleaned = cleaned[:48].rstrip("_")
    return f"{cleaned}_{short_hash}" if cleaned else f"dataset_{short_hash}"


def normalize_rel_key(file_path: Path, root: Path) -> str:
    """统一生成正斜杠相对路径键。"""
    try:
        return file_path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return file_path.resolve().as_posix()


def discover_data_files(
    root: Path,
    custom_inputs: list[Path] | None = None,
    scan_specs: list[tuple[str, str]] | None = None,
) -> list[DataSourceItem]:
    """发现所有待分析数据文件（按路径排序并去重）。"""
    items: list[DataSourceItem] = []
    seen_paths: set[Path] = set()

    def _add_file(fp: Path, label: str) -> None:
        resolved = fp.resolve()
        if resolved in seen_paths or not resolved.is_file():
            return
        name = resolved.name
        if name.startswith(".") or name.startswith("~$"):
            return
        if resolved.suffix.lower() not in SUPPORTED_EXTENSIONS:
            return
        seen_paths.add(resolved)
        rel_key = normalize_rel_key(resolved, root)
        items.append(
            DataSourceItem(
                path=resolved,
                source_label=label,
                rel_key=rel_key,
                slug=make_slug(rel_key),
            )
        )

    if custom_inputs:
        for raw_in in custom_inputs:
            target = raw_in if raw_in.is_absolute() else (root / raw_in)
            if target.is_file():
                _add_file(target, "手动指定文件")
            elif target.is_dir():
                for sub in sorted(target.rglob("*")):
                    if sub.is_file():
                        _add_file(sub, f"手动目录 ({target.name})")
            else:
                raise FileNotFoundError(f"未找到指定的数据文件或目录：{target}")
    else:
        active_specs = scan_specs if scan_specs is not None else list(DEFAULT_SCAN_SPECS)
        for rel_dir, label in active_specs:
            dir_path = Path(rel_dir)
            scan_dir = dir_path if dir_path.is_absolute() else (root / dir_path)
            if not scan_dir.is_dir():
                continue
            for sub in sorted(scan_dir.rglob("*")):
                if sub.is_file():
                    _add_file(sub, label)

    items.sort(key=lambda x: x.rel_key.lower())
    return items


def _col_letters_to_index(cell_ref: str) -> int:
    """将 Excel 单元格列字母（如 'A', 'AB'）转为 0-based 列索引。"""
    match = re.match(r"^([A-Za-z]+)", cell_ref)
    if not match:
        return 0
    letters = match.group(1).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _xml_local_name(tag: str) -> str:
    """提取 XML 标签或属性的本地名（去除命名空间前缀）。"""
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _extract_xlsx_rich_text(container: ET.Element) -> str:
    """提取 `<si>` / `<is>` 中的正文文本，仅采集直接 `<t>` 与 `<r>/<t>`，显式跳过 `<rPh>` 注音节点。"""
    parts: list[str] = []
    for child in container:
        lname = _xml_local_name(child.tag)
        if lname == "t":
            if child.text:
                parts.append(child.text)
        elif lname == "r":
            for sub in child:
                if _xml_local_name(sub.tag) == "t" and sub.text:
                    parts.append(sub.text)
    return "".join(parts)


def _normalize_tabular_grid(
    raw_grid: list[list[str]],
    file_path: Path,
) -> tuple[list[str], list[dict[str, str]]]:
    """统一清洗二维表格数据：跳过前导/全空行、裁剪尾部空白列、规范化并去重表头。"""
    cleaned_grid: list[list[str]] = []
    for row in raw_grid:
        last_non_empty = -1
        for idx, cell in enumerate(row):
            if cell.strip():
                last_non_empty = idx
        if last_non_empty >= 0:
            cleaned_grid.append(row[: last_non_empty + 1])

    if not cleaned_grid:
        raise ValueError(f"表格缺少表头或内容为空：{file_path}")

    header_raw = cleaned_grid[0]
    width = max(len(r) for r in cleaned_grid)
    columns: list[str] = []
    used_counts: dict[str, int] = {}
    seen_cols: set[str] = set()
    for i in range(width):
        base = (header_raw[i] if i < len(header_raw) else "").strip() or f"col_{i + 1}"
        if base not in seen_cols:
            col_name = base
            used_counts[base] = 1
        else:
            n = used_counts.get(base, 1) + 1
            while f"{base}_{n}" in seen_cols:
                n += 1
            used_counts[base] = n
            col_name = f"{base}_{n}"
        seen_cols.add(col_name)
        columns.append(col_name)

    rows: list[dict[str, str]] = []
    for data_row in cleaned_grid[1:]:
        padded = data_row + [""] * (width - len(data_row))
        if not any(cell.strip() for cell in padded):
            continue
        rows.append({columns[i]: padded[i] for i in range(width)})
    return columns, rows


def _resolve_first_xlsx_sheet(zf: zipfile.ZipFile, name_map: dict[str, str]) -> str:
    """按 workbook.xml + workbook.xml.rels 解析首个工作表路径，失败时按工作表数字编号回退。"""
    wb_member = name_map.get("xl/workbook.xml")
    rels_member = name_map.get("xl/_rels/workbook.xml.rels")
    if wb_member and rels_member:
        try:
            wb_root = ET.fromstring(zf.read(wb_member))
            rels_root = ET.fromstring(zf.read(rels_member))
            rel_targets: dict[str, str] = {}
            for rel_el in rels_root.iter():
                if _xml_local_name(rel_el.tag) == "Relationship":
                    rid = rel_el.attrib.get("Id")
                    target = rel_el.attrib.get("Target")
                    if rid and target:
                        rel_targets[rid] = target

            for sheet_el in wb_root.iter():
                if _xml_local_name(sheet_el.tag) != "sheet":
                    continue
                rid = ""
                for attr_k, attr_v in sheet_el.attrib.items():
                    if _xml_local_name(attr_k) == "id":
                        rid = attr_v
                        break
                if rid and rid in rel_targets:
                    raw_target = rel_targets[rid].replace("\\", "/")
                    if raw_target.startswith("/"):
                        resolved = posixpath.normpath(raw_target.lstrip("/"))
                    else:
                        resolved = posixpath.normpath(posixpath.join("xl", raw_target))
                    member = name_map.get(resolved.lower())
                    if member:
                        return member
        except ET.ParseError:
            pass

    numbered_sheets: list[tuple[int, str]] = []
    for norm_lower, orig_name in name_map.items():
        m = re.match(r"^xl/worksheets/sheet(\d+)\.xml$", norm_lower, re.IGNORECASE)
        if m:
            numbered_sheets.append((int(m.group(1)), orig_name))
    if numbered_sheets:
        numbered_sheets.sort(key=lambda x: (x[0], x[1].lower()))
        return numbered_sheets[0][1]

    fallback_sheets = sorted(
        orig_name
        for norm_lower, orig_name in name_map.items()
        if norm_lower.startswith("xl/worksheets/") and norm_lower.endswith(".xml")
    )
    if fallback_sheets:
        return fallback_sheets[0]

    raise ValueError("XLSX 文件中未找到有效工作表")


def _read_xlsx_as_rows(xlsx_path: Path) -> tuple[list[str], list[dict[str, str]]]:
    """零依赖读取标准 .xlsx 文件首个工作表，返回 (columns, rows)。"""
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        name_map = {n.replace("\\", "/").lower(): n for n in zf.namelist()}
        shared_strings: list[str] = []
        ss_member = name_map.get("xl/sharedstrings.xml")
        if ss_member:
            ss_root = ET.fromstring(zf.read(ss_member))
            for si in ss_root.iter():
                if _xml_local_name(si.tag) == "si":
                    shared_strings.append(_extract_xlsx_rich_text(si))

        try:
            sheet_member = _resolve_first_xlsx_sheet(zf, name_map)
        except ValueError as exc:
            raise ValueError(f"XLSX 文件中未找到工作表：{xlsx_path}") from exc

        sheet_root = ET.fromstring(zf.read(sheet_member))
        raw_grid: list[list[str]] = []
        for row_el in sheet_root.iter():
            if _xml_local_name(row_el.tag) != "row":
                continue
            row_vals: dict[int, str] = {}
            next_col = 0
            for cell_el in row_el:
                if _xml_local_name(cell_el.tag) != "c":
                    continue
                ref = cell_el.attrib.get("r", "")
                col_idx = _col_letters_to_index(ref) if ref else next_col
                next_col = col_idx + 1
                cell_type = cell_el.attrib.get("t", "")
                val_text = ""

                if cell_type == "inlineStr":
                    is_el = next(
                        (ch for ch in cell_el if _xml_local_name(ch.tag) == "is"),
                        None,
                    )
                    if is_el is not None:
                        val_text = _extract_xlsx_rich_text(is_el)
                    else:
                        val_text = _extract_xlsx_rich_text(cell_el)
                else:
                    v_el = next(
                        (ch for ch in cell_el if _xml_local_name(ch.tag) == "v"),
                        None,
                    )
                    if v_el is not None and v_el.text is not None:
                        raw_v = v_el.text
                        if cell_type == "s":
                            try:
                                val_text = shared_strings[int(raw_v)]
                            except (ValueError, IndexError):
                                val_text = raw_v
                        elif cell_type == "b":
                            val_text = "TRUE" if raw_v == "1" else "FALSE"
                        else:
                            val_text = raw_v
                # 忽略带样式但内容为空的单元格，避免虚增列宽或冒充表头
                if val_text.strip() != "":
                    row_vals[col_idx] = val_text

            if row_vals:
                width = max(row_vals.keys()) + 1
                raw_grid.append([row_vals.get(i, "") for i in range(width)])

    if not raw_grid:
        raise ValueError(f"XLSX 工作表内容为空：{xlsx_path}")

    return _normalize_tabular_grid(raw_grid, xlsx_path)


def load_tabular_raw(file_path: Path) -> tuple[list[str], list[dict[str, str]]]:
    """统一读取 CSV / TSV / XLSX 原始字符串表，不修改原文件。"""
    ext = file_path.suffix.lower()
    if ext == ".xlsx":
        return _read_xlsx_as_rows(file_path)

    delimiter = "\t" if ext == ".tsv" else ","
    encodings = ("utf-8-sig", "utf-8", "gb18030")
    last_error: Exception | None = None
    for enc in encodings:
        try:
            with file_path.open("r", encoding=enc, newline="") as f:
                reader = csv.reader(f, delimiter=delimiter)
                raw_grid = [list(row) for row in reader]
                return _normalize_tabular_grid(raw_grid, file_path)
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    raise ValueError(f"无法以常见编码读取文件 {file_path}：{last_error}")


def _try_parse_float(raw: str) -> float | None:
    text = raw.strip()
    if not text:
        return None
    try:
        val = float(text)
    except ValueError:
        return None
    return val if math.isfinite(val) else None


def _is_id_like_column(col_name: str, values: list[float], total_rows: int) -> bool:
    """判断数值列是否为序号/标识列，避免干扰分布与相关性可视化。"""
    lower = col_name.strip().lower()
    if any(lower == hint or lower.endswith(f"_{hint}") or lower.startswith(f"{hint}_") for hint in ID_NAME_HINTS):
        return True
    if any(tok in col_name for tok in ("序号", "编号", "实验号")):
        return True
    if len(values) >= 5 and len(values) == total_rows:
        # 严格单调递增整数序列通常是行号/实验编号
        if all(float(v).is_integer() for v in values):
            diffs = [values[i + 1] - values[i] for i in range(len(values) - 1)]
            if all(d == 1 for d in diffs):
                return True
    return False


def audit_and_profile_dataset(
    file_path: Path,
    ratio_threshold: float = 5.0,
    min_numeric_share: float = 0.6,
    min_positive_samples: int = 5,
) -> tuple[dict[str, Any], pd.DataFrame]:
    """对单个表格文件执行只读体检、描述性统计与相关性分析。"""
    columns, rows = load_tabular_raw(file_path)
    total_rows = len(rows)
    resolved_id_col = columns[0]

    seen_rows: dict[tuple[str, ...], int] = {}
    duplicate_rows: list[dict[str, int]] = []
    for idx, row in enumerate(rows, start=2):
        sig = tuple((row.get(c) or "").strip() for c in columns)
        if sig in seen_rows:
            duplicate_rows.append({"row_number": idx, "first_seen_row": seen_rows[sig]})
        else:
            seen_rows[sig] = idx

    column_profiles: list[dict[str, Any]] = []
    numeric_df_cols: dict[str, list[float]] = {}
    categorical_df_cols: dict[str, list[str]] = {}
    warnings_count = len(duplicate_rows)

    for col in columns:
        missing_count = 0
        non_empty_count = 0
        numeric_entries: list[tuple[int, str, float]] = []
        censored_entries: list[dict[str, Any]] = []
        non_numeric_entries: list[dict[str, Any]] = []
        parsed_col_floats: list[float] = []
        raw_col_strings: list[str] = []

        for idx, row in enumerate(rows, start=2):
            raw = (row.get(col) or "").strip()
            row_id = (row.get(resolved_id_col) or "").strip() or f"L{idx}"
            raw_col_strings.append(raw)
            if raw == "":
                missing_count += 1
                parsed_col_floats.append(float("nan"))
                continue
            non_empty_count += 1
            parsed = _try_parse_float(raw)
            if parsed is not None:
                numeric_entries.append((idx, row_id, parsed))
                parsed_col_floats.append(parsed)
            elif CENSORED_PATTERN.match(raw):
                censored_entries.append({"row_number": idx, "id": row_id, "value": raw})
                parsed_col_floats.append(float("nan"))
            else:
                non_numeric_entries.append({"row_number": idx, "id": row_id, "value": raw})
                parsed_col_floats.append(float("nan"))

        numeric_like_count = len(numeric_entries) + len(censored_entries)
        numeric_share = (numeric_like_count / non_empty_count) if non_empty_count else 0.0
        is_numeric = len(numeric_entries) > 0 and numeric_share >= min_numeric_share

        profile: dict[str, Any] = {
            "column": col,
            "is_numeric": is_numeric,
            "non_empty_count": non_empty_count,
            "missing_count": missing_count,
            "missing_rate": round(missing_count / total_rows, 4) if total_rows else 0.0,
        }

        if is_numeric:
            vals = [v for _, _, v in numeric_entries]
            arr = np.array(vals, dtype=float)
            mean_val = float(np.mean(arr))
            std_val = float(np.std(arr, ddof=1)) if len(vals) >= 2 else 0.0
            q25, med, q75 = (float(x) for x in np.percentile(arr, [25, 50, 75]))
            unique_count = len(set(vals))
            is_id_like = _is_id_like_column(col, vals, total_rows)
            is_binary = unique_count <= 2
            cv_pct = round(abs(std_val / mean_val) * 100.0, 2) if abs(mean_val) > 1e-12 else None

            profile["is_id_like"] = is_id_like
            profile["is_binary_or_constant"] = is_binary
            profile["unique_count"] = unique_count
            profile["stats"] = {
                "count": len(vals),
                "min": round(float(np.min(arr)), 4),
                "q25": round(q25, 4),
                "median": round(med, 4),
                "mean": round(mean_val, 4),
                "std": round(std_val, 4),
                "q75": round(q75, 4),
                "max": round(float(np.max(arr)), 4),
                "cv_pct": cv_pct,
            }
            profile["censored_values"] = censored_entries
            profile["non_numeric_anomalies"] = non_numeric_entries

            positive_entries = [(r, rid, v) for r, rid, v in numeric_entries if v > 0]
            magnitude_outliers: list[dict[str, Any]] = []
            if not is_id_like and not is_binary and len(positive_entries) >= min_positive_samples:
                pos_med = statistics.median([v for _, _, v in positive_entries])
                if pos_med > 0:
                    upper = pos_med * ratio_threshold
                    lower = pos_med / ratio_threshold
                    for rnum, rid, v in positive_entries:
                        if v >= upper or v <= lower:
                            magnitude_outliers.append(
                                {
                                    "row_number": rnum,
                                    "id": rid,
                                    "value": v,
                                    "positive_median": round(pos_med, 4),
                                    "ratio_to_median": round(v / pos_med, 3),
                                }
                            )
            profile["magnitude_outliers"] = magnitude_outliers
            warnings_count += len(censored_entries) + len(non_numeric_entries) + len(magnitude_outliers)
            numeric_df_cols[col] = parsed_col_floats
        else:
            non_empty_vals = [v for v in raw_col_strings if v != ""]
            unique_vals = sorted(set(non_empty_vals))
            top_counts = pd.Series(non_empty_vals).value_counts().head(5).to_dict() if non_empty_vals else {}
            profile["unique_count"] = len(unique_vals)
            profile["top_values"] = {str(k): int(v) for k, v in top_counts.items()}
            categorical_df_cols[col] = raw_col_strings

        column_profiles.append(profile)

    # 组装分析用 DataFrame
    df_data: dict[str, Any] = {}
    for col in columns:
        if col in numeric_df_cols:
            df_data[col] = numeric_df_cols[col]
        else:
            df_data[col] = categorical_df_cols[col]
    df = pd.DataFrame(df_data)

    # 筛选具备分析价值的连续/多水平数值列
    informative_numeric_cols = [
        p["column"]
        for p in column_profiles
        if p["is_numeric"]
        and not p.get("is_id_like")
        and not p.get("is_binary_or_constant")
        and p["stats"]["std"] > 0
        and p["stats"]["count"] >= 3
    ]

    # 计算两两 Pearson 相关性
    top_correlations: list[dict[str, Any]] = []
    if len(informative_numeric_cols) >= 2:
        for i in range(len(informative_numeric_cols)):
            for j in range(i + 1, len(informative_numeric_cols)):
                c1 = informative_numeric_cols[i]
                c2 = informative_numeric_cols[j]
                pair = df[[c1, c2]].dropna()
                if len(pair) < 4:
                    continue
                if pair[c1].std() == 0 or pair[c2].std() == 0:
                    continue
                r_val = float(pair[c1].corr(pair[c2]))
                if math.isfinite(r_val):
                    top_correlations.append(
                        {
                            "col_x": c1,
                            "col_y": c2,
                            "pearson_r": round(r_val, 4),
                            "abs_r": round(abs(r_val), 4),
                            "n_valid": int(len(pair)),
                        }
                    )
        top_correlations.sort(key=lambda item: (-item["abs_r"], -item["n_valid"]))

    metrics = {
        "file_name": file_path.name,
        "total_rows": total_rows,
        "total_columns": len(columns),
        "numeric_columns_count": sum(1 for p in column_profiles if p["is_numeric"]),
        "informative_numeric_columns": informative_numeric_cols,
        "duplicate_rows": duplicate_rows,
        "warnings_count": warnings_count,
        "columns": column_profiles,
        "top_correlations": top_correlations[:15],
    }
    return metrics, df


def _shorten_label(text: str, max_len: int = 18) -> str:
    cleaned = text.replace("\r\n", " ").replace("\r", " ").replace("\n", " ").strip()
    return cleaned if len(cleaned) <= max_len else cleaned[: max_len - 1] + "…"


def _escape_md_cell(value: Any) -> str:
    """转义 Markdown 表格单元格中的管道符与换行符，防止表格串列。"""
    text = str(value)
    text = text.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    return text.replace("|", "\\|")


def _rank_outcome_columns(
    candidate_cols: list[str],
    col_profiles: list[dict[str, Any]],
    exclude_col: str | None = None,
) -> list[str]:
    """优先挑选科研核心结果指标用于对比图，并避免冗余重复列霸占子图。"""
    prof_map = {p["column"]: p for p in col_profiles}
    filtered = [c for c in candidate_cols if c != exclude_col and c in prof_map]

    # 若同时存在 *_mean_* 与 *_v1_* / *_v2_*，降低单次重复读数的优先级
    has_mean_prefix = {
        re.sub(r"_mean.*$", "", c.lower())
        for c in filtered
        if "_mean" in c.lower()
    }

    def _score(col: str) -> tuple[int, int, float, int, str]:
        lower = col.lower()
        is_outcome = 0 if any(h in lower for h in OUTCOME_COL_HINTS) else 1
        base = re.sub(r"_v\d+.*$", "", lower)
        is_redundant_rep = 1 if (re.search(r"_v\d+", lower) and base in has_mean_prefix) else 0
        is_aux = 1 if any(tok in lower for tok in ("_count", "_rel_diff", "zero_count")) else 0
        miss_rate = float(prof_map[col]["missing_rate"])
        uniq = int(prof_map[col].get("unique_count", 0))
        return (is_outcome, is_redundant_rep + is_aux, round(miss_rate, 2), -uniq, col)

    return sorted(filtered, key=_score)


def _select_group_column(
    metrics: dict[str, Any],
    df: pd.DataFrame,
    preferred_group_col: str | None = None,
) -> str | None:
    """自动或按指定选择适合绘制分组对比图的低基数分组列。"""
    if preferred_group_col:
        if preferred_group_col not in df.columns:
            raise ValueError(f"指定的分组列 `{preferred_group_col}` 不存在于数据表中。")
        return preferred_group_col

    col_profiles = metrics["columns"]

    def _valid_group_stats(col: str) -> tuple[int, int]:
        s = df[col].dropna().astype(str).str.strip()
        s = s[s != ""]
        if s.empty:
            return 0, 0
        vc = s.value_counts()
        n_groups = int(len(vc))
        n_ge2 = int((vc >= 2).sum())
        return n_groups, n_ge2

    # 优先 1：非数值分类列（排除备注/标识列，缺失率 <= 35%，2~8 组，至少 2 组样本数 >= 2）
    cat_candidates: list[tuple[int, float, int, str]] = []
    for p in col_profiles:
        col = p["column"]
        lower = col.lower()
        if p["is_numeric"] or p["missing_rate"] > 0.35:
            continue
        if any(lower.endswith(sfx) for sfx in IGNORED_GROUP_SUFFIXES):
            continue
        n_grp, n_ge2 = _valid_group_stats(col)
        if 2 <= n_grp <= 8 and n_ge2 >= 2:
            # 轻度降权 qualifier / 布尔衍生标志列，优先真实实验分类/组别列
            penalty = 1 if (lower.endswith("_qualifier") or lower.startswith("meets_")) else 0
            cat_candidates.append((penalty, p["missing_rate"], abs(n_grp - 4), col))

    if cat_candidates:
        cat_candidates.sort()
        return cat_candidates[0][3]

    # 优先 2：低基数离散数值因子列（2~6 个水平，非结果指标、缺失率 <= 10%）
    factor_candidates: list[tuple[float, int, str]] = []
    for p in col_profiles:
        col = p["column"]
        lower = col.lower()
        if not p["is_numeric"] or p.get("is_id_like") or p["missing_rate"] > 0.10:
            continue
        if any(h in lower for h in OUTCOME_COL_HINTS) or any(tok in lower for tok in ("_count", "_diff")):
            continue
        n_grp, n_ge2 = _valid_group_stats(col)
        if 2 <= n_grp <= 6 and n_ge2 >= 2:
            factor_candidates.append((p["missing_rate"], abs(n_grp - 4), col))

    if factor_candidates:
        factor_candidates.sort()
        return factor_candidates[0][2]

    return None


def compute_group_comparison(
    df: pd.DataFrame,
    group_col: str,
    target_cols: list[str],
) -> dict[str, Any] | None:
    """按分组列聚合计算各核心指标的均值、标准差与中位数。"""
    work = df.copy()
    group_series = work[group_col].astype(str).str.strip()
    valid_mask = group_series.ne("") & group_series.str.lower().ne("nan") & work[group_col].notna()
    work = work.loc[valid_mask].copy()
    work["_group_key"] = group_series.loc[valid_mask]

    vc = work["_group_key"].value_counts()
    kept_groups = [str(g) for g, cnt in vc.items() if cnt >= 1][:8]
    if len(kept_groups) < 2:
        return None

    # 若组名全部可转数值则按数值升序，否则按样本数降序排列
    try:
        kept_groups.sort(key=lambda x: float(x))
    except ValueError:
        kept_groups.sort(key=lambda x: (-int(vc[x]), x))

    metrics_summary: list[dict[str, Any]] = []
    for col in target_cols:
        grp_rows: list[dict[str, Any]] = []
        for grp in kept_groups:
            vals = pd.to_numeric(work.loc[work["_group_key"] == grp, col], errors="coerce").dropna()
            if len(vals) == 0:
                continue
            arr = vals.to_numpy(dtype=float)
            grp_rows.append(
                {
                    "group": grp,
                    "count": int(len(arr)),
                    "mean": round(float(np.mean(arr)), 4),
                    "std": round(float(np.std(arr, ddof=1)), 4) if len(arr) >= 2 else 0.0,
                    "median": round(float(np.median(arr)), 4),
                }
            )
        if len(grp_rows) >= 2:
            metrics_summary.append({"metric": col, "groups": grp_rows})

    if not metrics_summary:
        return None
    return {
        "group_column": group_col,
        "groups_order": kept_groups,
        "metrics": metrics_summary,
    }


def generate_group_comparison_chart(
    group_summary: dict[str, Any],
    figures_dir: Path,
    dataset_title: str,
) -> dict[str, str]:
    """绘制 300 DPI 单表分组对比柱状图（均值 ± 标准差误差棒）。"""
    configure_plot_style()
    figures_dir.mkdir(parents=True, exist_ok=True)
    group_col = group_summary["group_column"]
    metric_blocks = group_summary["metrics"][:4]
    n_p = len(metric_blocks)
    n_c = min(2, n_p)
    n_r = math.ceil(n_p / n_c)

    fig, axes = plt.subplots(n_r, n_c, figsize=(6.2 * n_c, 4.6 * n_r), dpi=300)
    axes_flat = np.atleast_1d(axes).ravel()

    for idx, block in enumerate(metric_blocks):
        ax = axes_flat[idx]
        metric_name = block["metric"]
        rows = block["groups"]
        x_labels = [_shorten_label(r["group"], 14) for r in rows]
        means = [r["mean"] for r in rows]
        stds = [r["std"] for r in rows]
        counts = [r["count"] for r in rows]
        x_pos = np.arange(len(rows))
        bar_colors = [PALETTE[i % len(PALETTE)] for i in range(len(rows))]

        bars = ax.bar(
            x_pos,
            means,
            yerr=stds,
            capsize=4,
            color=bar_colors,
            alpha=0.84,
            edgecolor="#222222",
            linewidth=0.65,
            error_kw={"elinewidth": 1.1, "ecolor": "#333333"},
        )
        ax.set_xticks(x_pos)
        rot = 22 if any(len(lbl) > 6 for lbl in x_labels) or len(x_labels) > 4 else 0
        ha = "right" if rot else "center"
        ax.set_xticklabels(x_labels, rotation=rot, ha=ha, fontsize=9)
        ax.set_ylabel(_shorten_label(metric_name, 22), fontsize=10)
        ax.set_title(f"{_shorten_label(metric_name, 24)}（按 {_shorten_label(group_col, 14)} 分组）", fontsize=10.8)
        ax.grid(axis="y")

        tops = [m + s for m, s in zip(means, stds)]
        lows = [m - s for m, s in zip(means, stds)]
        y_max = max(0.0, max(tops)) if tops else 1.0
        y_min = min(0.0, min(lows)) if lows else 0.0
        span = max(abs(y_max - y_min), 1e-6)
        has_pos = any(m >= 0 for m in means)
        has_neg = any(m < 0 for m in means)
        bottom_pad = span * 0.28 if has_neg else (span * 0.08 if y_min < 0 else 0.0)
        top_pad = span * 0.28 if has_pos else (span * 0.12 if y_max == 0.0 else span * 0.18)
        ax.set_ylim(y_min - bottom_pad, y_max + top_pad)
        if has_neg:
            ax.axhline(0.0, color="#222222", linewidth=0.8)

        for bar, mean_v, std_v, cnt_v in zip(bars, means, stds, counts):
            label_y = (mean_v + std_v) + span * 0.03 if mean_v >= 0 else (mean_v - std_v) - span * 0.04
            va = "bottom" if mean_v >= 0 else "top"
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                label_y,
                f"{mean_v:.2f}\n(n={cnt_v})",
                ha="center",
                va=va,
                fontsize=8,
            )

    for extra_idx in range(n_p, len(axes_flat)):
        axes_flat[extra_idx].set_axis_off()

    fig.suptitle(
        f"分组对比分析（均值 ± 标准差，分组列：{group_col}）— {dataset_title}",
        fontsize=13,
        fontweight="bold",
        y=1.02,
    )
    fig.tight_layout()
    fig5_path = figures_dir / "fig05_group_comparison.png"
    fig.savefig(fig5_path, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return {"file": fig5_path.name, "title": f"分组对比柱状图（按 `{group_col}` 分组，均值 ± 标准差）"}


def generate_charts(
    metrics: dict[str, Any],
    df: pd.DataFrame,
    figures_dir: Path,
    dataset_title: str,
    group_summary: dict[str, Any] | None = None,
) -> list[dict[str, str]]:
    """按 300 DPI 中文科研绘图规范自动生成核心分析图表。"""
    configure_plot_style()
    figures_dir.mkdir(parents=True, exist_ok=True)
    generated: list[dict[str, str]] = []

    col_profiles = metrics["columns"]
    info_cols: list[str] = metrics["informative_numeric_columns"]

    # 图 1：数据完整性（缺失率）与核心指标变异度总览
    fig, axes = plt.subplots(1, 2, figsize=(12.2, 5.4), dpi=300)
    sorted_by_miss = sorted(col_profiles, key=lambda p: (-p["missing_rate"], p["column"]))[:15]
    labels_m = [_shorten_label(p["column"], 20) for p in sorted_by_miss][::-1]
    rates_m = [p["missing_rate"] * 100.0 for p in sorted_by_miss][::-1]
    colors_m = ["#c0392b" if r >= 20 else ("#d35400" if r > 0 else "#27ae60") for r in rates_m]

    ax_l = axes[0]
    y_pos_m = np.arange(len(labels_m))
    bars = ax_l.barh(y_pos_m, rates_m, color=colors_m, alpha=0.86, edgecolor="#333333", linewidth=0.5)
    ax_l.set_yticks(y_pos_m)
    ax_l.set_yticklabels(labels_m)
    ax_l.set_xlabel("缺失率 (%)", fontsize=11)
    ax_l.set_title("字段缺失率概览（按缺失降序，前 15 列）", fontsize=12, pad=10)
    ax_l.set_xlim(0, max(10.0, max(rates_m, default=0.0) * 1.22))
    ax_l.grid(axis="x")
    for bar, rate in zip(bars, rates_m):
        ax_l.text(
            bar.get_width() + max(0.4, ax_l.get_xlim()[1] * 0.015),
            bar.get_y() + bar.get_height() / 2,
            f"{rate:.1f}%",
            va="center",
            fontsize=8.5,
        )

    ax_r = axes[1]
    cv_items = [
        (p["column"], p["stats"]["cv_pct"], p["stats"]["count"])
        for p in col_profiles
        if p["column"] in info_cols and p["stats"].get("cv_pct") is not None
    ]
    cv_items.sort(key=lambda x: -x[1])
    cv_top = cv_items[:12][::-1]
    if cv_top:
        lbl_cv = [_shorten_label(x[0], 20) for x in cv_top]
        val_cv = [x[1] for x in cv_top]
        y_pos_cv = np.arange(len(lbl_cv))
        bars_r = ax_r.barh(y_pos_cv, val_cv, color="#2980b9", alpha=0.85, edgecolor="#333333", linewidth=0.5)
        ax_r.set_yticks(y_pos_cv)
        ax_r.set_yticklabels(lbl_cv)
        ax_r.set_xlabel("变异系数 CV (%)", fontsize=11)
        ax_r.set_title("核心数值字段离散度（CV = 标准差/|均值|）", fontsize=12, pad=10)
        ax_r.set_xlim(0, max(10.0, max(val_cv) * 1.38))
        ax_r.grid(axis="x")
        for bar, (_, cv_v, cnt_v) in zip(bars_r, cv_top):
            ax_r.text(
                bar.get_width() + ax_r.get_xlim()[1] * 0.015,
                bar.get_y() + bar.get_height() / 2,
                f"{cv_v:.1f}% (n={cnt_v})",
                va="center",
                fontsize=8.5,
            )
    else:
        ax_r.text(0.5, 0.5, "无足够非零变异数值列", ha="center", va="center", fontsize=12)
        ax_r.set_axis_off()

    fig.suptitle(f"数据质量与离散度总览 — {dataset_title}", fontsize=13.5, fontweight="bold", y=1.01)
    fig.tight_layout()
    fig1_path = figures_dir / "fig01_data_quality_overview.png"
    fig.savefig(fig1_path, dpi=300, bbox_inches="tight")
    plt.close(fig)
    generated.append({"file": fig1_path.name, "title": "数据质量（缺失率）与核心数值离散度总览"})

    # 图 2：核心数值字段分布面板（最多 6 列）
    if info_cols:
        # 优先选择缺失率较低、有效样本较多的前 6 个信息列
        prof_map = {p["column"]: p for p in col_profiles}
        ranked_dist_cols = sorted(
            info_cols,
            key=lambda c: (prof_map[c]["missing_rate"], -prof_map[c]["unique_count"], c),
        )[:6]
        n_panels = len(ranked_dist_cols)
        n_cols_grid = min(3, n_panels)
        n_rows_grid = math.ceil(n_panels / n_cols_grid)
        fig, axes = plt.subplots(
            n_rows_grid,
            n_cols_grid,
            figsize=(4.3 * n_cols_grid, 3.8 * n_rows_grid),
            dpi=300,
        )
        axes_flat = np.atleast_1d(axes).ravel()
        for idx, col in enumerate(ranked_dist_cols):
            ax = axes_flat[idx]
            series = df[col].dropna()
            color = PALETTE[idx % len(PALETTE)]
            bins = min(18, max(6, int(math.sqrt(len(series))) + 2))
            ax.hist(series, bins=bins, color=color, alpha=0.72, edgecolor="#222222", linewidth=0.6)
            med_v = float(series.median())
            mean_v = float(series.mean())
            ax.axvline(med_v, color="#c0392b", linestyle="--", linewidth=1.4, label=f"中位数 {med_v:.2f}")
            ax.axvline(mean_v, color="#1b4f72", linestyle="-", linewidth=1.4, label=f"均值 {mean_v:.2f}")
            ax.set_title(f"{_shorten_label(col, 22)} (n={len(series)})", fontsize=10.5)
            ax.set_xlabel(_shorten_label(col, 20), fontsize=9.5)
            ax.set_ylabel("频数", fontsize=9.5)
            ax.grid(axis="y")
            ax.legend(fontsize=8, frameon=True, loc="best")
        for extra_idx in range(n_panels, len(axes_flat)):
            axes_flat[extra_idx].set_axis_off()

        fig.suptitle(f"核心数值指标分布特征 — {dataset_title}", fontsize=13.5, fontweight="bold", y=1.02)
        fig.tight_layout()
        fig2_path = figures_dir / "fig02_numeric_distributions.png"
        fig.savefig(fig2_path, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated.append({"file": fig2_path.name, "title": "核心数值指标分布直方图（含中位数与均值）"})

    # 图 3：数值特征 Pearson 相关性热力图（当有效列 >= 2 时）
    if len(info_cols) >= 2:
        prof_map = {p["column"]: p for p in col_profiles}
        heat_cols = sorted(
            info_cols,
            key=lambda c: (prof_map[c]["missing_rate"], -prof_map[c]["unique_count"], c),
        )[:12]
        corr_df = df[heat_cols].corr(method="pearson")
        short_names = [_shorten_label(c, 15) for c in heat_cols]
        n_dim = len(heat_cols)
        side = max(6.2, min(11.0, 0.72 * n_dim + 2.6))
        fig, ax = plt.subplots(figsize=(side, side * 0.86), dpi=300)
        mat = corr_df.to_numpy(dtype=float)
        im = ax.imshow(mat, cmap="RdBu_r", vmin=-1.0, vmax=1.0, aspect="auto")
        cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
        cbar.set_label("Pearson 相关系数 r", fontsize=10.5)

        ax.set_xticks(range(n_dim))
        ax.set_yticks(range(n_dim))
        ax.set_xticklabels(short_names, rotation=38, ha="right", fontsize=9)
        ax.set_yticklabels(short_names, fontsize=9)
        for i in range(n_dim):
            for j in range(n_dim):
                val = mat[i, j]
                if math.isfinite(val):
                    txt_color = "white" if abs(val) >= 0.58 else "#1a1a1a"
                    ax.text(j, i, f"{val:.2f}", ha="center", va="center", color=txt_color, fontsize=8)
        ax.set_title(f"核心数值变量 Pearson 相关性热力图 — {dataset_title}", fontsize=12.5, fontweight="bold", pad=12)
        fig.tight_layout()
        fig3_path = figures_dir / "fig03_correlation_heatmap.png"
        fig.savefig(fig3_path, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated.append({"file": fig3_path.name, "title": "核心数值变量 Pearson 相关性热力图"})

    # 图 4：关键相关性散点与回归趋势面板（优先非完全共线的 Top 4 对，不足时回退至单变量趋势）
    non_trivial_pairs = [
        item for item in metrics["top_correlations"] if item["abs_r"] < 0.999 and item["n_valid"] >= 4
    ]
    selected_pairs = non_trivial_pairs[:4] if non_trivial_pairs else metrics["top_correlations"][:4]
    if selected_pairs:
        n_p = len(selected_pairs)
        n_c = min(2, n_p)
        n_r = math.ceil(n_p / n_c)
        fig, axes = plt.subplots(n_r, n_c, figsize=(6.0 * n_c, 4.6 * n_r), dpi=300)
        axes_flat = np.atleast_1d(axes).ravel()
        for idx, pair_info in enumerate(selected_pairs):
            ax = axes_flat[idx]
            cx, cy = pair_info["col_x"], pair_info["col_y"]
            sub = df[[cx, cy]].dropna()
            x_vals = sub[cx].to_numpy(dtype=float)
            y_vals = sub[cy].to_numpy(dtype=float)
            ax.scatter(
                x_vals,
                y_vals,
                color=PALETTE[idx % len(PALETTE)],
                alpha=0.78,
                s=34,
                edgecolors="#222222",
                linewidths=0.45,
                label=f"有效样本 (n={len(sub)})",
            )
            if len(sub) >= 2 and np.std(x_vals) > 0:
                try:
                    slope, intercept = np.polyfit(x_vals, y_vals, 1)
                except (np.linalg.LinAlgError, ValueError):
                    slope = intercept = None
                if slope is not None and math.isfinite(slope) and math.isfinite(intercept):
                    x_line = np.linspace(float(np.min(x_vals)), float(np.max(x_vals)), 100)
                    ax.plot(
                        x_line,
                        slope * x_line + intercept,
                        color="#c0392b",
                        linestyle="--",
                        linewidth=1.5,
                        label=f"线性趋势 (r={pair_info['pearson_r']:+.3f})",
                    )
            ax.set_xlabel(_shorten_label(cx, 24), fontsize=10)
            ax.set_ylabel(_shorten_label(cy, 24), fontsize=10)
            ax.set_title(f"{_shorten_label(cx, 16)} vs {_shorten_label(cy, 16)}", fontsize=11)
            ax.grid(True)
            ax.legend(fontsize=8.5, frameon=True, loc="best")
        for extra_idx in range(n_p, len(axes_flat)):
            axes_flat[extra_idx].set_axis_off()

        fig.suptitle(f"强相关变量散点与趋势关系 — {dataset_title}", fontsize=13.5, fontweight="bold", y=1.02)
        fig.tight_layout()
        fig4_path = figures_dir / "fig04_key_relationships.png"
        fig.savefig(fig4_path, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated.append({"file": fig4_path.name, "title": "强相关指标散点与线性趋势面板"})

    # 图 5：单表自动分组对比柱状图（当检测到有效分组列与指标时）
    if group_summary is not None:
        generated.append(generate_group_comparison_chart(group_summary, figures_dir, dataset_title))

    return generated


def render_summary_markdown(
    *,
    item: DataSourceItem,
    sha256_hex: str,
    metrics: dict[str, Any],
    figures: list[dict[str, str]],
    generated_at: str,
) -> str:
    """渲染单个数据集的结构化中文分析总结报告。"""
    lines: list[str] = [
        f"# 数据自动体检与图表总结报告：`{item.path.name}`",
        "",
        "## 1. 基本信息与运行溯源",
        "",
        f"- **来源分类**：{item.source_label}",
        f"- **源文件路径**：`{item.rel_key}`（只读扫描，原文件未作任何修改）",
        f"- **内容指纹（SHA-256 前 12 位）**：`{sha256_hex[:12]}`",
        f"- **生成时间**：{generated_at}",
        f"- **数据规模**：{metrics['total_rows']} 行 × {metrics['total_columns']} 列（数值列 {metrics['numeric_columns_count']} 个，具备分布分析价值列 {len(metrics['informative_numeric_columns'])} 个）",
        f"- **数据体检预警总数**：{metrics['warnings_count']} 项（完全重复行 {len(metrics['duplicate_rows'])} 行）",
        "",
        "## 2. 数据质量体检摘要",
        "",
    ]

    if not metrics["duplicate_rows"]:
        lines.append("- **重复行检查**：未发现完全重复行。")
    else:
        dup_preview = ", ".join(
            f"第 {d['row_number']} 行（同第 {d['first_seen_row']} 行）"
            for d in metrics["duplicate_rows"][:6]
        )
        lines.append(f"- **重复行检查**：发现 {len(metrics['duplicate_rows'])} 处完全重复行：{dup_preview}。")

    high_missing = [c for c in metrics["columns"] if c["missing_count"] > 0]
    high_missing.sort(key=lambda c: -c["missing_rate"])
    if not high_missing:
        lines.append("- **缺失值检查**：所有列均无缺失值。")
    else:
        miss_desc = "、".join(
            f"`{c['column']}`（缺失 {c['missing_count']} / {c['missing_rate'] * 100:.1f}%）"
            for c in high_missing[:8]
        )
        lines.append(f"- **缺失值检查**：共 {len(high_missing)} 列存在缺失，主要集中在：{miss_desc}。")

    anomalies_lines: list[str] = []
    for c in metrics["columns"]:
        if not c["is_numeric"]:
            continue
        cname = c["column"]
        if c["censored_values"]:
            sample = ", ".join(f"L{x['row_number']}({x['id']}): `{x['value']}`" for x in c["censored_values"][:4])
            anomalies_lines.append(f"  - `{cname}` 含 {len(c['censored_values'])} 处截尾值：{sample}")
        if c["non_numeric_anomalies"]:
            sample = ", ".join(f"L{x['row_number']}({x['id']}): `{x['value']}`" for x in c["non_numeric_anomalies"][:4])
            anomalies_lines.append(f"  - `{cname}` 含 {len(c['non_numeric_anomalies'])} 处非数值文本：{sample}")
        if c["magnitude_outliers"]:
            sample = ", ".join(
                f"L{x['row_number']}({x['id']}): {x['value']}（{x['ratio_to_median']}×中位数）"
                for x in c["magnitude_outliers"][:4]
            )
            anomalies_lines.append(f"  - `{cname}` 含 {len(c['magnitude_outliers'])} 处疑似 5× 数量级异常：{sample}")

    if anomalies_lines:
        lines.append("- **数值异常与口径核查提醒**：")
        lines.extend(anomalies_lines)
    else:
        lines.append("- **数值异常与口径核查提醒**：未检出截尾值、混入文本或 ≥5× 数量级突变。")

    lines.extend(["", "## 3. 核心数值字段统计表", ""])
    num_profiles = [c for c in metrics["columns"] if c["is_numeric"] and not c.get("is_id_like")]
    if not num_profiles:
        lines.append("> 未识别出非标识类数值字段。")
    else:
        lines.extend(
            [
                "| 字段名 | 有效数 | 缺失率 | 最小值 | P25 | 中位数 | 均值 | 标准差 | P75 | 最大值 |",
                "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
            ]
        )
        for c in num_profiles:
            st = c["stats"]
            lines.append(
                f"| `{_escape_md_cell(c['column'])}` | {st['count']} | {c['missing_rate'] * 100:.1f}% | "
                f"{st['min']} | {st['q25']} | {st['median']} | {st['mean']} | {st['std']} | {st['q75']} | {st['max']} |"
            )

    lines.extend(["", "## 4. 关键相关性洞察（Pearson r）", ""])
    corrs = metrics["top_correlations"]
    if not corrs:
        lines.append("> 有效连续数值列不足 2 个或有效配对样本不足 4 条，跳过相关性计算。")
    else:
        lines.extend(
            [
                "| 排名 | 变量 X | 变量 Y | Pearson r | 方向与强度 | 有效样本数 n |",
                "| :---: | :--- | :--- | :---: | :---: | :---: |",
            ]
        )
        for idx, item_c in enumerate(corrs[:10], start=1):
            r = item_c["pearson_r"]
            abs_r = abs(r)
            strength = "极强" if abs_r >= 0.8 else ("强" if abs_r >= 0.6 else ("中等" if abs_r >= 0.4 else "弱"))
            direction = "正相关" if r >= 0 else "负相关"
            lines.append(
                f"| {idx} | `{_escape_md_cell(item_c['col_x'])}` | `{_escape_md_cell(item_c['col_y'])}` | {r:+.4f} | {strength}{direction} | {item_c['n_valid']} |"
            )

    lines.extend(["", "## 5. 自动生成的 300 DPI 中文图表", ""])
    group_summary = metrics.get("group_comparison")
    if isinstance(group_summary, dict) and group_summary.get("metrics"):
        lines.extend(
            [
                f"### 分组对比统计摘要（分组列：`{group_summary['group_column']}`）",
                "",
                "| 核心指标 | 分组 | 样本数 n | 均值 | 标准差 | 中位数 |",
                "| :--- | :--- | :---: | :---: | :---: | :---: |",
            ]
        )
        for block in group_summary["metrics"]:
            for row_g in block["groups"]:
                lines.append(
                    f"| `{_escape_md_cell(block['metric'])}` | `{_escape_md_cell(row_g['group'])}` | {row_g['count']} | "
                    f"{row_g['mean']} | {row_g['std']} | {row_g['median']} |"
                )
        lines.append("")

    if not figures:
        lines.append("> 本数据集未生成图表。")
    else:
        for fig_meta in figures:
            lines.append(f"### {fig_meta['title']}")
            lines.append("")
            lines.append(f"![{fig_meta['title']}](figures/{fig_meta['file']})")
            lines.append("")

    lines.extend(["## 6. 风险提示与后续分析建议", ""])
    advice: list[str] = []
    if metrics["warnings_count"] > 0:
        advice.append(
            f"检测到 **{metrics['warnings_count']} 项**数据质量预警（含截尾值、非数值或数量级异常），正式统计建模前请先核对原始实验记录口径，切勿直接删除或静默替换。"
        )
    if any(c["missing_rate"] >= 0.2 for c in metrics["columns"]):
        advice.append("部分字段缺失率超过 20%，跨变量相关性与回归解读需留意样本选择偏差。")
    if metrics["total_rows"] < 15:
        advice.append("当前样本量较小（< 15 行），相关系数与分布形态易受单点波动影响，建议补充平行重复实验。")
    if not advice:
        advice.append("当前数据完整度良好且未检出显著格式异常，可直接进入假设检验、回归建模或论文专题出图。")
    for tip in advice:
        lines.append(f"- {tip}")
    lines.append("")
    return "\n".join(lines)


def sync_reports_index(output_dir: Path, state: dict[str, Any], updated_at: str) -> Path:
    """刷新自动化数据报告总控索引 automation/reports/INDEX.md。"""
    entries = list(state.get("datasets", {}).values())
    entries.sort(key=lambda x: (x.get("source_label", ""), x.get("rel_key", "")))

    lines = [
        "# 自动化数据图表与总结报告总索引",
        "",
        f"- **最后巡检时间**：{updated_at}",
        f"- **已归档数据集数**：{len(entries)} 个",
        "",
    ]

    if not entries:
        lines.append("> 当前尚无已生成的数据报告。将数据文件（`.csv` / `.tsv` / `.xlsx`）放入 `automation/data_inbox/` 后运行本工具即可自动生成。")
    else:
        lines.extend(
            [
                "| 序号 | 来源分类 | 数据文件 | 规模 | 预警数 | 图表数 | 更新时间 | 报告链接 |",
                "| :---: | :--- | :--- | :---: | :---: | :---: | :---: | :---: |",
            ]
        )
        for idx, rec in enumerate(entries, start=1):
            lines.append(
                f"| {idx} | {_escape_md_cell(rec.get('source_label', '-'))} | `{_escape_md_cell(rec.get('rel_key', '-'))}` | "
                f"{rec.get('total_rows', 0)}×{rec.get('total_columns', 0)} | "
                f"{rec.get('warnings_count', 0)} | {rec.get('figures_count', 0)} | "
                f"{_escape_md_cell(rec.get('processed_at', '-'))} | [查看报告]({rec.get('summary_rel', '-')}) |"
            )
    comparisons = list(state.get("comparisons", {}).values())
    comparisons.sort(key=lambda x: x.get("processed_at", ""), reverse=True)
    if comparisons:
        lines.extend(
            [
                "",
                "## 双表 A/B 对比报告",
                "",
                "| 序号 | 对比基准（A） | 对比对象（B） | 共有核心指标数 | 图表数 | 更新时间 | 报告链接 |",
                "| :---: | :--- | :--- | :---: | :---: | :---: | :---: |",
            ]
        )
        for idx, rec in enumerate(comparisons, start=1):
            lines.append(
                f"| {idx} | {_escape_md_cell(rec.get('label_a', '-'))} (`{_escape_md_cell(rec.get('rel_a', '-'))}`) | "
                f"{_escape_md_cell(rec.get('label_b', '-'))} (`{_escape_md_cell(rec.get('rel_b', '-'))}`) | "
                f"{rec.get('shared_metrics_count', 0)} | {rec.get('figures_count', 0)} | "
                f"{_escape_md_cell(rec.get('processed_at', '-'))} | [查看对比]({rec.get('summary_rel', '-')}) |"
            )

    lines.append("")
    index_path = output_dir / "INDEX.md"
    index_path.write_text("\n".join(lines), encoding="utf-8")
    return index_path


def load_state(state_path: Path) -> dict[str, Any]:
    if not state_path.is_file():
        return {"datasets": {}, "comparisons": {}}
    try:
        data = json.loads(state_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("datasets"), dict):
            data.setdefault("comparisons", {})
            return data
    except (OSError, json.JSONDecodeError):
        pass
    return {"datasets": {}, "comparisons": {}}


def compare_datasets(
    *,
    root: Path,
    file_a: Path,
    file_b: Path,
    output_dir: Path,
    label_a: str | None = None,
    label_b: str | None = None,
    ratio_threshold: float = 5.0,
    dry_run: bool = False,
) -> dict[str, Any]:
    """对两份表格数据执行双表 A/B 对比统计、生成 300 DPI 中文对比图与总结报告。"""
    path_a = file_a if file_a.is_absolute() else (root / file_a)
    path_b = file_b if file_b.is_absolute() else (root / file_b)
    if not path_a.is_file():
        raise FileNotFoundError(f"未找到对比基准文件 A：{path_a}")
    if not path_b.is_file():
        raise FileNotFoundError(f"未找到对比对象文件 B：{path_b}")

    rel_a = normalize_rel_key(path_a, root)
    rel_b = normalize_rel_key(path_b, root)
    name_a = (label_a or path_a.stem).strip()
    name_b = (label_b or path_b.stem).strip()

    metrics_a, df_a = audit_and_profile_dataset(path_a, ratio_threshold=ratio_threshold)
    metrics_b, df_b = audit_and_profile_dataset(path_b, ratio_threshold=ratio_threshold)

    cols_a = {
        p["column"]
        for p in metrics_a["columns"]
        if p["is_numeric"] and not p.get("is_id_like")
    }
    cols_b = {
        p["column"]
        for p in metrics_b["columns"]
        if p["is_numeric"] and not p.get("is_id_like")
    }
    shared_cols = sorted(cols_a & cols_b)
    ranked_shared = _rank_outcome_columns(shared_cols, metrics_a["columns"])

    rows_comp: list[dict[str, Any]] = []
    for col in ranked_shared:
        sa = pd.to_numeric(df_a[col], errors="coerce").dropna().to_numpy(dtype=float)
        sb = pd.to_numeric(df_b[col], errors="coerce").dropna().to_numpy(dtype=float)
        if len(sa) == 0 or len(sb) == 0:
            continue
        uniq_a = set(sa.tolist())
        uniq_b = set(sb.tolist())
        # 仅排除纯 0/1 二值指示列或双侧完全相同常数的列，保留单侧常数对照组与小样本连续指标
        if (uniq_a | uniq_b).issubset({0.0, 1.0}):
            continue
        if (
            len(uniq_a) == 1
            and len(uniq_b) == 1
            and math.isclose(
                float(next(iter(uniq_a))),
                float(next(iter(uniq_b))),
                rel_tol=1e-12,
                abs_tol=1e-12,
            )
        ):
            continue
        mean_a = float(np.mean(sa))
        std_a = float(np.std(sa, ddof=1)) if len(sa) >= 2 else 0.0
        med_a = float(np.median(sa))
        mean_b = float(np.mean(sb))
        std_b = float(np.std(sb, ddof=1)) if len(sb) >= 2 else 0.0
        med_b = float(np.median(sb))
        delta_mean = mean_b - mean_a
        pct_change = ((delta_mean / abs(mean_a)) * 100.0) if abs(mean_a) > 1e-12 else None
        rows_comp.append(
            {
                "metric": col,
                "n_a": int(len(sa)),
                "mean_a": round(mean_a, 4),
                "std_a": round(std_a, 4),
                "median_a": round(med_a, 4),
                "n_b": int(len(sb)),
                "mean_b": round(mean_b, 4),
                "std_b": round(std_b, 4),
                "median_b": round(med_b, 4),
                "delta_mean": round(delta_mean, 4),
                "pct_change": round(pct_change, 2) if pct_change is not None else None,
                "delta_median": round(med_b - med_a, 4),
            }
        )

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    comp_key = f"{rel_a}__vs__{rel_b}"
    stem_a = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff_-]+", "_", Path(rel_a).stem).strip("_")[:18].rstrip("_") or "dataset_a"
    stem_b = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff_-]+", "_", Path(rel_b).stem).strip("_")[:18].rstrip("_") or "dataset_b"
    comp_hash = hashlib.md5(comp_key.encode("utf-8")).hexdigest()[:8]
    comp_slug = f"compare_{stem_a}_vs_{stem_b}_{comp_hash}"

    if dry_run:
        return {
            "mode": "compare",
            "dry_run": True,
            "run_at": now_str,
            "label_a": name_a,
            "label_b": name_b,
            "rel_a": rel_a,
            "rel_b": rel_b,
            "comp_slug": comp_slug,
            "shared_metrics_count": len(rows_comp),
            "figures_count": 0,
            "comparison_rows": rows_comp,
            "summary_path": None,
            "figure_paths": [],
            "index_path": None,
        }

    target_dir = output_dir / comp_slug
    figures_dir = target_dir / "figures"
    figures_dir.mkdir(parents=True, exist_ok=True)

    configure_plot_style()
    generated_figs: list[dict[str, str]] = []
    top_rows = rows_comp[:6]

    # 对比图 1：前 6 项共有核心指标 A vs B 均值 ± 标准差对比柱状图（独立子图避开量纲冲突）
    if top_rows:
        n_p = len(top_rows)
        n_c = min(3, n_p)
        n_r = math.ceil(n_p / n_c)
        fig, axes = plt.subplots(n_r, n_c, figsize=(4.5 * n_c, 4.1 * n_r), dpi=300)
        axes_flat = np.atleast_1d(axes).ravel()
        for idx, row_c in enumerate(top_rows):
            ax = axes_flat[idx]
            means = [row_c["mean_a"], row_c["mean_b"]]
            stds = [row_c["std_a"], row_c["std_b"]]
            ns = [row_c["n_a"], row_c["n_b"]]
            bars = ax.bar(
                [0, 1],
                means,
                yerr=stds,
                width=0.52,
                capsize=5,
                color=["#2980b9", "#d35400"],
                alpha=0.86,
                edgecolor="#222222",
                linewidth=0.7,
                error_kw={"elinewidth": 1.15, "ecolor": "#333333"},
            )
            ax.set_xticks([0, 1])
            ax.set_xticklabels([_shorten_label(name_a, 14), _shorten_label(name_b, 14)], fontsize=9.5)
            pct_txt = f" ({row_c['pct_change']:+.1f}%)" if row_c["pct_change"] is not None else ""
            ax.set_title(f"{_shorten_label(row_c['metric'], 18)}{pct_txt}", fontsize=10.5)
            ax.grid(axis="y")
            tops = [m + s for m, s in zip(means, stds)]
            lows = [m - s for m, s in zip(means, stds)]
            top_v = max(0.0, max(tops)) if tops else 1.0
            low_v = min(0.0, min(lows)) if lows else 0.0
            span = max(abs(top_v - low_v), 1e-6)
            has_pos = any(m >= 0 for m in means)
            has_neg = any(m < 0 for m in means)
            bottom_pad = span * 0.30 if has_neg else (span * 0.08 if low_v < 0 else 0.0)
            top_pad = span * 0.30 if has_pos else (span * 0.12 if top_v == 0.0 else span * 0.18)
            ax.set_ylim(low_v - bottom_pad, top_v + top_pad)
            if has_neg:
                ax.axhline(0.0, color="#222222", linewidth=0.8)
            for bar, m_v, s_v, n_v in zip(bars, means, stds, ns):
                label_y = (m_v + s_v + span * 0.03) if m_v >= 0 else (m_v - s_v - span * 0.04)
                va = "bottom" if m_v >= 0 else "top"
                ax.text(
                    bar.get_x() + bar.get_width() / 2,
                    label_y,
                    f"{m_v:.2f}\n(n={n_v})",
                    ha="center",
                    va=va,
                    fontsize=8.2,
                )
        for extra_idx in range(n_p, len(axes_flat)):
            axes_flat[extra_idx].set_axis_off()
        fig.suptitle(f"双表核心指标均值对比（{name_a} vs {name_b}）", fontsize=13, fontweight="bold", y=1.02)
        fig.tight_layout()
        f1 = figures_dir / "fig01_ab_mean_comparison.png"
        fig.savefig(f1, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated_figs.append({"file": f1.name, "title": f"核心共有指标均值 ± 标准差对比（{name_a} vs {name_b}）"})

        # 对比图 2：A vs B 箱线图 + 散点分布叠加
        fig, axes = plt.subplots(n_r, n_c, figsize=(4.5 * n_c, 4.1 * n_r), dpi=300)
        axes_flat = np.atleast_1d(axes).ravel()
        rng = np.random.default_rng(42)
        for idx, row_c in enumerate(top_rows):
            ax = axes_flat[idx]
            col = row_c["metric"]
            sa = pd.to_numeric(df_a[col], errors="coerce").dropna().to_numpy(dtype=float)
            sb = pd.to_numeric(df_b[col], errors="coerce").dropna().to_numpy(dtype=float)
            bp = ax.boxplot(
                [sa, sb],
                positions=[0, 1],
                widths=0.45,
                patch_artist=True,
                showfliers=False,
                medianprops={"color": "#111111", "linewidth": 1.6},
            )
            for patch, clr in zip(bp["boxes"], ["#2980b9", "#d35400"]):
                patch.set_facecolor(clr)
                patch.set_alpha(0.32)
            for pos, arr, clr in ((0, sa, "#2980b9"), (1, sb, "#d35400")):
                jitter = rng.uniform(-0.11, 0.11, size=len(arr))
                ax.scatter(pos + jitter, arr, color=clr, alpha=0.72, s=22, edgecolors="#222222", linewidths=0.35)
            ax.set_xticks([0, 1])
            ax.set_xticklabels([_shorten_label(name_a, 14), _shorten_label(name_b, 14)], fontsize=9.5)
            ax.set_title(f"{_shorten_label(col, 22)}", fontsize=10.5)
            ax.grid(axis="y")
        for extra_idx in range(n_p, len(axes_flat)):
            axes_flat[extra_idx].set_axis_off()
        fig.suptitle(f"双表分布形态与离群点对比（{name_a} vs {name_b}）", fontsize=13, fontweight="bold", y=1.02)
        fig.tight_layout()
        f2 = figures_dir / "fig02_ab_distribution_overlay.png"
        fig.savefig(f2, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated_figs.append({"file": f2.name, "title": f"核心共有指标分布箱线与散点对比（{name_a} vs {name_b}）"})

    # 对比图 3：全部共有指标均值相对变化幅度发散横条图（先按绝对变化幅度取前 16，再按变化值排序展示）
    pct_rows = [r for r in rows_comp if r["pct_change"] is not None]
    if pct_rows:
        top_by_magnitude = sorted(pct_rows, key=lambda r: (-abs(r["pct_change"]), r["metric"]))[:16]
        pct_rows_sorted = sorted(top_by_magnitude, key=lambda r: r["pct_change"])
        labels_p = [_shorten_label(r["metric"], 22) for r in pct_rows_sorted]
        vals_p = [r["pct_change"] for r in pct_rows_sorted]
        colors_p = ["#27ae60" if v >= 0 else "#c0392b" for v in vals_p]
        fig_h = max(4.4, 0.42 * len(vals_p) + 1.8)
        fig, ax = plt.subplots(figsize=(9.6, fig_h), dpi=300)
        y_pos_p = np.arange(len(labels_p))
        bars = ax.barh(y_pos_p, vals_p, color=colors_p, alpha=0.84, edgecolor="#222222", linewidth=0.55)
        ax.set_yticks(y_pos_p)
        ax.set_yticklabels(labels_p)
        ax.axvline(0.0, color="#222222", linewidth=1.0)
        max_abs = max(abs(v) for v in vals_p) if vals_p else 10.0
        pad = max(8.0, max_abs * 1.28)
        ax.set_xlim(-pad, pad)
        ax.set_xlabel(f"均值相对变化幅度（({name_b} - {name_a}) / |{name_a}|，%）", fontsize=10.5)
        ax.set_title(f"共有指标相对变化总览（{name_a} → {name_b}）", fontsize=12.5, fontweight="bold", pad=10)
        ax.grid(axis="x")
        for bar, v in zip(bars, vals_p):
            offset = pad * 0.025
            x_txt = v + offset if v >= 0 else v - offset
            ha = "left" if v >= 0 else "right"
            ax.text(x_txt, bar.get_y() + bar.get_height() / 2, f"{v:+.1f}%", va="center", ha=ha, fontsize=8.5)
        fig.tight_layout()
        f3 = figures_dir / "fig03_ab_pct_change_summary.png"
        fig.savefig(f3, dpi=300, bbox_inches="tight")
        plt.close(fig)
        generated_figs.append({"file": f3.name, "title": f"共有指标均值变化幅度总览（{name_a} → {name_b}）"})

    md_lines = [
        f"# 双表 A/B 数据对比与图表总结报告：{name_a} vs {name_b}",
        "",
        "## 1. 对比基本信息",
        "",
        f"- **基准数据（A）**：{name_a} — `{rel_a}`（{metrics_a['total_rows']} 行 × {metrics_a['total_columns']} 列，预警 {metrics_a['warnings_count']} 项）",
        f"- **对比数据（B）**：{name_b} — `{rel_b}`（{metrics_b['total_rows']} 行 × {metrics_b['total_columns']} 列，预警 {metrics_b['warnings_count']} 项）",
        f"- **共有可比数值指标数**：{len(rows_comp)} 个",
        f"- **生成时间**：{now_str}（原文件严格只读）",
        "",
        "## 2. 共有核心指标对比表（A → B）",
        "",
    ]

    if not rows_comp:
        md_lines.append("> 两份数据表未发现同名可比数值指标列，请检查表头命名是否一致。")
    else:
        md_lines.extend(
            [
                f"| 指标 | {_escape_md_cell(name_a)} 均值±标准差 (n) | {_escape_md_cell(name_b)} 均值±标准差 (n) | 均值变化 Δ | 相对变化 (%) | 中位数变化 Δ |",
                "| :--- | :---: | :---: | :---: | :---: | :---: |",
            ]
        )
        for r in rows_comp:
            pct_str = f"{r['pct_change']:+.2f}%" if r["pct_change"] is not None else "-"
            md_lines.append(
                f"| `{_escape_md_cell(r['metric'])}` | {r['mean_a']} ± {r['std_a']} ({r['n_a']}) | "
                f"{r['mean_b']} ± {r['std_b']} ({r['n_b']}) | {r['delta_mean']:+.4f} | "
                f"{pct_str} | {r['delta_median']:+.4f} |"
            )

    md_lines.extend(["", "## 3. 300 DPI 中文对比图表", ""])
    for fg in generated_figs:
        md_lines.append(f"### {fg['title']}")
        md_lines.append("")
        md_lines.append(f"![{fg['title']}](figures/{fg['file']})")
        md_lines.append("")

    md_lines.extend(["## 4. 关键变化提炼与风险提示", ""])
    if pct_rows:
        top_up = max(pct_rows, key=lambda r: r["pct_change"])
        top_down = min(pct_rows, key=lambda r: r["pct_change"])
        md_lines.append(
            f"- **相对增幅最大指标**：`{top_up['metric']}`（均值由 `{top_up['mean_a']}` 变至 `{top_up['mean_b']}`，变化 **{top_up['pct_change']:+.2f}%**）。"
        )
        md_lines.append(
            f"- **相对降幅最大指标**：`{top_down['metric']}`（均值由 `{top_down['mean_a']}` 变至 `{top_down['mean_b']}`，变化 **{top_down['pct_change']:+.2f}%**）。"
        )
    if metrics_a["warnings_count"] > 0 or metrics_b["warnings_count"] > 0:
        md_lines.append(
            f"- **数据口径提醒**：基准表 A 含 {metrics_a['warnings_count']} 项质量预警，对比表 B 含 {metrics_b['warnings_count']} 项质量预警；跨批次对比结论前请确认测试条件（温度、原材料批次、单位换算）一致。"
        )
    md_lines.append("")

    summary_path = target_dir / "comparison_summary.md"
    summary_path.write_text("\n".join(md_lines), encoding="utf-8")
    metrics_path = target_dir / "comparison_metrics.json"
    metrics_path.write_text(
        json.dumps(
            {
                "label_a": name_a,
                "label_b": name_b,
                "rel_a": rel_a,
                "rel_b": rel_b,
                "generated_at": now_str,
                "figures": generated_figs,
                "comparison_rows": rows_comp,
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )

    state_path = output_dir / ".state.json"
    state = load_state(state_path)
    summary_rel = Path(os.path.relpath(summary_path, output_dir)).as_posix()
    state["comparisons"][comp_key] = {
        "label_a": name_a,
        "label_b": name_b,
        "rel_a": rel_a,
        "rel_b": rel_b,
        "shared_metrics_count": len(rows_comp),
        "figures_count": len(generated_figs),
        "processed_at": now_str,
        "summary_rel": summary_rel,
    }
    state["last_run_at"] = now_str
    output_dir.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    index_path = sync_reports_index(output_dir, state, now_str)

    return {
        "mode": "compare",
        "dry_run": False,
        "run_at": now_str,
        "label_a": name_a,
        "label_b": name_b,
        "rel_a": rel_a,
        "rel_b": rel_b,
        "comp_slug": comp_slug,
        "shared_metrics_count": len(rows_comp),
        "figures_count": len(generated_figs),
        "summary_path": str(summary_path),
        "figure_paths": [str(figures_dir / f["file"]) for f in generated_figs],
        "index_path": str(index_path),
    }


def run_pipeline(
    *,
    root: Path,
    output_dir: Path,
    custom_inputs: list[Path] | None = None,
    scan_specs: list[tuple[str, str]] | None = None,
    only_changed: bool = False,
    force: bool = False,
    dry_run: bool = False,
    ratio_threshold: float = 5.0,
    group_by: str | None = None,
) -> dict[str, Any]:
    """执行批量数据发现、增量比对、体检、出图与报告落盘。"""
    discovered = discover_data_files(root, custom_inputs, scan_specs=scan_specs)
    state_path = output_dir / ".state.json"
    state = load_state(state_path)
    datasets_state: dict[str, Any] = state["datasets"]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    processed: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    failed: list[dict[str, Any]] = []

    for item in discovered:
        sha = compute_sha256(item.path)
        prev = datasets_state.get(item.rel_key)
        target_dir = output_dir / item.slug
        summary_path = target_dir / "summary.md"

        has_changed = (
            prev is None
            or prev.get("sha256") != sha
            or not summary_path.is_file()
        )
        status_tag = "新增" if prev is None else ("已变更" if prev.get("sha256") != sha else "无变化")

        if only_changed and not force and not has_changed:
            skipped.append({"rel_key": item.rel_key, "source_label": item.source_label, "reason": "内容未变更"})
            continue

        if dry_run:
            processed.append(
                {
                    "rel_key": item.rel_key,
                    "source_label": item.source_label,
                    "status": status_tag,
                    "dry_run": True,
                }
            )
            continue

        try:
            metrics, df = audit_and_profile_dataset(item.path, ratio_threshold=ratio_threshold)
            group_col = _select_group_column(metrics, df, preferred_group_col=group_by)
            group_summary: dict[str, Any] | None = None
            if group_col is not None:
                ranked_targets = _rank_outcome_columns(
                    metrics["informative_numeric_columns"],
                    metrics["columns"],
                    exclude_col=group_col,
                )[:4]
                if ranked_targets:
                    group_summary = compute_group_comparison(df, group_col, ranked_targets)
            metrics["group_comparison"] = group_summary

            figures_dir = target_dir / "figures"
            figures = generate_charts(
                metrics,
                df,
                figures_dir,
                dataset_title=item.path.stem,
                group_summary=group_summary,
            )
            summary_md = render_summary_markdown(
                item=item,
                sha256_hex=sha,
                metrics=metrics,
                figures=figures,
                generated_at=now_str,
            )

            target_dir.mkdir(parents=True, exist_ok=True)
            summary_path.write_text(summary_md, encoding="utf-8")
            metrics_path = target_dir / "metrics.json"
            metrics_path.write_text(
                json.dumps(
                    {
                        "source_label": item.source_label,
                        "rel_key": item.rel_key,
                        "sha256": sha,
                        "generated_at": now_str,
                        "figures": figures,
                        "metrics": metrics,
                    },
                    ensure_ascii=False,
                    indent=2,
                )
                + "\n",
                encoding="utf-8",
            )

            summary_rel = Path(os.path.relpath(summary_path, output_dir)).as_posix()
            datasets_state[item.rel_key] = {
                "rel_key": item.rel_key,
                "source_label": item.source_label,
                "slug": item.slug,
                "sha256": sha,
                "processed_at": now_str,
                "total_rows": metrics["total_rows"],
                "total_columns": metrics["total_columns"],
                "warnings_count": metrics["warnings_count"],
                "figures_count": len(figures),
                "summary_rel": summary_rel,
            }
            processed.append(
                {
                    "rel_key": item.rel_key,
                    "source_label": item.source_label,
                    "status": status_tag,
                    "rows": metrics["total_rows"],
                    "cols": metrics["total_columns"],
                    "warnings_count": metrics["warnings_count"],
                    "figures_count": len(figures),
                    "summary_path": str(summary_path),
                    "figure_paths": [str(figures_dir / f["file"]) for f in figures],
                }
            )
        except Exception as exc:
            failed.append({"rel_key": item.rel_key, "source_label": item.source_label, "error": str(exc)})

    index_path: Path | None = None
    if not dry_run:
        output_dir.mkdir(parents=True, exist_ok=True)
        state["last_run_at"] = now_str
        state_path.write_text(json.dumps(state, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        index_path = sync_reports_index(output_dir, state, now_str)

    return {
        "run_at": now_str,
        "dry_run": dry_run,
        "only_changed": only_changed,
        "discovered_count": len(discovered),
        "processed": processed,
        "skipped": skipped,
        "failed": failed,
        "index_path": str(index_path) if index_path else None,
    }


def render_cli_report(result: dict[str, Any]) -> str:
    mode = "只读预览 (dry-run)" if result["dry_run"] else ("增量模式 (only-changed)" if result["only_changed"] else "全量生成")
    lines = [
        f"# 自动化数据出图与总结运行摘要（{mode}）",
        "",
        f"- **运行时间**：{result['run_at']}",
        f"- **扫描发现文件**：{result['discovered_count']} 个",
        f"- **本次处理**：{len(result['processed'])} 个",
        f"- **无变化跳过**：{len(result['skipped'])} 个",
        f"- **处理失败**：{len(result['failed'])} 个",
    ]
    if result.get("index_path"):
        lines.append(f"- **总览索引**：`{result['index_path']}`")
    lines.append("")

    if result["processed"]:
        lines.append("## 本次处理明细")
        for item in result["processed"]:
            if result["dry_run"]:
                lines.append(f"- [{item['status']}] `{item['rel_key']}`（{item['source_label']}）")
            else:
                lines.append(
                    f"- [{item['status']}] `{item['rel_key']}`（{item['source_label']}）："
                    f"{item['rows']}×{item['cols']}，预警 {item['warnings_count']} 项，生成 {item['figures_count']} 张图 → `{item['summary_path']}`"
                )
        lines.append("")

    if result["skipped"]:
        lines.append("## 跳过明细（数据未变化）")
        for item in result["skipped"]:
            lines.append(f"- `{item['rel_key']}`（{item['source_label']}）：{item['reason']}")
        lines.append("")

    if result["failed"]:
        lines.append("## 失败明细")
        for item in result["failed"]:
            lines.append(f"- `{item['rel_key']}`（{item['source_label']}）：{item['error']}")
        lines.append("")

    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="自动巡检数据文件并生成 300 DPI 中文图表与 Markdown 总结报告。"
    )
    parser.add_argument(
        "--root",
        type=Path,
        default=None,
        help="工作区根目录（默认自动推导）",
    )
    parser.add_argument(
        "--input",
        dest="inputs",
        action="append",
        type=Path,
        default=None,
        help="手动指定待分析文件或目录（可多次传入；省略时按默认或 --scan-dir 巡检）",
    )
    parser.add_argument(
        "--scan-dir",
        dest="scan_dirs",
        action="append",
        type=str,
        default=None,
        help="自定义巡检目录及标签，格式 DIR 或 DIR=LABEL（可多次传入）",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("automation/reports"),
        help="报告与图表输出总目录（默认 automation/reports）",
    )
    parser.add_argument(
        "--only-changed",
        action="store_true",
        help="增量模式：仅处理新增或 SHA-256 发生变更的文件",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="强制重绘并更新全部匹配文件的图表与总结（与 --only-changed 同时传入时覆盖跳过逻辑）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="只读预览将要处理、跳过或对比的内容，不写入磁盘（支持巡检与 --compare）",
    )
    parser.add_argument(
        "--ratio",
        type=float,
        default=5.0,
        help="疑似小数点/数量级异常的中位数倍数阈值（默认 5.0）",
    )
    parser.add_argument(
        "--group-by",
        type=str,
        default=None,
        help="可选：显式指定用于绘制单表分组对比柱状图（fig05）的分组列名",
    )
    parser.add_argument(
        "--compare",
        nargs=2,
        metavar=("FILE_A", "FILE_B"),
        type=Path,
        default=None,
        help="双表 A/B 对比模式：指定基准文件 A 与对比文件 B 生成 300 DPI 对比图与差值总结",
    )
    parser.add_argument(
        "--labels",
        nargs=2,
        metavar=("LABEL_A", "LABEL_B"),
        type=str,
        default=None,
        help="配合 --compare 使用，分别指定 A/B 数据集的中文展示名称",
    )
    parser.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="终端输出格式（markdown 或 json）",
    )
    return parser


def _ensure_utf8_stdio() -> None:
    """确保在非 UTF-8 终端（如英文 Windows cp1252）下安全输出中文。"""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def main(argv: list[str] | None = None) -> int:
    _ensure_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    root = args.root.resolve() if args.root is not None else detect_workspace_root()
    output_dir = args.output_dir if args.output_dir.is_absolute() else (root / args.output_dir)

    if args.compare:
        comp_res = compare_datasets(
            root=root,
            file_a=args.compare[0],
            file_b=args.compare[1],
            output_dir=output_dir,
            label_a=args.labels[0] if args.labels else None,
            label_b=args.labels[1] if args.labels else None,
            ratio_threshold=args.ratio,
            dry_run=args.dry_run,
        )
        if args.format == "json":
            sys.stdout.write(json.dumps(comp_res, ensure_ascii=False, indent=2) + "\n")
        elif args.dry_run:
            preview_lines = [
                f"# 双表 A/B 对比只读预览 (dry-run)：{comp_res['label_a']} vs {comp_res['label_b']}",
                "",
                f"- **基准数据（A）**：`{comp_res['rel_a']}`",
                f"- **对比数据（B）**：`{comp_res['rel_b']}`",
                f"- **共有可比数值指标**：{comp_res['shared_metrics_count']} 个（未写入任何文件）",
                "",
            ]
            for r in comp_res.get("comparison_rows", [])[:15]:
                pct_str = f"{r['pct_change']:+.2f}%" if r["pct_change"] is not None else "-"
                preview_lines.append(
                    f"- `{r['metric']}`：{r['mean_a']} (n={r['n_a']}) → {r['mean_b']} (n={r['n_b']})，变化 {pct_str}"
                )
            sys.stdout.write("\n".join(preview_lines) + "\n")
        else:
            sys.stdout.write(
                f"# 双表 A/B 对比完成：{comp_res['label_a']} vs {comp_res['label_b']}\n\n"
                f"- **共有可比数值指标**：{comp_res['shared_metrics_count']} 个\n"
                f"- **生成 300 DPI 中文对比图**：{comp_res['figures_count']} 张\n"
                f"- **对比报告**：`{comp_res['summary_path']}`\n"
                f"- **总览索引**：`{comp_res['index_path']}`\n"
            )
        return 0

    result = run_pipeline(
        root=root,
        output_dir=output_dir,
        custom_inputs=args.inputs,
        scan_specs=parse_scan_specs(args.scan_dirs, root=root),
        only_changed=args.only_changed,
        force=args.force,
        dry_run=args.dry_run,
        ratio_threshold=args.ratio,
        group_by=args.group_by,
    )

    if args.format == "json":
        sys.stdout.write(json.dumps(result, ensure_ascii=False, indent=2) + "\n")
    else:
        sys.stdout.write(render_cli_report(result))

    return 1 if result["failed"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
