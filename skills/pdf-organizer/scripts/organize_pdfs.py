"""PDF 论文与资料自动整理与 Markdown 目录索引工具。

零第三方依赖（仅使用 Python 3.12 标准库），支持：
1. 三级元数据提取：内嵌 XMP XML → PDF Info 字典（支持 UTF-16BE 中文与转义）→ 文件名启发式解析
2. 安全规范化重命名建议：`{年份}_{第一作者}_{精简标题}.pdf`（自动清洗 Windows 非法字符与防重名覆盖）
3. 自动生成/更新中文 Markdown 索引表（默认 `<target_dir>/INDEX.md`）

安全设计：
- 默认运行在只读预览模式（dry-run），不会修改任何文件；
- 仅在显式传入 `--apply` 时才执行重命名与写入索引，或传入 `--index-only` 仅生成索引不改文件名。

示例：
    # 安全预览 papers/ 目录整理计划
    python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers

    # 仅生成索引，不重命名原文件
    python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers --index-only

    # 正式重命名并更新 papers/INDEX.md
    python .agents/plugins/lab-automation/skills/pdf-organizer/scripts/organize_pdfs.py papers --apply
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import xml.etree.ElementTree as ET
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any
from urllib.parse import quote

# Windows 文件名非法字符与控制字符
INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WHITESPACE_RUN = re.compile(r"\s+")
YEAR_PATTERN = re.compile(r"(?<!\d)(19\d{2}|20\d{2})(?!\d)")
PDF_DATE_YEAR_PATTERN = re.compile(r"D:(19\d{2}|20\d{2})")
DOI_PATTERN = re.compile(r"(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)")
# 匹配文件名中常见的 "Wang2023_..." 或 "2023_Wang_..." 模式
AUTHOR_YEAR_PREFIX = re.compile(r"^([A-Za-z\u4e00-\u9fff]{2,20})[-_ ]?(19\d{2}|20\d{2})(?:[-_ ](.*))?$")
YEAR_AUTHOR_PREFIX = re.compile(r"^(19\d{2}|20\d{2})[-_ ]([A-Za-z\u4e00-\u9fff]{2,20})(?:[-_ ](.*))?$")

XMP_BLOCK_RE = re.compile(rb"<x:xmpmeta\b[^>]*>.*?</x:xmpmeta>", re.DOTALL | re.IGNORECASE)

# 明显无意义的占位标题（常见于扫描件或导出默认模板）
PLACEHOLDER_TITLES = {
    "untitled",
    "document",
    "microsoft word",
    "pdf",
    "slide 1",
    "adobe illustrator artwork",
    "无标题",
}


@dataclass
class PdfMetadata:
    """单篇 PDF 的解析元数据。"""

    title: str = ""
    authors: list[str] | None = None
    first_author: str = ""
    year: str = ""
    doi: str = ""
    source: str = "filename"

    def __post_init__(self) -> None:
        if self.authors is None:
            self.authors = []


def _clean_text(value: str) -> str:
    """压缩连续空白并去除首尾控制字符。"""
    cleaned = WHITESPACE_RUN.sub(" ", value.replace("\x00", " ")).strip()
    return cleaned


def _extract_year(text: str) -> str:
    """从 PDF 日期（D:YYYYMMDD...）或常规文本中提取 1900–2099 年份。"""
    pdf_match = PDF_DATE_YEAR_PATTERN.search(text)
    if pdf_match:
        return pdf_match.group(1)
    match = YEAR_PATTERN.search(text)
    return match.group(1) if match else ""


def _normalize_author_surname(author: str) -> str:
    """提取适合作为文件名前缀的第一作者短名（英文取姓，中文保留全名）。"""
    text = _clean_text(author)
    if not text:
        return ""
    # 处理多个作者混在一条字符串中的情况
    text = re.split(r"[;；]|(?:\s+and\s+)|(?:\s*&\s*)", text, maxsplit=1)[0].strip()
    if "," in text:
        # "Wang, Jian" -> "Wang"
        surname = text.split(",", 1)[0].strip()
    elif re.search(r"[\u4e00-\u9fff]", text):
        # 中文姓名直接保留（去除内部空格）
        surname = text.replace(" ", "")[:8]
    else:
        parts = [p for p in text.split() if p]
        surname = parts[-1] if parts else text
    surname = INVALID_FILENAME_CHARS.sub("", surname).strip("._- ")
    return surname[:24]


def _decode_pdf_bytes(raw: bytes) -> str:
    """解码 PDF 字符串字节（支持 UTF-16BE/LE BOM、UTF-8、GB18030 与 Latin-1 回退）。"""
    if not raw:
        return ""
    if raw.startswith(b"\xfe\xff"):
        return _clean_text(raw[2:].decode("utf-16-be", errors="replace"))
    if raw.startswith(b"\xff\xfe"):
        return _clean_text(raw[2:].decode("utf-16-le", errors="replace"))
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return _clean_text(raw.decode(enc))
        except UnicodeDecodeError:
            continue
    return _clean_text(raw.decode("latin-1", errors="replace"))


def _unescape_pdf_literal(data: bytes) -> bytes:
    """还原 PDF 括号字面字符串内部的转义序列（\\n、\\(、八进制等）。"""
    out = bytearray()
    i = 0
    n = len(data)
    escape_map = {
        ord("n"): b"\n",
        ord("r"): b"\r",
        ord("t"): b"\t",
        ord("b"): b"\b",
        ord("f"): b"\f",
        ord("("): b"(",
        ord(")"): b")",
        ord("\\"): b"\\",
    }
    while i < n:
        ch = data[i]
        if ch != ord("\\"):
            out.append(ch)
            i += 1
            continue
        i += 1
        if i >= n:
            break
        nxt = data[i]
        if nxt in escape_map:
            out.extend(escape_map[nxt])
            i += 1
        elif nxt in (ord("\r"), ord("\n")):
            # 反斜杠行续接
            if nxt == ord("\r") and i + 1 < n and data[i + 1] == ord("\n"):
                i += 2
            else:
                i += 1
        elif ord("0") <= nxt <= ord("7"):
            oct_digits = bytes([nxt])
            i += 1
            for _ in range(2):
                if i < n and ord("0") <= data[i] <= ord("7"):
                    oct_digits += bytes([data[i]])
                    i += 1
                else:
                    break
            out.append(int(oct_digits, 8) & 0xFF)
        else:
            out.append(nxt)
            i += 1
    return bytes(out)


def _read_pdf_string_at(blob: bytes, pos: int) -> str:
    """从 PDF 字典键值起始位置读取括号串 `(...)` 或十六进制串 `<...>`。"""
    n = len(blob)
    while pos < n and blob[pos] in b" \t\r\n":
        pos += 1
    if pos >= n:
        return ""

    # 括号字面串
    if blob[pos] == ord("("):
        pos += 1
        start = pos
        depth = 1
        while pos < n and depth > 0:
            ch = blob[pos]
            if ch == ord("\\"):
                pos += 2
                continue
            if ch == ord("("):
                depth += 1
            elif ch == ord(")"):
                depth -= 1
                if depth == 0:
                    raw = _unescape_pdf_literal(blob[start:pos])
                    return _decode_pdf_bytes(raw)
            pos += 1
        return ""

    # 十六进制串（排除字典起始 `<<`）
    if blob[pos] == ord("<") and (pos + 1 >= n or blob[pos + 1] != ord("<")):
        end = blob.find(b">", pos + 1)
        if end == -1:
            return ""
        hex_str = re.sub(rb"\s+", b"", blob[pos + 1 : end])
        if len(hex_str) % 2 == 1:
            hex_str += b"0"
        try:
            raw = bytes.fromhex(hex_str.decode("ascii"))
        except (ValueError, UnicodeDecodeError):
            return ""
        return _decode_pdf_bytes(raw)

    return ""


def extract_xmp_metadata(blob: bytes) -> PdfMetadata:
    """从 PDF 字节中解析内嵌的 XMP XML 元数据块。"""
    match = XMP_BLOCK_RE.search(blob)
    if not match:
        return PdfMetadata(source="none")

    try:
        root = ET.fromstring(match.group(0).decode("utf-8", errors="ignore"))
    except ET.ParseError:
        return PdfMetadata(source="none")

    title = ""
    authors: list[str] = []
    pub_year = ""
    create_year = ""
    doi = ""

    def _local_name(tag: str) -> str:
        return tag.rsplit("}", 1)[-1].lower() if "}" in tag else tag.lower()

    for elem in root.iter():
        lname = _local_name(elem.tag)
        # 同时检查 XML 属性（部分 PDF 将 dc:title / prism:doi 写在 rdf:Description 属性里）
        for attr_k, attr_v in elem.attrib.items():
            attr_name = _local_name(attr_k)
            val = _clean_text(attr_v)
            if not val:
                continue
            if attr_name == "doi" and not doi:
                m = DOI_PATTERN.search(val)
                doi = m.group(1) if m else val
            elif attr_name in ("coverdate", "publicationdate") and not pub_year:
                pub_year = _extract_year(val)
            elif attr_name in ("createdate", "modifydate") and not create_year:
                create_year = _extract_year(val)

        if lname == "title" and not title:
            li_texts = [_clean_text("".join(li.itertext())) for li in elem.iter() if _local_name(li.tag) == "li"]
            candidates = [t for t in li_texts if t]
            if candidates:
                title = candidates[0]
            elif elem.text and _clean_text(elem.text):
                title = _clean_text(elem.text)

        elif lname == "creator" and not authors:
            li_texts = [_clean_text("".join(li.itertext())) for li in elem.iter() if _local_name(li.tag) == "li"]
            authors = [t for t in li_texts if t]
            if not authors and elem.text and _clean_text(elem.text):
                authors = [_clean_text(elem.text)]

        elif lname in ("coverdate", "publicationdate", "date") and not pub_year:
            raw_text = _clean_text("".join(elem.itertext()))
            pub_year = _extract_year(raw_text)

        elif lname in ("createdate", "modifydate") and not create_year:
            raw_text = _clean_text("".join(elem.itertext()))
            create_year = _extract_year(raw_text)

        elif lname in ("doi", "identifier") and not doi:
            raw_text = _clean_text("".join(elem.itertext()))
            m = DOI_PATTERN.search(raw_text)
            if m:
                doi = m.group(1)

    if title.lower() in PLACEHOLDER_TITLES:
        title = ""

    first_author = _normalize_author_surname(authors[0]) if authors else ""
    year = pub_year or create_year
    has_any = any((title, first_author, year, doi))
    return PdfMetadata(
        title=title,
        authors=authors,
        first_author=first_author,
        year=year,
        doi=doi,
        source="xmp" if has_any else "none",
    )


def _extract_info_dict_block(blob: bytes) -> bytes:
    """定位 PDF 主文档 Info 字典字节块，避免误读 PDF 书签或内嵌插图的字典。"""
    # 1. 优先从 trailer / XRef 字典的 `/Info N G R` 精准定位主文档 Info 对象
    info_refs = list(re.finditer(rb"/Info\s+(\d+)\s+(\d+)\s+R\b", blob))
    for ref in reversed(info_refs):
        obj_num, gen_num = ref.group(1), ref.group(2)
        obj_pattern = re.compile(
            rb"(?:^|[\r\n])\s*" + obj_num + rb"\s+" + gen_num + rb"\s+obj\b(.*?)endobj",
            re.DOTALL,
        )
        obj_match = obj_pattern.search(blob)
        if obj_match:
            return obj_match.group(1)

    # 2. 若无 trailer /Info 引用（如极简或部分截断 PDF），回退到安全过滤后的候选 Info 字典
    candidate_blocks: list[bytes] = []
    pos = 0
    n = len(blob)
    while pos < n:
        start = blob.find(b"<<", pos)
        if start == -1:
            break
        # 寻找配对的 >>（跳过十六进制字符串中的单 < ... >）
        depth = 1
        i = start + 2
        limit = min(n, start + 4096)
        while i < limit and depth > 0:
            if blob[i : i + 2] == b"<<":
                depth += 1
                i += 2
            elif blob[i : i + 2] == b">>":
                depth -= 1
                i += 2
            else:
                i += 1
        if depth == 0:
            block = blob[start:i]
            # 排除 PDF 书签大纲（含 /Parent /Dest /Prev /Next）和图形 XObject（含 /Subtype /Type）
            is_non_info = any(
                marker in block for marker in (b"/Parent", b"/Dest", b"/Prev", b"/Next", b"/Subtype", b"/Type")
            )
            has_info_key = any(
                key in block for key in (b"/CreationDate", b"/ModDate", b"/Producer", b"/Creator", b"/Author", b"/Title")
            )
            if not is_non_info and has_info_key:
                candidate_blocks.append(block)
            pos = i
        else:
            pos = start + 2

    return candidate_blocks[-1] if candidate_blocks else b""


def extract_info_dict_metadata(blob: bytes) -> PdfMetadata:
    """从 PDF 主文档 Info 字典中提取 /Title、/Author、/CreationDate 与 DOI。"""
    info_block = _extract_info_dict_block(blob)
    if not info_block:
        return PdfMetadata(source="none")

    def _find_field(key: bytes) -> str:
        pattern = re.compile(rb"/" + key + rb"(?=[\s(<])")
        for m in pattern.finditer(info_block):
            val = _read_pdf_string_at(info_block, m.end())
            if val:
                return val
        return ""

    title = _find_field(b"Title")
    if title.lower().strip("() ") in PLACEHOLDER_TITLES:
        title = ""
    author_raw = _find_field(b"Author")
    authors = [a.strip() for a in re.split(r"[;；]|(?:\s+and\s+)", author_raw) if a.strip()] if author_raw else []
    first_author = _normalize_author_surname(authors[0]) if authors else ""
    date_raw = _find_field(b"CreationDate") or _find_field(b"ModDate")
    year = _extract_year(date_raw)

    subject = _find_field(b"Subject")
    doi_match = DOI_PATTERN.search(subject)
    doi = doi_match.group(1) if doi_match else ""

    has_any = any((title, first_author, year, doi))
    return PdfMetadata(
        title=title,
        authors=authors,
        first_author=first_author,
        year=year,
        doi=doi,
        source="info_dict" if has_any else "none",
    )


def extract_filename_metadata(pdf_path: Path) -> PdfMetadata:
    """基于文件名启发式解析年份、作者与标题片段。"""
    stem = pdf_path.stem.strip()
    year = ""
    author = ""
    title_part = stem

    m1 = AUTHOR_YEAR_PREFIX.match(stem)
    m2 = YEAR_AUTHOR_PREFIX.match(stem)
    if m1:
        author = _normalize_author_surname(m1.group(1))
        year = m1.group(2)
        title_part = (m1.group(3) or "").strip()
    elif m2:
        year = m2.group(1)
        author = _normalize_author_surname(m2.group(2))
        title_part = (m2.group(3) or "").strip()
    else:
        year = _extract_year(stem)

    title = _clean_text(title_part.replace("_", " ").replace("-", " "))
    if not title:
        title = _clean_text(stem.replace("_", " "))

    return PdfMetadata(
        title=title,
        authors=[author] if author else [],
        first_author=author,
        year=year,
        doi="",
        source="filename",
    )


def extract_pdf_metadata(pdf_path: Path, max_scan_bytes: int = 2 * 1024 * 1024) -> PdfMetadata:
    """三级融合提取 PDF 元数据（XMP 优先，Info 字典补全，文件名启发式兜底）。"""
    file_size = pdf_path.stat().st_size
    with pdf_path.open("rb") as f:
        if file_size <= max_scan_bytes:
            blob = f.read()
        else:
            # 大文件同时扫描头尾各一半区间（XMP 常位于头部或尾部，Info 字典常位于尾部）
            half = max_scan_bytes // 2
            head = f.read(half)
            f.seek(max(0, file_size - half))
            tail = f.read(half)
            blob = head + b"\n" + tail

    xmp = extract_xmp_metadata(blob)
    info = extract_info_dict_metadata(blob)
    fname = extract_filename_metadata(pdf_path)

    sources_used: list[str] = []
    if xmp.source == "xmp":
        sources_used.append("xmp")
    if info.source == "info_dict":
        sources_used.append("info_dict")

    title = xmp.title or info.title or fname.title
    authors = xmp.authors or info.authors or fname.authors
    first_author = xmp.first_author or info.first_author or fname.first_author
    year = xmp.year or info.year or fname.year
    doi = xmp.doi or info.doi

    if not year:
        mtime = dt.datetime.fromtimestamp(pdf_path.stat().st_mtime)
        year = str(mtime.year)
        sources_used.append("mtime_year")

    if not sources_used:
        sources_used.append("filename")

    return PdfMetadata(
        title=title,
        authors=authors,
        first_author=first_author,
        year=year,
        doi=doi,
        source="+".join(sources_used),
    )


def sanitize_filename_segment(text: str, max_len: int = 60) -> str:
    """将标题清洗为 Windows 安全的精简文件名片段。"""
    cleaned = INVALID_FILENAME_CHARS.sub(" ", text)
    cleaned = re.sub(r"[\s]+", "_", cleaned.strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("._- ")
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip("._- ")
    return cleaned


def build_target_filename(meta: PdfMetadata, fallback_stem: str, max_title_len: int = 60) -> str:
    """构造 `{年份}_{第一作者}_{精简标题}.pdf` 规范文件名。"""
    parts: list[str] = []
    if meta.year:
        parts.append(meta.year)
    if meta.first_author:
        author_seg = sanitize_filename_segment(meta.first_author, max_len=24)
        if author_seg:
            parts.append(author_seg)
    title_seg = sanitize_filename_segment(meta.title, max_len=max_title_len)
    if title_seg:
        # 避免标题段重复开头已有的年份或作者
        lower_title = title_seg.lower()
        if meta.year and lower_title.startswith(meta.year.lower() + "_"):
            title_seg = title_seg[len(meta.year) + 1 :]
        if title_seg:
            parts.append(title_seg)

    stem = "_".join(parts) if parts else sanitize_filename_segment(fallback_stem, max_len=max_title_len)
    stem = stem or "document"
    return f"{stem}.pdf"


def resolve_collision(target_path: Path, reserved: set[Path], current_path: Path) -> Path:
    """避免目标文件名与已有文件或同批目标冲突，自动追加 `_2`、`_3` 序号。"""
    candidate = target_path
    counter = 2
    while True:
        resolved = candidate.resolve()
        if resolved == current_path.resolve():
            return candidate
        if resolved not in reserved and not candidate.exists():
            return candidate
        candidate = target_path.with_name(f"{target_path.stem}_{counter}{target_path.suffix}")
        counter += 1


def plan_organization(
    target_dir: Path,
    recursive: bool = False,
    max_title_len: int = 60,
    index_only: bool = False,
) -> list[dict[str, Any]]:
    """只读扫描目录并生成每篇 PDF 的整理计划。"""
    if not target_dir.is_dir():
        raise NotADirectoryError(f"目标目录不存在或不是目录: {target_dir}")

    iterator = target_dir.rglob("*.pdf") if recursive else target_dir.glob("*.pdf")
    pdf_files = sorted(
        (p for p in iterator if p.is_file() and not any(part.startswith(".") for part in p.relative_to(target_dir).parts)),
        key=lambda p: str(p).lower(),
    )

    reserved: set[Path] = set()
    plan: list[dict[str, Any]] = []

    for pdf_path in pdf_files:
        meta = extract_pdf_metadata(pdf_path)
        size_kb = round(pdf_path.stat().st_size / 1024.0, 1)
        if index_only:
            proposed_path = pdf_path
        else:
            desired_name = build_target_filename(meta, fallback_stem=pdf_path.stem, max_title_len=max_title_len)
            proposed_path = resolve_collision(
                pdf_path.with_name(desired_name),
                reserved=reserved,
                current_path=pdf_path,
            )
        reserved.add(proposed_path.resolve())
        plan.append(
            {
                "original_path": str(pdf_path),
                "proposed_path": str(proposed_path),
                "original_name": pdf_path.name,
                "proposed_name": proposed_path.name,
                "will_rename": proposed_path.resolve() != pdf_path.resolve(),
                "size_kb": size_kb,
                "metadata": asdict(meta),
            }
        )

    return plan


def execute_plan(plan: list[dict[str, Any]], apply_rename: bool) -> list[dict[str, Any]]:
    """按需执行重命名（仅当 `apply_rename=True` 时生效），返回执行后清单。"""
    results: list[dict[str, Any]] = []
    for item in plan:
        updated = dict(item)
        if apply_rename and item["will_rename"]:
            src = Path(item["original_path"])
            dst = Path(item["proposed_path"])
            src.rename(dst)
            updated["renamed"] = True
            updated["final_path"] = str(dst)
            updated["final_name"] = dst.name
        else:
            updated["renamed"] = False
            updated["final_path"] = item["original_path"]
            updated["final_name"] = item["original_name"]
        results.append(updated)
    return results


def render_index_markdown(target_dir: Path, items: list[dict[str, Any]], generated_at: str | None = None) -> str:
    """生成目录级 `INDEX.md` 论文资料清单。"""
    ts = generated_at or dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    sorted_items = sorted(
        items,
        key=lambda x: (x["metadata"].get("year", ""), x["final_name"].lower()),
        reverse=True,
    )
    lines: list[str] = [
        f"# PDF 资料目录索引（`{target_dir.name}`）",
        "",
        f"- **更新时间**：{ts}",
        f"- **收录数量**：{len(sorted_items)} 篇",
        "",
    ]

    if not sorted_items:
        lines.append("> 当前目录暂无 PDF 文件。将论文或资料放入本目录后运行整理脚本即可自动刷新索引。")
        return "\n".join(lines) + "\n"

    lines.extend(
        [
            "| 序号 | 年份 | 第一作者 | 标题 | 文件 | 大小 (KB) | DOI | 元数据来源 |",
            "| :---: | :---: | :--- | :--- | :--- | :---: | :--- | :--- |",
        ]
    )

    for idx, item in enumerate(sorted_items, start=1):
        meta = item["metadata"]
        final_path = Path(item["final_path"])
        rel = final_path.resolve().relative_to(target_dir.resolve()).as_posix()
        link = f"[{item['final_name']}]({quote(rel, safe='/')})"
        title_cell = (meta.get("title") or item["final_name"]).replace("|", "\\|")
        author_cell = (meta.get("first_author") or "-").replace("|", "\\|")
        year_cell = meta.get("year") or "-"
        doi = meta.get("doi") or ""
        doi_cell = f"[{doi}](https://doi.org/{doi})" if doi else "-"
        source_cell = meta.get("source") or "-"
        lines.append(
            f"| {idx} | {year_cell} | {author_cell} | {title_cell} | {link} | {item['size_kb']} | {doi_cell} | `{source_cell}` |"
        )

    return "\n".join(lines) + "\n"


def render_preview_markdown(target_dir: Path, items: list[dict[str, Any]], mode: str) -> str:
    """渲染终端预览/执行汇总报告。"""
    rename_count = sum(1 for i in items if i["will_rename"])
    lines: list[str] = [
        f"# PDF 整理报告（模式：{mode}）",
        "",
        f"- **目标目录**：`{target_dir.resolve()}`",
        f"- **扫描 PDF 数量**：{len(items)}",
        f"- **建议/已执行重命名数量**：{rename_count}",
        "",
    ]
    if not items:
        lines.append("- 当前目录下未发现 `.pdf` 文件。")
        return "\n".join(lines) + "\n"

    for idx, item in enumerate(items, start=1):
        meta = item["metadata"]
        arrow = f"`{item['original_name']}` → `{item['proposed_name']}`" if item["will_rename"] else f"`{item['original_name']}`（保持不变）"
        lines.append(f"{idx}. {arrow}")
        lines.append(
            f"   - 年份：{meta.get('year') or '-'}｜第一作者：{meta.get('first_author') or '-'}｜"
            f"来源：`{meta.get('source')}`｜DOI：{meta.get('doi') or '-'}"
        )
        lines.append(f"   - 标题：{meta.get('title') or '-'}")

    return "\n".join(lines) + "\n"


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="PDF 论文/资料自动整理与 Markdown 目录索引工具（默认只读预览）。")
    parser.add_argument(
        "target_dir",
        type=Path,
        nargs="?",
        default=Path("papers"),
        help="要扫描的 PDF 目录（默认 papers）",
    )
    parser.add_argument("--recursive", action="store_true", help="递归扫描子目录中的 PDF")
    parser.add_argument(
        "--apply",
        action="store_true",
        help="执行重命名并写入索引文件（不加此参数时默认只读预览，不改任何文件）",
    )
    parser.add_argument(
        "--index-only",
        action="store_true",
        help="仅生成/更新索引文件，不重命名原 PDF",
    )
    parser.add_argument(
        "--index-file",
        type=Path,
        default=None,
        help="自定义索引 Markdown 输出路径（默认 <target_dir>/INDEX.md）",
    )
    parser.add_argument(
        "--max-title-len",
        type=int,
        default=60,
        help="目标文件名中标题段的最大字符长度（默认 60）",
    )
    parser.add_argument(
        "--format",
        choices=("markdown", "json"),
        default="markdown",
        help="控制台输出格式（markdown 或 json，默认 markdown）",
    )
    return parser.parse_args(argv)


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
    args = parse_args(argv)
    if args.apply and args.index_only:
        sys.stderr.write("错误：--apply 与 --index-only 不可同时使用。\n")
        return 2

    plan = plan_organization(
        target_dir=args.target_dir,
        recursive=args.recursive,
        max_title_len=args.max_title_len,
        index_only=args.index_only,
    )
    results = execute_plan(plan, apply_rename=args.apply)

    index_written: str | None = None
    if args.apply or args.index_only:
        index_path = args.index_file or (args.target_dir / "INDEX.md")
        index_md = render_index_markdown(args.target_dir, results)
        index_path.parent.mkdir(parents=True, exist_ok=True)
        index_path.write_text(index_md, encoding="utf-8")
        index_written = str(index_path)

    mode = "apply" if args.apply else ("index-only" if args.index_only else "dry-run")
    if args.format == "json":
        payload = {
            "mode": mode,
            "target_dir": str(args.target_dir.resolve()),
            "index_written": index_written,
            "items": results,
        }
        sys.stdout.write(json.dumps(payload, ensure_ascii=False, indent=2) + "\n")
    else:
        sys.stdout.write(render_preview_markdown(args.target_dir, results, mode=mode))
        if index_written:
            sys.stdout.write(f"\n已更新索引文件：`{index_written}`\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
