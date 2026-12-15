"""organize_pdfs.py 单元测试。"""

from __future__ import annotations

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import organize_pdfs  # noqa: E402


def _make_pdf_with_xmp(title: str, author: str, year: str, doi: str) -> bytes:
    xmp = (
        f'<x:xmpmeta xmlns:x="adobe:ns:meta/">'
        f'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" '
        f'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        f'xmlns:prism="http://prismstandard.org/namespaces/basic/2.0/">'
        f"<rdf:Description>"
        f"<dc:title><rdf:Alt><rdf:li>{title}</rdf:li></rdf:Alt></dc:title>"
        f"<dc:creator><rdf:Seq><rdf:li>{author}</rdf:li></rdf:Seq></dc:creator>"
        f"<prism:coverDate>{year}-06-15</prism:coverDate>"
        f"<prism:doi>{doi}</prism:doi>"
        f"</rdf:Description></rdf:RDF></x:xmpmeta>"
    ).encode("utf-8")
    return b"%PDF-1.7\n1 0 obj\n<< /Type /Metadata >>\nstream\n" + xmp + b"\nendstream\nendobj\n%%EOF\n"


def _make_pdf_with_utf16_info(title: str, author: str, year: str) -> bytes:
    title_hex = ("feff" + title.encode("utf-16-be").hex()).upper().encode("ascii")
    author_hex = ("feff" + author.encode("utf-16-be").hex()).upper().encode("ascii")
    return (
        b"%PDF-1.4\n1 0 obj\n<< /Title <"
        + title_hex
        + b"> /Author <"
        + author_hex
        + f"> /CreationDate (D:{year}0501120000+08'00') >>\nendobj\n%%EOF\n".encode("ascii")
    )


class TestOrganizePdfs(unittest.TestCase):
    def test_extracts_xmp_and_utf16_chinese_info_metadata(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xmp_pdf = root / "raw_download_001.pdf"
            xmp_pdf.write_bytes(
                _make_pdf_with_xmp(
                    title="Early Hydration Kinetics of Composite Materials: A Review?",
                    author="Zhang, Wei",
                    year="2024",
                    doi="10.1016/j.example.2024.107001",
                )
            )
            cn_pdf = root / "scan_002.pdf"
            cn_pdf.write_bytes(
                _make_pdf_with_utf16_info(
                    title="复合材料早期力学性能调控研究",
                    author="李明",
                    year="2025",
                )
            )

            meta1 = organize_pdfs.extract_pdf_metadata(xmp_pdf)
            self.assertEqual(meta1.year, "2024")
            self.assertEqual(meta1.first_author, "Zhang")
            self.assertEqual(meta1.doi, "10.1016/j.example.2024.107001")
            name1 = organize_pdfs.build_target_filename(meta1, fallback_stem=xmp_pdf.stem)
            self.assertTrue(name1.startswith("2024_Zhang_Early_Hydration_Kinetics"))
            self.assertNotIn("?", name1)
            self.assertNotIn(":", name1)

            meta2 = organize_pdfs.extract_pdf_metadata(cn_pdf)
            self.assertEqual(meta2.year, "2025")
            self.assertEqual(meta2.first_author, "李明")
            self.assertEqual(meta2.title, "复合材料早期力学性能调控研究")
            name2 = organize_pdfs.build_target_filename(meta2, fallback_stem=cn_pdf.stem)
            self.assertEqual(name2, "2025_李明_复合材料早期力学性能调控研究.pdf")

    def test_dry_run_does_not_modify_and_apply_handles_collisions(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p1 = root / "a.pdf"
            p2 = root / "b.pdf"
            payload = _make_pdf_with_xmp("Duplicate Paper", "Lin, Lei", "2023", "10.1000/test1")
            p1.write_bytes(payload)
            p2.write_bytes(payload)

            # 1. 默认 dry-run 不修改文件、不生成 INDEX.md
            dry = subprocess.run(
                [sys.executable, str(SCRIPT_DIR / "organize_pdfs.py"), str(root), "--format", "json"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(dry.returncode, 0, msg=dry.stderr)
            dry_data = json.loads(dry.stdout)
            self.assertEqual(dry_data["mode"], "dry-run")
            self.assertTrue(p1.exists() and p2.exists())
            self.assertFalse((root / "INDEX.md").exists())

            # 2. --apply 执行重命名且自动解决重名冲突，同时生成 INDEX.md
            applied = subprocess.run(
                [sys.executable, str(SCRIPT_DIR / "organize_pdfs.py"), str(root), "--apply", "--format", "json"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(applied.returncode, 0, msg=applied.stderr)
            names = sorted(p.name for p in root.glob("*.pdf"))
            self.assertEqual(
                names,
                ["2023_Lin_Duplicate_Paper.pdf", "2023_Lin_Duplicate_Paper_2.pdf"],
            )
            index_file = root / "INDEX.md"
            self.assertTrue(index_file.exists())
            index_text = index_file.read_text(encoding="utf-8")
            self.assertIn("2023_Lin_Duplicate_Paper.pdf", index_text)
            self.assertIn("10.1000/test1", index_text)

    def test_index_only_preserves_original_filenames(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            orig = root / "Zhao2023_Thermal_Analysis.pdf"
            orig.write_bytes(b"%PDF-1.4\n%%EOF\n")

            proc = subprocess.run(
                [sys.executable, str(SCRIPT_DIR / "organize_pdfs.py"), str(root), "--index-only"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            self.assertTrue(orig.exists())
            index_text = (root / "INDEX.md").read_text(encoding="utf-8")
            self.assertIn("Zhao2023_Thermal_Analysis.pdf", index_text)
            self.assertIn("| 2023 | Zhao |", index_text)

    def test_ignores_outline_bookmarks_and_embedded_figure_info(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = Path(tmp) / "Sun2025_Composite_Microstructure.pdf"
            # 模拟真实期刊 PDF：含内嵌插图 InfoDict、书签 /Title (References) 与主文档 Info 对象
            pdf_bytes = (
                b"%PDF-1.7\n"
                b"10 0 obj\n<< /Author (Publisher) /Title (Adobe Illustrator Artwork) >>\nendobj\n"
                b"20 0 obj\n<< /Title (References) /Parent 19 0 R /Dest [1 0 R /XYZ] >>\nendobj\n"
                b"30 0 obj\n<< /CreationDate (D:20250529165116+08'00') /Producer (Acrobat Distiller) >>\nendobj\n"
                b"trailer\n<< /Size 31 /Info 30 0 R >>\n%%EOF\n"
            )
            pdf_path.write_bytes(pdf_bytes)

            meta = organize_pdfs.extract_pdf_metadata(pdf_path)
            self.assertEqual(meta.year, "2025")
            self.assertEqual(meta.first_author, "Sun")
            self.assertEqual(meta.title, "Composite Microstructure")
            name = organize_pdfs.build_target_filename(meta, fallback_stem=pdf_path.stem)
            self.assertEqual(name, "2025_Sun_Composite_Microstructure.pdf")

    def test_incremental_update_picks_latest_info_revision(self) -> None:
        pdf_bytes = (
            b"%PDF-1.7\n"
            b"5 0 obj\n<< /Title (Old Draft Title) /Author (Old Author) /CreationDate (D:20200101) >>\nendobj\n"
            b"trailer\n<< /Size 6 /Info 5 0 R >>\n%%EOF\n"
            b"5 0 obj\n<< /Title (Final Revised Study) /Author (Li, Wei) /CreationDate (D:20250401) >>\nendobj\n"
            b"trailer\n<< /Size 6 /Info 5 0 R >>\n%%EOF\n"
        )
        meta = organize_pdfs.extract_info_dict_metadata(pdf_bytes)
        self.assertEqual(meta.title, "Final Revised Study")
        self.assertEqual(meta.first_author, "Li")
        self.assertEqual(meta.year, "2025")

    def test_xmp_avoids_figure_hijacking_and_large_pdf_truncation(self) -> None:
        # 1. 内嵌插图 XMP（Adobe Illustrator）出现在前面，主文档 XMP 在后面且含 DOI
        fig_xmp = (
            b'<x:xmpmeta xmlns:x="adobe:ns:meta/">'
            b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" '
            b'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/">'
            b'<rdf:Description xmp:CreatorTool="Adobe Illustrator 27.0">'
            b"<dc:title><rdf:Alt><rdf:li>Figure 1 Plot</rdf:li></rdf:Alt></dc:title>"
            b"</rdf:Description></rdf:RDF></x:xmpmeta>"
        )
        paper_xmp = (
            b'<x:xmpmeta xmlns:x="adobe:ns:meta/">'
            b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" '
            b'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            b'xmlns:prism="http://prismstandard.org/namespaces/basic/2.0/">'
            b"<rdf:Description>"
            b"<dc:title><rdf:Alt><rdf:li>Real Journal Article</rdf:li></rdf:Alt></dc:title>"
            b"<dc:creator><rdf:Seq><rdf:li>Chen, Hao</rdf:li></rdf:Seq></dc:creator>"
            b"<prism:coverDate>2024-09-01</prism:coverDate>"
            b"<prism:doi>10.1000/real.2024.99</prism:doi>"
            b"</rdf:Description></rdf:RDF></x:xmpmeta>"
        )
        combined = b"%PDF-1.7\n1 0 obj\n" + fig_xmp + b"\nendobj\n2 0 obj\n" + paper_xmp + b"\nendobj\n%%EOF\n"
        meta = organize_pdfs.extract_xmp_metadata(combined)
        self.assertEqual(meta.title, "Real Journal Article")
        self.assertEqual(meta.first_author, "Chen")
        self.assertEqual(meta.doi, "10.1000/real.2024.99")

        # 2. 通过 Catalog /Root -> /Metadata 精准定位主文档 XMP
        catalog_pdf = (
            b"%PDF-1.7\n"
            b"1 0 obj\n<< /Type /Catalog /Metadata 3 0 R >>\nendobj\n"
            b"2 0 obj\n" + fig_xmp + b"\nendobj\n"
            b"3 0 obj\n<< /Type /Metadata /Subtype /XML >>\nstream\n" + paper_xmp + b"\nendstream\nendobj\n"
            b"trailer\n<< /Root 1 0 R >>\n%%EOF\n"
        )
        meta_cat = organize_pdfs.extract_xmp_metadata(catalog_pdf)
        self.assertEqual(meta_cat.title, "Real Journal Article")

        # 3. 大文件截断：head 末尾含未闭合的 <x:xmpmeta>，tail 含完整合法 <x:xmpmeta>...</x:xmpmeta>
        with tempfile.TemporaryDirectory() as tmp:
            big_pdf = Path(tmp) / "large.pdf"
            head_part = b"%PDF-1.7\n" + (b"A" * 1800) + b"<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF>TRUNC"
            middle_pad = b"B" * 6000
            tail_part = b"\n5 0 obj\n" + paper_xmp + b"\nendobj\n%%EOF\n"
            big_pdf.write_bytes(head_part + middle_pad + tail_part)

            meta_big = organize_pdfs.extract_pdf_metadata(big_pdf, max_scan_bytes=4096)
            self.assertEqual(meta_big.title, "Real Journal Article")
            self.assertEqual(meta_big.first_author, "Chen")
            self.assertEqual(meta_big.doi, "10.1000/real.2024.99")

    def test_info_dict_fallback_handles_angles_in_strings_and_large_dict(self) -> None:
        padding = b"X" * 5000
        pdf_bytes = (
            b"%PDF-1.4\n1 0 obj\n<< "
            b"/Keywords (" + padding + b") "
            b"/Title (Effect of A >> B and C << D \\) Test) "
            b"/Author (Smith, Alice) "
            b"/CreationDate (D:20240701) "
            b">>\nendobj\n%%EOF\n"
        )
        meta = organize_pdfs.extract_info_dict_metadata(pdf_bytes)
        self.assertEqual(meta.title, "Effect of A >> B and C << D ) Test")
        self.assertEqual(meta.first_author, "Smith")
        self.assertEqual(meta.year, "2024")

    def test_custom_index_file_computes_relative_links(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            papers_dir = root / "papers"
            papers_dir.mkdir()
            (papers_dir / "Wu2024_Catalyst.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
            custom_index = root / "docs" / "catalog.md"

            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT_DIR / "organize_pdfs.py"),
                    str(papers_dir),
                    "--index-only",
                    "--index-file",
                    str(custom_index),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            self.assertTrue(custom_index.is_file())
            md = custom_index.read_text(encoding="utf-8")
            self.assertIn("](../papers/Wu2024_Catalyst.pdf)", md)

    def test_case_insensitive_pdf_discovery(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "upper.PDF").write_bytes(b"%PDF-1.4\n%%EOF\n")
            sub = root / "nested"
            sub.mkdir()
            (sub / "mixed.Pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
            (root / "ignore.txt").write_text("not pdf", encoding="utf-8")

            plan_flat = organize_pdfs.plan_organization(root, recursive=False, index_only=True)
            self.assertEqual([item["original_name"] for item in plan_flat], ["upper.PDF"])

            plan_rec = organize_pdfs.plan_organization(root, recursive=True, index_only=True)
            self.assertEqual(sorted(item["original_name"] for item in plan_rec), ["mixed.Pdf", "upper.PDF"])

    def test_windows_reserved_names_case_only_rename_and_duplicate_prefix_stripping(self) -> None:
        # 1. Windows 保留设备名防护
        for reserved in ("CON", "nul", "COM1", "LPT9"):
            meta_res = organize_pdfs.PdfMetadata(title=reserved)
            fname = organize_pdfs.build_target_filename(meta_res, fallback_stem=reserved)
            self.assertEqual(fname.lower(), f"{reserved.lower()}_doc.pdf")

        # 2. 去除重复年份与第一作者前缀
        meta_dup = organize_pdfs.PdfMetadata(
            year="2024",
            first_author="Zhang",
            title="2024__Zhang_Thermal_Stability",
        )
        self.assertEqual(
            organize_pdfs.build_target_filename(meta_dup, fallback_stem="fallback"),
            "2024_Zhang_Thermal_Stability.pdf",
        )

        # 3. 仅大小写变更在 Windows 上也正确识别并完成二阶段安全改名
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            lower_pdf = root / "2024_zhang_study.pdf"
            lower_pdf.write_bytes(
                _make_pdf_with_xmp("Study", "Zhang, Wei", "2024", "10.1000/case1")
            )
            plan = organize_pdfs.plan_organization(root)
            self.assertEqual(len(plan), 1)
            self.assertTrue(plan[0]["will_rename"])
            self.assertEqual(plan[0]["proposed_name"], "2024_Zhang_Study.pdf")

            results = organize_pdfs.execute_plan(plan, apply_rename=True)
            self.assertTrue(results[0]["renamed"])
            actual_names = [p.name for p in root.iterdir() if p.is_file()]
            self.assertEqual(actual_names, ["2024_Zhang_Study.pdf"])

    def test_multi_author_parsing_cn_and_en_comma_distinction(self) -> None:
        self.assertEqual(organize_pdfs._normalize_author_surname("张三、李四、王五"), "张三")
        self.assertEqual(organize_pdfs._normalize_author_surname("陈明，赵华"), "陈明")
        self.assertEqual(organize_pdfs._normalize_author_surname("Zhang, Wei"), "Zhang")
        self.assertEqual(organize_pdfs._normalize_author_surname("John Smith, Jane Doe"), "Smith")
        self.assertEqual(organize_pdfs._normalize_author_surname("Alice Brown, Bob Green, Carl White"), "Brown")

        pdf_bytes = (
            b"%PDF-1.4\n1 0 obj\n<< /Title (Multi Author Study) "
            b"/Author (John Smith & Jane Doe) /CreationDate (D:20240101) >>\nendobj\n%%EOF\n"
        )
        meta = organize_pdfs.extract_info_dict_metadata(pdf_bytes)
        self.assertEqual(meta.authors, ["John Smith", "Jane Doe"])
        self.assertEqual(meta.first_author, "Smith")

        pdf_single = (
            b"%PDF-1.4\n1 0 obj\n<< /Title (Single Author) "
            b"/Author (Zhang, Wei) /CreationDate (D:20240101) >>\nendobj\n%%EOF\n"
        )
        meta_single = organize_pdfs.extract_info_dict_metadata(pdf_single)
        self.assertEqual(meta_single.authors, ["Zhang, Wei"])
        self.assertEqual(meta_single.first_author, "Zhang")

    def test_utf8_bom_doi_cleanup_and_markdown_link_escaping(self) -> None:
        bom_title = b"\xef\xbb\xbf" + "碳捕集研究".encode("utf-8")
        pdf_bytes = (
            b"%PDF-1.4\n1 0 obj\n<< /Title ("
            + bom_title
            + b") /Author (Lin, Tao) /Subject (DOI: 10.1002/(SICI)1097-0258(1998)1.) "
            b"/CreationDate (D:20240201) >>\nendobj\n%%EOF\n"
        )
        meta = organize_pdfs.extract_info_dict_metadata(pdf_bytes)
        self.assertEqual(meta.title, "碳捕集研究")
        self.assertNotIn("\ufeff", meta.title)
        self.assertEqual(meta.doi, "10.1002/(SICI)1097-0258(1998)1")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            tricky_pdf = root / "doc_[v1].pdf"
            tricky_pdf.write_bytes(b"%PDF-1.4\n%%EOF\n")
            items = [
                {
                    "final_path": str(tricky_pdf),
                    "final_name": "doc_[v1].pdf",
                    "size_kb": 1.0,
                    "metadata": {
                        "year": "2024",
                        "first_author": "Lin",
                        "title": "A | B [Test]",
                        "doi": "10.1002/(SICI)1097-0258(1998)1.",
                        "source": "info_dict",
                    },
                }
            ]
            md = organize_pdfs.render_index_markdown(root, items)
            self.assertIn(r"[doc_\[v1\].pdf](", md)
            self.assertIn(r"A \| B [Test]", md)
            self.assertIn("https://doi.org/10.1002/%28SICI%291097-0258%281998%291)", md)

    def test_apply_is_fault_tolerant_when_one_file_is_locked(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            p1 = root / "a_locked.pdf"
            p2 = root / "b_ok.pdf"
            p1.write_bytes(_make_pdf_with_xmp("Locked Paper", "Wang, Lei", "2024", "10.1000/lock1"))
            p2.write_bytes(_make_pdf_with_xmp("Normal Paper", "Zhao, Ming", "2024", "10.1000/ok2"))

            orig_rename = Path.rename

            def _flaky_rename(self_path: Path, target: Path):
                if self_path.name == "a_locked.pdf":
                    raise PermissionError("file is locked by another process")
                return orig_rename(self_path, target)

            buf = io.StringIO()
            with mock.patch.object(Path, "rename", _flaky_rename), contextlib.redirect_stdout(buf):
                exit_code = organize_pdfs.main([str(root), "--apply", "--format", "json"])

            self.assertEqual(exit_code, 1)
            payload = json.loads(buf.getvalue())
            self.assertEqual(payload["failed_count"], 1)
            self.assertTrue(p1.exists(), "锁定文件失败后应保留原路径")
            self.assertTrue((root / "2024_Zhao_Normal_Paper.pdf").exists(), "其余未锁定文件应继续完成重命名")
            index_md = (root / "INDEX.md").read_text(encoding="utf-8")
            self.assertIn("a_locked.pdf", index_md)
            self.assertIn("2024_Zhao_Normal_Paper.pdf", index_md)


if __name__ == "__main__":
    unittest.main()
