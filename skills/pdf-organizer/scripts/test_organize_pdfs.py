"""organize_pdfs.py 单元测试。"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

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


if __name__ == "__main__":
    unittest.main()
