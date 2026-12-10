"""auto_data_report.py 单元测试。"""

from __future__ import annotations

import hashlib
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from auto_data_report import (  # noqa: E402
    audit_and_profile_dataset,
    compare_datasets,
    compute_sha256,
    load_tabular_raw,
    parse_scan_specs,
    run_pipeline,
)


def _create_minimal_xlsx(path: Path) -> None:
    """用标准库构造最小合法 .xlsx 文件用于测试零依赖读取。"""
    shared_strings = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t>样本号</t></si>
  <si><t>流动度_mm</t></si>
  <si><t>抗压强度_MPa</t></si>
  <si><t>E1</t></si>
</sst>"""
    sheet1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1" t="s"><v>2</v></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>3</v></c>
      <c r="B2"><v>412</v></c>
      <c r="C2"><v>38.5</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>E2</t></is></c>
      <c r="B3"><v>425</v></c>
      <c r="C3"><v>40.2</v></c>
    </row>
  </sheetData>
</worksheet>"""
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/sharedStrings.xml", shared_strings)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1)


class TestAutoDataReport(unittest.TestCase):
    def test_audit_detects_anomalies_and_keeps_source_readonly(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "lab_sample.csv"
            csv_path.write_text(
                "序号,配比系数,流动度_mm,抗压强度_MPa,抗折强度_MPa\n"
                "1,0.30,360,32.1,4.8\n"
                "2,0.30,385,34.5,5.1\n"
                "3,0.30,>400,37.4,5.3\n"
                "4,0.30,370,350.0,5.0\n"
                "5,0.30,375,33.2,4.9\n"
                "6,0.30,未测,31.8,4.7\n"
                "6,0.30,未测,31.8,4.7\n",
                encoding="utf-8-sig",
            )
            before_sha = compute_sha256(csv_path)
            metrics, df = audit_and_profile_dataset(csv_path, ratio_threshold=5.0)
            after_sha = compute_sha256(csv_path)

            self.assertEqual(before_sha, after_sha)
            self.assertEqual(metrics["total_rows"], 7)
            self.assertEqual(len(metrics["duplicate_rows"]), 1)

            col_map = {c["column"]: c for c in metrics["columns"]}
            self.assertEqual(len(col_map["流动度_mm"]["censored_values"]), 1)
            self.assertEqual(len(col_map["流动度_mm"]["non_numeric_anomalies"]), 2)
            self.assertEqual(len(col_map["抗压强度_MPa"]["magnitude_outliers"]), 1)
            self.assertEqual(col_map["抗压强度_MPa"]["magnitude_outliers"][0]["value"], 350.0)
            self.assertEqual(len(df), 7)

    def test_zero_dependency_xlsx_loader(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp) / "mini.xlsx"
            _create_minimal_xlsx(xlsx_path)
            cols, rows = load_tabular_raw(xlsx_path)
            self.assertEqual(cols, ["样本号", "流动度_mm", "抗压强度_MPa"])
            self.assertEqual(len(rows), 2)
            self.assertEqual(rows[0]["样本号"], "E1")
            self.assertEqual(rows[1]["抗压强度_MPa"], "40.2")

    def test_pipeline_dry_run_and_incremental_change_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inbox = root / "automation" / "data_inbox"
            inbox.mkdir(parents=True)
            out_dir = root / "automation" / "reports"

            sample_csv = inbox / "batch_01.csv"
            sample_csv.write_text(
                "编号,掺量_g,流动度_mm,抗压_MPa,抗折_MPa\n"
                "1,10,350,28.1,4.2\n"
                "2,20,365,30.5,4.5\n"
                "3,30,382,33.4,4.9\n"
                "4,40,398,36.2,5.3\n"
                "5,50,415,38.9,5.8\n"
                "6,60,422,39.4,5.9\n",
                encoding="utf-8-sig",
            )

            # 1. dry-run 不应写入任何报告或状态文件
            dry_res = run_pipeline(root=root, output_dir=out_dir, dry_run=True)
            self.assertEqual(len(dry_res["processed"]), 1)
            self.assertFalse(out_dir.exists())

            # 2. 首次增量运行应生成 4 张 PNG 图、summary.md、metrics.json 与 INDEX.md
            first_res = run_pipeline(root=root, output_dir=out_dir, only_changed=True)
            self.assertEqual(len(first_res["failed"]), 0)
            self.assertEqual(len(first_res["processed"]), 1)
            proc = first_res["processed"][0]
            self.assertEqual(proc["figures_count"], 4)
            self.assertTrue(Path(proc["summary_path"]).is_file())
            self.assertTrue(Path(first_res["index_path"]).is_file())

            for fig_p in proc["figure_paths"]:
                p = Path(fig_p)
                self.assertTrue(p.is_file())
                raw_bytes = p.read_bytes()
                self.assertGreater(len(raw_bytes), 10000)
                self.assertTrue(raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"))

            # 3. 内容未变更时，二次增量运行应跳过
            second_res = run_pipeline(root=root, output_dir=out_dir, only_changed=True)
            self.assertEqual(len(second_res["processed"]), 0)
            self.assertEqual(len(second_res["skipped"]), 1)

            # 4. 追加新数据后，增量运行应重新识别为“已变更”并刷新报告
            with sample_csv.open("a", encoding="utf-8-sig") as f:
                f.write("7,70,430,41.0,6.2\n")
            third_res = run_pipeline(root=root, output_dir=out_dir, only_changed=True)
            self.assertEqual(len(third_res["processed"]), 1)
            self.assertEqual(third_res["processed"][0]["status"], "已变更")
            self.assertEqual(third_res["processed"][0]["rows"], 7)

            # 5. 验证原文件哈希与内容未被篡改
            expected_sha = hashlib.sha256(sample_csv.read_bytes()).hexdigest()
            self.assertEqual(compute_sha256(sample_csv), expected_sha)

    def test_single_table_group_comparison_chart(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inbox = root / "automation" / "data_inbox"
            inbox.mkdir(parents=True)
            out_dir = root / "automation" / "reports"

            grouped_csv = inbox / "admixture_groups.csv"
            grouped_csv.write_text(
                "编号,添加剂组别,流动度_mm,24h抗压强度_MPa,24h抗折强度_MPa\n"
                "1,配方A,410,36.8,5.4\n"
                "2,配方A,420,37.5,5.6\n"
                "3,配方A,405,35.9,5.2\n"
                "4,配方B,380,31.2,4.9\n"
                "5,配方B,390,32.4,5.1\n"
                "6,配方B,375,30.5,4.8\n"
                "7,对照组,340,24.1,3.9\n"
                "8,对照组,350,25.3,4.1\n",
                encoding="utf-8-sig",
            )

            res = run_pipeline(root=root, output_dir=out_dir, only_changed=True)
            self.assertEqual(len(res["failed"]), 0)
            self.assertEqual(len(res["processed"]), 1)
            proc = res["processed"][0]
            self.assertEqual(proc["figures_count"], 5)

            fig5 = Path(proc["summary_path"]).parent / "figures" / "fig05_group_comparison.png"
            self.assertTrue(fig5.is_file())
            self.assertTrue(fig5.read_bytes().startswith(b"\x89PNG\r\n\x1a\n"))

            summary_text = Path(proc["summary_path"]).read_text(encoding="utf-8")
            self.assertIn("分组对比统计摘要（分组列：`添加剂组别`）", summary_text)
            self.assertIn("fig05_group_comparison.png", summary_text)

    def test_ab_two_table_comparison_mode(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            inbox = root / "automation" / "data_inbox"
            inbox.mkdir(parents=True)
            out_dir = root / "automation" / "reports"

            file_a = inbox / "batch_old.csv"
            file_b = inbox / "batch_new.csv"
            file_a.write_text(
                "编号,流动度_mm,24h抗压_MPa,24h抗折_MPa\n"
                "1,350,28.0,4.1\n"
                "2,360,30.0,4.3\n"
                "3,355,29.0,4.2\n"
                "4,365,31.0,4.4\n",
                encoding="utf-8-sig",
            )
            file_b.write_text(
                "编号,流动度_mm,24h抗压_MPa,24h抗折_MPa\n"
                "1,415,37.0,5.4\n"
                "2,425,39.0,5.8\n"
                "3,420,38.0,5.6\n"
                "4,430,40.0,5.9\n",
                encoding="utf-8-sig",
            )

            comp_res = compare_datasets(
                root=root,
                file_a=file_a,
                file_b=file_b,
                output_dir=out_dir,
                label_a="历史基线",
                label_b="新批次验证",
            )
            self.assertEqual(comp_res["shared_metrics_count"], 3)
            self.assertEqual(comp_res["figures_count"], 3)
            self.assertTrue(Path(comp_res["summary_path"]).is_file())
            self.assertTrue(Path(comp_res["index_path"]).is_file())

            for fig_p in comp_res["figure_paths"]:
                p = Path(fig_p)
                self.assertTrue(p.is_file())
                self.assertGreater(p.stat().st_size, 10000)
                self.assertTrue(p.read_bytes().startswith(b"\x89PNG\r\n\x1a\n"))

            summary_md = Path(comp_res["summary_path"]).read_text(encoding="utf-8")
            self.assertIn("历史基线 vs 新批次验证", summary_md)
            self.assertIn("24h抗压_MPa", summary_md)
            index_md = Path(comp_res["index_path"]).read_text(encoding="utf-8")
            self.assertIn("双表 A/B 对比报告", index_md)

    def test_custom_scan_specs_and_cli_parsing(self) -> None:
        parsed = parse_scan_specs(["custom/raw=定制原始库", "custom/extra"])
        self.assertEqual(parsed, [("custom/raw", "定制原始库"), ("custom/extra", "extra")])

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            custom_dir = root / "custom" / "raw"
            custom_dir.mkdir(parents=True)
            out_dir = root / "reports"
            (custom_dir / "exp.csv").write_text(
                "序号,温度_C,收率_pct\n1,20,82.1\n2,25,85.4\n3,30,88.0\n",
                encoding="utf-8-sig",
            )
            res = run_pipeline(
                root=root,
                output_dir=out_dir,
                scan_specs=parsed,
                dry_run=True,
            )
            self.assertEqual(res["discovered_count"], 1)
            self.assertEqual(res["processed"][0]["source_label"], "定制原始库")


if __name__ == "__main__":
    unittest.main()
