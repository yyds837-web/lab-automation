"""auto_data_report.py 单元测试。"""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import matplotlib.axes
import numpy as np

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from auto_data_report import (  # noqa: E402
    audit_and_profile_dataset,
    compare_datasets,
    compute_sha256,
    detect_workspace_root,
    generate_charts,
    generate_group_comparison_chart,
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

    def test_duplicate_and_blank_csv_tsv_headers_do_not_crash(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "dup_headers.csv"
            csv_path.write_text(
                "编号,抗压强度,,抗压强度,抗压强度_2\n"
                "1,30.0,10.0,40.0,50.0\n"
                "2,32.0,12.0,43.0,54.0\n"
                "3,35.0,14.0,46.0,58.0\n"
                "4,38.0,16.0,49.0,62.0\n"
                "5,41.0,18.0,52.0,66.0\n",
                encoding="utf-8-sig",
            )
            cols, rows = load_tabular_raw(csv_path)
            self.assertEqual(cols, ["编号", "抗压强度", "col_3", "抗压强度_2", "抗压强度_2_2"])
            self.assertEqual(rows[0]["抗压强度"], "30.0")
            self.assertEqual(rows[0]["抗压强度_2"], "40.0")
            self.assertEqual(rows[0]["抗压强度_2_2"], "50.0")

            metrics, df = audit_and_profile_dataset(csv_path)
            self.assertEqual(metrics["total_columns"], 5)
            self.assertGreater(len(metrics["top_correlations"]), 0)
            self.assertEqual(list(df.columns), cols)

            tsv_path = Path(tmp) / "dup_headers.tsv"
            tsv_path.write_text(
                "A\t\tA\n1\t2\t3\n4\t5\t6\n7\t8\t9\n10\t11\t12\n",
                encoding="utf-8",
            )
            tsv_cols, tsv_rows = load_tabular_raw(tsv_path)
            self.assertEqual(tsv_cols, ["A", "col_2", "A_2"])
            self.assertEqual(tsv_rows[0]["A_2"], "3")

    def test_xlsx_parser_workbook_rels_phonetic_empty_rows_and_numeric_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 1. workbook.xml + workbook.xml.rels + 大小写不敏感 + <rPh> 跳过 + 空样式行跳过
            xlsx1 = Path(tmp) / "complex.xlsx"
            wb_xml = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="RealFirst" sheetId="2" r:id="rId2"/>
    <sheet name="Other" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""
            rels_xml = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Target="/xl/worksheets/Sheet3.xml"/>
</Relationships>"""
            ss_xml = """<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <si><t>抗压强度</t><rPh sb="0" eb="4"><t>KANGYA</t></rPh></si>
  <si><r><t>试样</t></r><r><t>编号</t></r><rPh sb="0" eb="4"><t>SHIYANG</t></rPh></si>
</sst>"""
            sheet1_decoy = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Decoy</t></is></c></row></sheetData>
</worksheet>"""
            sheet3_real = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="1"/><c r="Z1" s="1"/></row>
    <row r="2">
      <c r="A2" t="s"><v>1</v></c>
      <c r="B2" t="s"><v>0</v></c>
      <c r="H2" s="2"/>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>S1</t><rPh sb="0" eb="2"><t>ESUWAN</t></rPh></is></c>
      <c r="B3"><v>42.5</v></c>
      <c r="K3" s="3"/>
    </row>
  </sheetData>
</worksheet>"""
            with zipfile.ZipFile(xlsx1, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("XL/Workbook.xml", wb_xml)
                zf.writestr("xl/_rels/WORKBOOK.xml.rels", rels_xml)
                zf.writestr("XL/SharedStrings.XML", ss_xml)
                zf.writestr("xl/worksheets/sheet1.xml", sheet1_decoy)
                zf.writestr("xl/worksheets/Sheet3.xml", sheet3_real)

            cols, rows = load_tabular_raw(xlsx1)
            self.assertEqual(cols, ["试样编号", "抗压强度"])
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["试样编号"], "S1")
            self.assertEqual(rows[0]["抗压强度"], "42.5")

            # 2. 无 workbook.xml 回退：sheet2.xml 应排在 sheet10.xml 之前（数值排序 + 大小写不敏感）
            xlsx2 = Path(tmp) / "fallback_order.xlsx"
            sheet2_xml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>SheetTwoCol</t></is></c></row>
    <row r="2"><c r="A2"><v>2</v></c></row>
  </sheetData>
</worksheet>"""
            sheet10_xml = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>SheetTenCol</t></is></c></row>
    <row r="2"><c r="A2"><v>10</v></c></row>
  </sheetData>
</worksheet>"""
            with zipfile.ZipFile(xlsx2, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("xl/worksheets/sheet10.xml", sheet10_xml)
                zf.writestr("XL/WORKSHEETS/Sheet2.XML", sheet2_xml)

            cols2, rows2 = load_tabular_raw(xlsx2)
            self.assertEqual(cols2, ["SheetTwoCol"])
            self.assertEqual(rows2[0]["SheetTwoCol"], "2")

    def test_ab_comp_slug_hash_prevents_long_filename_collision(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out_dir = root / "reports"
            a1 = root / "very_long_experiment_prefix_2026_batch_alpha.csv"
            b1 = root / "very_long_experiment_prefix_2026_batch_beta_one.csv"
            b2 = root / "very_long_experiment_prefix_2026_batch_beta_two.csv"
            payload_a = "编号,强度_MPa\n1,30\n2,31\n3,32\n"
            payload_b1 = "编号,强度_MPa\n1,40\n2,41\n3,42\n"
            payload_b2 = "编号,强度_MPa\n1,50\n2,51\n3,52\n"
            a1.write_text(payload_a, encoding="utf-8")
            b1.write_text(payload_b1, encoding="utf-8")
            b2.write_text(payload_b2, encoding="utf-8")

            r1 = compare_datasets(root=root, file_a=a1, file_b=b1, output_dir=out_dir)
            r2 = compare_datasets(root=root, file_a=a1, file_b=b2, output_dir=out_dir)
            self.assertNotEqual(r1["comp_slug"], r2["comp_slug"])
            self.assertNotEqual(r1["summary_path"], r2["summary_path"])
            self.assertTrue(Path(r1["summary_path"]).is_file())
            self.assertTrue(Path(r2["summary_path"]).is_file())

    def test_barh_uses_numeric_positions_for_truncated_duplicate_labels(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            csv_a = root / "long_a.csv"
            csv_b = root / "long_b.csv"
            c1 = "extremely_long_shared_prefix_metric_alpha"
            c2 = "extremely_long_shared_prefix_metric_beta"
            c3 = "extremely_long_shared_prefix_metric_gamma"
            csv_a.write_text(
                f"编号,{c1},{c2},{c3}\n"
                "1,10,20,30\n2,12,24,36\n3,15,28,42\n4,18,32,48\n",
                encoding="utf-8",
            )
            csv_b.write_text(
                f"编号,{c1},{c2},{c3}\n"
                "1,20,25,33\n2,22,29,39\n3,25,33,45\n4,28,37,51\n",
                encoding="utf-8",
            )

            recorded_y: list[list[float]] = []
            orig_barh = matplotlib.axes.Axes.barh

            def _spy_barh(self_ax, y, width, *args, **kwargs):
                recorded_y.append(list(y))
                return orig_barh(self_ax, y, width, *args, **kwargs)

            with mock.patch.object(matplotlib.axes.Axes, "barh", _spy_barh):
                metrics, df = audit_and_profile_dataset(csv_a)
                generate_charts(metrics, df, root / "figs", "long_a")
                compare_datasets(root=root, file_a=csv_a, file_b=csv_b, output_dir=root / "cmp")

            self.assertGreaterEqual(len(recorded_y), 3)
            for ys in recorded_y:
                self.assertTrue(all(isinstance(v, (int, float, np.integer, np.floating)) for v in ys))
                self.assertEqual(len(ys), len(set(ys)))

    def test_all_negative_bar_charts_preserve_zero_baseline_and_label_placement(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            group_summary = {
                "group_column": "组别",
                "groups_order": ["A", "B"],
                "metrics": [
                    {
                        "metric": "自由收缩率_pct",
                        "groups": [
                            {"group": "A", "count": 4, "mean": -12.5, "std": 1.2, "median": -12.4},
                            {"group": "B", "count": 4, "mean": -18.0, "std": 1.5, "median": -18.1},
                        ],
                    }
                ],
            }
            ylims: list[tuple[float, float]] = []
            text_calls: list[dict[str, object]] = []
            orig_set_ylim = matplotlib.axes.Axes.set_ylim
            orig_text = matplotlib.axes.Axes.text

            def _spy_ylim(self_ax, bottom=None, top=None, *args, **kwargs):
                if isinstance(bottom, (int, float)) and isinstance(top, (int, float)):
                    ylims.append((float(bottom), float(top)))
                return orig_set_ylim(self_ax, bottom, top, *args, **kwargs)

            def _spy_text(self_ax, x, y, s, *args, **kwargs):
                text_calls.append({"y": float(y), "s": str(s), "va": kwargs.get("va")})
                return orig_text(self_ax, x, y, s, *args, **kwargs)

            fa = root / "neg_a.csv"
            fb = root / "neg_b.csv"
            fa.write_text("编号,收缩_pct\n1,-10.0\n2,-11.0\n3,-12.0\n", encoding="utf-8")
            fb.write_text("编号,收缩_pct\n1,-20.0\n2,-22.0\n3,-24.0\n", encoding="utf-8")

            with (
                mock.patch.object(matplotlib.axes.Axes, "set_ylim", _spy_ylim),
                mock.patch.object(matplotlib.axes.Axes, "text", _spy_text),
            ):
                generate_group_comparison_chart(group_summary, root / "gfigs", "neg")
                compare_datasets(root=root, file_a=fa, file_b=fb, output_dir=root / "cmp_neg")

            self.assertGreaterEqual(len(ylims), 2)
            for low, high in ylims:
                self.assertGreaterEqual(high, 0.0, "全负值柱状图必须包含 y=0 基线")
                self.assertLess(low, -19.5, "全负值柱状图底部需留足误差棒与标签空间")

            neg_bar_labels = [t for t in text_calls if "(n=" in str(t["s"])]
            self.assertEqual(len(neg_bar_labels), 4)
            for lbl in neg_bar_labels:
                self.assertEqual(lbl["va"], "top")

    def test_compare_dry_run_mode_writes_nothing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            fa = root / "base.csv"
            fb = root / "new.csv"
            out_dir = root / "reports"
            fa.write_text("编号,强度_MPa\n1,30\n2,32\n3,34\n", encoding="utf-8")
            fb.write_text("编号,强度_MPa\n1,40\n2,42\n3,44\n", encoding="utf-8")

            res = compare_datasets(root=root, file_a=fa, file_b=fb, output_dir=out_dir, dry_run=True)
            self.assertTrue(res["dry_run"])
            self.assertEqual(res["shared_metrics_count"], 1)
            self.assertEqual(res["figures_count"], 0)
            self.assertIsNone(res["summary_path"])
            self.assertFalse(out_dir.exists())

            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT_DIR / "auto_data_report.py"),
                    "--root",
                    str(root),
                    "--output-dir",
                    str(out_dir),
                    "--compare",
                    str(fa),
                    str(fb),
                    "--dry-run",
                    "--format",
                    "json",
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertTrue(payload["dry_run"])
            self.assertEqual(payload["shared_metrics_count"], 1)
            self.assertFalse(out_dir.exists())

    def test_scan_dir_handles_equals_sign_in_directory_name(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            eq_dir = root / "data" / "pH=7_batch"
            eq_dir.mkdir(parents=True)

            parsed = parse_scan_specs(
                ["data/pH=7_batch", "data/pH=7_batch=中性批次"],
                root=root,
            )
            self.assertEqual(
                parsed,
                [
                    ("data/pH=7_batch", "pH=7_batch"),
                    ("data/pH=7_batch", "中性批次"),
                ],
            )

    def test_detect_workspace_root_prefers_cwd_over_script_parents(self) -> None:
        orig_cwd = Path.cwd()
        with tempfile.TemporaryDirectory() as tmp:
            plain_dir = Path(tmp).resolve() / "plain_workspace"
            plain_dir.mkdir()
            marked_root = Path(tmp).resolve() / "marked_repo"
            marked_sub = marked_root / "sub" / "nested"
            marked_sub.mkdir(parents=True)
            (marked_root / "pyproject.toml").write_text("[project]\nname='demo'\n", encoding="utf-8")

            try:
                os.chdir(plain_dir)
                self.assertEqual(detect_workspace_root(), plain_dir)

                os.chdir(marked_sub)
                self.assertEqual(detect_workspace_root(), marked_root)
            finally:
                os.chdir(orig_cwd)

    def test_compare_keeps_constant_control_small_n_and_top_abs_pct_changes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out_dir = root / "reports"
            # 1) 单侧常数对照组 + 小样本 n=2 保留；纯 0/1 二值与双侧同常数排除
            fa = root / "ctrl.csv"
            fb = root / "treat.csv"
            fa.write_text(
                "编号,ctrl_const,small_n2,same_const,is_valid\n"
                "1,30,10,50,0\n"
                "2,30,12,50,1\n"
                "3,30,,50,1\n",
                encoding="utf-8",
            )
            fb.write_text(
                "编号,ctrl_const,small_n2,same_const,is_valid\n"
                "1,45,20,50,1\n"
                "2,46,22,50,0\n"
                "3,47,,50,1\n",
                encoding="utf-8",
            )
            preview = compare_datasets(root=root, file_a=fa, file_b=fb, output_dir=out_dir, dry_run=True)
            kept = {r["metric"] for r in preview["comparison_rows"]}
            self.assertIn("ctrl_const", kept)
            self.assertIn("small_n2", kept)
            self.assertNotIn("same_const", kept)
            self.assertNotIn("is_valid", kept)

            # 2) 20 个指标：16 个小负变化 (-1%..-16%) + 4 个大正增益 (+50%..+200%)，发散条形图不得丢弃大正增益
            headers = ["编号"] + [f"m_neg_{i:02d}" for i in range(1, 17)] + [f"m_pos_{i:02d}" for i in range(1, 5)]
            rows_a = [",".join(headers)]
            rows_b = [",".join(headers)]
            for r_idx in range(1, 5):
                vals_a = [str(r_idx)] + [str(100.0 + r_idx * 0.1) for _ in range(20)]
                vals_b = [str(r_idx)]
                for i in range(1, 17):
                    vals_b.append(f"{(100.0 + r_idx * 0.1) * (1.0 - i * 0.01):.4f}")
                for i in range(1, 5):
                    vals_b.append(f"{(100.0 + r_idx * 0.1) * (1.0 + i * 0.5):.4f}")
                rows_a.append(",".join(vals_a))
                rows_b.append(",".join(vals_b))

            f20_a = root / "m20_a.csv"
            f20_b = root / "m20_b.csv"
            f20_a.write_text("\n".join(rows_a) + "\n", encoding="utf-8")
            f20_b.write_text("\n".join(rows_b) + "\n", encoding="utf-8")

            plotted_widths: list[list[float]] = []
            orig_barh = matplotlib.axes.Axes.barh

            def _spy_barh(self_ax, y, width, *args, **kwargs):
                plotted_widths.append([float(v) for v in width])
                return orig_barh(self_ax, y, width, *args, **kwargs)

            with mock.patch.object(matplotlib.axes.Axes, "barh", _spy_barh):
                compare_datasets(root=root, file_a=f20_a, file_b=f20_b, output_dir=out_dir)

            self.assertEqual(len(plotted_widths), 1)
            self.assertEqual(len(plotted_widths[0]), 16)
            self.assertGreater(max(plotted_widths[0]), 150.0, "发散条形图必须保留大正增幅指标")

    def test_markdown_table_escaping_and_polyfit_lin_alg_guard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out_dir = root / "reports"
            inbox = root / "automation" / "data_inbox"
            inbox.mkdir(parents=True)
            tricky = inbox / "pipe_table.csv"
            tricky.write_text(
                '"编号","组|别","强度|A\n(MPa)","流动|B"\n'
                '"1","A|组",30.0,350.0\n'
                '"2","A|组",32.0,365.0\n'
                '"3","B|组",36.0,390.0\n'
                '"4","B|组",38.0,405.0\n'
                '"5","B|组",40.0,420.0\n',
                encoding="utf-8-sig",
            )

            with mock.patch.object(np, "polyfit", side_effect=np.linalg.LinAlgError("SVD did not converge")):
                res = run_pipeline(root=root, output_dir=out_dir, only_changed=True)

            self.assertEqual(len(res["failed"]), 0)
            self.assertEqual(len(res["processed"]), 1)
            summary_md = Path(res["processed"][0]["summary_path"]).read_text(encoding="utf-8")
            self.assertIn("强度\\|A (MPa)", summary_md)
            self.assertIn("A\\|组", summary_md)
            fig4 = Path(res["processed"][0]["summary_path"]).parent / "figures" / "fig04_key_relationships.png"
            self.assertTrue(fig4.is_file())

            cmp_res = compare_datasets(
                root=root,
                file_a=tricky,
                file_b=tricky,
                output_dir=out_dir,
                label_a="基线|A",
                label_b="新批次|B",
            )
            cmp_md = Path(cmp_res["summary_path"]).read_text(encoding="utf-8")
            self.assertIn("基线\\|A", cmp_md)
            self.assertIn("强度\\|A (MPa)", cmp_md)
            idx_md = Path(cmp_res["index_path"]).read_text(encoding="utf-8")
            self.assertIn("基线\\|A", idx_md)


if __name__ == "__main__":
    unittest.main()
