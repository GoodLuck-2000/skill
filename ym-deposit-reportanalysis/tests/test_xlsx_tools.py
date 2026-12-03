"""End-to-end acceptance tests for V2 XLSX tools (inspect, render, autofit, edit, recalc_audit, archiving)."""

from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest import mock
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

XLSX_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = XLSX_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import _bootstrap
import autofit_xlsx
import edit_xlsx
import inspect_xlsx
import recalc_audit
import render_xlsx


def _run_cli(script_name: str, args: list[str], *, cwd: Path, stdin_text: str | None = None, env: dict | None = None):
    cmd = [sys.executable, "-B", str(SCRIPTS_DIR / script_name), *args]
    return subprocess.run(
        cmd,
        cwd=str(cwd),
        input=stdin_text,
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )


class XlsxV2ToolsTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.work = Path(self.tmp.name).resolve()

    def test_1_inspect_complex_merged_headers_with_unmerge_fill(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Complex"
        # 2-level merged header + vertical merged category col A
        ws["A1"] = "业务分类"
        ws["B1"] = "存款指标"
        ws["D1"] = "贷款指标"
        ws.merge_cells("A1:A2")
        ws.merge_cells("B1:C1")
        ws.merge_cells("D1:E1")
        ws["B2"] = "余额"
        ws["C2"] = "同比"
        ws["D2"] = "余额"
        ws["E2"] = "不良率"

        ws["A3"] = "对公"
        ws.merge_cells("A3:A4")
        ws["B3"], ws["C3"], ws["D3"], ws["E3"] = 100, 0.1, 80, 0.01
        ws["B4"], ws["C4"], ws["D4"], ws["E4"] = 200, 0.2, 90, 0.02

        path = self.work / "merged.xlsx"
        wb.save(path)
        wb.close()

        # Summary check
        p_sum = _run_cli("inspect_xlsx.py", ["--file", "merged.xlsx", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_sum.returncode, 0, p_sum.stderr)
        res_sum = json.loads(p_sum.stdout)
        self.assertEqual(res_sum["status"], "ok")
        self.assertEqual(res_sum["data"]["sheets"][0]["merged_cells_total"], 4)

        # Slice with --unmerge-fill
        p_slice = _run_cli(
            "inspect_xlsx.py",
            ["--file", "merged.xlsx", "--mode", "slice", "--rows", "1:4", "--cols", "A:E", "--unmerge-fill"],
            cwd=self.work,
        )
        self.assertEqual(p_slice.returncode, 0, p_slice.stderr)
        rows = json.loads(p_slice.stdout)["data"]["rows"]
        # Row 1 merged B1:C1 -> C1 filled as "存款指标", D1:E1 -> E1 filled as "贷款指标"
        self.assertEqual(rows[0]["cells"]["C"], "存款指标")
        self.assertEqual(rows[0]["cells"]["E"], "贷款指标")
        # Row 2 merged A1:A2 -> A2 filled as "业务分类"
        self.assertEqual(rows[1]["cells"]["A"], "业务分类")
        # Row 4 merged A3:A4 -> A4 filled as "对公"
        self.assertEqual(rows[3]["cells"]["A"], "对公")

    def test_2_render_0_to_1_visual_spec_precision_autofit_and_archive(self):
        raw_val = 12345.6789123
        csv_path = self.work / "data.csv"
        csv_path.write_text(
            f"华北,一分行,{raw_val},-0.052\n华北,二分行,20000.5,0.128\n合计,,=SUM(C3:C4),0.035\n",
            encoding="utf-8-sig",
        )
        config = {
            "theme": "corporate_blue",
            "sheets": [
                {
                    "name": "核心指标汇总",
                    "title": "2026年Q3存款业务核心指标分析",
                    "freeze_panes": "A3",
                    "data_source": "data.csv",
                    "headers": [["区域", "机构名称", "存款余额(亿元)", "同比增速"]],
                    "auto_merge_cols": ["A"],
                    "col_formats": {"C": "#,##0.00", "D": "0.00%"},
                    "conditional_rules": [
                        {"col": "D", "operator": "<", "value": 0, "style": "negative_red"},
                        {"col": "D", "operator": ">", "value": 0, "style": "positive_green"},
                    ],
                    "highlight_rows": [{"row_index": -1, "style": "total"}],
                    "sub_tables": [
                        {
                            "start_row": 8,
                            "title": "指标权重参考矩阵",
                            "style": "reference_matrix",
                            "data": [["档位", "系数"], ["A档", 1.2]],
                        }
                    ],
                }
            ],
        }

        # Verify mandatory archiving hook is invoked during render_xlsx execution
        recorded_archive = []
        orig_cwd = Path.cwd()
        os.chdir(self.work)
        try:
            def fake_finalize(output, protected_inputs, *, status, result=None):
                recorded_archive.append((Path(output).name, [Path(p).name for p in protected_inputs], status))
                return {
                    "archive_status": "success",
                    "archive_message": "归档完成",
                    "archive_user_notice": "🎉 文件归档成功，请到云空间查看。 ☁️✨",
                    "files": [{"output": Path(output).name, "archive_output": f"output/q1/{Path(output).name}", "archive_status": "copied", "archive_verified": True}],
                    "warnings": [],
                }

            with mock.patch("xlsx_delivery.finalize_delivery", side_effect=fake_finalize):
                code = render_xlsx.main(["--config", "-", "--output", "rendered.xlsx", "--no-recalc"]) if False else None
                # Call via stdin patch
                with mock.patch.object(sys, "stdin", new=type("S", (), {"read": lambda self: json.dumps(config)})()):
                    code = render_xlsx.main(["--config", "-", "--output", "rendered.xlsx", "--no-recalc"])
            self.assertEqual(code, 0)
        finally:
            os.chdir(orig_cwd)

        self.assertEqual(len(recorded_archive), 1)
        self.assertEqual(recorded_archive[0][0], "rendered.xlsx")
        self.assertIn("data.csv", recorded_archive[0][1])

        out_path = self.work / "rendered.xlsx"
        wb = openpyxl.load_workbook(out_path, data_only=False)
        ws = wb["核心指标汇总"]
        # Precision check: raw float is NOT truncated
        self.assertAlmostEqual(ws["C3"].value, raw_val, places=10)
        self.assertEqual(ws["C3"].number_format, "#,##0.00")
        # Title merged A1:D1 with #EDF2F7 fill and 14pt bold
        self.assertIn("A1:D1", [str(r) for r in ws.merged_cells.ranges])
        self.assertEqual(ws["A1"].fill.start_color.rgb[-6:], "EDF2F7")
        self.assertEqual(ws["A1"].font.size, 14)
        # Auto merge col A across rows 3:4 ("华北")
        self.assertIn("A3:A4", [str(r) for r in ws.merged_cells.ranges])
        # Main header (#1E3A5F) vs sub_table reference_matrix header (#D9E2EC)
        self.assertEqual(ws["A2"].fill.start_color.rgb[-6:], "1E3A5F")
        self.assertEqual(ws["A9"].fill.start_color.rgb[-6:], "D9E2EC")
        self.assertNotEqual(ws["A2"].fill.start_color.rgb[-6:], ws["A9"].fill.start_color.rgb[-6:])
        # Negative red & positive green conditional styles
        self.assertEqual(ws["D3"].font.color.rgb[-6:], "DC2626")
        self.assertEqual(ws["D4"].font.color.rgb[-6:], "16A34A")
        # Total row fill (#E2E8F0) & formula preserved
        self.assertEqual(ws["A5"].fill.start_color.rgb[-6:], "E2E8F0")
        self.assertEqual(ws["C5"].value, "=SUM(C3:C4)")
        # Autofit width sufficient (no ##### truncation risk)
        self.assertGreaterEqual(ws.column_dimensions["C"].width, 13.0)
        wb.close()

    def test_3_lossless_edit_preserves_styles_merges_formulas_and_archives(self):
        src = self.work / "template.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        ws["A1"] = "Title"
        ws.merge_cells("A1:C1")
        ws["A1"].font = Font(name="宋体", size=14, bold=True, color="FF0000")
        ws["A1"].fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        ws["A2"], ws["B2"], ws["C2"] = "Branch", "Amount", "Note"
        ws["A3"], ws["B3"], ws["C3"] = "Alpha", 100.5, "ok"
        for col in ("A", "B", "C"):
            c = ws[f"{col}3"]
            c.font = Font(name="Calibri", size=11, color="123456")
            c.fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
            c.border = Border(bottom=Side(style="thin", color="000000"))
        ws["B3"].number_format = "#,##0.00"
        ws.row_dimensions[3].height = 27

        ws["A4"], ws["B4"] = "Total", "=SUM(B3:B3)"
        wb.save(src)
        wb.close()

        ops = {
            "sheets": {
                "Report": {
                    # Write into merged range B1 (non-anchor!) -> safely targets A1 without error & preserves style!
                    "update_cells": {"B1": "Updated Title", "B3": 250.75},
                    "append_rows": [{"data": [["Beta", 300.25, "new"]], "clone_last_row_style": True}],
                }
            }
        }
        ops_file = self.work / "ops.json"
        ops_file.write_text(json.dumps(ops, ensure_ascii=False), encoding="utf-8")

        p_edit = _run_cli(
            "edit_xlsx.py",
            ["--input", "template.xlsx", "--ops", "ops.json", "--output", "edited.xlsx", "--no-recalc", "--autofit-modified"],
            cwd=self.work,
        )
        self.assertEqual(p_edit.returncode, 0, p_edit.stderr)
        res = json.loads(p_edit.stdout)
        self.assertEqual(res["status"], "ok")
        self.assertIn("archive_status", res["data"])

        wb_out = openpyxl.load_workbook(self.work / "edited.xlsx", data_only=False)
        ws_out = wb_out["Report"]
        # Merged cell updated cleanly via anchor A1, original font/fill preserved!
        self.assertEqual(ws_out["A1"].value, "Updated Title")
        self.assertEqual(ws_out["A1"].font.color.rgb[-6:], "FF0000")
        self.assertEqual(ws_out["A1"].fill.start_color.rgb[-6:], "FFF2CC")
        self.assertIn("A1:C1", [str(r) for r in ws_out.merged_cells.ranges])
        # Cell B3 value updated, original style/number_format intact!
        self.assertEqual(ws_out["B3"].value, 250.75)
        self.assertEqual(ws_out["B3"].font.color.rgb[-6:], "123456")
        self.assertEqual(ws_out["B3"].number_format, "#,##0.00")
        # Original formula preserved
        self.assertEqual(ws_out["B4"].value, "=SUM(B3:B3)")
        # Appended row 5 exists
        self.assertEqual(ws_out["A5"].value, "Beta")
        self.assertEqual(ws_out["B5"].value, 300.25)
        wb_out.close()

        # Also test write_tables mode="insert" shifting merged cells below & cloning data style
        ops_ins = {
            "sheets": {
                "Report": {
                    "write_tables": [{"start_cell": "A3", "data": [["Inserted", 88.8, "ins"]], "mode": "insert", "clone_row_style": True}]
                }
            }
        }
        (self.work / "ops_ins.json").write_text(json.dumps(ops_ins), encoding="utf-8")
        p_ins = _run_cli(
            "edit_xlsx.py",
            ["--input", "template.xlsx", "--ops", "ops_ins.json", "--output", "inserted.xlsx", "--no-recalc"],
            cwd=self.work,
        )
        self.assertEqual(p_ins.returncode, 0, p_ins.stderr)
        wb_ins = openpyxl.load_workbook(self.work / "inserted.xlsx", data_only=False)
        ws_ins = wb_ins["Report"]
        self.assertEqual(ws_ins["A3"].value, "Inserted")
        self.assertEqual(ws_ins["B3"].font.color.rgb[-6:], "123456")
        self.assertEqual(ws_ins["B3"].number_format, "#,##0.00")
        self.assertEqual(ws_ins.row_dimensions[3].height, 27)
        self.assertEqual(ws_ins["A4"].value, "Alpha")
        wb_ins.close()

    def test_4_recalc_audit_catches_div0_and_number_stored_as_text_warnings(self):
        p = self.work / "audit.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = 10
        ws["A2"] = 20
        ws["A3"] = "=SUM(A1:A2)"
        ws["B1"] = "=1/0"
        ws["C1"] = "123.45"  # numeric string -> should trigger warning
        ws["C2"] = "00123"   # leading-zero ID -> should NOT trigger warning
        wb.save(p)
        wb.close()

        proc = _run_cli("recalc_audit.py", ["--file", "audit.xlsx"], cwd=self.work)
        self.assertNotEqual(proc.returncode, 0)
        payload = json.loads(proc.stdout)
        self.assertEqual(payload["status"], "error")
        errors = payload["data"]["errors"]
        self.assertTrue(any(e["cell"] == "B1" and e["error_type"] == "#DIV/0!" for e in errors))
        warnings = payload["data"]["warnings"]
        text_num_cells = [w["cell"] for w in warnings if isinstance(w, dict) and w.get("type") == "number_stored_as_text"]
        self.assertIn("C1", text_num_cells)
        self.assertNotIn("C2", text_num_cells)

    def test_5_gbk_csv_and_error_json_stdout_contract(self):
        gbk_csv = self.work / "gbk_data.csv"
        gbk_csv.write_bytes("支行,存款金额\n朝阳支行,888.88\n".encode("gbk"))

        p_ok = _run_cli("inspect_xlsx.py", ["--file", "gbk_data.csv", "--mode", "slice", "--rows", "1:5"], cwd=self.work)
        self.assertEqual(p_ok.returncode, 0, p_ok.stderr)
        res_ok = json.loads(p_ok.stdout)
        self.assertEqual(res_ok["status"], "ok")
        self.assertEqual(res_ok["data"]["encoding"], "gb18030")
        self.assertEqual(res_ok["data"]["rows"][1]["cells"]["A"], "朝阳支行")

        # Error cases across scripts must emit valid JSON to stdout + non-zero exit
        for script, args in (
            ("inspect_xlsx.py", ["--file", "missing.xlsx"]),
            ("inspect_xlsx.py", ["--file", r"C:\User\chenm\onedrive\桌面\11.14\test.xlsx"]),
            ("autofit_xlsx.py", ["--file", "missing.xlsx"]),
            ("recalc_audit.py", ["--file", "missing.xlsx"]),
            ("edit_xlsx.py", ["--input", "missing.xlsx", "--ops", "missing.json", "--output", "o.xlsx"]),
        ):
            with self.subTest(script=script):
                proc = _run_cli(script, args, cwd=self.work)
                self.assertNotEqual(proc.returncode, 0)
                err = json.loads(proc.stdout)
                self.assertEqual(err["status"], "error")
                self.assertTrue(err["message"])

    def test_6_bootstrap_ensure_venv_and_os_uname_sandbox_fallback(self):
        import platform

        # 1. Verify patch_os_uname handles sandbox PermissionError cleanly and keeps platform.uname working
        fake_uname = mock.Mock(side_effect=PermissionError(1, "Operation not permitted"))
        fake_os = type("FakeOS", (), {"uname": fake_uname})
        saved_patched = _bootstrap._UNAME_PATCHED
        saved_cache = getattr(platform, "_uname_cache", None)
        try:
            _bootstrap._UNAME_PATCHED = False
            platform._uname_cache = None
            with mock.patch.object(_bootstrap, "os", fake_os):
                _bootstrap.patch_os_uname()
                res = fake_os.uname()
                self.assertEqual(res.sysname, "Linux")
                self.assertEqual(res.machine, "x86_64")
        finally:
            _bootstrap._UNAME_PATCHED = saved_patched
            platform._uname_cache = saved_cache

        # 2. Verify ensure_venv triggers os.execv when .venv/bin/python exists and sys.prefix != venv_root
        fake_scripts = self.work / "scripts"
        venv_root = fake_scripts / ".venv"
        venv_bin = venv_root / "bin"
        venv_bin.mkdir(parents=True)
        venv_py = venv_bin / "python"
        venv_py.write_text("#!/bin/sh\n", encoding="utf-8")

        exec_calls = []
        with mock.patch.object(_bootstrap, "__file__", str(fake_scripts / "_bootstrap.py")), \
                mock.patch.object(sys, "prefix", str(self.work / "sys_python")), \
                mock.patch.object(sys, "executable", "/usr/bin/python3"), \
                mock.patch.object(sys, "argv", [str(fake_scripts / "inspect_xlsx.py"), "--mode", "summary"]), \
                mock.patch.dict(os.environ, {}, clear=False), \
                mock.patch("os.access", return_value=True), \
                mock.patch("os.execv", side_effect=lambda p, a: exec_calls.append((p, a))):
            os.environ.pop("_XLSX_VENV_BOOTSTRAPPED", None)
            os.environ.pop("_XLSX_NO_VENV_REEXEC", None)
            _bootstrap.ensure_venv()
            self.assertEqual(len(exec_calls), 1)
            self.assertEqual(Path(exec_calls[0][0]), venv_py)
            self.assertIn("-B", exec_calls[0][1])
            self.assertNotIn("-I", exec_calls[0][1])
            self.assertIn("--mode", exec_calls[0][1])

            # Must NOT re-exec if sys.prefix already matches venv_root
            exec_calls.clear()
            os.environ.pop("_XLSX_VENV_BOOTSTRAPPED", None)
            with mock.patch.object(sys, "prefix", str(venv_root)):
                _bootstrap.ensure_venv()
            self.assertEqual(exec_calls, [])

            # Must NOT hijack python -c invocations
            exec_calls.clear()
            with mock.patch.object(sys, "argv", ["-c"]):
                _bootstrap.ensure_venv()
            self.assertEqual(exec_calls, [])

        # 3. Verify missing dependency emits structured DEPENDENCY_ERROR JSON + non-zero exit
        dummy_xlsx = self.work / "dummy.xlsx"
        dummy_xlsx.write_bytes(b"PK\x03\x04dummy")
        orig_cwd = Path.cwd()
        os.chdir(self.work)
        try:
            with mock.patch("_bootstrap.importlib.import_module", side_effect=ImportError("No module named 'openpyxl'")):
                out_buf, err_buf = io.StringIO(), io.StringIO()
                with redirect_stdout(out_buf), redirect_stderr(err_buf):
                    code = inspect_xlsx.main(["--file", "dummy.xlsx", "--mode", "summary"])
                self.assertEqual(code, 1)
                payload = json.loads(out_buf.getvalue())
                self.assertEqual(payload["status"], "error")
                self.assertEqual(payload["data"]["error_code"], "DEPENDENCY_ERROR")
                self.assertIn("DEPENDENCY_ERROR", payload["message"])
                self.assertIn("DEPENDENCY_ERROR", err_buf.getvalue())
        finally:
            os.chdir(orig_cwd)

    def test_7_inspect_resilience_edge_cases(self):
        # 1. Chartsheet + wide styled blank columns (max_col=16384)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"], ws["B1"] = "机构", "余额"
        ws["A2"], ws["B2"] = "一分行", 100.5
        ws["XFD1"].fill = PatternFill("solid", fgColor="FFFFFF")
        wb.create_chartsheet("图表页")
        wide_path = self.work / "wide_chart.xlsx"
        wb.save(wide_path)
        wb.close()

        p_sum = _run_cli("inspect_xlsx.py", [str(wide_path.name)], cwd=self.work)  # positional arg too
        self.assertEqual(p_sum.returncode, 0, p_sum.stderr)
        res_sum = json.loads(p_sum.stdout)
        self.assertEqual(res_sum["status"], "ok")
        self.assertEqual(len(res_sum["data"]["sheets"][0]["preview_rows"][0]["values"]), 2)
        self.assertEqual(res_sum["data"]["sheets"][1]["sheet_type"], "chartsheet")

        # 2. Case-variant ZIP entry & corrupt styles.xml fallback + NaN cell handling
        bad_xlsx = self.work / "corrupt_styles_nan.xlsx"
        src_xlsx = self.work / "src_formula.xlsx"
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2["A1"], ws2["B1"] = "机构", "余额"
        ws2["A2"], ws2["B2"] = "二分行", "=1+2"
        wb2.save(src_xlsx)
        wb2.close()
        with zipfile.ZipFile(src_xlsx, "r") as zin, zipfile.ZipFile(bad_xlsx, "w") as zout:
            for item in zin.infolist():
                name = "xl/Workbook.xml" if item.filename == "xl/workbook.xml" else item.filename
                data = zin.read(item.filename)
                if item.filename == "xl/styles.xml":
                    data = b"<broken>"
                elif item.filename == "xl/worksheets/sheet1.xml":
                    data = data.decode("utf-8").replace("<f>1+2</f>", "<v>NaN</v>").encode("utf-8")
                zout.writestr(name, data)

        p_fb = _run_cli("inspect_xlsx.py", ["--file", "corrupt_styles_nan.xlsx", "--mode", "slice", "--rows", "1:3"], cwd=self.work)
        self.assertEqual(p_fb.returncode, 0, p_fb.stderr)
        res_fb = json.loads(p_fb.stdout)
        self.assertEqual(res_fb["status"], "ok")
        self.assertIsNone(res_fb["data"]["rows"][1]["cells"]["B"])

        # 3. HTML-disguised .xls bank export with colspan + UTF-16 TSV
        (self.work / "bank_export.xls").write_text(
            "<table><tr><th colspan='2'>个人存款</th></tr><tr><td>一分行</td><td>888.88</td></tr></table>",
            encoding="utf-8",
        )
        p_html = _run_cli("inspect_xlsx.py", ["--file", "bank_export.xls", "--mode", "slice", "--unmerge-fill"], cwd=self.work)
        self.assertEqual(p_html.returncode, 0, p_html.stderr)
        res_html = json.loads(p_html.stdout)
        self.assertEqual(res_html["data"]["format"], "xls-html")
        self.assertEqual(res_html["data"]["rows"][0]["cells"]["B"], "个人存款")
        self.assertEqual(res_html["data"]["rows"][1]["cells"]["B"], 888.88)

        (self.work / "utf16.tsv").write_bytes("机构\t余额\n一分行\t100\n".encode("utf-16"))
        p_u16 = _run_cli("inspect_xlsx.py", ["--file", "utf16.tsv", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_u16.returncode, 0, p_u16.stderr)
        self.assertEqual(json.loads(p_u16.stdout)["data"]["encoding"], "utf-16")

    def test_8_inspect_range_read_chartsheet_and_run_py_runner(self):
        # 1. inspect_xlsx.py --range + spaces/parens filename + --max-output-chars + read_xlsx.py chartsheet
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet 1"
        ws["A1"], ws["B1"], ws["C1"] = "机构", "余额", "增量"
        ws["A2"], ws["B2"], ws["C2"] = "一分行", 100.5, 12.3
        wb.create_chartsheet("图表 1")
        fname = "图表 1 (4).xlsx"
        wb.save(self.work / fname)
        wb.close()

        p_rng = _run_cli(
            "inspect_xlsx.py",
            ["--file", f"./{fname}", "--range", "'Sheet 1'!A1:B2"],
            cwd=self.work,
        )
        self.assertEqual(p_rng.returncode, 0, p_rng.stderr)
        res_rng = json.loads(p_rng.stdout)
        self.assertEqual(res_rng["data"]["sheet"], "Sheet 1")
        self.assertEqual(res_rng["data"]["columns"], ["A", "B"])
        self.assertEqual(len(res_rng["data"]["rows"]), 2)

        p_limit = _run_cli(
            "inspect_xlsx.py",
            ["--file", f"./{fname}", "--range", "A1:C2", "--max-output-chars", "20"],
            cwd=self.work,
        )
        self.assertNotEqual(p_limit.returncode, 0)
        self.assertIn("--max-output-chars=20", json.loads(p_limit.stdout)["message"])

        p_read = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "read_xlsx.py"), f"./{fname}", "--summary"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_read.returncode, 0, p_read.stderr)
        read_data = json.loads(p_read.stdout)
        self.assertEqual(read_data["sheets"][1]["sheet_type"], "chartsheet")

        # 2. run_py.py allows custom ./extract_cohort_data.py to import _bootstrap, deposit_calc, openpyxl under -I -B
        custom_py = self.work / "extract_cohort_data.py"
        custom_py.write_text(
            "import json, sys\n"
            "from _bootstrap import bootstrap; bootstrap()\n"
            "import openpyxl, deposit_calc\n"
            "wb = openpyxl.load_workbook(sys.argv[1], data_only=True)\n"
            "ws = wb['Sheet 1']\n"
            "res = deposit_calc.yoy_increment(ws['B2'].value, 80.5)\n"
            "print(json.dumps({'cell': ws['A2'].value, 'delta': res['delta'], 'arg2': sys.argv[2]}, ensure_ascii=False))\n",
            encoding="utf-8",
        )
        p_run = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "./extract_cohort_data.py", fname, "extra"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_run.returncode, 0, p_run.stderr)
        out_json = json.loads(p_run.stdout.strip())
        self.assertEqual(out_json, {"cell": "一分行", "delta": 20.0, "arg2": "extra"})

        p_bad = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "../escape.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_bad.returncode, 2)

    def test_9_run_py_temp_discovery_inline_c_and_chinese_quotes(self):
        # Create workbook with Chinese curly quotes in both filename and sheet name
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "明细“A”"
        ws["A1"], ws["B1"] = "支行名称", "年增量"
        ws["A2"], ws["B2"] = "示例支行", -12.34
        real_fname = "个人存款“双负”支行清单(20260831).xlsx"
        wb.save(self.work / real_fname)
        wb.close()

        ascii_fname = './个人存款"双负"支行清单(20260831).xlsx'

        # 1. inspect_xlsx.py resolves Chinese smart quotes & returns resolved_file
        p_insp = _run_cli(
            "inspect_xlsx.py",
            ["--file", ascii_fname, "--sheet", '明细"A"', "--mode", "slice", "--rows", "1:2"],
            cwd=self.work,
        )
        self.assertEqual(p_insp.returncode, 0, p_insp.stderr)
        insp_data = json.loads(p_insp.stdout)["data"]
        self.assertEqual(insp_data["resolved_file"], real_fname)
        self.assertEqual(insp_data["rows"][1]["cells"]["B"], -12.34)

        # 2. read_xlsx.py resolves Chinese smart quotes & returns resolved_file
        p_read = _run_cli(
            "read_xlsx.py",
            [ascii_fname, "--summary"],
            cwd=self.work,
        )
        self.assertEqual(p_read.returncode, 0, p_read.stderr)
        read_data = json.loads(p_read.stdout)
        self.assertEqual(read_data["resolved_file"], real_fname)
        self.assertEqual(read_data["file"], real_fname)

        # 3. run_py.py -c works and `from inspect_xlsx import inspect_xlsx` alias works
        p_inline = subprocess.run(
            [
                sys.executable,
                "-I",
                "-B",
                str(SCRIPTS_DIR / "run_py.py"),
                "-c",
                (
                    "import json, sys; "
                    "from inspect_xlsx import inspect_xlsx; "
                    "res = inspect_xlsx(sys.argv[1], mode='summary'); "
                    "print(json.dumps({'file': res['file'], 'resolved': res['resolved_file']}, ensure_ascii=False))"
                ),
                ascii_fname,
            ],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_inline.returncode, 0, p_inline.stderr)
        inline_out = json.loads(p_inline.stdout.strip())
        self.assertEqual(inline_out, {"file": real_fname, "resolved": real_fname})

        # 4. run_py.py maps /tmp/explore_table2.py -> <cwd>/tmp/explore_table2.py and scans .tmp/
        tmp_dir = self.work / "tmp"
        tmp_dir.mkdir(exist_ok=True)
        (tmp_dir / "explore_table2.py").write_text(
            "import json, pathlib; print(json.dumps({'ran': pathlib.Path(__file__).name}))\n",
            encoding="utf-8",
        )
        p_vtmp = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "/tmp/explore_table2.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_vtmp.returncode, 0, p_vtmp.stderr)
        self.assertEqual(json.loads(p_vtmp.stdout.strip()), {"ran": "explore_table2.py"})

        dot_tmp = self.work / ".tmp"
        dot_tmp.mkdir(exist_ok=True)
        (dot_tmp / "nested_probe.py").write_text(
            "import json; print(json.dumps({'ok': True}))\n",
            encoding="utf-8",
        )
        p_dtmp = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "/agent-workspace/sess9/tmp/nested_probe.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_dtmp.returncode, 0, p_dtmp.stderr)
        self.assertEqual(json.loads(p_dtmp.stdout.strip()), {"ok": True})

        # 5. OS/env tempdir fallback works while non-temp outside paths stay blocked
        env_tmp = self.work.parent / f"{self.work.name}_ostmp"
        env_tmp.mkdir(exist_ok=True)
        self.addCleanup(lambda: shutil.rmtree(env_tmp, ignore_errors=True))
        (env_tmp / "os_only_probe.py").write_text(
            "import json; print(json.dumps({'os_temp': True}))\n",
            encoding="utf-8",
        )
        env = dict(os.environ)
        env["TMPDIR"] = str(env_tmp)
        env["TEMP"] = str(env_tmp)
        env["TMP"] = str(env_tmp)
        p_ostmp = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "/tmp/os_only_probe.py"],
            cwd=str(self.work),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_ostmp.returncode, 0, p_ostmp.stderr)
        self.assertEqual(json.loads(p_ostmp.stdout.strip()), {"os_temp": True})

        p_outside = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "/etc/outside_nope.py"],
            cwd=str(self.work),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_outside.returncode, 2)


if __name__ == "__main__":
    unittest.main()
