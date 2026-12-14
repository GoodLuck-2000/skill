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

    def test_10_read_xlsx_import_ws_max_col_stdin_and_open_fallback(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "明细“A”"
        ws["A1"], ws["B1"], ws["C1"] = "支行", "余额", "增量"
        ws["A2"], ws["B2"], ws["C2"] = "一分行", 100.0, -5.0
        real_fname = "个人存款“双负”支行清单(20260831).xlsx"
        wb.save(self.work / real_fname)
        wb.close()

        ascii_fname = './个人存款"双负"支行清单(20260831).xlsx'

        # 1. `run_py.py -` executes stdin heredoc with quotes, read_xlsx alias, ws.max_col, and open() fallback
        stdin_code = (
            "import json\n"
            "import openpyxl\n"
            "from pathlib import Path\n"
            "from read_xlsx import read_xlsx\n"
            f"r = read_xlsx({ascii_fname!r}, sheet='明细\"A\"', summary=True)\n"
            f"wb = openpyxl.load_workbook({ascii_fname!r}, data_only=True)\n"
            "ws = wb.active\n"
            f"wb_ro = openpyxl.load_workbook({ascii_fname!r}, read_only=True, data_only=True)\n"
            "ws_ro = wb_ro.active\n"
            f"with open({ascii_fname!r}, 'rb') as fh:\n"
            "    sig1 = fh.read(2).decode('latin1')\n"
            f"with Path({ascii_fname!r}).open('rb') as fh2:\n"
            "    sig2 = fh2.read(2).decode('latin1')\n"
            "d = {'row': ws.max_row, 'col': ws.max_col, 'ro_col': ws_ro.max_col}\n"
            "msg = f\"{r['resolved_file']}: row={d['row']}, col={d['col']}, ro={d['ro_col']}\"\n"
            "wb.close(); wb_ro.close()\n"
            "print(json.dumps({'msg': msg, 'sig1': sig1, 'sig2': sig2}, ensure_ascii=False))\n"
        )
        p_stdin = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input=stdin_code,
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_stdin.returncode, 0, p_stdin.stderr)
        stdin_out = json.loads(p_stdin.stdout.strip())
        self.assertEqual(stdin_out["msg"], f"{real_fname}: row=2, col=3, ro=3")
        self.assertEqual(stdin_out["sig1"], "PK")
        self.assertEqual(stdin_out["sig2"], "PK")

        # 2. Missing read still raises FileNotFoundError and write mode does not overwrite existing smart-quote file
        check_safety = (
            "import openpyxl\n"
            "try:\n"
            "    open('./really_missing_123.xlsx', 'rb')\n"
            "    raise AssertionError('should have raised FileNotFoundError')\n"
            "except FileNotFoundError:\n"
            "    pass\n"
            "print('safe')\n"
        )
        p_safe = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-c", check_safety],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_safe.returncode, 0, p_safe.stderr)
        self.assertEqual(p_safe.stdout.strip(), "safe")

        # 3. SyntaxError hints are context-aware (f-string backslash vs unclosed bracket)
        p_syn = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-c", r'print(f"{d[\"row\"]}")'],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_syn.returncode, 1)
        self.assertIn("SyntaxError", p_syn.stderr)
        self.assertIn("Avoid backslash quote escapes", p_syn.stderr)

        p_bracket = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-c", "x = [1, 2"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_bracket.returncode, 1)
        self.assertIn("never closed", p_bracket.stderr)
        self.assertIn("Unclosed bracket/quote", p_bracket.stderr)

        # 4. recalc_audit defaults to lightweight static audit (skips LibreOffice), caps >15 text-number warnings, and emits verification_done=True
        wb_warn = openpyxl.Workbook()
        ws_warn = wb_warn.active
        ws_warn["B1"] = "=1+2"
        for idx in range(1, 21):
            ws_warn[f"A{idx}"] = str(100 + idx)
        wb_warn.save(self.work / "many_text_nums.xlsx")
        wb_warn.close()

        with mock.patch("recalc.recalc", side_effect=AssertionError("LibreOffice must not run by default")):
            audit_rep = recalc_audit.audit_workbook(self.work / "many_text_nums.xlsx")
        self.assertTrue(audit_rep["verification_done"])
        self.assertTrue(audit_rep["recalc_skipped"])
        detail_w = [w for w in audit_rep["warnings"] if isinstance(w, dict) and w.get("type") == "number_stored_as_text"]
        summary_w = [w for w in audit_rep["warnings"] if isinstance(w, dict) and w.get("type") == "number_stored_as_text_summary"]
        self.assertEqual(len(detail_w), 15)
        self.assertEqual(len(summary_w), 1)
        self.assertEqual(summary_w[0]["suppressed_count"], 5)
        self.assertEqual(summary_w[0]["total_count"], 20)

        # 5. save_workbook_delivery defaults to lightweight verification (skips LibreOffice) & emits verification_done=True
        import xlsx_delivery
        wb_deliv = openpyxl.Workbook()
        ws_deliv = wb_deliv.active
        ws_deliv["A1"], ws_deliv["B1"], ws_deliv["C1"] = "机构", 10.5, "=B1*2"
        old_cwd = Path.cwd()
        self.addCleanup(os.chdir, old_cwd)
        os.chdir(self.work)
        with mock.patch("xlsx_delivery.recalc_mod.recalc", side_effect=AssertionError("LibreOffice must not run by default")), \
                mock.patch(
                    "xlsx_delivery.finalize_delivery",
                    return_value={
                        "archive_status": "success",
                        "archive_message": "归档完成",
                        "archive_user_notice": "🎉 文件归档成功，请到云空间查看。 ☁️✨",
                        "files": [{"output": "delivered_out.xlsx", "archive_output": "output/q1/delivered_out.xlsx", "archive_status": "copied", "archive_verified": True}],
                        "warnings": [],
                    },
                ):
            receipt = xlsx_delivery.save_workbook_delivery(wb_deliv, "delivered_out.xlsx")
        wb_deliv.close()
        self.assertTrue(receipt["verification_done"])
        self.assertEqual(receipt["audit"]["total_errors"], 0)

    def test_11_run_py_builtin_resolution_model_discovery_and_shadowing_guard(self):
        # 1. Built-in skill scripts passed through run_py.py resolve deterministically to scripts/
        for script_ref, flag, expected_token in (
            (".skills/.../inspect_xlsx.py", "--check", '"status":"ok"'),
            (".skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py", "--check", '"status":"ok"'),
            ("<skill-root>/scripts/read_xlsx.py", "--check", "read-check-ok"),
            ("scripts/inspect_xlsx.py", "--check", '"status":"ok"'),
            ("inspect_xlsx.py", "--check", '"status":"ok"'),
        ):
            with self.subTest(script_ref=script_ref):
                proc = subprocess.run(
                    [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), script_ref, flag],
                    cwd=str(self.work),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                )
                self.assertEqual(proc.returncode, 0, f"stderr={proc.stderr!r} stdout={proc.stdout!r}")
                self.assertIn(expected_token, proc.stdout)

        # Reject nonexistent built-in paths and outside OS paths
        for bad_ref in (".skills/.../missing_tool_999.py", "/etc/inspect_xlsx.py", "../escape.py"):
            with self.subTest(bad_ref=bad_ref):
                p_bad = subprocess.run(
                    [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), bad_ref],
                    cwd=str(self.work),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                )
                self.assertEqual(p_bad.returncode, 2)

        # 2. Bounded workspace discovery locates nested model-generated scripts while skipping .venv/.git/output
        nested = self.work / "work" / "analysis"
        nested.mkdir(parents=True)
        (nested / "cohort_probe.py").write_text(
            "import json, pathlib; print(json.dumps({'found': pathlib.Path(__file__).name}))\n",
            encoding="utf-8",
        )
        for skip_dir in (".venv", ".git", "output"):
            d = self.work / skip_dir
            d.mkdir(parents=True, exist_ok=True)
            (d / "cohort_probe.py").write_text("raise AssertionError('should skip')\n", encoding="utf-8")

        p_nested = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "cohort_probe.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_nested.returncode, 0, p_nested.stderr)
        self.assertEqual(json.loads(p_nested.stdout.strip()), {"found": "cohort_probe.py"})

        # Missing script reports discovered workspace .py files
        p_miss = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "no_such_probe.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_miss.returncode, 2)
        self.assertIn("work/analysis/cohort_probe.py", p_miss.stderr)

        # 3. Sys.path places stdlib & site-packages ahead of cwd/tmp/scripts to prevent pandas circular imports
        (self.work / "json.py").write_text("raise AssertionError('cwd json.py shadowed stdlib!')\n", encoding="utf-8")
        tmp_sub = self.work / "tmp"
        tmp_sub.mkdir(exist_ok=True)
        (tmp_sub / "json.py").write_text(
            "import json; print(json.dumps({'stdlib_ok': True}))\n",
            encoding="utf-8",
        )
        p_std = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "./tmp/json.py"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_std.returncode, 0, p_std.stderr)
        self.assertEqual(json.loads(p_std.stdout.strip()), {"stdlib_ok": True})

        fake_site = self.work.parent / f"{self.work.name}_site"
        fake_pkg = fake_site / "fake_pandas"
        fake_pkg.mkdir(parents=True)
        self.addCleanup(lambda: shutil.rmtree(fake_site, ignore_errors=True))
        (fake_pkg / "__init__.py").write_text(
            "from fake_pandas import testing\nVERSION = testing.MARKER\n",
            encoding="utf-8",
        )
        (fake_pkg / "testing.py").write_text("MARKER = 'real-site-pkg'\n", encoding="utf-8")

        (self.work / "fake_pandas.py").write_text(
            "raise AssertionError('cwd fake_pandas.py shadowed site-packages!')\n",
            encoding="utf-8",
        )
        (tmp_sub / "fake_pandas.py").write_text(
            "import json, fake_pandas\n"
            "from fake_pandas import testing\n"
            "print(json.dumps({'ver': fake_pandas.VERSION, 'marker': testing.MARKER}))\n",
            encoding="utf-8",
        )
        env = dict(os.environ)
        env["PYTHONPATH"] = str(fake_site)
        p_pkg = subprocess.run(
            [sys.executable, "-B", str(SCRIPTS_DIR / "run_py.py"), "./tmp/fake_pandas.py"],
            cwd=str(self.work),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_pkg.returncode, 0, p_pkg.stderr)
        self.assertEqual(
            json.loads(p_pkg.stdout.strip()),
            {"ver": "real-site-pkg", "marker": "real-site-pkg"},
        )

    def test_12_cli_json_inline_edit_render_and_host_path_errors(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws["A1"], ws["B1"] = "机构", "余额"
        wb.save(self.work / "tpl.xlsx")
        wb.close()

        # 1. Long inline JSON (>400 chars) on edit_xlsx --ops and render_xlsx --config must NOT raise ENAMETOOLONG
        long_updates = {f"B{i}": float(i) * 1.25 for i in range(2, 35)}
        long_ops_json = json.dumps({"sheets": {"Sheet1": {"update_cells": long_updates}}}, ensure_ascii=False)
        self.assertGreater(len(long_ops_json), 400)

        p_edit_inline = _run_cli(
            "edit_xlsx.py",
            ["--input", "tpl.xlsx", "--ops", long_ops_json, "--output", "inline_edited.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_edit_inline.returncode, 0, p_edit_inline.stderr)
        res_edit = json.loads(p_edit_inline.stdout)
        self.assertEqual(res_edit["status"], "ok")

        # Bare list JSON (>400 chars) gives actionable 'sheets' schema guidance rather than File name too long
        long_bad_ops = json.dumps(
            [{"row": i, "col": 2, "value": 15210.56} for i in range(6, 25)],
            ensure_ascii=False,
        )
        self.assertGreater(len(long_bad_ops), 400)
        p_bad_ops = _run_cli(
            "edit_xlsx.py",
            ["--input", "tpl.xlsx", "--ops", long_bad_ops, "--output", "should_fail.xlsx"],
            cwd=self.work,
        )
        self.assertNotEqual(p_bad_ops.returncode, 0)
        bad_payload = json.loads(p_bad_ops.stdout)
        self.assertIn("sheets", bad_payload["message"])
        self.assertNotIn("File name too long", bad_payload["message"])

        long_cfg = {
            "theme": "corporate_blue",
            "sheets": [
                {
                    "name": "汇总",
                    "title": "个人存款业务长配置测试标题" + "X" * 80,
                    "headers": [["机构", "余额(亿元)"]],
                    "data": [[f"分行{i}", float(i) * 100.5] for i in range(1, 20)],
                }
            ],
        }
        long_cfg_json = json.dumps(long_cfg, ensure_ascii=False)
        self.assertGreater(len(long_cfg_json), 400)
        p_render_inline = _run_cli(
            "render_xlsx.py",
            ["--config", long_cfg_json, "--output", "inline_rendered.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_render_inline.returncode, 0, p_render_inline.stderr)
        self.assertEqual(json.loads(p_render_inline.stdout)["status"], "ok")

        # 2. Host desktop paths give immediate relative-path / no-write_file guidance
        host_xlsx = "/Users/lamh_c2c/Desktop/示例1.xlsx"
        p_insp_host = _run_cli("inspect_xlsx.py", ["--file", host_xlsx], cwd=self.work)
        self.assertNotEqual(p_insp_host.returncode, 0)
        self.assertIn("./示例1.xlsx", p_insp_host.stdout)

        p_read_host = _run_cli("read_xlsx.py", [host_xlsx], cwd=self.work)
        self.assertNotEqual(p_read_host.returncode, 0)
        self.assertIn("./示例1.xlsx", p_read_host.stderr)

        p_edit_host = _run_cli(
            "edit_xlsx.py",
            ["--input", host_xlsx, "--ops", '{"sheets":{"Sheet1":{}}}', "--output", "x.xlsx"],
            cwd=self.work,
        )
        self.assertNotEqual(p_edit_host.returncode, 0)
        self.assertIn("./示例1.xlsx", p_edit_host.stdout)

        host_py = "/Users/lamh_c2c/Desktop/tmp/fill_template.py"
        p_py_missing = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), host_py],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_py_missing.returncode, 2)
        self.assertIn("write_file", p_py_missing.stderr)

        # If ./tmp/fill_template.py actually exists in task workspace, Tier 2 finds and executes it
        tmp_dir = self.work / "tmp"
        tmp_dir.mkdir(exist_ok=True)
        (tmp_dir / "fill_template.py").write_text("print('mapped_ok')\n", encoding="utf-8")
        p_py_mapped = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), host_py],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_py_mapped.returncode, 0, p_py_mapped.stderr)
        self.assertEqual(p_py_mapped.stdout.strip(), "mapped_ok")

    def test_13_stdout_cap_prevents_context_bloat(self):
        # 1. inspect_xlsx.py and read_xlsx.py enforce default 20,000-char stdout cap
        wb = openpyxl.Workbook()
        ws = wb.active
        long_val = "存款指标测试数据" * 12  # ~96 chars (< default max-cell-len=100)
        for r in range(1, 310):
            ws.cell(row=r, column=1, value=long_val)
            ws.cell(row=r, column=2, value=float(r) * 1.5)
        wb.save(self.work / "large.xlsx")
        wb.close()

        p_insp_cap = _run_cli(
            "inspect_xlsx.py",
            ["--file", "large.xlsx", "--mode", "slice", "--rows", "1:309"],
            cwd=self.work,
        )
        self.assertNotEqual(p_insp_cap.returncode, 0)
        self.assertIn("--max-output-chars=20000", json.loads(p_insp_cap.stdout)["message"])

        p_insp_unlim = _run_cli(
            "inspect_xlsx.py",
            ["--file", "large.xlsx", "--mode", "slice", "--rows", "1:309", "--max-output-chars", "0"],
            cwd=self.work,
        )
        self.assertEqual(p_insp_unlim.returncode, 0, p_insp_unlim.stderr)
        self.assertGreater(len(p_insp_unlim.stdout), 20000)

        p_read_cap = _run_cli(
            "read_xlsx.py",
            ["large.xlsx", "--max-rows", "309"],
            cwd=self.work,
        )
        self.assertNotEqual(p_read_cap.returncode, 0)
        self.assertIn("--max-output-chars=20000", p_read_cap.stderr)

        # 2. run_py.py truncates runaway >20,000-char stdout while preserving head + tail
        p_run_cap = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-c", "print('HEAD_' + 'X'*25000 + '_TAIL')"],
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_run_cap.returncode, 0, p_run_cap.stderr)
        self.assertTrue(p_run_cap.stdout.startswith("HEAD_"))
        self.assertIn("run_py truncated", p_run_cap.stdout)
        self.assertIn("_TAIL", p_run_cap.stdout)
        self.assertLessEqual(len(p_run_cap.stdout), 20200)

        env_unlim = {**os.environ, "RUN_PY_MAX_STDOUT_CHARS": "0"}
        p_run_unlim = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-c", "print('Y'*25000)"],
            cwd=str(self.work),
            env=env_unlim,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_run_unlim.returncode, 0, p_run_unlim.stderr)
        self.assertGreater(len(p_run_unlim.stdout), 25000)

    def test_14_venv_python3_streaming_summary_and_openpyxl_getitem_guard(self):
        # 1. _bootstrap.ensure_venv resolves .venv/bin/python3 when .venv/bin/python does not exist
        fake_scripts = self.work / "scripts_py3"
        venv_root = fake_scripts / ".venv"
        venv_bin = venv_root / "bin"
        venv_bin.mkdir(parents=True)
        venv_py3 = venv_bin / "python3"
        venv_py3.write_text("#!/bin/sh\n", encoding="utf-8")

        exec_calls = []
        with mock.patch.object(_bootstrap, "__file__", str(fake_scripts / "_bootstrap.py")), \
                mock.patch.object(sys, "prefix", str(self.work / "sys_py")), \
                mock.patch.object(sys, "executable", "/usr/bin/python3"), \
                mock.patch.object(sys, "argv", [str(fake_scripts / "inspect_xlsx.py"), "--check"]), \
                mock.patch("os.access", return_value=True), \
                mock.patch("os.execv", side_effect=lambda p, a: exec_calls.append((p, a))):
            os.environ.pop("_XLSX_VENV_BOOTSTRAPPED", None)
            os.environ.pop("_XLSX_NO_VENV_REEXEC", None)
            _bootstrap.ensure_venv()
        self.assertEqual(len(exec_calls), 1)
        self.assertEqual(Path(exec_calls[0][0]), venv_py3)

        # 2. Multi-sheet inspect_xlsx --mode summary auto-compacts cleanly instead of failing >20,000 chars
        wb_multi = openpyxl.Workbook()
        for s_idx in range(1, 16):
            ws = wb_multi.active if s_idx == 1 else wb_multi.create_sheet(f"机构分表_{s_idx}")
            if s_idx == 1:
                ws.title = "机构分表_1"
            for r in range(1, 6):
                for c in range(1, 18):
                    ws.cell(row=r, column=c, value=f"字段{s_idx}-{r}-{c}_个人存款明细预览数值测试")
            for m_idx in range(1, 40, 2):
                ws.merge_cells(start_row=6 + m_idx, start_column=1, end_row=6 + m_idx, end_column=3)
        wb_multi.save(self.work / "multi_summary.xlsx")
        wb_multi.close()

        p_sum = _run_cli("inspect_xlsx.py", ["--file", "multi_summary.xlsx", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_sum.returncode, 0, p_sum.stderr)
        self.assertLessEqual(len(p_sum.stdout), 20000)
        sum_data = json.loads(p_sum.stdout)["data"]
        self.assertTrue(sum_data["summary_compacted"])
        self.assertEqual(len(sum_data["sheets"]), 15)
        self.assertEqual(sum_data["sheets"][0]["merged_cells_total"], 20)

        # 3. inspect_xlsx --mode slice without --cols trims trailing sparse empty columns
        wb_sparse = openpyxl.Workbook()
        ws_sp = wb_sparse.active
        ws_sp["A1"], ws_sp["B1"], ws_sp["C1"] = "机构", "余额", "增量"
        ws_sp["A2"], ws_sp["B2"], ws_sp["C2"] = "一分行", 100.0, 10.0
        ws_sp["Z200"] = "far_col"
        wb_sparse.save(self.work / "sparse_wide.xlsx")
        wb_sparse.close()

        p_sp = _run_cli("inspect_xlsx.py", ["--file", "sparse_wide.xlsx", "--mode", "slice", "--rows", "1:5"], cwd=self.work)
        self.assertEqual(p_sp.returncode, 0, p_sp.stderr)
        sp_data = json.loads(p_sp.stdout)["data"]
        self.assertEqual(sp_data["columns"], ["A", "B", "C"])

        # 4. run_py guards openpyxl ReadOnlyWorksheet[row] tuple-index-out-of-range and 0-based ws[0]
        wb_emp = openpyxl.Workbook()
        wb_emp.active.title = "EmptySheet"
        wb_emp.save(self.work / "empty_ro.xlsx")
        wb_emp.close()

        py_guard = (
            "import json, openpyxl\n"
            "wb = openpyxl.load_workbook('empty_ro.xlsx', read_only=True)\n"
            "ws = wb['EmptySheet']\n"
            "val = ws[1][0].value\n"
            "wb.close()\n"
            "wb_rw = openpyxl.Workbook()\n"
            "ws_rw = wb_rw.active\n"
            "err_msg = ''\n"
            "try:\n"
            "    _ = ws_rw[0]\n"
            "except IndexError as exc:\n"
            "    err_msg = str(exc)\n"
            "wb_rw.close()\n"
            "print(json.dumps({'val': val, 'has_hint': 'ws.cell' in err_msg}))\n"
        )
        p_guard = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input=py_guard,
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_guard.returncode, 0, p_guard.stderr)
        self.assertEqual(json.loads(p_guard.stdout.strip()), {"val": None, "has_hint": True})

    def test_15_incomplete_venv_fallback_and_env_dependency_error_message(self):
        # 1. Incomplete .venv (has site-packages without openpyxl) must NOT override working current Python
        fake_scripts = self.work / "scripts_incomplete"
        venv_root = fake_scripts / ".venv"
        (venv_root / "bin").mkdir(parents=True)
        (venv_root / "bin" / "python3").write_text("#!/bin/sh\n", encoding="utf-8")
        (venv_root / "lib" / "python3.12" / "site-packages").mkdir(parents=True)

        exec_calls = []
        err_buf = io.StringIO()
        with mock.patch.object(_bootstrap, "__file__", str(fake_scripts / "_bootstrap.py")), \
                mock.patch.object(sys, "prefix", str(self.work / "sys_py")), \
                mock.patch.object(sys, "executable", "/opt/python/bin/python3"), \
                mock.patch.object(sys, "argv", [str(fake_scripts / "inspect_xlsx.py"), "--check"]), \
                mock.patch("os.access", return_value=True), \
                mock.patch("os.execv", side_effect=lambda p, a: exec_calls.append((p, a))), \
                redirect_stderr(err_buf):
            os.environ.pop("_XLSX_VENV_BOOTSTRAPPED", None)
            os.environ.pop("_XLSX_NO_VENV_REEXEC", None)
            _bootstrap.ensure_venv()
        self.assertEqual(exec_calls, [])
        self.assertIn("lacks openpyxl", err_buf.getvalue())

        # 2. environmental_testing.py emits clear DEPENDENCY_ERROR + DO NOT pip + exit 3 when openpyxl is missing
        import environmental_testing
        orig_import = __import__

        def _block_openpyxl(name, globals=None, locals=None, fromlist=(), level=0):
            if name == "openpyxl" or name.startswith("openpyxl."):
                raise ImportError("No module named 'openpyxl'")
            return orig_import(name, globals, locals, fromlist, level)

        env_err = io.StringIO()
        with mock.patch("builtins.__import__", side_effect=_block_openpyxl), redirect_stderr(env_err):
            code = environmental_testing.run_check()
        self.assertEqual(code, environmental_testing.ENV_ERROR_EXIT)
        self.assertIn("DEPENDENCY_ERROR", env_err.getvalue())
        self.assertIn("DO NOT run pip", env_err.getvalue())

    def test_16_template_and_source_overwrite_protection(self):
        import xlsx_delivery

        # Simulate user uploading 2 source tables + 1 template file (3 files in ./).
        for name, sheet_val in (("source1.xlsx", 100.0), ("source2.xlsx", 200.0)):
            wb_s = openpyxl.Workbook()
            ws_s = wb_s.active
            ws_s["A1"], ws_s["B1"] = "机构", "余额"
            ws_s["A2"], ws_s["B2"] = "一分行", sheet_val
            wb_s.save(self.work / name)
            wb_s.close()

        wb_t = openpyxl.Workbook()
        ws_t = wb_t.active
        ws_t.title = "Sheet1"
        ws_t["A1"], ws_t["B1"], ws_t["C1"] = "机构", "填报值", "双倍公式"
        ws_t["A2"], ws_t["B2"], ws_t["C2"] = "一分行", None, "=B2*2"
        wb_t.save(self.work / "template.xlsx")
        wb_t.close()

        src1_bytes = (self.work / "source1.xlsx").read_bytes()
        src2_bytes = (self.work / "source2.xlsx").read_bytes()
        tpl_bytes = (self.work / "template.xlsx").read_bytes()

        ops_str = json.dumps({"sheets": {"Sheet1": {"update_cells": {"B2": 50.0}}}}, ensure_ascii=False)

        # 1. edit_xlsx must reject overwriting --input (both with and without --in-place) and existing source files
        for extra_args, out_name, err_sub in (
            ([], "template.xlsx", "overwrite"),
            (["--in-place"], "template.xlsx", "--in-place is disabled"),
            ([], "source1.xlsx", "already exists"),
        ):
            with self.subTest(out_name=out_name, extra_args=extra_args):
                p_bad = _run_cli(
                    "edit_xlsx.py",
                    ["--input", "template.xlsx", "--ops", ops_str, "--output", out_name, *extra_args],
                    cwd=self.work,
                )
                self.assertNotEqual(p_bad.returncode, 0)
                self.assertIn(err_sub, json.loads(p_bad.stdout)["message"])
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)
        self.assertEqual((self.work / "source1.xlsx").read_bytes(), src1_bytes)

        # 2. render_xlsx must reject overwriting an existing uploaded file
        render_cfg = json.dumps({"theme": "corporate_blue", "sheets": [{"name": "S1", "headers": [["A"]], "data": [[1]]}]})
        p_rnd_bad = _run_cli("render_xlsx.py", ["--config", render_cfg, "--output", "template.xlsx"], cwd=self.work)
        self.assertNotEqual(p_rnd_bad.returncode, 0)
        self.assertIn("already exists", json.loads(p_rnd_bad.stdout)["message"])
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)

        # 3. run_py blocks direct wb.save('template.xlsx'), wb.save('source2.xlsx'), open('template.xlsx', 'wb'),
        #    and xlsx_delivery.save_workbook_delivery(wb, 'template.xlsx') even without explicit source_path
        for snippet in (
            "import openpyxl\nwb = openpyxl.load_workbook('template.xlsx')\nwb['Sheet1']['B2'] = 1\nwb.save('template.xlsx')\n",
            "import openpyxl\nwb = openpyxl.Workbook()\nwb.active['A1'] = 1\nwb.save('source2.xlsx')\n",
            "open('template.xlsx', 'wb').write(b'corrupt')\n",
            "import openpyxl, xlsx_delivery\nwb = openpyxl.load_workbook('template.xlsx')\nxlsx_delivery.save_workbook_delivery(wb, 'template.xlsx')\n",
        ):
            with self.subTest(snippet=snippet.splitlines()[-1]):
                p_block = subprocess.run(
                    [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
                    input=snippet,
                    cwd=str(self.work),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                )
                self.assertNotEqual(p_block.returncode, 0)
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)
        self.assertEqual((self.work / "source2.xlsx").read_bytes(), src2_bytes)

        # 4. Direct xlsx_delivery.save_workbook_delivery outside run_py also refuses overwriting existing ./ file
        old_cwd = Path.cwd()
        self.addCleanup(os.chdir, old_cwd)
        os.chdir(self.work)
        wb_direct = openpyxl.Workbook()
        wb_direct.active["A1"] = "overwrite-test"
        with self.assertRaisesRegex(ValueError, "already exists|overwrite"):
            xlsx_delivery.save_workbook_delivery(wb_direct, "template.xlsx")
        wb_direct.close()
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)

        # 5. Filling to a brand-new filename preserves all 3 original files and adds the 4th output file
        p_ok = _run_cli(
            "edit_xlsx.py",
            ["--input", "template.xlsx", "--ops", ops_str, "--output", "template_已填充.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_ok.returncode, 0, p_ok.stderr)
        xlsx_names = sorted(p.name for p in self.work.glob("*.xlsx"))
        self.assertEqual(xlsx_names, ["source1.xlsx", "source2.xlsx", "template.xlsx", "template_已填充.xlsx"])
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)

        # 6. Inside run_py, save_workbook_delivery with a NEW filename auto-protects opened template/sources
        py_ok = (
            "import json, openpyxl, xlsx_delivery\n"
            "from unittest import mock\n"
            "wb_s1 = openpyxl.load_workbook('source1.xlsx', read_only=True)\n"
            "val = wb_s1.active.cell(row=2, column=2).value\n"
            "wb_s1.close()\n"
            "wb = openpyxl.load_workbook('template.xlsx')\n"
            "wb['Sheet1']['B2'] = val\n"
            "recorded = []\n"
            "def fake_fin(output, protected_inputs, *, status, result=None):\n"
            "    recorded.append((str(output), [str(p) for p in protected_inputs], status))\n"
            "    return {'status': status, 'archive_status': 'success', 'files': [{'output': str(output), 'archive_output': f'output/q1/{output}', 'archive_status': 'copied', 'archive_verified': True}], 'warnings': []}\n"
            "with mock.patch('xlsx_delivery.finalize_delivery', side_effect=fake_fin):\n"
            "    res = xlsx_delivery.save_workbook_delivery(wb, 'custom_已填充.xlsx')\n"
            "wb.close()\n"
            "print(json.dumps({'status': res['status'], 'recorded': recorded}, ensure_ascii=False))\n"
        )
        p_custom = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input=py_ok,
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_custom.returncode, 0, p_custom.stderr)
        custom_out = json.loads(p_custom.stdout.strip())
        self.assertEqual(custom_out["status"], "edited")
        prot_list = custom_out["recorded"][0][1]
        self.assertIn("template.xlsx", prot_list)
        self.assertIn("source1.xlsx", prot_list)
        self.assertEqual((self.work / "template.xlsx").read_bytes(), tpl_bytes)
        self.assertTrue((self.work / "custom_已填充.xlsx").is_file())

    def test_17_autofit_prevents_hash_truncation_by_default(self):
        import datetime
        import xlsx_delivery

        # 1. Formatted numeric/date display estimator covers parens, unit suffixes, and Excel serial dates
        self.assertEqual(autofit_xlsx.format_display_text(-123456.78, '#,##0.00;(#,##0.00);"-"'), "(123,456.78)")
        self.assertEqual(autofit_xlsx.format_display_text(12.34, '#,##0.00"亿元"'), "12.34亿元")
        self.assertRegex(autofit_xlsx.format_display_text(46100, "yyyy-mm-dd"), r"^2026-\d{2}-\d{2}$")

        # 2. edit_xlsx widens modified numeric cols AND dependent formula cols by default (without --autofit-modified)
        #    while preserving wider cols and pre-wrapped note columns
        tpl = self.work / "narrow_tpl.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws["A1"], ws["B1"], ws["C1"], ws["D1"], ws["E1"] = "机构", "余额", "合计公式", "口径说明", "宽列"
        ws["A2"] = "一分行"
        ws["B2"].number_format = "#,##0.00"
        ws["C2"] = "=B2+100"
        ws["C2"].number_format = "#,##0.00"
        ws["D2"] = "这是一段很长的口径说明文字，保持自动换行且不强制撑爆既定列宽"
        ws["D2"].alignment = Alignment(wrap_text=True)
        ws["E2"] = "ok"
        for col, w in (("A", 8.5), ("B", 8.5), ("C", 8.5), ("D", 20.0), ("E", 32.0)):
            ws.column_dimensions[col].width = w
        wb.save(tpl)
        wb.close()

        ops_str = json.dumps({"sheets": {"Sheet1": {"update_cells": {"B2": 123456789.12}}}}, ensure_ascii=False)
        p_def = _run_cli("edit_xlsx.py", ["--input", "narrow_tpl.xlsx", "--ops", ops_str, "--output", "narrow_filled.xlsx"], cwd=self.work)
        self.assertEqual(p_def.returncode, 0, p_def.stderr)
        wb_out = openpyxl.load_workbook(self.work / "narrow_filled.xlsx", data_only=False)
        ws_out = wb_out["Sheet1"]
        self.assertGreaterEqual(ws_out.column_dimensions["B"].width, 18.0)
        self.assertGreaterEqual(ws_out.column_dimensions["C"].width, 18.0)
        self.assertEqual(ws_out.column_dimensions["D"].width, 20.0)
        self.assertEqual(ws_out.column_dimensions["E"].width, 32.0)
        self.assertFalse(ws_out["B2"].alignment and ws_out["B2"].alignment.wrap_text)
        wb_out.close()

        p_no = _run_cli(
            "edit_xlsx.py",
            ["--input", "narrow_tpl.xlsx", "--ops", ops_str, "--output", "narrow_no_fit.xlsx", "--no-autofit-modified"],
            cwd=self.work,
        )
        self.assertEqual(p_no.returncode, 0, p_no.stderr)
        wb_no = openpyxl.load_workbook(self.work / "narrow_no_fit.xlsx", data_only=False)
        self.assertEqual(wb_no["Sheet1"].column_dimensions["B"].width, 8.5)
        wb_no.close()

        # 3. save_workbook_delivery widens narrow numeric/date/formula cols (only_widen=True) by default
        wb_custom = openpyxl.Workbook()
        ws_c = wb_custom.active
        ws_c["A1"], ws_c["B1"], ws_c["C1"], ws_c["D1"] = "日期", "年增量", "双倍公式", "保留宽度"
        ws_c["A2"] = datetime.date(2026, 8, 31)
        ws_c["B2"] = -1234567.89
        ws_c["B2"].number_format = '#,##0.00;(#,##0.00);"-"'
        ws_c["C2"] = "=B2*2"
        ws_c["C2"].number_format = "#,##0.00"
        ws_c["D2"] = "备注"
        ws_c.column_dimensions["D"].width = 28.0
        with mock.patch("xlsx_delivery.finalize_delivery", side_effect=lambda o, p, status="verified": {"status": status, "archive_status": "success", "files": [{"output": str(o), "archive_output": f"output/q1/{o}", "archive_status": "copied", "archive_verified": True}], "warnings": []}):
            orig_cwd = Path.cwd()
            os.chdir(self.work)
            try:
                res_deliv = xlsx_delivery.save_workbook_delivery(wb_custom, "custom_autofit.xlsx")
            finally:
                os.chdir(orig_cwd)
        self.assertEqual(res_deliv["status"], "verified")
        wb_custom.close()

        wb_chk = openpyxl.load_workbook(self.work / "custom_autofit.xlsx", data_only=False)
        ws_chk = wb_chk.active
        self.assertGreaterEqual(ws_chk.column_dimensions["A"].width, 14.0)
        self.assertGreaterEqual(ws_chk.column_dimensions["B"].width, 17.0)
        self.assertGreaterEqual(ws_chk.column_dimensions["C"].width, 18.0)
        self.assertEqual(ws_chk.column_dimensions["D"].width, 28.0)
        wb_chk.close()


if __name__ == "__main__":
    unittest.main()
