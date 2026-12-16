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

    def test_18_et_and_ett_input_support_conversion_and_template_protection(self):
        import struct
        import types
        import _et_compat
        import read_xlsx
        import run_py
        import xlsx_delivery

        def _make_minimal_cfb(streams: list[str]) -> bytes:
            buf = bytearray(512 * 3)
            buf[0:8] = _et_compat.CFB_SIGNATURE
            struct.pack_into("<H", buf, 30, 9)
            struct.pack_into("<I", buf, 48, 1)
            struct.pack_into("<I", buf, 76, 0)
            struct.pack_into("<II", buf, 512, 0xFFFFFFFD, 0xFFFFFFFE)
            entries = [("Root Entry", 5), *[(name, 2) for name in streams]]
            for idx, (name, obj_type) in enumerate(entries[:4]):
                off = 1024 + idx * 128
                enc = (name + "\x00").encode("utf-16-le")
                buf[off : off + len(enc)] = enc
                struct.pack_into("<H", buf, off + 64, len(enc))
                buf[off + 66] = obj_type
            return bytes(buf)

        # 1. OOXML .ett template (with non-standard ContentType) inspect, read, edit -> .xlsx deliverable
        wb_t = openpyxl.Workbook()
        wb_t.template = True
        ws_t = wb_t.active
        ws_t.title = "支行填报"
        ws_t.merge_cells("A1:C1")
        ws_t["A1"] = "2026年个人存款统计表"
        ws_t["A2"], ws_t["B2"], ws_t["C2"] = "机构", "余额(亿元)", "双倍公式"
        ws_t["A3"], ws_t["B3"], ws_t["C3"] = "一分行", None, "=B3*2"
        ws_t["C3"].number_format = "#,##0.00"
        wb_t.save(self.work / "raw_tpl.xltx")
        wb_t.close()
        with zipfile.ZipFile(self.work / "raw_tpl.xltx", "r") as zin, zipfile.ZipFile(self.work / "tpl.ett", "w") as zout:
            for item in zin.infolist():
                payload = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    payload = payload.replace(
                        b"application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
                        b"application/vnd.kingsoft.et.template+xml",
                    )
                zout.writestr(item, payload)
        tpl_bytes = (self.work / "tpl.ett").read_bytes()

        p_sum = _run_cli("inspect_xlsx.py", ["--file", "tpl.ett", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_sum.returncode, 0, p_sum.stderr)
        sum_data = json.loads(p_sum.stdout)["data"]
        self.assertEqual(sum_data["file"], "tpl.ett")
        self.assertEqual(sum_data["format"], "ett-ooxml")
        self.assertTrue(sum_data["sheets"][0]["has_formulas"])

        p_read = _run_cli("read_xlsx.py", ["tpl.ett", "--range", "A1:C3", "--include-styles"], cwd=self.work)
        self.assertEqual(p_read.returncode, 0, p_read.stderr)
        self.assertEqual(json.loads(p_read.stdout)["source_format"], "ett")

        ops = json.dumps({"sheets": {"支行填报": {"update_cells": {"B3": 123456.78}}}}, ensure_ascii=False)
        p_edit = _run_cli("edit_xlsx.py", ["--input", "tpl.ett", "--ops", ops, "--output", "tpl_已填充.xlsx"], cwd=self.work)
        self.assertEqual(p_edit.returncode, 0, p_edit.stderr)
        self.assertEqual((self.work / "tpl.ett").read_bytes(), tpl_bytes)
        with zipfile.ZipFile(self.work / "tpl_已填充.xlsx", "r") as zout_chk:
            ct = zout_chk.read("[Content_Types].xml")
            self.assertIn(b"spreadsheetml.sheet.main+xml", ct)
            self.assertNotIn(b"template.main+xml", ct)
        wb_filled = openpyxl.load_workbook(self.work / "tpl_已填充.xlsx", data_only=False)
        self.assertFalse(wb_filled.template)
        self.assertEqual(wb_filled["支行填报"]["B3"].value, 123456.78)
        self.assertEqual(wb_filled["支行填报"]["C3"].value, "=B3*2")
        self.assertGreaterEqual(wb_filled["支行填报"].column_dimensions["B"].width, 15.0)
        self.assertGreaterEqual(wb_filled["支行填报"].column_dimensions["C"].width, 18.0)
        wb_filled.close()

        # 2. Disguised HTML and TSV .et files work for inspect/read/run_py, while edit rejects non-OOXML templates
        (self.work / "src_html.et").write_text(
            "<table><tr><th>机构</th><th>余额</th></tr><tr><td>二分行</td><td>345.67</td></tr></table>",
            encoding="utf-8",
        )
        (self.work / "src_tsv.et").write_text("机构\t年增量\n二分行\t25.5\n", encoding="utf-8")

        p_html = _run_cli("inspect_xlsx.py", ["--file", "src_html.et", "--mode", "slice"], cwd=self.work)
        self.assertEqual(p_html.returncode, 0, p_html.stderr)
        self.assertEqual(json.loads(p_html.stdout)["data"]["format"], "et-html")
        self.assertEqual(json.loads(p_html.stdout)["data"]["rows"][1]["cells"]["B"], 345.67)

        p_tsv = _run_cli("inspect_xlsx.py", ["--file", "src_tsv.et", "--mode", "slice"], cwd=self.work)
        self.assertEqual(p_tsv.returncode, 0, p_tsv.stderr)
        self.assertEqual(json.loads(p_tsv.stdout)["data"]["format"], "et-text")
        self.assertEqual(json.loads(p_tsv.stdout)["data"]["rows"][1]["cells"]["A"], "二分行")

        p_html_tpl = _run_cli(
            "edit_xlsx.py",
            ["--input", "src_html.et", "--ops", json.dumps({"sheets": {"Table1": {"update_cells": {"B2": 1}}}}), "--output", "filled_html.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_html_tpl.returncode, 0, p_html_tpl.stderr)
        wb_ht = openpyxl.load_workbook(self.work / "filled_html.xlsx", data_only=True)
        self.assertEqual(wb_ht["Table1"]["B2"].value, 1)
        wb_ht.close()

        # 3. run_py supports openpyxl.load_workbook(.et/.ett), pd.read_excel(.et), protects .et/.ett against overwrite,
        #    and cleans up temp artifacts cleanly
        runpy_script = (
            "import json, openpyxl, xlsx_delivery\n"
            "from unittest import mock\n"
            "wb_s = openpyxl.load_workbook('src_html.et', read_only=True)\n"
            "val = wb_s.active.cell(row=2, column=2).value\n"
            "wb_s.close()\n"
            "wb_t = openpyxl.load_workbook('tpl.ett')\n"
            "wb_t['支行填报']['B3'] = val\n"
            "recorded = []\n"
            "def fake_fin(output, protected_inputs, *, status, result=None):\n"
            "    recorded.append([str(p) for p in protected_inputs])\n"
            "    return {'status': status, 'archive_status': 'success', 'files': [{'output': str(output), 'archive_output': f'output/q1/{output}', 'archive_status': 'copied', 'archive_verified': True}], 'warnings': []}\n"
            "with mock.patch('xlsx_delivery.finalize_delivery', side_effect=fake_fin):\n"
            "    res = xlsx_delivery.save_workbook_delivery(wb_t, 'runpy_ett_filled.xlsx')\n"
            "wb_t.close()\n"
            "print(json.dumps({'val': val, 'status': res['status'], 'prot': recorded[0]}, ensure_ascii=False))\n"
        )
        p_rpy = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input=runpy_script,
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_rpy.returncode, 0, p_rpy.stderr)
        rpy_out = json.loads(p_rpy.stdout.strip())
        self.assertEqual(rpy_out["val"], 345.67)
        self.assertEqual(rpy_out["status"], "edited")
        self.assertIn("tpl.ett", rpy_out["prot"])
        self.assertIn("src_html.et", rpy_out["prot"])

        # Refuse in-place wb.save('tpl.ett'), while allowing saving decoded .et to a NEW .xlsx file
        p_blk = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input="import openpyxl\nwb = openpyxl.load_workbook('tpl.ett')\nwb.save('tpl.ett')\n",
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertNotEqual(p_blk.returncode, 0)
        self.assertEqual((self.work / "tpl.ett").read_bytes(), tpl_bytes)

        p_ok_et = subprocess.run(
            [sys.executable, "-I", "-B", str(SCRIPTS_DIR / "run_py.py"), "-"],
            input="import openpyxl, xlsx_delivery\nwb = openpyxl.load_workbook('src_html.et')\nxlsx_delivery.save_workbook_delivery(wb, 'out_from_et.xlsx')\n",
            cwd=str(self.work),
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(p_ok_et.returncode, 0, p_ok_et.stderr)
        self.assertTrue((self.work / "out_from_et.xlsx").is_file())

        # Verify pd.read_excel patch intercepts .et/.ett cleanly when pandas module is present
        seen_io = []
        fake_pd = types.SimpleNamespace(read_excel=lambda io_arg, **_kw: seen_io.append(io_arg) or "df_ok")
        old_cwd = Path.cwd()
        self.addCleanup(os.chdir, old_cwd)
        os.chdir(self.work)
        with mock.patch.dict(sys.modules, {"pandas": fake_pd}):
            run_py._PATCHED_REFS.pop("pd_read_excel", None)
            run_py._patch_pandas_read_excel()
            res_pd = fake_pd.read_excel("src_html.et")
            run_py._cleanup_et_cache()
        self.assertEqual(res_pd, "df_ok")
        self.assertTrue(seen_io[0].endswith(".xlsx"))

        # 4. Encrypted & proprietary CFB .et handling (plus mocked soffice & xlrd decoders)
        (self.work / "enc.et").write_bytes(_make_minimal_cfb(["EncryptionInfo", "EncryptedPackage"]))
        p_enc = _run_cli("inspect_xlsx.py", ["--file", "enc.et"], cwd=self.work)
        self.assertNotEqual(p_enc.returncode, 0)
        self.assertIn("加密", json.loads(p_enc.stdout)["message"])

        (self.work / "prop.et").write_bytes(_make_minimal_cfb(["Workbook", "ETStream"]))
        p_prop = _run_cli("inspect_xlsx.py", ["--file", "prop.et"], cwd=self.work)
        self.assertNotEqual(p_prop.returncode, 0)
        self.assertIn("ETStream", json.loads(p_prop.stdout)["message"])

        # Mocked soffice conversion enables full CFB inspect + lossless template edit
        def _fake_soffice(src_arg: Path, timeout: int = 45):
            del src_arg, timeout
            tmp_dir = Path(tempfile.mkdtemp(prefix="test_lo_"))
            out_x = tmp_dir / "lo_out.xlsx"
            shutil.copyfile(self.work / "raw_tpl.xltx", out_x)
            wb_lo = openpyxl.load_workbook(out_x)
            wb_lo.template = False
            wb_lo.save(out_x)
            wb_lo.close()
            return _et_compat.PreparedETWorkbook(
                path=out_x,
                source_path=self.work / "prop.et",
                tmp_dir=tmp_dir,
                kind="cfb",
                backend="soffice",
                lossy=False,
                warning="converted via soffice",
            )

        with mock.patch.object(_et_compat, "convert_et_via_soffice", side_effect=_fake_soffice):
            buf_out = io.StringIO()
            with redirect_stdout(buf_out):
                rc_insp = inspect_xlsx.main(["--file", "prop.et", "--mode", "summary"])
            self.assertEqual(rc_insp, 0)
            self.assertEqual(json.loads(buf_out.getvalue())["data"]["format"], "et-soffice")

            buf_edit = io.StringIO()
            with redirect_stdout(buf_edit), redirect_stderr(io.StringIO()):
                rc_ed = edit_xlsx.main(["--input", "prop.et", "--ops", ops, "--output", "prop_filled.xlsx"])
            self.assertEqual(rc_ed, 0)
            self.assertTrue((self.work / "prop_filled.xlsx").is_file())

        # Mocked xlrd decoder allows CFB inspect/read but refuses lossy template edit
        class _FakeCell:
            def __init__(self, ctype, value):
                self.ctype = ctype
                self.value = value

        class _FakeSheet:
            name = "支行表"
            nrows = 2
            ncols = 2
            merged_cells = []

            def cell(self, r, c):
                grid = [["机构", "余额"], ["三分行", 99.5]]
                return _FakeCell(1 if isinstance(grid[r][c], str) else 2, grid[r][c])

        class _FakeBook:
            datemode = 0

            def sheets(self):
                return [_FakeSheet()]

        fake_xlrd = types.ModuleType("xlrd")
        fake_xlrd.XL_CELL_EMPTY = 0
        fake_xlrd.XL_CELL_DATE = 3
        fake_xlrd.XL_CELL_BOOLEAN = 4
        fake_xlrd.open_workbook = lambda **_kw: _FakeBook()
        with mock.patch.dict(sys.modules, {"xlrd": fake_xlrd}), \
                mock.patch.object(_et_compat, "convert_et_via_soffice", return_value=None):
            buf_xlrd = io.StringIO()
            with redirect_stdout(buf_xlrd):
                rc_x = inspect_xlsx.main(["--file", "prop.et", "--mode", "slice"])
            self.assertEqual(rc_x, 0)
            x_payload = json.loads(buf_xlrd.getvalue())["data"]
            self.assertEqual(x_payload["format"], "et-xlrd")
            self.assertEqual(x_payload["rows"][1]["cells"]["B"], 99.5)

            buf_rx = io.StringIO()
            with redirect_stdout(buf_rx):
                rc_rx = read_xlsx.main(["prop.et"])
            self.assertEqual(rc_rx, 0)
            self.assertEqual(json.loads(buf_rx.getvalue())["conversion_backend"], "xlrd")

            ops_prop = json.dumps({"sheets": {"支行表": {"update_cells": {"B2": 188.5}}}})
            buf_ed_ok = io.StringIO()
            with redirect_stdout(buf_ed_ok), redirect_stderr(io.StringIO()):
                rc_ed_ok = edit_xlsx.main(["--input", "prop.et", "--ops", ops_prop, "--output", "prop_xlrd_filled.xlsx"])
            self.assertEqual(rc_ed_ok, 0, buf_ed_ok.getvalue())
            wb_pf = openpyxl.load_workbook("prop_xlrd_filled.xlsx", data_only=True)
            self.assertEqual(wb_pf["支行表"]["B2"].value, 188.5)
            wb_pf.close()

        # Mocked python_calamine fallback when xlrd and soffice are both absent
        import datetime

        class _FakeCalSheet:
            def to_python(self, skip_empty_area=False):
                del skip_empty_area
                return [["日期", "金额"], [datetime.datetime(2026, 6, 30, 0, 0), 88.5]]

        class _FakeCalBook:
            sheet_names = ["汇总"]

            def get_sheet_by_name(self, name):
                del name
                return _FakeCalSheet()

        fake_cal = types.SimpleNamespace(
            CalamineWorkbook=types.SimpleNamespace(from_object=lambda _bio: _FakeCalBook())
        )
        with mock.patch.dict(sys.modules, {"python_calamine": fake_cal}), \
                mock.patch.object(_et_compat, "convert_et_via_soffice", return_value=None):
            buf_cal = io.StringIO()
            with redirect_stdout(buf_cal):
                rc_cal = inspect_xlsx.main(["--file", "prop.et", "--mode", "slice"])
            self.assertEqual(rc_cal, 0)
            cal_data = json.loads(buf_cal.getvalue())["data"]
            self.assertEqual(cal_data["format"], "et-calamine")
            self.assertEqual(cal_data["rows"][1]["cells"]["A"], "2026-06-30")
            self.assertEqual(cal_data["rows"][1]["cells"]["B"], 88.5)


        # 5. Pure-Python CFB + BIFF8 reader (including CONTINUE SST, MiniFAT, dates, merges, formulas)
        #    and CFB zlib-OOXML support when xlrd/calamine/soffice are all absent
        import datetime
        import zlib
        import _biff_compat

        def _pack_rec(opcode: int, payload: bytes) -> bytes:
            return struct.pack("<HH", opcode, len(payload)) + payload

        def _pack_u16_str(text: str, *, one_byte: bool = False) -> bytes:
            raw_u = text.encode("utf-16-le")
            hdr = struct.pack("<BB" if one_byte else "<HB", len(text), 1)
            return hdr + raw_u

        def _build_full_cfb(streams_dict: dict[str, bytes], *, use_minifat: bool = False) -> bytes:
            # Build clean 512-byte sector OLE2 CFB storing arbitrary regular or MiniFAT streams.
            sec_size = 512
            fat_entries: list[int] = [0xFFFFFFFD, 0xFFFFFFFE]  # sec 0 = FAT, sec 1 = Dir
            data_sectors: list[bytes] = []
            dir_specs: list[tuple[str, int, int, int]] = []
            mini_fat: list[int] = []
            mini_chunks: list[bytes] = []

            def _append_regular_stream(payload: bytes) -> tuple[int, int]:
                if not payload:
                    return 0xFFFFFFFE, 0
                start = len(fat_entries)
                n_sec = (len(payload) + sec_size - 1) // sec_size
                padded = payload.ljust(n_sec * sec_size, b"\x00")
                for i in range(n_sec):
                    sid = len(fat_entries)
                    fat_entries.append(0xFFFFFFFE if i == n_sec - 1 else sid + 1)
                    data_sectors.append(padded[i * sec_size : (i + 1) * sec_size])
                return start, len(payload)

            for sname, sdata in streams_dict.items():
                if use_minifat and len(sdata) < 4096:
                    mstart = len(mini_fat)
                    n_m = (len(sdata) + 63) // 64
                    mpad = sdata.ljust(n_m * 64, b"\x00")
                    for i in range(n_m):
                        msid = len(mini_fat)
                        mini_fat.append(0xFFFFFFFE if i == n_m - 1 else msid + 1)
                        mini_chunks.append(mpad[i * 64 : (i + 1) * 64])
                    dir_specs.append((sname, 2, mstart, len(sdata)))
                else:
                    rstart, rsize = _append_regular_stream(sdata)
                    dir_specs.append((sname, 2, rstart, rsize))

            minifat_start, minifat_cnt = 0xFFFFFFFE, 0
            root_start, root_size = 0xFFFFFFFE, 0
            if mini_chunks:
                root_start, root_size = _append_regular_stream(b"".join(mini_chunks))
                mf_bytes = struct.pack(f"<{len(mini_fat)}I", *mini_fat)
                minifat_start, _ = _append_regular_stream(mf_bytes)
                minifat_cnt = 1

            dir_buf = bytearray(sec_size)
            all_dirs = [("Root Entry", 5, root_start, root_size), *dir_specs]
            for idx, (dname, dtype, dstart, dsize) in enumerate(all_dirs[:4]):
                off = idx * 128
                enc = (dname + "\x00").encode("utf-16-le")
                dir_buf[off : off + len(enc)] = enc
                struct.pack_into("<H", dir_buf, off + 64, len(enc))
                dir_buf[off + 66] = dtype
                struct.pack_into("<II", dir_buf, off + 116, dstart, dsize)

            hdr = bytearray(sec_size)
            hdr[0:8] = _biff_compat.CFB_SIGNATURE
            struct.pack_into("<H", hdr, 26, 3)
            struct.pack_into("<H", hdr, 28, 0xFFFE)
            struct.pack_into("<HH", hdr, 30, 9, 6)
            struct.pack_into("<I", hdr, 44, 1)  # 1 FAT sector
            struct.pack_into("<I", hdr, 48, 1)  # dir at sec 1
            struct.pack_into("<I", hdr, 56, 4096)
            struct.pack_into("<III", hdr, 60, minifat_start, minifat_cnt, 0xFFFFFFFE)
            difat = [0xFFFFFFFF] * 109
            difat[0] = 0
            struct.pack_into("<109I", hdr, 76, *difat)

            fat_buf = bytearray(struct.pack(f"<{len(fat_entries)}I", *fat_entries))
            fat_buf.extend(b"\xff" * (sec_size - len(fat_buf)))
            return bytes(hdr) + bytes(fat_buf) + bytes(dir_buf) + b"".join(data_sectors)

        # Build BIFF8 stream with SST spanning CONTINUE boundary, XF date format, RK/MULRK, BOOLERR, FORMULA+STRING, MERGEDCELLS
        g_head = (
            _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0005, 0x0DBB, 0x07CC))
            + _pack_rec(0x0042, struct.pack("<H", 1200))
            + _pack_rec(0x0022, struct.pack("<H", 0))
            + _pack_rec(0x00E0, struct.pack("<HH", 0, 0))    # xf 0: General
            + _pack_rec(0x00E0, struct.pack("<HH", 0, 14))   # xf 1: built-in date format 14
        )
        # String 0 ("标题合并"), String 1 split across SST + CONTINUE ("一" in SST, "分行" in CONTINUE!)
        s0_bytes = _pack_u16_str("标题合并")
        s1_head = struct.pack("<HB", 3, 1) + "一".encode("utf-16-le")
        s1_cont = b"\x01" + "分行".encode("utf-16-le")
        sst_rec = _pack_rec(0x00FC, struct.pack("<II", 2, 2) + s0_bytes + s1_head) + _pack_rec(0x003C, s1_cont)

        ws_body = (
            _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0010, 0x0DBB, 0x07CC))
            + _pack_rec(0x00FD, struct.pack("<HHHI", 0, 0, 0, 0))                 # A1 = "标题合并"
            + _pack_rec(0x00E5, struct.pack("<HHHHH", 1, 0, 0, 0, 1))              # merge A1:B1
            + _pack_rec(0x00FD, struct.pack("<HHHI", 1, 0, 0, 1))                 # A2 = "一分行" (split SST!)
            + _pack_rec(0x027E, struct.pack("<HHHI", 1, 1, 0, ((-125 << 2) | 0x02) & 0xFFFFFFFF))  # B2 = -125 (signed RK int)
            + _pack_rec(0x027E, struct.pack("<HHHI", 1, 2, 0, (12345 << 2) | 0x03))  # C2 = 123.45 (RK div100)
            + _pack_rec(0x0203, struct.pack("<HHHd", 1, 3, 1, 46203.0))            # D2 = 2026-06-30 (date xf=1)
            + _pack_rec(0x0205, struct.pack("<HHHBB", 2, 0, 0, 1, 0))              # A3 = True
            + _pack_rec(0x0205, struct.pack("<HHHBB", 2, 1, 0, 0x07, 1))           # B3 = #DIV/0!
            + _pack_rec(0x0006, struct.pack("<HHHd", 2, 2, 0, 99.5) + b"\x00\x00\x00\x00\x00\x00\x00\x00")  # C3 formula
            + _pack_rec(0x0006, struct.pack("<HHHBB4sH", 2, 3, 0, 0, 0, b"\x00" * 4, 0xFFFF) + b"\x00\x00\x00\x00\x00\x00\x00\x00")
            + _pack_rec(0x0207, _pack_u16_str("合格"))                             # D3 cached string formula
            + _pack_rec(0x000A, b"")
        )
        bs_placeholder = _pack_rec(0x0085, struct.pack("<IH", 0, 0) + _pack_u16_str("存款明细", one_byte=True))
        eof_rec = _pack_rec(0x000A, b"")
        ws_offset = len(g_head + bs_placeholder + sst_rec + eof_rec)
        bs_real = _pack_rec(0x0085, struct.pack("<IH", ws_offset, 0) + _pack_u16_str("存款明细", one_byte=True))
        biff_stream = g_head + bs_real + sst_rec + eof_rec + ws_body

        # Put under WPS variant stream name 'Workbooks' inside MiniFAT CFB (<4096B if padded or regular)
        (self.work / "biff_mini.et").write_bytes(_build_full_cfb({"Workbooks": biff_stream}, use_minifat=True))
        (self.work / "biff_reg.xls").write_bytes(_build_full_cfb({"Workbook": biff_stream}, use_minifat=False))

        p_biff = _run_cli(
            "inspect_xlsx.py",
            ["--file", "biff_mini.et", "--mode", "slice", "--rows", "1:3", "--unmerge-fill"],
            cwd=self.work,
        )
        self.assertEqual(p_biff.returncode, 0, p_biff.stderr)
        b_res = json.loads(p_biff.stdout)["data"]
        self.assertEqual(b_res["format"], "et-biff-stdlib")
        self.assertEqual(b_res["sheet"], "存款明细")
        self.assertEqual(b_res["rows"][0]["cells"]["B"], "标题合并")
        self.assertEqual(b_res["rows"][1]["cells"]["A"], "一分行")
        self.assertEqual(b_res["rows"][1]["cells"]["B"], -125)
        self.assertAlmostEqual(b_res["rows"][1]["cells"]["C"], 123.45)
        self.assertEqual(b_res["rows"][1]["cells"]["D"], "2026-06-30")
        self.assertIs(b_res["rows"][2]["cells"]["A"], True)
        self.assertEqual(b_res["rows"][2]["cells"]["B"], "#DIV/0!")
        self.assertEqual(b_res["rows"][2]["cells"]["C"], 99.5)
        self.assertEqual(b_res["rows"][2]["cells"]["D"], "合格")

        # Pure-Python BIFF8 also works via read_xlsx.py and legacy .xls without xlrd
        p_biff_r = _run_cli("read_xlsx.py", ["biff_mini.et"], cwd=self.work)
        self.assertEqual(p_biff_r.returncode, 0, p_biff_r.stderr)
        self.assertEqual(json.loads(p_biff_r.stdout)["conversion_backend"], "biff-stdlib")

        p_xls_r = _run_cli("inspect_xlsx.py", ["--file", "biff_reg.xls", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_xls_r.returncode, 0, p_xls_r.stderr)
        self.assertEqual(json.loads(p_xls_r.stdout)["data"]["sheets"][0]["name"], "存款明细")

        # Embedded zlib-compressed OOXML inside CFB ETStream supports LOSSLESS inspect + template edit!
        zlib_et = zlib.compress((self.work / "tpl.ett").read_bytes())
        (self.work / "cfb_zlib_tpl.ett").write_bytes(_build_full_cfb({"ETStream": zlib_et}, use_minifat=False))
        p_cz = _run_cli("edit_xlsx.py", ["--input", "cfb_zlib_tpl.ett", "--ops", ops, "--output", "cfb_zlib_filled.xlsx"], cwd=self.work)
        self.assertEqual(p_cz.returncode, 0, p_cz.stderr)
        wb_cz = openpyxl.load_workbook(self.work / "cfb_zlib_filled.xlsx", data_only=False)
        self.assertEqual(wb_cz["支行填报"]["B3"].value, 123456.78)
        self.assertEqual(wb_cz["支行填报"]["C3"].value, "=B3*2")
        wb_cz.close()

        # FILEPASS BIFF record triggers clear encryption rejection
        enc_biff = _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0005, 0, 0)) + _pack_rec(0x002F, b"\x01\x00\x02\x00") + _pack_rec(0x000A, b"")
        (self.work / "biff_enc.et").write_bytes(_build_full_cfb({"Workbook": enc_biff}, use_minifat=False))
        p_benc = _run_cli("inspect_xlsx.py", ["--file", "biff_enc.et"], cwd=self.work)
        self.assertNotEqual(p_benc.returncode, 0)
        self.assertIn("FILEPASS", json.loads(p_benc.stdout)["message"])

        # Proprietary ETStream non-BIFF reports exact stream list & header bytes
        (self.work / "raw_etstream.et").write_bytes(_build_full_cfb({"ETStream": b"\xaa\xbb\xcc\xdd12345678"}, use_minifat=True))
        p_raw = _run_cli("inspect_xlsx.py", ["--file", "raw_etstream.et"], cwd=self.work)
        self.assertNotEqual(p_raw.returncode, 0)
        msg_raw = json.loads(p_raw.stdout)["message"]
        self.assertIn("ETStream(12B, head=aabbccdd", msg_raw)

        # Fake PK header inside ETStream must never trigger unhandled KeyError in inspect_xlsx or read_xlsx
        fake_pk = zlib.compress(b"PK\x03\x04not_a_real_ooxml_zip_payload")
        (self.work / "fake_pk_et.et").write_bytes(_build_full_cfb({"ETStream": fake_pk}, use_minifat=True))
        p_fpk = _run_cli("inspect_xlsx.py", ["--file", "fake_pk_et.et"], cwd=self.work)
        self.assertNotEqual(p_fpk.returncode, 0)
        self.assertIn("ETStream", json.loads(p_fpk.stdout)["message"])
        p_fpk_r = _run_cli("read_xlsx.py", ["fake_pk_et.et"], cwd=self.work)
        self.assertNotEqual(p_fpk_r.returncode, 0)
        self.assertEqual(json.loads(p_fpk_r.stdout)["status"], "unsupported")

        # BIFF8 with giant MERGEDCELLS (65536x256), control chars (\x00\x07), and NaN float must not OOM or crash
        nan_bytes = struct.pack("<d", float("nan"))
        giant_ws = (
            _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0010, 0x0DBB, 0x07CC))
            + _pack_rec(0x00FD, struct.pack("<HHHI", 0, 0, 0, 0))
            + _pack_rec(0x0204, struct.pack("<HHH", 1, 0, 0) + _pack_u16_str("清洗\x00\x07文本"))
            + _pack_rec(0x0203, struct.pack("<HHH", 1, 1, 0) + nan_bytes)
            + _pack_rec(0x00E5, struct.pack("<HHHHH", 1, 0, 65535, 0, 255))
            + _pack_rec(0x000A, b"")
        )
        giant_bs = _pack_rec(0x0085, struct.pack("<IH", len(g_head + bs_placeholder + sst_rec + eof_rec), 0) + _pack_u16_str("大跨度表", one_byte=True))
        giant_biff = g_head + giant_bs + sst_rec + eof_rec + giant_ws
        (self.work / "giant_merge.et").write_bytes(_build_full_cfb({"Workbook": giant_biff}, use_minifat=False))
        p_giant = _run_cli("inspect_xlsx.py", ["--file", "giant_merge.et", "--mode", "slice", "--rows", "1:5"], cwd=self.work)
        self.assertEqual(p_giant.returncode, 0, p_giant.stderr)
        g_data = json.loads(p_giant.stdout)["data"]
        self.assertEqual(g_data["sheet"], "大跨度表")
        self.assertEqual(g_data["rows"][0]["cells"]["A"], "标题合并")
        p_giant_r = _run_cli("read_xlsx.py", ["giant_merge.et"], cwd=self.work)
        self.assertEqual(p_giant_r.returncode, 0, p_giant_r.stderr)
        gr_cells = {c["coord"]: c["value"] for r in json.loads(p_giant_r.stdout)["sheets"][0]["rows"] for c in r}
        self.assertEqual(gr_cells["A2"], "清洗文本")
        self.assertNotIn("B2", gr_cells)

        # Corrupt CFB DIFAT header must fail cleanly without hanging or OOM
        corrupt_cfb = bytearray(_build_full_cfb({"ETStream": b"\xaa\xbb"}, use_minifat=False))
        struct.pack_into("<I", corrupt_cfb, 44, 0x0FFFFFFF)
        struct.pack_into("<I", corrupt_cfb, 68, 2)
        (self.work / "corrupt_difat.et").write_bytes(bytes(corrupt_cfb))
        p_bad_cfb = _run_cli("inspect_xlsx.py", ["--file", "corrupt_difat.et"], cwd=self.work)
        self.assertNotEqual(p_bad_cfb.returncode, 0)
        self.assertIn("无法读取", json.loads(p_bad_cfb.stdout)["message"])

        # OOXML .et with mixed-case xl/Workbook.xml loads and edits cleanly to .xlsx
        with zipfile.ZipFile(self.work / "tpl.ett", "r") as zin, zipfile.ZipFile(self.work / "case_tpl.et", "w") as zout:
            for item in zin.infolist():
                out_n = "xl/Workbook.xml" if item.filename.lower() == "xl/workbook.xml" else item.filename
                zout.writestr(out_n, zin.read(item.filename))
        p_case = _run_cli("edit_xlsx.py", ["--input", "case_tpl.et", "--ops", ops, "--output", "case_filled.xlsx"], cwd=self.work)
        self.assertEqual(p_case.returncode, 0, p_case.stderr)
        self.assertTrue((self.work / "case_filled.xlsx").is_file())

        # Root-layout .et (workbook.xml without xl/), missing _rels/.rels, UTF-8 BOM [Content_Types].xml, and hidden sheet state
        wb_vis_hid = openpyxl.Workbook()
        ws_main = wb_vis_hid.active
        ws_main.title = "主表"
        ws_main["A1"] = "机构"
        ws_main["B1"] = "余额"
        ws_hid = wb_vis_hid.create_sheet("隐藏参数")
        ws_hid.sheet_state = "hidden"
        ws_hid["A1"] = "系数"
        wb_vis_hid.save(self.work / "vis_hid_src.xlsx")
        wb_vis_hid.close()

        with zipfile.ZipFile(self.work / "vis_hid_src.xlsx", "r") as zin, zipfile.ZipFile(self.work / "root_no_rels.et", "w") as zout:
            for item in zin.infolist():
                low = item.filename.lower()
                if low == "_rels/.rels":
                    continue
                payload = zin.read(item.filename)
                if low == "[content_types].xml":
                    payload = b"\xef\xbb\xbf" + payload.replace(b"/xl/", b"/")
                    zout.writestr(item.filename, payload)
                elif low.startswith("xl/"):
                    zout.writestr(item.filename[3:], payload)
                else:
                    zout.writestr(item.filename, payload)

        p_root_sum = _run_cli("inspect_xlsx.py", ["--file", "root_no_rels.et", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_root_sum.returncode, 0, p_root_sum.stderr)
        r_sheets = json.loads(p_root_sum.stdout)["data"]["sheets"]
        self.assertNotIn("sheet_state", r_sheets[0])
        self.assertEqual(r_sheets[1]["sheet_state"], "hidden")

        # XML fallback handles GBK XML, sequential <row>/<c> missing r="A1" (plus empty <c/> gap), and hidden sheet_state
        gbk_sheet = (
            '<?xml version="1.0" encoding="GBK"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            '<row><c/><c t="inlineStr"><is><t>中文表头</t></is></c><c><v>123.5</v></c></row>'
            '</sheetData></worksheet>'
        ).encode("gbk")
        with zipfile.ZipFile(self.work / "xml_seq_fallback.et", "w") as zout:
            zout.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.wps-office.et.workbook"/></Types>',
            )
            zout.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                '<sheet name="顺序坐标" sheetId="1" state="hidden" r:id="rId1"/></sheets></workbook>',
            )
            zout.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
            )
            zout.writestr("xl/styles.xml", b"<broken-style")  # trigger openpyxl -> stdlib XML fallback cleanly
            zout.writestr("xl/worksheets/sheet1.xml", gbk_sheet)

        p_seq_i = _run_cli("inspect_xlsx.py", ["--file", "xml_seq_fallback.et", "--mode", "slice", "--rows", "1:1"], cwd=self.work)
        self.assertEqual(p_seq_i.returncode, 0, p_seq_i.stderr)
        seq_data = json.loads(p_seq_i.stdout)["data"]
        self.assertEqual(seq_data["rows"][0]["cells"]["B"], "中文表头")
        self.assertEqual(seq_data["rows"][0]["cells"]["C"], 123.5)

        p_seq_r = _run_cli("read_xlsx.py", ["xml_seq_fallback.et"], cwd=self.work)
        self.assertEqual(p_seq_r.returncode, 0, p_seq_r.stderr)
        seq_rd = json.loads(p_seq_r.stdout)["sheets"][0]
        self.assertEqual(seq_rd["sheet_state"], "hidden")
        self.assertEqual(seq_rd["rows"][0][0]["coord"], "B1")
        self.assertEqual(seq_rd["rows"][0][1]["coord"], "C1")




    def test_19_cloud_sandbox_et_xls_and_template_guards(self):
        """Verify P0/P1 cloud-sandbox upgrades: BIFF phonetic+numfmt, .xls full pipeline, OOXML self-heal, edit guards, fullCalcOnLoad, and static audit."""
        import struct
        import zipfile
        import openpyxl

        # 1. BIFF8 .xls & .et with Asian phonetic flag (0x04) + percentage number_format (0x0A -> 0.00%)
        def _pack_rec(op: int, payload: bytes) -> bytes:
            return struct.pack("<HH", op, len(payload)) + payload

        def _build_cfb(streams: dict[str, bytes]) -> bytes:
            sec_size = 512
            fat_entries: list[int] = [0xFFFFFFFD, 0xFFFFFFFE]  # sec 0=FAT, sec 1=Dir
            body_secs: list[bytes] = []
            dir_buf = bytearray(sec_size)
            root_n = ("Root Entry\x00").encode("utf-16-le")
            dir_buf[0 : len(root_n)] = root_n
            struct.pack_into("<H", dir_buf, 64, len(root_n))
            dir_buf[66] = 5
            struct.pack_into("<III", dir_buf, 68, 0xFFFFFFFF, 0xFFFFFFFF, 1 if streams else 0xFFFFFFFF)
            struct.pack_into("<II", dir_buf, 116, 0xFFFFFFFE, 0)
            for idx, (sname, sdata) in enumerate(streams.items(), start=1):
                padded = sdata + b"\x00" * ((sec_size - (len(sdata) % sec_size)) % sec_size)
                if len(padded) < 4096:
                    padded += b"\x00" * (4096 - len(padded))
                n_secs = len(padded) // sec_size
                start_sid = len(fat_entries)
                for k in range(n_secs):
                    body_secs.append(padded[k * sec_size : (k + 1) * sec_size])
                    fat_entries.append(start_sid + k + 1 if k + 1 < n_secs else 0xFFFFFFFE)
                off = idx * 128
                rn = (sname + "\x00").encode("utf-16-le")
                dir_buf[off : off + len(rn)] = rn
                struct.pack_into("<H", dir_buf, off + 64, len(rn))
                dir_buf[off + 66] = 2
                struct.pack_into("<III", dir_buf, off + 68, 0xFFFFFFFF, 0xFFFFFFFF, 0xFFFFFFFF)
                struct.pack_into("<II", dir_buf, off + 116, start_sid, len(sdata))
            fat_sec = bytearray(sec_size)
            for i in range(128):
                val = fat_entries[i] if i < len(fat_entries) else 0xFFFFFFFF
                struct.pack_into("<I", fat_sec, i * 4, val)
            hdr = bytearray(sec_size)
            hdr[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
            struct.pack_into("<HH", hdr, 24, 0x003E, 0x0003)
            struct.pack_into("<H", hdr, 28, 0xFFFE)
            struct.pack_into("<HH", hdr, 30, 9, 6)
            struct.pack_into("<I", hdr, 44, 1)
            struct.pack_into("<I", hdr, 48, 1)
            struct.pack_into("<I", hdr, 56, 4096)
            struct.pack_into("<II", hdr, 60, 0xFFFFFFFE, 0)
            struct.pack_into("<II", hdr, 68, 0xFFFFFFFE, 0)
            for slot in range(109):
                struct.pack_into("<I", hdr, 76 + slot * 4, 0 if slot == 0 else 0xFFFFFFFF)
            return bytes(hdr) + bytes(fat_sec) + bytes(dir_buf) + b"".join(body_secs)

        # Build BIFF8 stream: XF[0]=General, XF[1]=fmt 10 (0.00%); LABEL with Asian phonetic flag (0x04 | 0x01)
        g_bof = _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0005, 0, 0))
        xf0 = _pack_rec(0x00E0, struct.pack("<HH", 0, 0) + b"\x00" * 16)
        xf1 = _pack_rec(0x00E0, struct.pack("<HH", 0, 10) + b"\x00" * 16)  # built-in 0.00%
        eof = _pack_rec(0x000A, b"")
        ws_bof = _pack_rec(0x0809, struct.pack("<HHHH", 0x0600, 0x0010, 0, 0))
        zh_txt = "个人存款增速".encode("utf-16-le")
        phonetic_ext = b"\xde\xad\xbe\xef\x01\x02"
        # LABEL (0x0204): row=0, col=0, xf=0, cch=6, flags=0x05 (utf16 + ext/phonetic), ext_size=6, text, ext_data
        lbl_rec = _pack_rec(
            0x0204,
            struct.pack("<HHHHBI", 0, 0, 0, 6, 0x05, len(phonetic_ext)) + zh_txt + phonetic_ext,
        )
        num_rec = _pack_rec(0x0203, struct.pack("<HHHd", 0, 1, 1, 0.215))  # B1 = 0.215 with XF 1 (0.00%)
        ws_body = ws_bof + lbl_rec + num_rec + eof
        bs_name = b"\x05\x00Sheet"
        bs_placeholder = _pack_rec(0x0085, struct.pack("<IBB", 0, 0, 0) + bs_name)
        ws_offset = len(g_bof + xf0 + xf1 + bs_placeholder + eof)
        bs_real = _pack_rec(0x0085, struct.pack("<IBB", ws_offset, 0, 0) + bs_name)
        biff_stream = g_bof + xf0 + xf1 + bs_real + eof + ws_body

        # Wrap under Workbooks so xlrd won't claim it and biff-stdlib decodes it with number_format + phonetic fix
        (self.work / "biff_pct.et").write_bytes(_build_cfb({"Workbooks": biff_stream}))
        (self.work / "biff_pct.xls").write_bytes(_build_cfb({"Workbooks": biff_stream}))
        (self.work / "html_src.xls").write_text(
            "<html><body><table><tr><td>机构</td><td>余额</td></tr><tr><td>一分行</td><td>888.5</td></tr></table></body></html>",
            encoding="utf-8",
        )

        # inspect_xlsx summary exposes et_capabilities.editable_template == True (rebuilt_xlsx mode)
        p_et_sum = _run_cli("inspect_xlsx.py", ["--file", "biff_pct.et", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_et_sum.returncode, 0, p_et_sum.stderr)
        et_sum = json.loads(p_et_sum.stdout)["data"]
        self.assertTrue(et_sum["et_capabilities"]["editable_template"])
        self.assertEqual(et_sum["et_capabilities"]["template_mode"], "rebuilt_xlsx")
        self.assertTrue(et_sum["et_capabilities"]["readable"])

        # read_xlsx --include-styles preserves Chinese phonetic string without garbling AND preserves 0.00% number_format
        p_et_rd = _run_cli("read_xlsx.py", ["biff_pct.et", "--include-styles"], cwd=self.work)
        self.assertEqual(p_et_rd.returncode, 0, p_et_rd.stderr)
        rd_row = json.loads(p_et_rd.stdout)["sheets"][0]["rows"][0]
        self.assertEqual(rd_row[0]["value"], "个人存款增速")
        self.assertAlmostEqual(rd_row[1]["value"], 0.215, places=6)
        self.assertEqual(rd_row[1]["number_format"], "0.00%")

        # .xls full pipeline: read_xlsx + run_py (openpyxl) work on both HTML .xls and BIFF .xls
        p_xls_html_rd = _run_cli("read_xlsx.py", ["html_src.xls"], cwd=self.work)
        self.assertEqual(p_xls_html_rd.returncode, 0, p_xls_html_rd.stderr)
        self.assertEqual(json.loads(p_xls_html_rd.stdout)["sheets"][0]["rows"][1][1]["value"], 888.5)

        p_xls_biff_rd = _run_cli("read_xlsx.py", ["biff_pct.xls", "--include-styles"], cwd=self.work)
        self.assertEqual(p_xls_biff_rd.returncode, 0, p_xls_biff_rd.stderr)
        self.assertEqual(json.loads(p_xls_biff_rd.stdout)["sheets"][0]["rows"][0][0]["value"], "个人存款增速")

        p_xls_runpy = _run_cli(
            "run_py.py",
            ["-"],
            cwd=self.work,
            stdin_text=(
                "import json, openpyxl\n"
                "wb1 = openpyxl.load_workbook('html_src.xls', data_only=True)\n"
                "wb2 = openpyxl.load_workbook('biff_pct.xls', data_only=True)\n"
                "print(json.dumps({'h': wb1.active.cell(2, 2).value, 'b': wb2.active.cell(1, 1).value, 'nf': wb2.active.cell(1, 2).number_format}, ensure_ascii=False))\n"
            ),
        )
        self.assertEqual(p_xls_runpy.returncode, 0, p_xls_runpy.stderr)
        xls_rp = json.loads(p_xls_runpy.stdout.strip().splitlines()[-1])
        self.assertEqual(xls_rp["h"], 888.5)
        self.assertEqual(xls_rp["b"], "个人存款增速")
        self.assertEqual(xls_rp["nf"], "0.00%")

        # run_py allows wb.save() from decoded .et/.xls to a NEW .xlsx, while blocking in-place overwrite
        p_xls_save = _run_cli(
            "run_py.py",
            ["-"],
            cwd=self.work,
            stdin_text="import openpyxl\nwb = openpyxl.load_workbook('html_src.xls')\nwb.save('exported_from_xls.xlsx')\n",
        )
        self.assertEqual(p_xls_save.returncode, 0, p_xls_save.stderr)
        self.assertTrue((self.work / "exported_from_xls.xlsx").is_file())
        p_xls_overwrite = _run_cli(
            "run_py.py",
            ["-"],
            cwd=self.work,
            stdin_text="import openpyxl\nwb = openpyxl.load_workbook('html_src.xls')\nwb.save('html_src.xls')\n",
        )
        self.assertNotEqual(p_xls_overwrite.returncode, 0)

        # 2. OOXML .et with quirky styles.xml self-heals in run_py openpyxl.load_workbook
        with zipfile.ZipFile(self.work / "quirky_styles.et", "w") as zout:
            zout.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.kingsoft.et.sheet+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.kingsoft.et.worksheet+xml"/>'
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.kingsoft.et.styles+xml"/>'
                "</Types>",
            )
            zout.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>",
            )
            zout.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            zout.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                "</Relationships>",
            )
            zout.writestr("xl/styles.xml", "<broken_styles_xml")
            zout.writestr(
                "xl/worksheets/sheet1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>自愈成功</t></is></c><c r="B1"><v>321</v></c></row></sheetData>'
                "</worksheet>",
            )
        p_heal = _run_cli(
            "run_py.py",
            ["-"],
            cwd=self.work,
            stdin_text="import json, openpyxl\nwb = openpyxl.load_workbook('quirky_styles.et', read_only=True)\nprint(json.dumps([wb['S1'].cell(1,1).value, wb['S1'].cell(1,2).value], ensure_ascii=False))\n",
        )
        self.assertEqual(p_heal.returncode, 0, p_heal.stderr)
        self.assertEqual(json.loads(p_heal.stdout.strip().splitlines()[-1]), ["自愈成功", 321])

        # 3. edit_xlsx formula-overwrite guard + horizontal merged-cell guard + fullCalcOnLoad
        wb_tpl = openpyxl.Workbook()
        ws_tpl = wb_tpl.active
        ws_tpl.title = "T1"
        ws_tpl["A1"] = "机构"
        ws_tpl["B1"] = "指标1"
        ws_tpl["C1"] = "指标2"
        ws_tpl["D1"] = "合计"
        ws_tpl.merge_cells("B2:C2")
        ws_tpl["D2"] = "=B2*2"
        wb_tpl.save(self.work / "guard_tpl.xlsx")
        wb_tpl.close()

        # Overwriting formula cell D2 with literal must fail by default
        bad_ops = json.dumps({"sheets": {"T1": {"update_cells": {"D2": 999}}}})
        p_fml_blk = _run_cli(
            "edit_xlsx.py",
            ["--input", "guard_tpl.xlsx", "--ops", bad_ops, "--output", "should_fail_fml.xlsx"],
            cwd=self.work,
        )
        self.assertNotEqual(p_fml_blk.returncode, 0)
        self.assertIn("formula", p_fml_blk.stdout.lower() + p_fml_blk.stderr.lower())

        # Writing across horizontal merge B2:C2 preserves first value (100), not overwritten by second (999)
        ok_ops = json.dumps({"sheets": {"T1": {"write_tables": [{"start_cell": "A2", "data": [["一分行", 100, 999]]}]}}})
        p_m_ok = _run_cli(
            "edit_xlsx.py",
            ["--input", "guard_tpl.xlsx", "--ops", ok_ops, "--output", "guard_filled.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_m_ok.returncode, 0, p_m_ok.stderr)
        wb_chk = openpyxl.load_workbook(self.work / "guard_filled.xlsx", data_only=False)
        self.assertEqual(wb_chk["T1"]["B2"].value, 100)
        self.assertEqual(wb_chk["T1"]["D2"].value, "=B2*2")
        self.assertTrue(wb_chk.calculation.fullCalcOnLoad)
        wb_chk.close()

        # 4. recalc_audit pure-Python static formula checks
        wb_bad_fml = openpyxl.Workbook()
        ws_bf = wb_bad_fml.active
        ws_bf.title = "Main"
        ws_bf["A1"] = '=XLOOKUP("a", B1:B5, C1:C5)'
        ws_bf["A2"] = '=TEXTJOIN(",", TRUE, B1:B3)'
        ws_bf["A3"] = "=MissingSheet!B2"
        ws_bf["A4"] = "=SUM(B1:B5"
        wb_bad_fml.save(self.work / "static_bad.xlsx")
        wb_bad_fml.close()

        p_aud = _run_cli("recalc_audit.py", ["--file", "static_bad.xlsx", "--no-recalc"], cwd=self.work)
        self.assertNotEqual(p_aud.returncode, 0)
        aud_data = json.loads(p_aud.stdout)["data"]
        self.assertEqual(aud_data["total_errors"], 4)
        err_cells = {e["cell"]: e["error_type"] for e in aud_data["errors"]}
        self.assertEqual(err_cells, {"A1": "#NAME?", "A2": "#NAME?", "A3": "#REF!", "A4": "#VALUE!"})


    def test_20_embedded_et_engine_biff8_quirks_and_xlsx_isolation(self):
        """Verify embedded pure-stdlib et_engine handles WPS CFB/BIFF8 quirks and leaves .xlsx path untouched."""
        import struct
        from unittest import mock
        import openpyxl
        import inspect_xlsx
        import read_xlsx

        def _rec(opcode: int, payload: bytes) -> bytes:
            return struct.pack("<HH", opcode, len(payload)) + payload

        # Build BIFF8 Workbook stream with:
        # - Unknown global record 0x089C (WPS proprietary metadata)
        # - SST with Chinese text
        # - RSTRING (0x00D6) rich text cell
        # - NUMBER cell + MERGEDCELLS
        bof_glob = _rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0005, 0x0DBB, 0x07CC, 0, 0x00000600))
        codepage = _rec(0x0042, struct.pack("<H", 1200))
        unknown_wps = _rec(0x089C, b"\x01\x02\x03\x04")
        s_hdr = "机构名称".encode("utf-16-le")
        sst_payload = struct.pack("<II", 1, 1) + struct.pack("<HB", 4, 1) + s_hdr
        sst = _rec(0x00FC, sst_payload)
        eof = _rec(0x000A, b"")

        # Build sheet substream
        bof_ws = _rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0010, 0x0DBB, 0x07CC, 0, 0x00000600))
        lbl_sst = _rec(0x00FD, struct.pack("<HHHI", 0, 0, 0, 0))  # A1 = "机构名称"
        # RSTRING (0x00D6) at A2 = "北京分行" with 0 format runs
        rstr_txt = "北京分行".encode("utf-16-le")
        rstring = _rec(0x00D6, struct.pack("<HHHHB", 1, 0, 0, 4, 1) + rstr_txt + struct.pack("<H", 0))
        # NUMBER at B2 = 8888.25
        num_b2 = _rec(0x0203, struct.pack("<HHHd", 1, 1, 0, 8888.25))
        # MERGEDCELLS A1:B1
        merges = _rec(0x00E5, struct.pack("<HHHHH", 1, 0, 0, 0, 1))
        ws_stream = bof_ws + lbl_sst + rstring + num_b2 + merges + eof

        sheet_name_bytes = "存款表".encode("utf-16-le")
        bs_stub = _rec(0x0085, struct.pack("<IBBBB", 0, 0, 0, len("存款表"), 1) + sheet_name_bytes)
        ws_offset = len(bof_glob) + len(codepage) + len(unknown_wps) + len(bs_stub) + len(sst) + len(eof)
        boundsheet = _rec(0x0085, struct.pack("<IBBBB", ws_offset, 0, 0, len("存款表"), 1) + sheet_name_bytes)
        wb_stream = (bof_glob + codepage + unknown_wps + boundsheet + sst + eof + ws_stream).ljust(4096, b'\x00')

        # Wrap in a quirky CFB container: fat_count=0 (DIFAT recovery), nonzero CLSID, trailing padding
        sec_size = 512
        n_wb_secs = (len(wb_stream) + sec_size - 1) // sec_size
        wb_padded = wb_stream.ljust(n_wb_secs * sec_size, b"\x00")
        fat_entries = [0xFFFFFFFD, 0xFFFFFFFE]  # sec 0 = FAT, sec 1 = Dir
        wb_start = 2
        for i in range(n_wb_secs):
            fat_entries.append(0xFFFFFFFE if i == n_wb_secs - 1 else wb_start + i + 1)
        while len(fat_entries) < 128:
            fat_entries.append(0xFFFFFFFF)
        fat_sec = struct.pack("<128I", *fat_entries[:128])

        def _dir_entry(name: str, etype: int, start_sid: int, size: int, child: int = 0xFFFFFFFF) -> bytes:
            raw_n = (name + "\x00").encode("utf-16-le")
            buf = bytearray(128)
            buf[0 : len(raw_n)] = raw_n
            struct.pack_into("<H", buf, 64, len(raw_n))
            buf[66] = etype
            buf[67] = 1
            struct.pack_into("<III", buf, 68, 0xFFFFFFFF, 0xFFFFFFFF, child)
            struct.pack_into("<I", buf, 116, start_sid)
            struct.pack_into("<Q", buf, 120, size)
            return bytes(buf)

        dir_sec = (_dir_entry("Root Entry", 5, 0xFFFFFFFE, 0, child=1) + _dir_entry("Workbook", 2, wb_start, len(wb_stream))).ljust(sec_size, b"\x00")
        hdr = bytearray(sec_size)
        hdr[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        hdr[8:24] = b"\x20\x08\x02\x00" + b"\x00" * 12  # nonzero legacy CLSID
        struct.pack_into("<HHHHHH", hdr, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
        struct.pack_into("<IIIIIII", hdr, 44, 0, 1, 0, 4096, 0xFFFFFFFE, 0, 0xFFFFFFFE)  # fat_count=0!
        struct.pack_into("<I", hdr, 72, 0)  # difat_count=0
        difat = [0] + [0xFFFFFFFF] * 108  # FAT is at sector 0 in DIFAT
        struct.pack_into("<109I", hdr, 76, *difat)
        quirky_cfb = bytes(hdr) + fat_sec + dir_sec + wb_padded + b"\x00" * 37  # trailing padding!

        et_path = self.work / "wps_quirky.et"
        et_path.write_bytes(quirky_cfb)

        # 1. inspect_xlsx (summary + slice) must succeed via embedded et-engine
        p_sum = _run_cli("inspect_xlsx.py", ["--file", "wps_quirky.et", "--mode", "summary"], cwd=self.work)
        self.assertEqual(p_sum.returncode, 0, p_sum.stderr)
        sum_data = json.loads(p_sum.stdout)["data"]
        self.assertEqual(sum_data["conversion_backend"], "et-engine")
        self.assertIn("et_diagnostics", sum_data)

        p_ins = _run_cli("inspect_xlsx.py", ["--file", "wps_quirky.et", "--mode", "slice", "--rows", "1:5"], cwd=self.work)
        self.assertEqual(p_ins.returncode, 0, p_ins.stderr)
        ins_data = json.loads(p_ins.stdout)["data"]
        self.assertEqual(ins_data["format"], "et-et-engine")
        self.assertEqual(ins_data["sheet"], "存款表")
        row_map = {r["row"]: r["cells"] for r in ins_data["rows"]}
        self.assertEqual(row_map[1]["A"], "机构名称")
        self.assertEqual(row_map[2]["A"], "北京分行")
        self.assertAlmostEqual(float(row_map[2]["B"]), 8888.25, places=2)

        # 2. read_xlsx must succeed via embedded et-engine
        p_rd = _run_cli("read_xlsx.py", ["wps_quirky.et", "--sheet", "存款表"], cwd=self.work)
        self.assertEqual(p_rd.returncode, 0, p_rd.stderr)
        rd_obj = json.loads(p_rd.stdout)
        self.assertEqual(rd_obj["conversion_backend"], "et-engine")
        flat_cells = [c for row in rd_obj["sheets"][0]["rows"] for c in row]
        cells_b2 = [c for c in flat_cells if c["coord"] == "B2"]
        self.assertEqual(cells_b2[0]["value"], 8888.25)

        # 3. run_py (openpyxl + pandas) must seamlessly read quirky .et via embedded et-engine
        py_code = (
            "import openpyxl, pandas as pd\n"
            "wb = openpyxl.load_workbook('wps_quirky.et', data_only=True)\n"
            "ws = wb['存款表']\n"
            "assert ws['A1'].value == '机构名称' and ws['A2'].value == '北京分行'\n"
            "assert abs(float(ws['B2'].value) - 8888.25) < 1e-6\n"
            "df = pd.read_excel('wps_quirky.et', sheet_name='存款表')\n"
            "assert len(df) == 1\n"
            "print('ET_ENGINE_RUN_PY_OK')\n"
        )
        p_rp = _run_cli("run_py.py", ["-c", py_code], cwd=self.work)
        self.assertEqual(p_rp.returncode, 0, p_rp.stderr)
        self.assertIn("ET_ENGINE_RUN_PY_OK", p_rp.stdout)

        # 3b. Binary CFB .et uploaded as a template can be filled via edit_xlsx and exported as .xlsx (even without soffice!)
        import _et_compat
        import edit_xlsx
        fill_ops = json.dumps({"sheets": {"存款表": {"update_cells": {"B2": 9999.5, "A3": "上海分行", "B3": 4321.0}}}})
        old_cwd_ed = os.getcwd()
        buf_ed = io.StringIO()
        try:
            os.chdir(self.work)
            with mock.patch.object(_et_compat, "convert_et_via_soffice", return_value=None),                     redirect_stdout(buf_ed), redirect_stderr(io.StringIO()):
                rc_ed = edit_xlsx.main(["--input", "wps_quirky.et", "--ops", fill_ops, "--output", "wps_quirky_filled.xlsx"])
        finally:
            os.chdir(old_cwd_ed)
        self.assertEqual(rc_ed, 0, buf_ed.getvalue())
        wb_filled = openpyxl.load_workbook(self.work / "wps_quirky_filled.xlsx", data_only=True)
        self.assertIn("存款表", wb_filled.sheetnames)
        ws_f = wb_filled["存款表"]
        self.assertEqual(ws_f["A1"].value, "机构名称")
        self.assertEqual(ws_f["A2"].value, "北京分行")
        self.assertAlmostEqual(float(ws_f["B2"].value), 9999.5, places=2)
        self.assertEqual(ws_f["A3"].value, "上海分行")
        self.assertAlmostEqual(float(ws_f["B3"].value), 4321.0, places=2)
        self.assertIn("A1:B1", [str(rng) for rng in ws_f.merged_cells.ranges])
        wb_filled.close()

        # 4. Strict .xlsx isolation: normal .xlsx must NEVER touch et_engine
        wb_norm = openpyxl.Workbook()
        ws_norm = wb_norm.active
        ws_norm.title = "NativeXlsx"
        ws_norm["A1"] = "字段"
        ws_norm["B1"] = "数值"
        ws_norm["A2"] = "正常"
        ws_norm["B2"] = 123.45
        xlsx_path = self.work / "native_normal.xlsx"
        wb_norm.save(xlsx_path)
        wb_norm.close()

        with mock.patch("et_engine.parse_et_bytes", side_effect=AssertionError("xlsx must not call et_engine")):
            ins_x = inspect_xlsx.inspect_file(xlsx_path, mode="slice", rows="1:5")
            self.assertEqual(ins_x["format"], "xlsx")
            self.assertNotIn("conversion_backend", ins_x)
            self.assertEqual(ins_x["rows"][1]["cells"]["B"], 123.45)

            buf_rx = io.StringIO()
            old_cwd = os.getcwd()
            try:
                os.chdir(self.work)
                with redirect_stdout(buf_rx):
                    rc_rx = read_xlsx.main(["native_normal.xlsx"])
            finally:
                os.chdir(old_cwd)
            self.assertEqual(rc_rx, 0)
            rd_x = json.loads(buf_rx.getvalue())
            self.assertEqual(rd_x["format"], "xlsx-model")
            self.assertNotIn("conversion_backend", rd_x)
            flat_x = [c for row in rd_x["sheets"][0]["rows"] for c in row]
            cells_x = [c for c in flat_x if c["coord"] == "B2"]
            self.assertEqual(cells_x[0]["value"], 123.45)

    def test_21_biff8_et_visual_style_and_layout_preservation(self):
        """Verify binary CFB .et templates preserve Font, Fill, Border, Alignment, RowHeight, ColWidth, and Blank cell styles in output .xlsx."""
        import struct
        from unittest import mock
        import openpyxl
        import _et_compat
        import edit_xlsx

        def _rec(opcode: int, payload: bytes) -> bytes:
            return struct.pack("<HH", opcode, len(payload)) + payload

        bof_glob = _rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0005, 0x0DBB, 0x07CC, 0, 0x00000600))
        codepage = _rec(0x0042, struct.pack("<H", 1200))

        # Font 0: normal 10pt 宋体; Font 1: bold 12pt 微软雅黑, blue (icv=12 -> 0000FF)
        f0_name = "宋体".encode("utf-16-le")
        font0 = _rec(0x0031, struct.pack("<HHHHHBBBBBB", 200, 0, 8, 400, 0, 0, 0, 0, 0, len("宋体"), 1) + f0_name)
        f1_name = "微软雅黑".encode("utf-16-le")
        font1 = _rec(0x0031, struct.pack("<HHHHHBBBBBB", 240, 0, 12, 700, 0, 0, 0, 0, 0, len("微软雅黑"), 1) + f1_name)

        # XF 0: default style; XF 1: header style (font 1, center+wrap+vcenter, thin borders, solid fill icvFore=44 -> 99CCFF)
        xf0 = _rec(0x00E0, bytes(20))
        # align1: horiz=2 (center) | wrap=8 | vert=1<<4 (center) = 0x1A
        # border1: L=1, R=1, T=1, B=1 -> 0x1111; border2: Lcol=8, Rcol=8 -> (8 | (8<<7))
        # border3_fill: Tcol=8, Bcol=8, fls=1<<26 -> 8 | (8<<7) | (1<<26)
        # fill_colors: icvFore=44, icvBack=65 -> 44 | (65<<7)
        xf1_payload = struct.pack(
            "<HHHBBBBHHIH",
            1, 0, 0x0001,
            0x1A, 0, 0, 0,
            0x1111, 8 | (8 << 7),
            8 | (8 << 7) | (1 << 26),
            44 | (65 << 7),
        )
        xf1 = _rec(0x00E0, xf1_payload)
        # XF 2: data style (font 0, ifmt=4 -> #,##0.00, right align=3 | vcenter=1<<4 = 0x13, thin borders)
        xf2_payload = struct.pack(
            "<HHHBBBBHHIH",
            0, 4, 0x0001,
            0x13, 0, 0, 0,
            0x1111, 8 | (8 << 7),
            8 | (8 << 7),
            0,
        )
        xf2 = _rec(0x00E0, xf2_payload)
        # XF 3: child XF inheriting from parent XF 1 (prot = 0x0001 | (1 << 4) = 0x0011), empty own align/border/fill
        xf3_payload = struct.pack(
            "<HHHBBBBHHIH",
            0, 0, 0x0011,
            0x00, 0, 0, 0,
            0, 0, 0, 0,
        )
        xf3 = _rec(0x00E0, xf3_payload)
        # XFExt (0x087D) overriding XF 1 foreground fill color with 24-bit RGB #2F5597 (ext_type=4, xclrType=2)
        ext_prop = struct.pack("<HH", 4, 20) + struct.pack("<Hh", 2, 0) + bytes([0x2F, 0x55, 0x97, 0xFF]) + bytes(8)
        xfext1_payload = struct.pack("<H", 0x087D) + bytes(12) + struct.pack("<HHH", 1, 0, 1) + ext_prop
        xfext1 = _rec(0x087D, xfext1_payload)

        s0 = "表头指标".encode("utf-16-le")
        s1 = "北京分行".encode("utf-16-le")
        s2 = "继承表头".encode("utf-16-le")
        sst_payload = (
            struct.pack("<II", 3, 3)
            + struct.pack("<HB", 4, 1) + s0
            + struct.pack("<HB", 4, 1) + s1
            + struct.pack("<HB", 4, 1) + s2
        )
        sst = _rec(0x00FC, sst_payload)
        eof = _rec(0x000A, b"")

        # Worksheet substream: ColInfo (A=24 chars, B=18 chars, C=16 chars with default_xf=2), Row 1 height=30pt
        bof_ws = _rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0010, 0x0DBB, 0x07CC, 0, 0x00000600))
        col_a = _rec(0x007D, struct.pack("<HHHHHH", 0, 0, 24 * 256, 0, 0, 0))
        col_b = _rec(0x007D, struct.pack("<HHHHHH", 1, 1, 18 * 256, 0, 0, 0))
        col_c = _rec(0x007D, struct.pack("<HHHHHH", 2, 2, 16 * 256, 2, 0, 0))
        row1 = _rec(0x0208, struct.pack("<HHHHHHHH", 0, 0, 3, 600, 0, 0, 0, 0))
        cell_a1 = _rec(0x00FD, struct.pack("<HHHI", 0, 0, 1, 0))  # A1 = "表头指标", xf=1
        cell_c1 = _rec(0x00FD, struct.pack("<HHHI", 0, 2, 3, 2))  # C1 = "继承表头", xf=3 (inherits from xf=1)
        cell_a2 = _rec(0x00FD, struct.pack("<HHHI", 1, 0, 0, 1))  # A2 = "北京分行", xf=0
        blank_b2 = _rec(0x0201, struct.pack("<HHH", 1, 1, 2))     # B2 = BLANK template slot with xf=2
        merges = _rec(0x00E5, struct.pack("<HHHHH", 1, 0, 0, 0, 1))
        ws_stream = bof_ws + col_a + col_b + col_c + row1 + cell_a1 + cell_c1 + cell_a2 + blank_b2 + merges + eof

        sn = "分群表".encode("utf-16-le")
        bs_stub = _rec(0x0085, struct.pack("<IBBBB", 0, 0, 0, len("分群表"), 1) + sn)
        glob_prefix = bof_glob + codepage + font0 + font1 + xf0 + xf1 + xf2 + xf3 + xfext1
        ws_offset = len(glob_prefix) + len(bs_stub) + len(sst) + len(eof)
        boundsheet = _rec(0x0085, struct.pack("<IBBBB", ws_offset, 0, 0, len("分群表"), 1) + sn)
        wb_stream = (glob_prefix + boundsheet + sst + eof + ws_stream).ljust(4096, b"\x00")

        # Pack into standard 512-byte CFB
        sec_size = 512
        n_wb_secs = (len(wb_stream) + sec_size - 1) // sec_size
        wb_padded = wb_stream.ljust(n_wb_secs * sec_size, b"\x00")
        fat_entries = [0xFFFFFFFD, 0xFFFFFFFE]
        for i in range(n_wb_secs):
            fat_entries.append(0xFFFFFFFE if i == n_wb_secs - 1 else 2 + i + 1)
        while len(fat_entries) < 128:
            fat_entries.append(0xFFFFFFFF)
        fat_sec = struct.pack("<128I", *fat_entries[:128])

        def _dir_e(name: str, etype: int, start_sid: int, size: int, child: int = 0xFFFFFFFF) -> bytes:
            rn = (name + "\x00").encode("utf-16-le")
            buf = bytearray(128)
            buf[0 : len(rn)] = rn
            struct.pack_into("<H", buf, 64, len(rn))
            buf[66] = etype
            buf[67] = 1
            struct.pack_into("<III", buf, 68, 0xFFFFFFFF, 0xFFFFFFFF, child)
            struct.pack_into("<I", buf, 116, start_sid)
            struct.pack_into("<Q", buf, 120, size)
            return bytes(buf)

        dir_sec = (_dir_e("Root Entry", 5, 0xFFFFFFFE, 0, child=1) + _dir_e("Workbook", 2, 2, len(wb_stream))).ljust(sec_size, b"\x00")
        hdr = bytearray(sec_size)
        hdr[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
        struct.pack_into("<HHHHHH", hdr, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
        struct.pack_into("<IIIIIII", hdr, 44, 1, 1, 0, 4096, 0xFFFFFFFE, 0, 0xFFFFFFFE)
        struct.pack_into("<I", hdr, 72, 0)
        struct.pack_into("<109I", hdr, 76, *([0] + [0xFFFFFFFF] * 108))
        cfb_bytes = bytes(hdr) + fat_sec + dir_sec + wb_padded

        (self.work / "styled_tpl.et").write_bytes(cfb_bytes)

        ops = json.dumps({"sheets": {"分群表": {"update_cells": {"B2": 12345.67}}}})
        old_cwd = os.getcwd()
        buf = io.StringIO()
        try:
            os.chdir(self.work)
            with mock.patch.object(_et_compat, "convert_et_via_soffice", return_value=None), \
                    redirect_stdout(buf), redirect_stderr(io.StringIO()):
                rc = edit_xlsx.main(["--input", "styled_tpl.et", "--ops", ops, "--output", "styled_filled.xlsx"])
        finally:
            os.chdir(old_cwd)
        self.assertEqual(rc, 0, buf.getvalue())

        wb = openpyxl.load_workbook(self.work / "styled_filled.xlsx")
        ws = wb["分群表"]
        # Header A1 preserved Font, Alignment, Fill, Border
        self.assertEqual(ws["A1"].font.name, "微软雅黑")
        self.assertEqual(ws["A1"].font.size, 12.0)
        self.assertTrue(ws["A1"].font.bold)
        self.assertTrue((ws["A1"].font.color.rgb or "").endswith("0000FF"))
        self.assertEqual(ws["A1"].alignment.horizontal, "center")
        self.assertTrue(ws["A1"].alignment.wrap_text)
        self.assertEqual(ws["A1"].fill.fill_type, "solid")
        # XFExt 24-bit RGB override (#2F5597) takes precedence over legacy palette 99CCFF
        self.assertTrue((ws["A1"].fill.start_color.rgb or "").endswith("2F5597"))
        self.assertEqual(ws["A1"].border.top.style, "thin")
        # Child XF 3 on C1 inherits alignment & thin borders from parent XF 1
        self.assertEqual(ws["C1"].alignment.horizontal, "center")
        self.assertEqual(ws["C1"].border.top.style, "thin")
        # Empty cell C2 (no BLANK record) inherits column C's COLINFO default_xf=2 (right align + thin border)
        self.assertEqual(ws["C2"].alignment.horizontal, "right")
        self.assertEqual(ws["C2"].border.left.style, "thin")
        self.assertEqual(ws["A1"].border.bottom.style, "thin")
        # Filled blank template slot B2 preserved value + original number_format + alignment + border
        self.assertAlmostEqual(float(ws["B2"].value), 12345.67, places=2)
        self.assertEqual(ws["B2"].number_format, "#,##0.00")
        self.assertEqual(ws["B2"].alignment.horizontal, "right")
        self.assertEqual(ws["B2"].border.left.style, "thin")
        # Merged header trailing cell B1 (inside A1:B1) propagated outer borders cleanly
        self.assertEqual(ws["B1"].border.top.style, "thin")
        self.assertEqual(ws["B1"].border.bottom.style, "thin")
        self.assertEqual(ws["B1"].border.right.style, "thin")
        # Row height & Column widths preserved
        self.assertAlmostEqual(ws.row_dimensions[1].height, 30.0, places=1)
        self.assertGreaterEqual(ws.column_dimensions["A"].width, 24.0)
        self.assertGreaterEqual(ws.column_dimensions["B"].width, 18.0)
        wb.close()

    def test_22_et_save_list_ops_and_dotslash_archive(self):
        """Verify v2.5.1 fixes: run_py wb.save on .et, edit_xlsx list update_cells, and ./filename archive normalization."""
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "分群表"
        ws["A1"], ws["B1"] = "机构", "余额"
        ws["A2"], ws["A3"], ws["A4"] = "一分行", "二分行", "三分行"
        wb.save(self.work / "tpl_v251.xlsx")
        wb.close()

        # 1. edit_xlsx accepts update_cells as list of dicts (cell/coord or row+col) and list of pairs,
        #    and normalizes leading "./" on --output so archiving succeeds cleanly.
        list_ops = json.dumps({
            "sheets": {
                "分群表": {
                    "update_cells": [
                        {"cell": "B2", "value": 100.5},
                        {"row": 3, "col": 2, "value": 200.25},
                        ["B4", 300.75],
                    ]
                }
            }
        }, ensure_ascii=False)
        p_ed = _run_cli(
            "edit_xlsx.py",
            ["--input", "tpl_v251.xlsx", "--ops", list_ops, "--output", "./ 示例 1_已填充.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_ed.returncode, 0, p_ed.stderr)
        res = json.loads(p_ed.stdout)
        self.assertEqual(res["status"], "ok")
        # Passed bare-filename check and reached finalize_delivery (no non_bare_output_path warning)
        self.assertTrue(len(res["data"].get("files", [])) == 1, res)
        self.assertNotIn("bare filename", str(res["data"].get("archive_warnings", [])))

        wb_out = openpyxl.load_workbook(self.work / " 示例 1_已填充.xlsx", data_only=True)
        ws_out = wb_out["分群表"]
        self.assertAlmostEqual(float(ws_out["B2"].value), 100.5, places=2)
        self.assertAlmostEqual(float(ws_out["B3"].value), 200.25, places=2)
        self.assertAlmostEqual(float(ws_out["B4"].value), 300.75, places=2)
        wb_out.close()

        # 2. Subdirectory path with ./sub/file.xlsx is still rejected as non-bare by archive
        p_sub = _run_cli(
            "edit_xlsx.py",
            ["--input", "tpl_v251.xlsx", "--ops", list_ops, "--output", "./sub/not_bare.xlsx"],
            cwd=self.work,
        )
        self.assertEqual(p_sub.returncode, 0, p_sub.stderr)
        res_sub = json.loads(p_sub.stdout)
        self.assertEqual(res_sub["data"]["archive_status"], "failed")
        self.assertIn("bare filename", str(res_sub["data"].get("archive_warnings", [])))

if __name__ == "__main__":
    unittest.main()
