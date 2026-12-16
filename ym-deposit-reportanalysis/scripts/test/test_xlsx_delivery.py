"""Tests for XLSX delivery, mandatory archiving, verification, reading, and runner constraints."""

from contextlib import redirect_stderr, redirect_stdout
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest import mock
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl

import archive_delivery
import read_xlsx
import recalc
import run_xlsx_task
import xlsx_delivery

POSIX_CAPABLE = (
    hasattr(os, "O_NOFOLLOW")
    and hasattr(os, "O_DIRECTORY")
    and hasattr(os, "fchmod")
    and len(os.supports_dir_fd) > 0
    and run_xlsx_task.fcntl is not None
)


def _mock_finalize_factory(recorded_calls):
    def _fake_finalize(output, protected_inputs, *, status, result=None):
        recorded_calls.append({
            "output": Path(output).as_posix(),
            "protected_inputs": [Path(p).as_posix() for p in protected_inputs],
            "status": status,
        })
        name = Path(output).name
        return {
            "status": status,
            "archive_contract": "archive-delivery-v2",
            "archive_status": "success",
            "used_fallback": False,
            "fallback_reason": None,
            "output": name,
            "archive_message": "归档完成",
            "archive_user_notice": "🎉 文件归档成功，请到云空间查看。 ☁️✨",
            "completed_count": 1,
            "failed_count": 0,
            "files": [{
                "output": name,
                "archive_output": f"output/q-test/{name}",
                "archive_status": "copied",
                "archive_verified": True,
            }],
            "warnings": [],
        }
    return _fake_finalize


class ValidationAndSpecTests(unittest.TestCase):
    def test_formula_validation_rules(self):
        self.assertEqual(xlsx_delivery.validate_formula_text("=SUM(A1:A10)"), "=SUM(A1:A10)")
        self.assertEqual(xlsx_delivery.validate_formula_text('=IF(A1="SORT","OK","NO")'), '=IF(A1="SORT","OK","NO")')
        self.assertEqual(xlsx_delivery.validate_formula_text('=_xlfn.IFS(A1>0,"Yes",TRUE,"No")'), '=_xlfn.IFS(A1>0,"Yes",TRUE,"No")')

        for bad in (
            "SUM(A1:A2)",
            "=XLOOKUP(A1,B:B,C:C)",
            "=SORT(A1:A10)",
            "=FILTER(A1:B10,B1:B10>0)",
            "=IFS(A1>0,1,TRUE,0)",
            "=SUM(A1:A5",
        ):
            with self.subTest(bad=bad):
                with self.assertRaises(ValueError):
                    xlsx_delivery.validate_formula_text(bad)

    def test_number_format_and_sheet_name_validation(self):
        self.assertEqual(xlsx_delivery.validate_number_format('$#,##0;($#,##0);"-"'), '$#,##0;($#,##0);"-"')
        with self.assertRaises(ValueError):
            xlsx_delivery.validate_number_format('0.00 "USD')
        with self.assertRaises(ValueError):
            xlsx_delivery.validate_sheet_name("A" * 32)
        with self.assertRaises(ValueError):
            xlsx_delivery.validate_sheet_name("Bad/Name")

    def test_chart_rules_and_financial_model_built_from_spec(self):
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "model.xlsx"
            spec = {
                "financial_model": True,
                "sheets": [{
                    "name": "Forecast",
                    "columns": ["Year", "Revenue ($mm)"],
                    "rows": [
                        ["2024", {"value": 1000, "role": "input", "number_format": "$#,##0;($#,##0);-"}],
                        ["2025", {"formula": "=B2*1.1", "role": "formula", "number_format": "$#,##0;($#,##0);-"}],
                    ],
                    "charts": [{
                        "type": "col",
                        "title": "Revenue",
                        "data_range": "B1:B3",
                        "categories_range": "A2:A3",
                        "position": "D2",
                        "x_title": "Year",
                        "y_title": "USD mm",
                        "date_axis": True,
                    }],
                }],
            }
            xlsx_delivery.build_workbook_from_spec(spec, dest)
            wb = openpyxl.load_workbook(dest)
            ws = wb["Forecast"]
            self.assertEqual(ws["B2"].font.color.rgb[-6:], "0000FF")
            self.assertEqual(ws["B3"].font.color.rgb[-6:], "000000")
            self.assertEqual(len(ws._charts), 1)
            chart = ws._charts[0]
            self.assertFalse(chart.roundedCorners)
            self.assertFalse(chart.title.overlay)
            self.assertFalse(chart.legend.overlay)
            self.assertFalse(chart.x_axis.delete)
            self.assertFalse(chart.y_axis.delete)
            self.assertFalse(chart.x_axis.title.overlay)
            self.assertFalse(chart.y_axis.title.overlay)
            self.assertEqual(chart.y_axis.crossAx, 500)
            wb.close()

    def test_drawings_slicers_and_merged_cells_protection(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp).resolve()
            orig_cwd = Path.cwd()
            os.chdir(work)
            try:
                src = Path("with_shape.xlsx")
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.merge_cells("A1:B1")
                ws["A1"] = "Header"
                ws["A2"] = 10
                wb.save(src)
                wb.close()

                # Inject drawing XML with <xdr:sp > and slicer part
                with zipfile.ZipFile(src, "a") as zf:
                    zf.writestr("xl/drawings/drawing1.xml", '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:sp /></xdr:wsDr>')
                    zf.writestr("xl/slicers/slicer1.xml", "<slicers/>")

                features = xlsx_delivery.inspect_ooxml_features(src)
                self.assertTrue(features["has_drawings_shapes"])
                self.assertTrue(features["has_slicers"])

                out = Path("edited.xlsx")
                with self.assertRaisesRegex(ValueError, "shapes/textboxes"):
                    xlsx_delivery.edit_workbook_from_spec(src, out, {"set_cells": [{"cell": "A2", "value": 20}]})

                with self.assertRaisesRegex(ValueError, "merged range"):
                    xlsx_delivery.edit_workbook_from_spec(
                        src,
                        out,
                        {"set_cells": [{"cell": "B1", "value": "Bad"}]},
                        allow_drop_shapes=True,
                    )
            finally:
                os.chdir(orig_cwd)


class DeliveryAndArchivingTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.work = Path(self.tmp.name).resolve()
        self.orig_cwd = Path.cwd()
        os.chdir(self.work)
        self.addCleanup(os.chdir, self.orig_cwd)

    def test_create_edit_convert_save_and_deliver_all_invoke_mandatory_archiving(self):
        recorded = []
        with mock.patch("xlsx_delivery.finalize_delivery", side_effect=_mock_finalize_factory(recorded)):
            # 1. Create without formulas (pure values -> no LibreOffice needed)
            res_create = xlsx_delivery.create_workbook_delivery(
                {"sheets": [{"name": "Sales", "columns": ["Region", "Amount"], "rows": [["East", 100], ["West", 200]]}]},
                "sales.xlsx",
            )
            self.assertEqual(res_create["status"], "verified")
            self.assertEqual(res_create["archive_status"], "success")
            self.assertEqual(res_create["archive_output"], "output/q-test/sales.xlsx")
            self.assertTrue((self.work / "sales.xlsx").is_file())

            # 2. Edit existing file -> protects sales.xlsx and archives new file
            res_edit = xlsx_delivery.edit_workbook_delivery(
                "sales.xlsx",
                "sales_edited.xlsx",
                {"set_cells": [{"sheet": "Sales", "cell": "B2", "value": 150}]},
            )
            self.assertEqual(res_edit["status"], "edited")
            self.assertEqual(res_edit["archive_status"], "success")
            self.assertTrue((self.work / "sales_edited.xlsx").is_file())

            # 3. Convert CSV -> XLSX
            (self.work / "raw.csv").write_text("col1,col2\n1,2\n", encoding="utf-8")
            res_conv = xlsx_delivery.convert_spreadsheet_delivery("raw.csv", "converted.xlsx")
            self.assertEqual(res_conv["status"], "verified")
            self.assertEqual(res_conv["archive_status"], "success")

            # 4. Custom openpyxl save_workbook_delivery
            wb = openpyxl.Workbook()
            wb.active["A1"] = "Custom"
            res_save = xlsx_delivery.save_workbook_delivery(wb, "custom.xlsx", protected_inputs=["sales.xlsx"])
            self.assertEqual(res_save["status"], "verified")
            self.assertEqual(res_save["archive_status"], "success")
            wb.close()

            # 5. Staged deliver_workbook with remove_staged
            wb2 = openpyxl.Workbook()
            wb2.active["A1"] = "Staged"
            wb2.save(self.work / "_stage.xlsx")
            wb2.close()
            res_deliv = xlsx_delivery.deliver_workbook(
                "_stage.xlsx", "final.xlsx", protected_inputs=["sales.xlsx"], remove_staged=True
            )
            self.assertEqual(res_deliv["status"], "verified")
            self.assertEqual(res_deliv["archive_status"], "success")
            self.assertFalse((self.work / "_stage.xlsx").exists())
            self.assertTrue((self.work / "final.xlsx").is_file())

        self.assertEqual(
            [c["output"] for c in recorded],
            ["sales.xlsx", "sales_edited.xlsx", "converted.xlsx", "custom.xlsx", "final.xlsx"],
        )
        self.assertIn("sales.xlsx", recorded[1]["protected_inputs"])
        self.assertIn("raw.csv", recorded[2]["protected_inputs"])

    def test_formula_errors_block_delivery_and_archiving(self):
        recorded = []
        fake_recalc = {
            "status": "errors_found",
            "total_errors": 1,
            "total_formulas": 1,
            "error_summary": {"#DIV/0!": {"count": 1, "locations": ["Sheet1!A2"]}},
        }
        with mock.patch("xlsx_delivery.recalc_mod.recalc", return_value=fake_recalc), \
                mock.patch("xlsx_delivery.finalize_delivery", side_effect=_mock_finalize_factory(recorded)):
            with self.assertRaisesRegex(ValueError, "1 formula error"):
                xlsx_delivery.create_workbook_delivery(
                    {"columns": ["Val"], "rows": [[{"formula": "=1/0"}]]},
                    "broken.xlsx",
                    recalc=True,
                )
        self.assertEqual(recorded, [])
        self.assertFalse((self.work / "broken.xlsx").exists())

    def test_inherited_formula_errors_can_be_verified_against_source(self):
        src = self.work / "orig.xlsx"
        wb = openpyxl.Workbook()
        wb.active["A1"] = "#N/A"
        wb.active["A2"] = 10
        wb.save(src)
        wb.close()

        recorded = []
        fake_recalc = {
            "status": "errors_found",
            "total_errors": 1,
            "total_formulas": 1,
            "error_summary": {"#N/A": {"count": 1, "locations": ["Sheet!A1"]}},
        }
        with mock.patch("xlsx_delivery.recalc_mod.recalc", return_value=fake_recalc), \
                mock.patch("xlsx_delivery.finalize_delivery", side_effect=_mock_finalize_factory(recorded)):
            res = xlsx_delivery.edit_workbook_delivery(
                "orig.xlsx",
                "orig_edited.xlsx",
                {"set_cells": [{"cell": "A2", "value": 99}]},
                recalc=True,
                allow_inherited_errors=True,
            )
        self.assertEqual(res["status"], "edited")
        self.assertEqual(res["archive_status"], "success")
        self.assertEqual(len(recorded), 1)

    def test_recalc_deliver_blocks_on_errors_and_archives_on_clean(self):
        target = self.work / "calc.xlsx"
        wb = openpyxl.Workbook()
        wb.active["A1"] = 42
        wb.save(target)
        wb.close()

        recorded = []
        with mock.patch("recalc.recalc", return_value={"status": "errors_found", "total_errors": 1, "total_formulas": 1}), \
                mock.patch.object(sys, "argv", ["recalc.py", "calc.xlsx", "--deliver"]), \
                redirect_stdout(io.StringIO()) as out:
            with self.assertRaises(SystemExit) as cm:
                recalc.main()
            self.assertEqual(cm.exception.code, 1)
            self.assertEqual(json.loads(out.getvalue())["archive_status"], "not_attempted")

        with mock.patch("recalc.recalc", return_value={"status": "success", "total_errors": 0, "total_formulas": 1}), \
                mock.patch("archive_delivery.finalize_delivery", side_effect=_mock_finalize_factory(recorded)), \
                mock.patch.object(sys, "argv", ["recalc.py", "calc.xlsx", "--deliver", "--protect-input", "src.xlsx"]), \
                redirect_stdout(io.StringIO()) as out:
            with self.assertRaises(SystemExit) as cm:
                recalc.main()
            self.assertEqual(cm.exception.code, 0)
            payload = json.loads(out.getvalue())
            self.assertEqual(payload["archive_status"], "success")
            self.assertEqual(recorded[0]["protected_inputs"], ["src.xlsx"])


class ReaderAndRunnerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.work = Path(self.tmp.name).resolve()
        self.orig_cwd = Path.cwd()
        os.chdir(self.work)
        self.addCleanup(os.chdir, self.orig_cwd)

    def test_read_xlsx_check_and_two_pass_reading_and_delivery(self):
        with redirect_stdout(io.StringIO()) as out, redirect_stderr(io.StringIO()):
            code = read_xlsx.main(["--check"])
        self.assertEqual(code, 0)
        self.assertIn("read-check-ok", out.getvalue())

        # Create sample workbook with formula & value
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws["A1"] = "Item"
        ws["B1"] = "Price"
        ws["A2"] = "Pen"
        ws["B2"] = "=10+5"
        wb.save(self.work / "sample.xlsx")
        wb.close()

        with redirect_stdout(io.StringIO()) as out:
            code = read_xlsx.main(["sample.xlsx"])
        self.assertEqual(code, 0)
        data = json.loads(out.getvalue())
        self.assertEqual(data["total_formulas"], 1)
        self.assertEqual(data["uncached_formula_count"], 1)
        self.assertEqual(data["sheets"][0]["rows"][1][1]["formula"], "=10+5")

        # Test --delivery archives exported json
        recorded = []
        with mock.patch("read_xlsx.finalize_delivery", side_effect=_mock_finalize_factory(recorded)), \
                redirect_stdout(io.StringIO()) as out:
            code = read_xlsx.main(["sample.xlsx", "--summary", "-o", "summary.json", "--delivery"])
        self.assertEqual(code, 0)
        res = json.loads(out.getvalue())
        self.assertEqual(res["archive_status"], "success")
        self.assertEqual(recorded[0]["output"], "summary.json")

        # Test legacy .xls / .wps rejections vs OOXML .et/.ett support
        (self.work / "legacy.xls").write_bytes(read_xlsx.CFB_SIGNATURE + b"0000")
        with redirect_stdout(io.StringIO()) as out:
            self.assertEqual(read_xlsx.main(["legacy.xls"]), 1)
        self.assertEqual(json.loads(out.getvalue())["status"], "unsupported")

        (self.work / "doc.wps").write_bytes(b"placeholder")
        with redirect_stdout(io.StringIO()) as out:
            self.assertEqual(read_xlsx.main(["doc.wps"]), 1)
        self.assertIn("wps skill", json.loads(out.getvalue())["message"])

        # Real OOXML .et workbook can be read and converted cleanly (with template flag cleared on .ett -> .xlsx)
        wb_et = openpyxl.Workbook()
        wb_et.template = True
        wb_et.active.title = "存款"
        wb_et.active["A1"] = "机构"
        wb_et.active["B1"] = "=10+5"
        wb_et.save(self.work / "sheet.xltx")
        wb_et.close()
        (self.work / "sheet.xltx").rename(self.work / "sheet.ett")

        with redirect_stdout(io.StringIO()) as out:
            self.assertEqual(read_xlsx.main(["sheet.ett"]), 0)
        et_data = json.loads(out.getvalue())
        self.assertEqual(et_data["source_format"], "ett")
        self.assertEqual(et_data["sheets"][0]["rows"][0][1]["formula"], "=10+5")

        recorded_conv = []
        with mock.patch("xlsx_delivery.finalize_delivery", side_effect=_mock_finalize_factory(recorded_conv)):
            conv_res = xlsx_delivery.convert_spreadsheet_delivery("sheet.ett", "sheet_conv.xlsx")
        self.assertEqual(conv_res["status"], "verified")
        self.assertIn("sheet.ett", recorded_conv[0]["protected_inputs"])
        with zipfile.ZipFile(self.work / "sheet_conv.xlsx", "r") as zf:
            self.assertIn(b"spreadsheetml.sheet.main+xml", zf.read("[Content_Types].xml"))
            self.assertNotIn(b"template.main+xml", zf.read("[Content_Types].xml"))

    def test_delivery_filename_validation_and_user_notices(self):
        for bad in ("./a.xlsx", "sub/a.xlsx", "CON.xlsx", "bad?.xlsx", "../a.xlsx", ""):
            with self.subTest(bad=bad):
                with self.assertRaises(ValueError):
                    archive_delivery.validate_delivery_output(bad)

        (self.work / "report.xlsx").write_bytes(b"placeholder")
        chosen = archive_delivery.choose_delivery_output(Path("report.xlsx"))
        self.assertEqual(chosen, Path("report_第2版.xlsx"))

        self.assertEqual(
            archive_delivery.archive_user_notice({
                "archive_status": "success",
                "files": [{"archive_status": "copied", "archive_verified": True}],
            }),
            "🎉 文件归档成功，请到云空间查看。 ☁️✨",
        )
        self.assertEqual(
            archive_delivery.archive_user_notice({"archive_status": "failed", "files": []}),
            "🥺 本次归档未完成，请先核对文件结果。 📄",
        )

    def test_compact_success_receipt_only_compacts_full_success(self):
        full = {
            "status": "verified",
            "task_status": "completed",
            "output": "a.xlsx",
            "archive_status": "success",
            "archive_output": "output/q1/a.xlsx",
            "archive_user_notice": "🎉 文件归档成功，请到云空间查看。 ☁️✨",
            "recalc": {"status": "success", "total_errors": 0},
            "warnings": [],
            "cleanup": {"cleanup_complete": True, "manifest_removed": True, "deliverables_unchanged": True, "deleted": []},
            "environment": {"status": "ready"},
        }
        compact = run_xlsx_task.compact_success_receipt(full)
        self.assertNotIn("environment", compact)
        self.assertNotIn("deleted", compact["cleanup"])

        failed_arch = {**full, "archive_status": "failed"}
        self.assertIs(run_xlsx_task.compact_success_receipt(failed_arch), failed_arch)

    @unittest.skipUnless(POSIX_CAPABLE, "Full runner lock/archive/cleanup tests require POSIX O_NOFOLLOW and fcntl")
    def test_posix_full_runner_create_edit_deliver_and_archive(self):
        cfg = json.dumps([{"name": "commonParam", "value": json.dumps([{"name": "questionId", "value": "q-posix-1"}])}])
        env = {**os.environ, "ROUTER_CONFIG_VARIABLES": cfg}
        scripts_dir = Path(__file__).resolve().parents[1]

        proc_check = subprocess.run(
            [sys.executable, "-B", str(scripts_dir / "run_xlsx_task.py"), "check"],
            cwd=self.work, env=env, capture_output=True, text=True,
        )
        self.assertEqual(proc_check.returncode, 0, proc_check.stderr)
        self.assertIn("check-ok", proc_check.stdout)

        spec = json.dumps({"sheets": [{"name": "S1", "columns": ["A", "B"], "rows": [[1, 2]]}]})
        proc_create = subprocess.run(
            [sys.executable, "-B", str(scripts_dir / "run_xlsx_task.py"), "create", "out.xlsx", "--compact-receipt"],
            cwd=self.work, env=env, input=spec, capture_output=True, text=True,
        )
        self.assertEqual(proc_create.returncode, 0, proc_create.stderr)
        res = json.loads(proc_create.stdout)
        self.assertEqual(res["status"], "verified")
        self.assertEqual(res["archive_status"], "success")
        self.assertEqual((self.work / "out.xlsx").read_bytes(), (self.work / "output/q-posix-1/out.xlsx").read_bytes())
        self.assertTrue(res["cleanup"]["cleanup_complete"])


if __name__ == "__main__":
    unittest.main()
