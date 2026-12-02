"""Tests for personal deposit business calculations and end-to-end deposit template filling."""

from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

import openpyxl
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import deposit_calc


def _run_cli(script_name: str, args: list[str], *, cwd: Path, stdin_text: str | None = None):
    cmd = [sys.executable, "-I", "-B", str(SCRIPTS_DIR / script_name), *args]
    return subprocess.run(
        cmd,
        cwd=str(cwd),
        input=stdin_text,
        capture_output=True,
        text=True,
        encoding="utf-8",
    )


class DepositCalcUnitTests(unittest.TestCase):
    def test_compare_periods_and_fixed_anchors(self):
        june = deposit_calc.compare_periods(2026, 6)
        self.assertEqual(june["yoy_period"], "2025-06")
        self.assertEqual(june["mom_period"], "2026-03")
        self.assertEqual(june["fixed_prev_month"], "2026-05")

        may = deposit_calc.compare_periods(2026, 5)
        self.assertEqual(may["mom_period"], "2026-04")

        mar = deposit_calc.compare_periods(2026, 3)
        self.assertEqual(mar["mom_period"], "2025-12")

        fixed = deposit_calc.compare_periods(2026, 6, explicit_anchor="较上月")
        self.assertEqual(fixed["effective_anchor_period"], "2026-05")
        self.assertEqual(fixed["effective_anchor_rule"], "fixed_anchor_prev_month")

    def test_yoy_increment_rules_and_missing_guard(self):
        pos = deposit_calc.yoy_increment(120, 100)
        self.assertTrue(pos["rate_calculable"])
        self.assertAlmostEqual(pos["delta"], 20.0)
        self.assertAlmostEqual(pos["growth_rate"], 0.2)

        neg = deposit_calc.yoy_increment(50, -100)
        self.assertTrue(neg["calculable"])
        self.assertFalse(neg["rate_calculable"])
        self.assertAlmostEqual(neg["delta"], 150.0)
        self.assertIsNone(neg["growth_rate"])
        self.assertEqual(neg["rule"], "negative_base_amount_only")

        zero = deposit_calc.yoy_increment(50, 0)
        self.assertFalse(zero["rate_calculable"])
        self.assertIsNone(zero["growth_rate"])
        self.assertEqual(zero["rule"], "zero_base_undefined")

        missing = deposit_calc.yoy_increment(50, None)
        self.assertFalse(missing["calculable"])
        self.assertIsNone(missing["delta"])

    def test_level_ratio_rank_and_pp_diff(self):
        conv = deposit_calc.level_ratio_to_growth(40, 100, input_scale="percent")
        self.assertTrue(conv["rate_calculable"])
        self.assertAlmostEqual(conv["growth_rate"], -0.6)

        no_conv = deposit_calc.level_ratio_to_growth(1.2, -50, input_scale="decimal")
        self.assertFalse(no_conv["rate_calculable"])

        rk = deposit_calc.rank_change(5, 2)
        self.assertEqual(rk["change"], 3)
        self.assertEqual(rk["direction"], "进位")

        pp_dec = deposit_calc.pp_diff(0.21, 0.20, input_scale="decimal")
        self.assertAlmostEqual(pp_dec["pp_diff"], 1.0)
        pp_pct = deposit_calc.pp_diff(21.0, 20.0, input_scale="percent")
        self.assertAlmostEqual(pp_pct["pp_diff"], 1.0)

    def test_operating_metrics_red_branch_deviation_stability(self):
        curr_red = deposit_calc.red_branch_summary([-60, 0, 15, None])
        prev_red = deposit_calc.red_branch_summary([-70, -30, 5])
        self.assertEqual(curr_red["red_count"], 1)
        self.assertAlmostEqual(curr_red["negative_increment_sum"], -60.0)
        self.assertAlmostEqual(curr_red["negative_scale"], 60.0)
        self.assertEqual(curr_red["missing_count"], 1)

        chg = deposit_calc.red_branch_change(curr_red, prev_red)
        self.assertEqual(chg["red_count_change"], -1)
        self.assertAlmostEqual(chg["negative_scale_change"], -40.0)
        self.assertEqual(chg["scale_direction"], "收窄")

        dev = deposit_calc.deposit_deviation(105, 100)
        self.assertAlmostEqual(dev["deviation_decimal"], 0.05)

        jan_stab = deposit_calc.deposit_stability(1, 50, 200)
        self.assertFalse(jan_stab["applicable"])
        self.assertIsNone(jan_stab["stability_decimal"])

        feb_stab = deposit_calc.deposit_stability(2, 80, 100)
        self.assertTrue(feb_stab["applicable"])
        self.assertFalse(feb_stab["mom_applicable"])
        self.assertAlmostEqual(feb_stab["stability_decimal"], 0.8)

        neg_stab = deposit_calc.deposit_stability(6, -20, -40)
        self.assertTrue(neg_stab["negative_denominator_warning"])
        self.assertAlmostEqual(neg_stab["stability_decimal"], 0.5)

    def test_cohort_summary_and_exact_attribution(self):
        base = {
            "new": {"customers": 10, "balance": 100, "increment": 20},
            "retain": {"customers": 80, "balance": 800, "increment": 40},
            "churn": {"customers": 10, "balance": 50, "increment": -10},
        }
        curr = {
            "new": {"customers": 20, "balance": 160, "increment": 30},
            "retain": {"customers": 75, "balance": 825, "increment": 50},
            "churn": {"customers": 15, "balance": 60, "increment": -15},
        }
        summary = deposit_calc.cohort_three_way_summary(
            curr["new"], curr["retain"], curr["churn"],
            reported_current_customers=95,
            reported_year_start_customers=90,
        )
        self.assertEqual(summary["total_customers"], 110.0)
        self.assertEqual(summary["total_balance"], 1045.0)
        self.assertAlmostEqual(summary["household_avg_balance"], 1045.0 / 110.0)
        self.assertEqual(summary["warnings"], [])

        attr = deposit_calc.cohort_avg_attribution(base, curr)
        self.assertAlmostEqual(attr["reconciliation_diff"], 0.0, places=10)
        self.assertAlmostEqual(attr["contributions_sum"], attr["total_avg_change"], places=10)

    def test_bootstrap_patches_uname_on_import(self):
        import _bootstrap
        self.assertTrue(_bootstrap._UNAME_PATCHED)

    def test_cli_mode_with_isolated_python(self):
        with tempfile.TemporaryDirectory() as tmp:
            proc = _run_cli(
                "deposit_calc.py",
                ["--action", "yoy_increment"],
                cwd=Path(tmp),
                stdin_text=json.dumps({"current": 120, "prior": -50}),
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            res = json.loads(proc.stdout)
            self.assertEqual(res["status"], "ok")
            self.assertEqual(res["data"]["delta"], 170.0)
            self.assertFalse(res["data"]["rate_calculable"])

    def test_end_to_end_deposit_source_to_template_fill_and_audit(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = Path(tmp).resolve()
            # 1. Create source workbook with multi-level merged header
            src_wb = openpyxl.Workbook()
            src_ws = src_wb.active
            src_ws.title = "分行明细"
            src_ws["A1"] = "机构代码"
            src_ws["B1"] = "机构名称"
            src_ws["C1"] = "个人存款年增量(亿元)"
            src_ws.merge_cells("C1:D1")
            src_ws.merge_cells("A1:A2")
            src_ws.merge_cells("B1:B2")
            src_ws["C2"] = "2026年6月"
            src_ws["D2"] = "2025年6月"
            src_ws.append(["01", "二分行", 45.1234, -10.5])
            src_ws.append(["02", "一分行", 120.5, 100.0])
            src_wb.save(work / "source_deposit.xlsx")
            src_wb.close()

            # 2. Create template workbook with merged header, fixed row order, and pre-built SUM/IF formulas
            tpl_wb = openpyxl.Workbook()
            tpl_ws = tpl_wb.active
            tpl_ws.title = "6月统计表"
            tpl_ws["A1"] = "2026年6月个人存款年增量统计表"
            tpl_ws.merge_cells("A1:F1")
            tpl_ws["A1"].font = Font(name="微软雅黑", size=14, bold=True)
            tpl_ws["A2"], tpl_ws["B2"], tpl_ws["C2"], tpl_ws["D2"], tpl_ws["E2"], tpl_ws["F2"] = (
                "机构代码", "机构名称", "上年同期(亿元)", "本期(亿元)", "同比多增(亿元)", "同比增长率"
            )
            tpl_ws["A3"], tpl_ws["B3"] = "02", "一分行"
            tpl_ws["E3"] = "=D3-C3"
            tpl_ws["F3"] = deposit_calc.excel_yoy_growth_formula("D3", "C3")
            tpl_ws["F3"].number_format = "0.00%"

            tpl_ws["A4"], tpl_ws["B4"] = "01", "二分行"
            tpl_ws["E4"] = "=D4-C4"
            tpl_ws["F4"] = deposit_calc.excel_yoy_growth_formula("D4", "C4")
            tpl_ws["F4"].number_format = "0.00%"

            tpl_ws["A5"], tpl_ws["B5"] = "", "合计"
            tpl_ws["C5"] = "=SUM(C3:C4)"
            tpl_ws["D5"] = "=SUM(D3:D4)"
            tpl_ws["E5"] = "=D5-C5"
            tpl_ws["F5"] = deposit_calc.excel_yoy_growth_formula("D5", "C5")
            tpl_ws["F5"].number_format = "0.00%"
            tpl_wb.save(work / "template.xlsx")
            tpl_wb.close()

            # 3. Inspect template and source using inspect_xlsx.py --unmerge-fill
            p_tpl = _run_cli("inspect_xlsx.py", ["--file", "template.xlsx", "--mode", "summary"], cwd=work)
            self.assertEqual(p_tpl.returncode, 0, p_tpl.stderr)
            self.assertTrue(json.loads(p_tpl.stdout)["data"]["sheets"][0]["has_formulas"])

            p_src = _run_cli(
                "inspect_xlsx.py",
                ["--file", "source_deposit.xlsx", "--mode", "slice", "--rows", "1:4", "--cols", "A:D", "--unmerge-fill"],
                cwd=work,
            )
            self.assertEqual(p_src.returncode, 0, p_src.stderr)
            src_rows = json.loads(p_src.stdout)["data"]["rows"]
            # Map by org code (02 -> row 3 in template, 01 -> row 4 in template)
            by_code = {
                r["cells"]["A"]: {"curr": r["cells"]["C"], "prior": r["cells"]["D"]}
                for r in src_rows[2:]
            }

            # 4. Fill ONLY input cells in template via edit_xlsx.py (preserving existing formulas)
            ops = {
                "sheets": {
                    "6月统计表": {
                        "update_cells": {
                            "C3": by_code["02"]["prior"],
                            "D3": by_code["02"]["curr"],
                            "C4": by_code["01"]["prior"],
                            "D4": by_code["01"]["curr"],
                        }
                    }
                }
            }
            p_edit = _run_cli(
                "edit_xlsx.py",
                ["--input", "template.xlsx", "--ops", "-", "--output", "filled_report.xlsx", "--no-recalc"],
                cwd=work,
                stdin_text=json.dumps(ops, ensure_ascii=False),
            )
            self.assertEqual(p_edit.returncode, 0, p_edit.stderr)
            edit_res = json.loads(p_edit.stdout)
            self.assertEqual(edit_res["status"], "ok")
            self.assertEqual(edit_res["data"]["audit"]["total_errors"], 0)

            out_wb = openpyxl.load_workbook(work / "filled_report.xlsx", data_only=False)
            out_ws = out_wb["6月统计表"]
            self.assertAlmostEqual(out_ws["D4"].value, 45.1234, places=6)
            self.assertEqual(out_ws["E4"].value, "=D4-C4")
            self.assertEqual(out_ws["F4"].value, '=IF(C4>0,(D4-C4)/C4,"")')
            self.assertEqual(out_ws["D5"].value, "=SUM(D3:D4)")
            out_wb.close()


if __name__ == "__main__":
    unittest.main()
