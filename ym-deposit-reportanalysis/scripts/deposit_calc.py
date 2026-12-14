"""Deterministic personal deposit business-rule calculations and Excel formula helpers."""

from __future__ import annotations

import argparse
from decimal import Decimal
import json
import math
from pathlib import Path
import sys
from typing import Any

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import bootstrap  # pylint: disable=wrong-import-position

bootstrap()


def _parse_numeric_str(raw: str) -> float | None:
    stripped = raw.strip()
    if not stripped or stripped in {"-", "--", "—", "N/A", "NA", "null", "None", "缺失"}:
        return None
    try:
        num = float(stripped.replace(",", ""))
    except ValueError:
        return None
    return None if (math.isnan(num) or math.isinf(num)) else num


def _to_number(value: Any) -> float | None:
    """Parse finite numeric input without coercing missing values to zero."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float, Decimal)):
        num = float(value)
        return None if (math.isnan(num) or math.isinf(num)) else num
    if isinstance(value, str):
        return _parse_numeric_str(value)
    return None


def _ym_str(year: int, month: int) -> str:
    return f"{year:04d}-{month:02d}"


def compare_periods(year: int, month: int, *, explicit_anchor: str | None = None) -> dict[str, Any]:
    """Resolve YoY, MoM/QoQ, and fixed previous-month anchors per deposit rules."""
    if not isinstance(year, int) or isinstance(year, bool) or year < 1900:
        raise ValueError(f"Invalid year: {year!r}")
    if not isinstance(month, int) or isinstance(month, bool) or not 1 <= month <= 12:
        raise ValueError(f"Invalid month: {month!r}")

    yoy = (year - 1, month)
    fixed_prev = (year - 1, 12) if month == 1 else (year, month - 1)
    is_quarter_end = month in (3, 6, 9, 12)
    if month == 3:
        mom = (year - 1, 12)
    elif is_quarter_end:
        mom = (year, month - 3)
    else:
        mom = fixed_prev

    mom_rule = "quarter_end_to_prev_quarter_end" if is_quarter_end else "non_quarter_end_to_prev_month"
    result: dict[str, Any] = {
        "report_period": _ym_str(year, month),
        "is_quarter_end": is_quarter_end,
        "yoy_period": _ym_str(*yoy),
        "mom_period": _ym_str(*mom),
        "mom_rule": mom_rule,
        "fixed_prev_month": _ym_str(*fixed_prev),
    }
    if explicit_anchor:
        norm = explicit_anchor.strip()
        if norm in {"较上月", "上月末", "prev_month", "prev_month_end"}:
            result["effective_anchor_period"] = _ym_str(*fixed_prev)
            result["effective_anchor_rule"] = "fixed_anchor_prev_month"
        elif norm in {"同比", "yoy"}:
            result["effective_anchor_period"] = _ym_str(*yoy)
            result["effective_anchor_rule"] = "yoy"
        elif norm in {"环比", "mom"}:
            result["effective_anchor_period"] = _ym_str(*mom)
            result["effective_anchor_rule"] = mom_rule
        else:
            raise ValueError(f"Unknown explicit_anchor: {explicit_anchor!r}")
    return result


def yoy_increment(current: Any, prior: Any) -> dict[str, Any]:
    """Compute annual-increment YoY delta and growth rate enforcing B>0 / B<0 / B=0 rules."""
    curr_num = _to_number(current)
    prior_num = _to_number(prior)
    if curr_num is None or prior_num is None:
        return {
            "current": curr_num,
            "prior": prior_num,
            "delta": None,
            "growth_rate": None,
            "calculable": False,
            "rate_calculable": False,
            "rule": "missing_value",
        }

    delta = curr_num - prior_num
    if prior_num > 0:
        return {
            "current": curr_num,
            "prior": prior_num,
            "delta": delta,
            "growth_rate": delta / prior_num,
            "calculable": True,
            "rate_calculable": True,
            "rule": "positive_base",
        }
    if prior_num < 0:
        return {
            "current": curr_num,
            "prior": prior_num,
            "delta": delta,
            "growth_rate": None,
            "calculable": True,
            "rate_calculable": False,
            "rule": "negative_base_amount_only",
        }
    return {
        "current": curr_num,
        "prior": prior_num,
        "delta": delta,
        "growth_rate": None,
        "calculable": True,
        "rate_calculable": False,
        "rule": "zero_base_undefined",
    }


def level_ratio_to_growth(
    level_ratio: Any,
    prior_amount: Any,
    *,
    input_scale: str = "decimal",
) -> dict[str, Any]:
    """Convert A/B level ratio ('为上年的 XX%') into growth rate only when B > 0."""
    if input_scale not in {"decimal", "percent"}:
        raise ValueError("input_scale must be 'decimal' or 'percent'")
    ratio_num = _to_number(level_ratio)
    prior_num = _to_number(prior_amount)
    if ratio_num is None or prior_num is None:
        return {
            "level_ratio_decimal": None,
            "prior": prior_num,
            "growth_rate": None,
            "rate_calculable": False,
            "rule": "missing_value",
        }
    ratio_dec = ratio_num / 100.0 if input_scale == "percent" else ratio_num
    if prior_num <= 0:
        return {
            "level_ratio_decimal": ratio_dec,
            "prior": prior_num,
            "growth_rate": None,
            "rate_calculable": False,
            "rule": "non_positive_base_cannot_convert_level_ratio",
        }
    return {
        "level_ratio_decimal": ratio_dec,
        "prior": prior_num,
        "growth_rate": ratio_dec - 1.0,
        "rate_calculable": True,
        "rule": "converted_from_level_ratio",
    }


def rank_change(base_rank: Any, current_rank: Any) -> dict[str, Any]:
    """Compute rank progression: positive = improved (进位), negative = dropped (退位)."""
    base_num = _to_number(base_rank)
    curr_num = _to_number(current_rank)
    if base_num is None or curr_num is None:
        return {
            "base_rank": base_num,
            "current_rank": curr_num,
            "change": None,
            "direction": None,
            "calculable": False,
        }
    change = base_num - curr_num
    if isinstance(base_rank, int) and isinstance(current_rank, int) and not isinstance(base_rank, bool):
        change = int(change)
    direction = "进位" if change > 0 else ("退位" if change < 0 else "持平")
    return {
        "base_rank": base_num,
        "current_rank": curr_num,
        "change": change,
        "direction": direction,
        "calculable": True,
    }


def share_ratio(part: Any, total: Any) -> dict[str, Any]:
    """Compute share ratio = part / total when total > 0."""
    part_num = _to_number(part)
    total_num = _to_number(total)
    if part_num is None or total_num is None:
        return {"share_decimal": None, "share_percent": None, "calculable": False, "rule": "missing_value"}
    if total_num <= 0:
        return {"share_decimal": None, "share_percent": None, "calculable": False, "rule": "non_positive_total"}
    dec = part_num / total_num
    return {"share_decimal": dec, "share_percent": dec * 100.0, "calculable": True, "rule": "ok"}


def pp_diff(current_ratio: Any, base_ratio: Any, *, input_scale: str = "decimal") -> dict[str, Any]:
    """Compute percentage-point difference without double-multiplying by 100."""
    if input_scale not in {"decimal", "percent"}:
        raise ValueError("input_scale must be 'decimal' or 'percent'")
    curr_num = _to_number(current_ratio)
    base_num = _to_number(base_ratio)
    if curr_num is None or base_num is None:
        return {
            "pp_diff": None,
            "diff_decimal": None,
            "calculable": False,
            "input_scale": input_scale,
        }
    if input_scale == "decimal":
        diff_dec = curr_num - base_num
        pp = diff_dec * 100.0
    else:
        pp = curr_num - base_num
        diff_dec = pp / 100.0
    return {
        "pp_diff": pp,
        "diff_decimal": diff_dec,
        "calculable": True,
        "input_scale": input_scale,
    }


def red_branch_summary(branch_increments: list[Any]) -> dict[str, Any]:
    """Identify red branches (annual increment < 0; excludes 0 and missing)."""
    red_vals: list[float] = []
    zero_count = 0
    positive_count = 0
    missing_count = 0
    for item in branch_increments:
        num = _to_number(item)
        if num is None:
            missing_count += 1
        elif num < 0:
            red_vals.append(num)
        elif num == 0:
            zero_count += 1
        else:
            positive_count += 1
    neg_sum = sum(red_vals)
    return {
        "red_count": len(red_vals),
        "negative_increment_sum": neg_sum,
        "negative_scale": -neg_sum,
        "zero_count": zero_count,
        "positive_count": positive_count,
        "valid_branch_count": len(red_vals) + zero_count + positive_count,
        "missing_count": missing_count,
    }


def red_branch_change(current_summary: dict[str, Any], prev_month_summary: dict[str, Any]) -> dict[str, Any]:
    """Compare red branch count and negative scale vs previous month (fixed anchor)."""
    k_diff = current_summary["red_count"] - prev_month_summary["red_count"]
    l_diff = current_summary["negative_increment_sum"] - prev_month_summary["negative_increment_sum"]
    m_diff = current_summary["negative_scale"] - prev_month_summary["negative_scale"]
    direction = "扩大" if m_diff > 0 else ("收窄" if m_diff < 0 else "持平")
    return {
        "red_count_change": k_diff,
        "negative_increment_sum_change": l_diff,
        "negative_scale_change": m_diff,
        "scale_direction": direction,
    }


def branch_avg_increment(total_increment: Any, branch_count: Any) -> dict[str, Any]:
    """Compute per-branch average annual increment (including zero/negative branches)."""
    inc = _to_number(total_increment)
    cnt = _to_number(branch_count)
    if inc is None or cnt is None:
        return {"avg_increment": None, "calculable": False, "rule": "missing_value"}
    if cnt <= 0:
        return {"avg_increment": None, "calculable": False, "rule": "non_positive_branch_count"}
    return {"avg_increment": inc / cnt, "calculable": True, "rule": "ok"}


def deposit_deviation(month_end_balance: Any, month_avg_balance: Any) -> dict[str, Any]:
    """Compute deposit deviation rate Dm = Bm / Am - 1 using monthly daily average Am."""
    bm = _to_number(month_end_balance)
    am = _to_number(month_avg_balance)
    if bm is None or am is None:
        return {"deviation_decimal": None, "deviation_percent": None, "calculable": False, "rule": "missing_value"}
    if am == 0:
        return {"deviation_decimal": None, "deviation_percent": None, "calculable": False, "rule": "zero_month_avg"}
    if am < 0:
        return {"deviation_decimal": None, "deviation_percent": None, "calculable": False, "rule": "negative_month_avg"}
    dev = bm / am - 1.0
    return {"deviation_decimal": dev, "deviation_percent": dev * 100.0, "calculable": True, "rule": "ok"}


def deposit_stability(month: int, day10_increment: Any, prev_month_end_increment: Any) -> dict[str, Any]:
    """Compute deposit stability Sm (Feb-Dec: day10_inc / prev_month_end_inc, no -1; Jan excluded)."""
    if not isinstance(month, int) or isinstance(month, bool) or not 1 <= month <= 12:
        raise ValueError(f"Invalid month: {month!r}")
    d10 = _to_number(day10_increment)
    prev_end = _to_number(prev_month_end_increment)
    if month == 1:
        return {
            "applicable": False,
            "mom_applicable": False,
            "stability_decimal": None,
            "stability_percent": None,
            "day10_increment": d10,
            "prev_month_end_increment": prev_end,
            "negative_denominator_warning": False,
            "rule": "january_no_stability_use_day10_callback",
        }

    mom_ok = month != 2
    mom_reason = None if mom_ok else "february_mom_unavailable_jan_no_stability"
    if d10 is None or prev_end is None:
        return {
            "applicable": True,
            "mom_applicable": mom_ok,
            "mom_reason": mom_reason,
            "stability_decimal": None,
            "stability_percent": None,
            "day10_increment": d10,
            "prev_month_end_increment": prev_end,
            "negative_denominator_warning": False,
            "rule": "missing_value",
        }
    if prev_end == 0:
        return {
            "applicable": True,
            "mom_applicable": mom_ok,
            "mom_reason": mom_reason,
            "stability_decimal": None,
            "stability_percent": None,
            "day10_increment": d10,
            "prev_month_end_increment": prev_end,
            "negative_denominator_warning": False,
            "rule": "zero_prev_month_end_increment",
        }
    ratio = d10 / prev_end
    neg_warn = prev_end < 0
    return {
        "applicable": True,
        "mom_applicable": mom_ok,
        "mom_reason": mom_reason,
        "stability_decimal": ratio,
        "stability_percent": ratio * 100.0,
        "day10_increment": d10,
        "prev_month_end_increment": prev_end,
        "negative_denominator_warning": neg_warn,
        "rule": "negative_denominator_preserve_components" if neg_warn else "ok",
    }


def _parse_cohort(entry: dict[str, Any], name: str, *, require_increment: bool = True) -> dict[str, float | None]:
    if not isinstance(entry, dict):
        raise ValueError(f"Cohort {name!r} must be a dict")
    cust = _to_number(entry.get("customers"))
    bal = _to_number(entry.get("balance"))
    inc = _to_number(entry.get("increment")) if "increment" in entry else None
    if cust is None or bal is None or (require_increment and inc is None):
        raise ValueError(f"Cohort {name!r} has missing required numeric fields")
    return {"customers": cust, "balance": bal, "increment": inc}


def _check_cohort_customer_consistency(
    parsed: dict[str, dict[str, float | None]],
    reported_current_customers: Any,
    reported_year_start_customers: Any,
    warnings: list[str],
) -> None:
    curr_check = _to_number(reported_current_customers)
    if curr_check is not None:
        expected_curr = parsed["new"]["customers"] + parsed["retain"]["customers"]
        if abs(curr_check - expected_curr) > 1e-6:
            warnings.append(f"current_customers_mismatch: reported={curr_check}, new+retain={expected_curr}")

    start_check = _to_number(reported_year_start_customers)
    if start_check is not None:
        expected_start = parsed["retain"]["customers"] + parsed["churn"]["customers"]
        if abs(start_check - expected_start) > 1e-6:
            warnings.append(f"year_start_customers_mismatch: reported={start_check}, retain+churn={expected_start}")


def cohort_three_way_summary(
    new_cohort: dict[str, Any],
    retain_cohort: dict[str, Any],
    churn_cohort: dict[str, Any],
    *,
    reported_current_customers: Any = None,
    reported_year_start_customers: Any = None,
) -> dict[str, Any]:
    """Compute 3-cohort totals (new+retain+churn) and household-average deposit balance."""
    parsed = {
        "new": _parse_cohort(new_cohort, "new", require_increment=False),
        "retain": _parse_cohort(retain_cohort, "retain", require_increment=False),
        "churn": _parse_cohort(churn_cohort, "churn", require_increment=False),
    }
    total_n = sum(v["customers"] for v in parsed.values() if v["customers"] is not None)
    total_b = sum(v["balance"] for v in parsed.values() if v["balance"] is not None)
    total_a = sum(v["increment"] for v in parsed.values()) if all(v["increment"] is not None for v in parsed.values()) else None

    warnings: list[str] = []
    sub_avgs: dict[str, float | None] = {}
    for key, val in parsed.items():
        n_g, b_g = val["customers"], val["balance"]
        if n_g == 0 and b_g != 0:
            warnings.append(f"{key}: zero customers with nonzero balance ({b_g})")
        sub_avgs[key] = (b_g / n_g) if (n_g is not None and n_g > 0 and b_g is not None) else None

    _check_cohort_customer_consistency(parsed, reported_current_customers, reported_year_start_customers, warnings)
    return {
        "total_customers": total_n,
        "total_balance": total_b,
        "total_increment": total_a,
        "household_avg_balance": (total_b / total_n) if total_n > 0 else None,
        "household_avg_increment": (total_a / total_n) if (total_a is not None and total_n > 0) else None,
        "subcohort_avg_balance": sub_avgs,
        "warnings": warnings,
    }


def _compute_cohort_contributions(
    keys: tuple[str, ...],
    b_parsed: dict[str, dict[str, float | None]],
    c_parsed: dict[str, dict[str, float | None]],
    h0: float,
    n1: float,
) -> tuple[dict[str, dict[str, float]], list[str]]:
    warnings: list[str] = []
    contributions: dict[str, dict[str, float]] = {}
    for k in keys:
        if b_parsed[k]["customers"] == 0 and b_parsed[k]["balance"] != 0:
            warnings.append(f"base.{k}: zero customers with nonzero balance")
        if c_parsed[k]["customers"] == 0 and c_parsed[k]["balance"] != 0:
            warnings.append(f"curr.{k}: zero customers with nonzero balance")
        db_g = c_parsed[k]["balance"] - b_parsed[k]["balance"]
        dn_g = c_parsed[k]["customers"] - b_parsed[k]["customers"]
        contributions[k] = {
            "delta_balance": db_g,
            "delta_customers": dn_g,
            "contribution": (db_g - h0 * dn_g) / n1,
        }
    return contributions, warnings


def cohort_avg_attribution(base_cohorts: dict[str, dict[str, Any]], curr_cohorts: dict[str, dict[str, Any]]) -> dict[str, Any]:
    """Compute exact accounting contribution C_g = (dB_g - H_0 * dN_g) / N_1 across 3 cohorts."""
    keys = ("new", "retain", "churn")
    b_parsed = {k: _parse_cohort(base_cohorts[k], f"base.{k}", require_increment=False) for k in keys}
    c_parsed = {k: _parse_cohort(curr_cohorts[k], f"curr.{k}", require_increment=False) for k in keys}

    n0 = sum(b_parsed[k]["customers"] for k in keys)
    b0 = sum(b_parsed[k]["balance"] for k in keys)
    n1 = sum(c_parsed[k]["customers"] for k in keys)
    b1 = sum(c_parsed[k]["balance"] for k in keys)
    if n0 <= 0 or n1 <= 0:
        raise ValueError("Both base and current total customers must be > 0 for attribution")

    h0, h1 = b0 / n0, b1 / n1
    delta_h = h1 - h0
    contributions, warnings = _compute_cohort_contributions(keys, b_parsed, c_parsed, h0, n1)
    contrib_sum = sum(v["contribution"] for v in contributions.values())
    return {
        "base_total_customers": n0,
        "base_total_balance": b0,
        "base_household_avg": h0,
        "curr_total_customers": n1,
        "curr_total_balance": b1,
        "curr_household_avg": h1,
        "total_avg_change": delta_h,
        "contributions": contributions,
        "contributions_sum": contrib_sum,
        "reconciliation_diff": contrib_sum - delta_h,
        "warnings": warnings,
    }


def benchmark_scale_gap(benchmark_scale: Any, target_scale: Any) -> dict[str, Any]:
    """Compute absolute and signed/unsigned relative scale gap vs target branch."""
    bench = _to_number(benchmark_scale)
    target = _to_number(target_scale)
    if bench is None or target is None:
        return {"abs_diff": None, "relative_gap": None, "abs_relative_gap": None, "calculable": False}
    abs_diff = bench - target
    if target <= 0:
        return {
            "abs_diff": abs_diff,
            "relative_gap": None,
            "abs_relative_gap": None,
            "calculable": False,
        }
    rel = abs_diff / target
    return {
        "abs_diff": abs_diff,
        "relative_gap": rel,
        "abs_relative_gap": abs(rel),
        "calculable": True,
    }


def excel_yoy_growth_formula(curr_cell: str, prior_cell: str) -> str:
    """Return Excel 2007 compatible YoY growth formula guarding B <= 0."""
    return f'=IF({prior_cell}>0,({curr_cell}-{prior_cell})/{prior_cell},"")'


def excel_level_ratio_growth_formula(ratio_cell: str, prior_cell: str) -> str:
    """Return Excel 2007 compatible A/B level-ratio conversion formula guarding B <= 0."""
    return f'=IF({prior_cell}>0,{ratio_cell}-1,"")'


def excel_deviation_formula(end_bal_cell: str, month_avg_cell: str) -> str:
    """Return Excel 2007 compatible deposit deviation formula guarding Am <= 0."""
    return f'=IF({month_avg_cell}>0,{end_bal_cell}/{month_avg_cell}-1,"")'


def excel_stability_formula(day10_inc_cell: str, prev_end_inc_cell: str) -> str:
    """Return Excel 2007 compatible deposit stability formula (Feb-Dec) guarding 0."""
    return f'=IF({prev_end_inc_cell}=0,"",{day10_inc_cell}/{prev_end_inc_cell})'


def excel_cohort_avg_formula(balance_range: str, customer_range: str) -> str:
    """Return Excel 2007 compatible 3-cohort household average formula guarding N <= 0."""
    return f'=IF(SUM({customer_range})>0,SUM({balance_range})/SUM({customer_range}),"")'


_CLI_HANDLERS = {
    "compare_periods": lambda p: compare_periods(
        int(p["year"]), int(p["month"]), explicit_anchor=p.get("explicit_anchor")
    ),
    "yoy_increment": lambda p: yoy_increment(p.get("current"), p.get("prior")),
    "level_ratio_to_growth": lambda p: level_ratio_to_growth(
        p.get("level_ratio"), p.get("prior_amount"), input_scale=p.get("input_scale", "decimal")
    ),
    "rank_change": lambda p: rank_change(p.get("base_rank"), p.get("current_rank")),
    "share_ratio": lambda p: share_ratio(p.get("part"), p.get("total")),
    "pp_diff": lambda p: pp_diff(
        p.get("current_ratio"), p.get("base_ratio"), input_scale=p.get("input_scale", "decimal")
    ),
    "red_branch_summary": lambda p: red_branch_summary(p["branch_increments"]),
    "branch_avg_increment": lambda p: branch_avg_increment(p.get("total_increment"), p.get("branch_count")),
    "deposit_deviation": lambda p: deposit_deviation(p.get("month_end_balance"), p.get("month_avg_balance")),
    "deposit_stability": lambda p: deposit_stability(
        int(p["month"]), p.get("day10_increment"), p.get("prev_month_end_increment")
    ),
    "cohort_summary": lambda p: cohort_three_way_summary(
        p["new"],
        p["retain"],
        p["churn"],
        reported_current_customers=p.get("reported_current_customers"),
        reported_year_start_customers=p.get("reported_year_start_customers"),
    ),
    "cohort_attribution": lambda p: cohort_avg_attribution(p["base"], p["curr"]),
    "benchmark_scale_gap": lambda p: benchmark_scale_gap(p.get("benchmark_scale"), p.get("target_scale")),
}


def _dispatch_cli(action: str, payload: dict[str, Any]) -> dict[str, Any]:
    handler = _CLI_HANDLERS.get(action)
    if handler is None:
        raise ValueError(f"Unsupported action: {action!r}")
    return handler(payload)


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint for deterministic deposit calculations."""
    parser = argparse.ArgumentParser(description="Deterministic personal deposit business calculations.")
    parser.add_argument(
        "--action",
        required=True,
        choices=(
            "compare_periods",
            "yoy_increment",
            "level_ratio_to_growth",
            "rank_change",
            "share_ratio",
            "pp_diff",
            "red_branch_summary",
            "branch_avg_increment",
            "deposit_deviation",
            "deposit_stability",
            "cohort_summary",
            "cohort_attribution",
            "benchmark_scale_gap",
        ),
    )
    parser.add_argument("--input", default="-", help="JSON input path or '-' for stdin")
    args = parser.parse_args(argv)

    try:
        raw_text = sys.stdin.read() if args.input == "-" else Path(args.input).read_text(encoding="utf-8")
        payload = json.loads(raw_text)
        if not isinstance(payload, dict):
            raise ValueError("Input JSON must be an object")
        data = _dispatch_cli(args.action, payload)
        sys.stdout.write(json.dumps({"status": "ok", "data": data, "message": f"{args.action} completed"}, ensure_ascii=False, separators=(",", ":")) + "\n")
        return 0
    except (OSError, ValueError, KeyError, TypeError, json.JSONDecodeError) as exc:
        sys.stdout.write(json.dumps({"status": "error", "data": None, "message": str(exc)}, ensure_ascii=False, separators=(",", ":")) + "\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
