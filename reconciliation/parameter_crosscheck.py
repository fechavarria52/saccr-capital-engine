"""Compare every parameter in engine/settings.toml with the matching workbook value.

Plain-English summary:
    For each supervisory parameter, this script looks up where the Excel EUC
    keeps the same number (a cell value, or a constant typed inside a cell
    formula) and writes a side-by-side table to docs/parameter_crosscheck.md.
    It never changes the workbook or the settings file; it only reports.

Run from the repository root:
    .venv/Scripts/python -m reconciliation.parameter_crosscheck
    .venv/Scripts/python -m reconciliation.parameter_crosscheck --workbook data/archive/<file>.xlsx
The --workbook option checks another copy (for example an archived version) instead of
the main workbook.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

import openpyxl

from engine.settings import NOT_APPLICABLE, TO_VERIFY, Settings, load_settings

REPO_ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_PATH = REPO_ROOT / "data" / "SA-CCR_Model_Representative_IHC.xlsx"
OUTPUT_PATH = REPO_ROOT / "docs" / "parameter_crosscheck.md"

NUM = r"(\d+(?:\.\d+)?)"
TOLERANCE = 1e-12


@dataclass
class Source:
    """Where the workbook keeps a parameter.

    kind = "value"   : the cell's displayed value
           "formula" : a constant inside the cell's formula, picked out by `pattern`
           "text"    : a number inside the cell's text, picked out by `pattern`
           "none"    : the workbook does not hold this parameter
    """

    kind: str
    sheet: str = ""
    cell: str = ""
    pattern: str = ""
    note: str = ""
    # Optional custom comparison: (settings value, workbook raw) -> (match text, note)
    compare: Callable[[Any, Any], tuple[str, str]] | None = None


def V(sheet, cell, note=""):
    return Source("value", sheet, cell, note=note)


def F(sheet, cell, pattern, note=""):
    return Source("formula", sheet, cell, pattern, note=note)


def T(sheet, cell, pattern, note=""):
    return Source("text", sheet, cell, pattern, note=note)


def NONE(note=""):
    return Source("none", note=note)


# --- custom comparisons ---

def _compare_asset_classes(settings_value, raw):
    from engine.load_trades import ASSET_CLASS_LABELS
    mapped = {ASSET_CLASS_LABELS.get(x) for x in raw}
    ok = mapped == set(settings_value)
    return ("yes" if ok else "no"), "Workbook labels mapped through engine/load_trades.py ASSET_CLASS_LABELS."


def _compare_commodity_sets(settings_value, raw):
    workbook_sets = {str(x).strip().lower() for x in raw}
    ok = workbook_sets == set(settings_value)
    note = (
        "Distinct hedging sets in 3_SF column G (the mapping 8a_AddOnGrids AN and AX use since "
        "workbook v1.3), compared case-insensitively."
    )
    if not ok:
        note += f" Workbook sets: {sorted(workbook_sets)}; rule sets: {sorted(settings_value)}."
    return ("yes" if ok else "no"), note


def _compare_cem_bucket_1(settings_value, raw):
    """raw is the first-bucket test read from the formula, for example '<1' or '<=1'.

    The rule's first bucket is 'one year or less', so exactly 1.0 year must fall in it:
    the test must be '<=' with the settings boundary.
    """
    m = re.fullmatch(r"(<=?)" + NUM, str(raw or ""))
    if not m:
        return "no", f"First-bucket test not recognised in the formula (found {raw!r})."
    op, number = m.group(1), float(m.group(2))
    if abs(number - float(settings_value)) > TOLERANCE:
        return "no", f"First-bucket boundary is {number:g} years; the rule's is {settings_value} years."
    if op == "<=":
        return "yes", "Formula uses '<=' so exactly 1.0 year falls in bucket 1, as the rule requires."
    return "no", (
        "Same number but a different boundary: the rule's bucket is 'one year or less', so exactly "
        "1.0 year belongs in bucket 1. The workbook formula uses '<', which puts exactly 1.0 year "
        "into bucket 2."
    )


def _bucket_test(required_op, rule_words):
    """Build a compare for a maturity-bucket test read from a formula, e.g. '<1' or '<=5'.

    Matches only when both the boundary and the comparison sign agree with the rule.
    """
    def compare(settings_value, raw):
        m = re.fullmatch(r"(<=?)" + NUM, str(raw or ""))
        if not m:
            return "no", f"Bucket test not recognised in the formula (found {raw!r})."
        op, number = m.group(1), float(m.group(2))
        if abs(number - float(settings_value)) > TOLERANCE:
            return "no", f"Formula boundary is {number:g} years; the rule's is {settings_value} years."
        if op != required_op:
            return "no", f"Formula uses '{op}' but the rule ({rule_words}) requires '{required_op}'."
        return "yes", f"Formula uses '{op}{number:g}', consistent with the rule ({rule_words})."
    return compare


SA = "sa_ccr."
T3 = "sa_ccr.table_3."
CEM = "cem."
T1 = "cem.table_1."

TABLE3_ROWS = {
    "interest_rate": 5,
    "exchange_rate": 6,
    "credit_single_name_investment_grade": 7,
    "credit_single_name_speculative_grade": 8,
    "credit_single_name_sub_speculative_grade": 9,
    "credit_index_investment_grade": 10,
    "credit_index_speculative_grade": 11,
    "equity_single_name": 12,
    "equity_index": 13,
    "commodity_energy_electricity": 14,
    "commodity_energy_other": 15,
    "commodity_metals": 16,
    "commodity_agricultural": 17,
    "commodity_other": 18,
}
TABLE3_COLUMNS = {"supervisory_factor": "D", "supervisory_correlation": "E", "supervisory_option_volatility": "F"}

TABLE1_CELLS = {
    "interest_rate": ("D7", "D8", "D9"),
    "foreign_exchange_and_gold": ("D10", "D11", "D12"),
    "equity": ("D13", "D14", "D15"),
    "other": ("D16", "D17", "D18"),
    "credit_investment_grade": ("D19", "D19", "D19"),
    "credit_non_investment_grade": ("D20", "D20", "D20"),
}
TABLE1_BUCKETS = ("one_year_or_less", "over_one_to_five_years", "over_five_years")


def build_mapping() -> list[tuple[str, Source]]:
    m: list[tuple[str, Source]] = [
        (SA + "asset_classes", Source("labels", "2_Subledger", "E4:E5203", compare=_compare_asset_classes)),
        (SA + "commodity_hedging_set_categories",
         Source("labels", "3_SF", "G14:G18", compare=_compare_commodity_sets)),
        (SA + "alpha", V("1_Calibration", "B6")),
        (SA + "alpha_commercial_end_user", NONE("Workbook applies alpha 1.4 to every netting set.")),
        (SA + "pfe_multiplier_floor", V("1_Calibration", "B7")),
        (SA + "pfe_multiplier_exponent_denominator_factor",
         F("9_NettingSet", "P5", r"/\(" + NUM + r"\*\(1-", "Constant typed inside the multiplier formula.")),
        # Each pattern is tied to the bucket number its test returns (",1," and ",2,").
        (SA + "ir_bucket_1_upper_years",
         Source("formula", "8_CalcEngine", "AG4", r"S4(<=?\d+(?:\.\d+)?),1,",
                compare=_bucket_test("<", "AddOnIRTB1: end date of less than one year"))),
        (SA + "ir_bucket_2_upper_years",
         Source("formula", "8_CalcEngine", "AG4", r"S4(<=?\d+(?:\.\d+)?),2,",
                compare=_bucket_test("<=", "TB2: one to five years; TB3: more than five years"))),
        (SA + "ir_correlation_bucket_1_2", V("5_Corr_HedgingSets", "C13",
            "Also typed as 1.4 (=2 x 0.7) inside 8a_AddOnGrids!G5 formula.")),
        (SA + "ir_correlation_bucket_2_3", V("5_Corr_HedgingSets", "D14",
            "Also typed as 1.4 (=2 x 0.7) inside 8a_AddOnGrids!G5 formula.")),
        (SA + "ir_correlation_bucket_1_3", V("5_Corr_HedgingSets", "D13",
            "Also typed as 0.6 (=2 x 0.3) inside 8a_AddOnGrids!G5 formula.")),
        (SA + "supervisory_duration_rate",
         F("8_CalcEngine", "Y4", r"EXP\(-" + NUM + r"\*R4\)", "Constant typed inside the formula.")),
        (SA + "supervisory_duration_business_days_per_year",
         F("8_CalcEngine", "R4", r"\)/" + NUM + r"\)",
           "Workbook converts start and end dates to years using 365.25 calendar days, not business days.")),
        (SA + "delta_linear_long", V("4_Delta", "B5")),
        (SA + "delta_linear_short", V("4_Delta", "B6")),
        (SA + "option_lambda_shift", NONE("Workbook has no negative-rate shift for interest rate options.")),
        (SA + "binary_option_lower_strike_multiplier", NONE("No binary options in the population.")),
        (SA + "binary_option_upper_strike_multiplier", NONE("No binary options in the population.")),
        (SA + "maturity_factor_margined_coefficient",
         F("8_CalcEngine", "AB4", r"IF\(P4=1," + NUM + r"\*SQRT", "Constant typed inside the formula.")),
        (SA + "maturity_factor_margined_business_days_per_year", V("1_Calibration", "B8")),
        (SA + "mpor_floor_business_days_not_client_facing", V("6_MPOR_MF", "B7")),
        (SA + "mpor_floor_business_days_client_facing", V("6_MPOR_MF", "B6")),
        # Workbook v1.2 (audit finding H2): floors held as inputs on 1_Calibration and used by 8_CalcEngine!AL.
        (SA + "mpor_floor_business_days_not_client_facing", V("1_Calibration", "B15")),
        (SA + "mpor_floor_business_days_client_facing", V("1_Calibration", "B16")),
        (SA + "mpor_remargining_adjustment_business_days",
         NONE("Workbook uses MPOR as given per trade; no re-margining periodicity adjustment.")),
        (SA + "mpor_large_netting_set_trade_threshold", T("6_MPOR_MF", "A8", r">([\d,]+)")),
        (SA + "mpor_floor_business_days_large_or_illiquid", V("6_MPOR_MF", "B8")),
        (SA + "mpor_dispute_count_threshold", NONE()),
        (SA + "mpor_dispute_lookback_quarters", NONE()),
        (SA + "mpor_dispute_floor_multiplier", NONE()),
        (SA + "maturity_floor_business_days_unmargined", V("1_Calibration", "B9")),
        (SA + "maturity_factor_unmargined_cap_business_days",
         F("8_CalcEngine", "AB4", r"MIN\(T4," + NUM + r"\)", "Workbook value is in years, not business days.")),
        (SA + "maturity_factor_unmargined_business_days_per_year", V("1_Calibration", "B8")),
        (SA + "basis_supervisory_factor_multiplier",
         NONE("Not applied; 0_README!B51 logs this as a known simplification.")),
        (SA + "volatility_supervisory_factor_multiplier",
         NONE("Not applied; 0_README!B51 logs this as a known simplification.")),
    ]
    for row_key, row in TABLE3_ROWS.items():
        for col_key in ("supervisory_option_volatility", "supervisory_correlation", "supervisory_factor"):
            m.append((f"{T3}{row_key}.{col_key}", V("3_SF", f"{TABLE3_COLUMNS[col_key]}{row}")))
    # Interest rate and FX supervisory factors are also held on 1_Calibration.
    m.append((T3 + "interest_rate.supervisory_factor", V("1_Calibration", "B10")))
    m.append((T3 + "exchange_rate.supervisory_factor", V("1_Calibration", "B11")))

    m += [
        (CEM + "maturity_bucket_1_upper_years",
         Source("formula", "10_CEM", "F5", r"E5(<=?\d+(?:\.\d+)?),1,", compare=_compare_cem_bucket_1)),
        (CEM + "maturity_bucket_2_upper_years", F("10_CEM", "F5", r"E5<=" + NUM + r",2,")),
    ]
    for col_key, cells in TABLE1_CELLS.items():
        for bucket, cell in zip(TABLE1_BUCKETS, cells):
            m.append((f"{T1}{col_key}.{bucket}", V("7_Buckets", cell)))
    # Workbook v1.4 (audit finding H4): precious metals (except gold) rows PM_1 to PM_3.
    for bucket, cell in zip(TABLE1_BUCKETS, ("D21", "D22", "D23")):
        m.append((f"{T1}precious_metals_except_gold.{bucket}", V("7_Buckets", cell)))
    m += [
        (CEM + "interest_rate_reset_minimum_conversion_factor", NONE()),
        (CEM + "netting_gross_weight", F("11_Comparison", "H5", r"=" + NUM + r"\*D5")),
        (CEM + "netting_ngr_weight", F("11_Comparison", "H5", r"\+" + NUM + r"\*G5")),
        (CEM + "client_facing_scaling_factor", NONE()),
    ]
    return m


def _as_number(v: Any) -> float | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.replace(",", "").strip())
        except ValueError:
            return None
    return None


def _fmt(v: Any) -> str:
    if v is None or v == "":
        return "(empty)"
    if isinstance(v, list):
        return ", ".join(str(x) for x in v)
    if isinstance(v, float):
        return f"{v:g}"
    return str(v).replace("|", "/")


def read_workbook_value(src: Source, wb_values, wb_formulas) -> tuple[Any, str]:
    """Return (raw workbook value, location text)."""
    if src.kind == "none":
        return None, "not in workbook"
    if src.kind == "labels":
        col = src.cell.split(":")[0][0]
        ws = wb_values[src.sheet]
        labels = sorted({c.value for (c,) in ws[src.cell] if c.value})
        return labels, f"{src.sheet}!{src.cell}"
    loc = f"{src.sheet}!{src.cell}"
    if src.kind == "value":
        return wb_values[src.sheet][src.cell].value, loc
    text = wb_formulas[src.sheet][src.cell].value if src.kind == "formula" else wb_values[src.sheet][src.cell].value
    match = re.search(src.pattern, str(text or ""))
    where = f"{loc} (constant in formula)" if src.kind == "formula" else f"{loc} (number in label)"
    return (match.group(1).replace(",", "") if match else None), where


def read_workbook_version(path: Path = WORKBOOK_PATH) -> str:
    """Latest version number on the workbook's 14_ChangeControl tab."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if "14_ChangeControl" not in wb.sheetnames:
            return "unknown"
        versions = [str(r[0]) for r in wb["14_ChangeControl"].iter_rows(values_only=True)
                    if r and r[0] is not None and re.fullmatch(r"\d+(\.\d+)*", str(r[0]).strip())]
    finally:
        wb.close()
    return versions[-1] if versions else "unknown"


def build_rows(settings: Settings, workbook_path: Path | str = WORKBOOK_PATH) -> list[dict]:
    wb_values = openpyxl.load_workbook(workbook_path, data_only=True)
    wb_formulas = openpyxl.load_workbook(workbook_path, data_only=False)
    mapping = build_mapping()
    mapped_keys = {k for k, _ in mapping}
    unmapped = [k for k in settings.keys() if k not in mapped_keys]
    if unmapped:
        raise SystemExit(f"Settings keys with no cross-check mapping: {unmapped}")

    rows = []
    for key, src in mapping:
        p = settings.parameter(key)
        raw, where = read_workbook_value(src, wb_values, wb_formulas)
        note = src.note
        if src.compare is not None:
            match, extra = src.compare(p.value, raw)
            note = " ".join(x for x in (note, extra) if x)
        elif src.kind == "none":
            match = "no: not in workbook"
        elif p.status == TO_VERIFY:
            match = "cannot check: settings value is TO_VERIFY"
        elif p.status == NOT_APPLICABLE:
            wn = _as_number(raw)
            match = "yes" if wn in (None, 0.0) else "no"
            note = " ".join(x for x in (note, "Rule shows N/A; workbook holds 0, which is unused.") if x)
        else:
            sn, wn = _as_number(p.value), _as_number(raw)
            if sn is None or wn is None:
                match = "no" if raw is not None else "no: not found"
            else:
                match = "yes" if abs(sn - wn) <= TOLERANCE else "no"
        rows.append(dict(key=key, settings=_fmt(p.value), status=p.status, citation=p.citation,
                         workbook=_fmt(raw), cell=where, match=match, note=note))
    return rows


def write_markdown(rows: list[dict], settings: Settings, wb_version: str = "unknown",
                   wb_label: str = "data/SA-CCR_Model_Representative_IHC.xlsx") -> str:
    def count(prefix):
        return sum(1 for r in rows if r["match"].startswith(prefix))

    lines = [
        "# Parameter cross-check: settings.toml against the Excel EUC",
        "",
        "Generated by `reconciliation/parameter_crosscheck.py`. Do not edit by hand; rerun the script.",
        "",
        f"- Settings: `engine/settings.toml`, rule version `{settings.rule_version}`, "
        f"eCFR up to date as of {settings.meta.get('ecfr_up_to_date_as_of', 'unknown')}.",
        f"- Workbook: `{wb_label}` (read only), version {wb_version} "
        "per its 14_ChangeControl tab.",
        "- Neither side has been changed to make them agree. Differences are reported, not fixed.",
        "",
        "## Summary",
        "",
        f"- Rows compared: {len(rows)} (a few parameters appear twice because the workbook holds them in two places)",
        f"- Match yes: {count('yes')}",
        f"- Match no (different value or treatment): {sum(1 for r in rows if r['match'] == 'no')}",
        f"- Not in workbook: {count('no: not in workbook')}",
        f"- Cannot check because the settings value is TO_VERIFY: {count('cannot check')}",
        "",
        "Workbook values shown against TO_VERIFY rows are for information only. "
        "They are not a source and were not used to fill settings.toml.",
        "",
        "## Table",
        "",
        "| Parameter | Settings value | Citation | Workbook value | Workbook cell | Match |",
        "|---|---|---|---|---|---|",
    ]
    for r in rows:
        lines.append(
            f"| `{r['key']}` | {r['settings']} | {r['citation']} | {r['workbook']} | {r['cell']} | {r['match']} |"
        )
    lines += ["", "## Notes by parameter", ""]
    for r in rows:
        if r["note"]:
            lines.append(f"- `{r['key']}` ({r['cell']}): {r['note']}")
    lines.append("")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Cross-check settings.toml against the workbook.")
    parser.add_argument("--workbook", default=str(WORKBOOK_PATH), help="workbook to check (default: main workbook)")
    parser.add_argument("--output", default=str(OUTPUT_PATH), help="markdown file to write")
    args = parser.parse_args(argv)
    workbook = Path(args.workbook).resolve()
    output = Path(args.output).resolve()
    try:
        label = workbook.relative_to(REPO_ROOT).as_posix()
    except ValueError:
        label = workbook.name
    settings = load_settings(strict=False)
    rows = build_rows(settings, workbook)
    output.write_text(write_markdown(rows, settings, read_workbook_version(workbook), label), encoding="utf-8")
    print(f"Wrote {output} with {len(rows)} rows (workbook {label})")
    for r in rows:
        if r["match"] != "yes":
            print(f"  {r['match']:45s} {r['key']}  settings={r['settings']}  workbook={r['workbook']} @ {r['cell']}")


if __name__ == "__main__":
    main()
