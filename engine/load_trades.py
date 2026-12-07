"""Load the trade population from the 2_Subledger tab of the EUC workbook.

Plain-English summary:
    This module opens the workbook read-only, finds the header row on the
    2_Subledger tab, and turns each row into a Trade record (a dataclass, a
    simple named container for one trade's fields). It then checks every
    trade and collects all problems into a list, rather than stopping at the
    first one, so a reviewer sees the full picture in one pass.

    It contains no supervisory numbers. The list of recognised asset classes
    comes from settings.toml.

Run from the repository root to see a summary:
    .venv/Scripts/python -m engine.load_trades
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl

from engine.settings import Settings, load_settings

REPO_ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_PATH = REPO_ROOT / "data" / "SA-CCR_Model_Representative_IHC.xlsx"
SUBLEDGER_SHEET = "2_Subledger"
CALIBRATION_SHEET = "1_Calibration"
REPORT_DATE_LABEL = "Report date"

# Workbook labels for asset classes, mapped to the names used in settings.toml.
ASSET_CLASS_LABELS = {
    "InterestRate": "interest_rate",
    "ForeignExchange": "exchange_rate",
    "Credit": "credit",
    "Equity": "equity",
    "Commodity": "commodity",
}

# Workbook column header -> Trade field name.
COLUMN_MAP = {
    "Trade ID": "trade_id",
    "Netting Set": "netting_set",
    "Counterparty": "counterparty",
    "CP Type": "counterparty_type",
    "Asset Class": "asset_class_label",
    "Sub Type": "sub_type",
    "Product": "product",
    "Direction": "direction",
    "Notional (USD)": "notional_usd",
    "Ccy": "currency",
    "Reference/Underlier": "reference",
    "Commodity Type": "commodity_type",
    "Rating": "rating",
    "Trade Date": "trade_date",
    "Start Date": "start_date",
    "Maturity Date": "maturity_date",
    "Is Option": "is_option",
    "Option Type": "option_type",
    "Strike": "strike",
    "Und Price": "underlying_price",
    "MtM (USD)": "mtm_usd",
    "Margined": "margined",
    "Cleared": "cleared",
    "MPOR (bd)": "mpor_business_days",
    "Threshold (USD)": "threshold_usd",
    "MTA (USD)": "mta_usd",
    "NICA (USD)": "nica_usd",
}

TEXT_FIELDS = {
    "trade_id", "netting_set", "counterparty", "counterparty_type", "asset_class_label",
    "sub_type", "product", "currency", "reference", "commodity_type", "rating", "option_type",
}
NUMBER_FIELDS = {
    "notional_usd", "strike", "underlying_price", "mtm_usd", "threshold_usd", "mta_usd", "nica_usd",
}
INTEGER_FIELDS = {"direction", "mpor_business_days"}
FLAG_FIELDS = {"is_option", "margined", "cleared"}
DATE_FIELDS = {"trade_date", "start_date", "maturity_date"}

# Fields every trade must have. Others are required only for some trades.
REQUIRED_FIELDS = [
    "trade_id", "netting_set", "counterparty", "counterparty_type", "asset_class_label",
    "sub_type", "product", "direction", "notional_usd", "currency", "reference",
    "trade_date", "start_date", "maturity_date", "is_option", "mtm_usd",
    "margined", "cleared", "mpor_business_days", "threshold_usd", "mta_usd", "nica_usd",
]


@dataclass(frozen=True)
class Trade:
    """One derivative trade from the sub-ledger. Blank optional cells are None."""

    source_row: int
    trade_id: str
    netting_set: str
    counterparty: str
    counterparty_type: str
    asset_class: str | None          # settings name, e.g. "interest_rate"; None if unrecognised
    asset_class_label: str           # as written in the workbook, e.g. "InterestRate"
    sub_type: str
    product: str
    direction: int | None            # +1 long / pay-fixed, -1 short / receive-fixed
    notional_usd: float | None
    currency: str
    reference: str
    commodity_type: str | None
    rating: str | None
    trade_date: date | None
    start_date: date | None
    maturity_date: date | None
    is_option: bool | None
    option_type: str | None
    strike: float | None
    underlying_price: float | None
    mtm_usd: float | None
    margined: bool | None
    cleared: bool | None
    mpor_business_days: int | None
    threshold_usd: float | None
    mta_usd: float | None
    nica_usd: float | None


@dataclass(frozen=True)
class ValidationProblem:
    """One problem found with one trade."""

    source_row: int
    trade_id: str
    field: str
    message: str


@dataclass
class LoadResult:
    """Everything the loader found: trades, problems, and the report date."""

    trades: list[Trade]
    problems: list[ValidationProblem] = field(default_factory=list)
    report_date: date | None = None

    def failed_trade_ids(self) -> list[str]:
        return sorted({p.trade_id for p in self.problems})


# --- conversion helpers: each returns (converted value, problem text or None) ---

def _blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def _to_text(v: Any) -> tuple[str | None, str | None]:
    return (None, None) if _blank(v) else (str(v).strip(), None)


def _to_number(v: Any) -> tuple[float | None, str | None]:
    if _blank(v):
        return None, None
    if isinstance(v, bool):
        return None, f"expected a number, found {v!r}"
    try:
        return float(v), None
    except (TypeError, ValueError):
        return None, f"expected a number, found {v!r}"


def _to_integer(v: Any) -> tuple[int | None, str | None]:
    n, err = _to_number(v)
    if err or n is None:
        return None, err
    if n != int(n):
        return None, f"expected a whole number, found {v!r}"
    return int(n), None


def _to_flag(v: Any) -> tuple[bool | None, str | None]:
    n, err = _to_integer(v)
    if err or n is None:
        return None, err
    if n not in (0, 1):
        return None, f"expected 0 or 1, found {v!r}"
    return bool(n), None


def _to_date(v: Any) -> tuple[date | None, str | None]:
    if _blank(v):
        return None, None
    if isinstance(v, datetime):
        return v.date(), None
    if isinstance(v, date):
        return v, None
    if isinstance(v, str):
        try:
            return date.fromisoformat(v.strip()), None
        except ValueError:
            pass
    return None, f"expected a date, found {v!r}"


def _convert(field_name: str, v: Any) -> tuple[Any, str | None]:
    if field_name in DATE_FIELDS:
        return _to_date(v)
    if field_name in FLAG_FIELDS:
        return _to_flag(v)
    if field_name in INTEGER_FIELDS:
        return _to_integer(v)
    if field_name in NUMBER_FIELDS:
        return _to_number(v)
    return _to_text(v)


# --- workbook reading ---

def _find_header_row(ws, first_header: str = "Trade ID", search_rows: int = 20) -> int:
    for row in ws.iter_rows(min_row=1, max_row=search_rows, max_col=1):
        cell = row[0]
        if isinstance(cell.value, str) and cell.value.strip() == first_header:
            return cell.row
    raise ValueError(f"Header '{first_header}' not found in column A of the first {search_rows} rows")


def read_report_date(wb) -> date | None:
    """Report (as-of) date from the 1_Calibration tab, found by its label."""
    if CALIBRATION_SHEET not in wb.sheetnames:
        return None
    for label, value, *_ in wb[CALIBRATION_SHEET].iter_rows(min_row=1, max_row=40, max_col=2, values_only=True):
        if isinstance(label, str) and label.strip() == REPORT_DATE_LABEL:
            d, _err = _to_date(value)
            return d
    return None


def load_trades(
    workbook_path: Path | str = WORKBOOK_PATH,
    settings: Settings | None = None,
) -> LoadResult:
    """Read and validate every trade on the 2_Subledger tab.

    The workbook is opened read-only and is never modified.
    """
    if settings is None:
        settings = load_settings(strict=False)
    recognised = set(settings.get("sa_ccr.asset_classes"))

    wb = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        ws = wb[SUBLEDGER_SHEET]
        header_row = _find_header_row(ws)
        headers = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
        positions = {str(h).strip(): i for i, h in enumerate(headers) if h is not None}
        missing_cols = [h for h in COLUMN_MAP if h not in positions]
        if missing_cols:
            raise ValueError(f"{SUBLEDGER_SHEET} is missing columns: {missing_cols}")

        report_date = read_report_date(wb)
        trades: list[Trade] = []
        problems: list[ValidationProblem] = []

        for row_number, row in enumerate(
            ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1
        ):
            if all(_blank(v) for v in row):
                continue
            values: dict[str, Any] = {}
            row_problems: list[tuple[str, str]] = []
            for header, field_name in COLUMN_MAP.items():
                raw = row[positions[header]] if positions[header] < len(row) else None
                converted, err = _convert(field_name, raw)
                values[field_name] = converted
                if err:
                    row_problems.append((field_name, err))

            label = values["asset_class_label"]
            values["asset_class"] = ASSET_CLASS_LABELS.get(label) if label else None
            trade = Trade(source_row=row_number, **values)
            trades.append(trade)

            for field_name, msg in row_problems + _validate(trade, recognised, report_date):
                problems.append(
                    ValidationProblem(row_number, trade.trade_id or f"(row {row_number})", field_name, msg)
                )

        # Duplicate trade IDs across the population.
        counts = Counter(t.trade_id for t in trades if t.trade_id)
        for t in trades:
            if t.trade_id and counts[t.trade_id] > 1:
                problems.append(ValidationProblem(t.source_row, t.trade_id, "trade_id", "duplicate trade ID"))
    finally:
        wb.close()

    return LoadResult(trades=trades, problems=problems, report_date=report_date)


def _validate(t: Trade, recognised: set[str], report_date: date | None) -> list[tuple[str, str]]:
    """Return every problem with one trade as (field, message) pairs."""
    out: list[tuple[str, str]] = []

    for name in REQUIRED_FIELDS:
        if getattr(t, name) is None:
            out.append((name, "required field is blank"))

    # Asset class recognised.
    if t.asset_class_label is not None:
        if t.asset_class is None:
            out.append(("asset_class", f"asset class '{t.asset_class_label}' is not recognised"))
        elif t.asset_class not in recognised:
            out.append(("asset_class", f"asset class '{t.asset_class}' is not in settings sa_ccr.asset_classes"))

    # Fields required for some trades only.
    if t.asset_class == "commodity" and t.commodity_type is None:
        out.append(("commodity_type", "commodity trade has no commodity type"))
    if t.asset_class == "credit" and t.rating is None:
        out.append(("rating", "credit trade has no rating"))
    if t.is_option:
        for name in ("option_type", "strike", "underlying_price"):
            if getattr(t, name) is None:
                out.append((name, "option trade is missing this field"))
        for name in ("strike", "underlying_price"):
            v = getattr(t, name)
            if v is not None and v <= 0:
                out.append((name, f"must be positive for an option, found {v}"))

    # Direction must be +1 or -1.
    if t.direction is not None and t.direction not in (1, -1):
        out.append(("direction", f"expected 1 or -1, found {t.direction}"))

    # Notional positive.
    if t.notional_usd is not None and t.notional_usd <= 0:
        out.append(("notional_usd", f"notional must be positive, found {t.notional_usd}"))

    # Dates valid and in a sensible order.
    if t.start_date and t.maturity_date and t.start_date > t.maturity_date:
        out.append(("start_date", f"start date {t.start_date} is after maturity date {t.maturity_date}"))
    if t.trade_date and t.maturity_date and t.trade_date > t.maturity_date:
        out.append(("trade_date", f"trade date {t.trade_date} is after maturity date {t.maturity_date}"))
    if report_date is not None:
        if t.trade_date and t.trade_date > report_date:
            out.append(("trade_date", f"trade date {t.trade_date} is after report date {report_date}"))
        if t.maturity_date and t.maturity_date <= report_date:
            out.append(("maturity_date", f"trade has matured: {t.maturity_date} is on or before report date {report_date}"))

    return out


def main() -> None:
    result = load_trades()
    print(f"Report date: {result.report_date}")
    print(f"Trades loaded: {len(result.trades)}")
    print(f"Netting sets: {len({t.netting_set for t in result.trades})}")
    print(f"Problems: {len(result.problems)} across {len(result.failed_trade_ids())} trade(s)")
    by_field = Counter(p.field for p in result.problems)
    for fld, n in by_field.most_common():
        examples = [p for p in result.problems if p.field == fld][:3]
        print(f"  {n:5d}  {fld}")
        for p in examples:
            print(f"         e.g. {p.trade_id} (row {p.source_row}): {p.message}")


if __name__ == "__main__":
    main()
