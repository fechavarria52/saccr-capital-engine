"""Tests for engine/load_trades.py."""

import openpyxl
import pytest

from engine.load_trades import SUBLEDGER_SHEET, WORKBOOK_PATH, load_trades


@pytest.fixture(scope="module")
def result():
    return load_trades()


@pytest.fixture(scope="module")
def workbook_trade_count():
    """Count trade IDs in the workbook directly, independent of the loader."""
    wb = openpyxl.load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    try:
        ws = wb[SUBLEDGER_SHEET]
        rows = list(ws.iter_rows(min_col=1, max_col=1, values_only=True))
    finally:
        wb.close()
    header = next(i for i, (v,) in enumerate(rows) if v == "Trade ID")
    return sum(1 for (v,) in rows[header + 1:] if v not in (None, ""))


def test_trade_count_matches_workbook(result, workbook_trade_count):
    assert len(result.trades) == workbook_trade_count


def test_every_trade_has_a_netting_set(result):
    assert [t.trade_id for t in result.trades if not t.netting_set] == []


def test_every_trade_has_a_recognised_asset_class(result):
    assert [t.trade_id for t in result.trades if not t.asset_class] == []


def test_trade_ids_unique(result):
    ids = [t.trade_id for t in result.trades]
    assert len(ids) == len(set(ids))


def test_report_date_read(result):
    assert result.report_date is not None


def test_problems_point_at_real_trades(result):
    ids = {t.trade_id for t in result.trades}
    assert all(p.trade_id in ids for p in result.problems)


def test_problems_are_collected_not_raised(result):
    """The loader must return all problems in a list rather than stop at the first."""
    assert isinstance(result.problems, list)
