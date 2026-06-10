"""
tests/test_planner_service.py
Integration tests for services/planner_service.py
54 tests: helpers, planner pipeline, KPI summary, edge cases, error handling.

Stubs for cx_Oracle and config.settings are installed by conftest.py.
"""

import os
import sys
import pytest
import pandas as pd

# ---------------------------------------------------------------------------
# Make project root importable
# ---------------------------------------------------------------------------
PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

import services.planner_service as pm  # noqa: E402


# ---------------------------------------------------------------------------
# Data helpers
# ---------------------------------------------------------------------------

def _make_orders(**overrides):
    base = {
        "ORDER_NUMBER": ["ORD-001", "ORD-001", "ORD-002"],
        "ITEM_CODE":    ["ITEM-A",  "ITEM-B",  "ITEM-A"],
        "ORDER_QTY":    [10,         5,         20],
        "ORDERED_DATE": [pd.Timestamp("2024-01-15"),
                         pd.Timestamp("2024-01-15"),
                         pd.Timestamp("2024-01-16")],
        "ACCOUNT_NAME": ["Acme Corp", "Acme Corp", "Beta Ltd"],
        "DESCRIPTION":  ["Widget A",  "Widget B",  "Widget A"],
    }
    base.update(overrides)
    return pd.DataFrame(base)


def _make_stock(**overrides):
    base = {
        "ITEM_CODE": ["ITEM-A", "ITEM-B"],
        "ON_HAND":   [15,        3],
    }
    base.update(overrides)
    return pd.DataFrame(base)


@pytest.fixture
def excel_dir(tmp_path):
    """Write default Excel files and aim cfg at them; restore on teardown."""
    o = str(tmp_path / "orders.xlsx")
    s = str(tmp_path / "stock.xlsx")
    _make_orders().to_excel(o, index=False, engine="openpyxl")
    _make_stock().to_excel(s,  index=False, engine="openpyxl")
    orig_o, orig_s = pm._cfg.ORDERS_FILE, pm._cfg.STOCK_FILE
    pm._cfg.ORDERS_FILE = o
    pm._cfg.STOCK_FILE  = s
    yield tmp_path, o, s
    pm._cfg.ORDERS_FILE = orig_o
    pm._cfg.STOCK_FILE  = orig_s


def _write_excel(tmp_path, orders_df, stock_df):
    """Write custom DataFrames and point cfg at them."""
    o = str(tmp_path / "orders.xlsx")
    s = str(tmp_path / "stock.xlsx")
    orders_df.to_excel(o, index=False, engine="openpyxl")
    stock_df.to_excel(s,  index=False, engine="openpyxl")
    pm._cfg.ORDERS_FILE = o
    pm._cfg.STOCK_FILE  = s
    return o, s


# ===========================================================================
# 1. _safe_pct
# ===========================================================================

class TestSafePct:
    def test_full_fill(self):
        assert pm._safe_pct(100, 100) == 100.0

    def test_over_fill_capped(self):
        assert pm._safe_pct(200, 100) == 100.0

    def test_partial_fill(self):
        assert pm._safe_pct(5, 10) == 50.0

    def test_zero_order_qty(self):
        assert pm._safe_pct(10, 0) == 0.0

    def test_negative_order_qty(self):
        assert pm._safe_pct(10, -5) == 0.0

    def test_zero_on_hand(self):
        assert pm._safe_pct(0, 10) == 0.0

    def test_none_values(self):
        assert pm._safe_pct(None, None) == 0.0

    def test_string_numbers(self):
        assert pm._safe_pct("8", "10") == 80.0

    def test_rounding(self):
        assert pm._safe_pct(1, 3) == round(1 / 3 * 100, 1)


# ===========================================================================
# 2. _status_label
# ===========================================================================

class TestStatusLabel:
    def test_ready_100(self):
        assert pm._status_label(100.0) == "Ready"

    def test_ready_boundary(self):
        assert pm._status_label(100.0) == "Ready"

    def test_partial_low_boundary(self):
        assert pm._status_label(50.0) == "Partial"

    def test_partial_mid(self):
        assert pm._status_label(75.0) == "Partial"

    def test_partial_upper(self):
        assert pm._status_label(99.9) == "Partial"

    def test_low_stock_zero(self):
        assert pm._status_label(0.0) == "Low Stock"

    def test_low_stock_below_50(self):
        assert pm._status_label(49.9) == "Low Stock"


# ===========================================================================
# 3. _safe_date_str
# ===========================================================================

class TestSafeDateStr:
    def test_timestamp(self):
        assert pm._safe_date_str(pd.Timestamp("2024-03-15")) == "15-Mar-2024"

    def test_none(self):
        assert pm._safe_date_str(None) == ""

    def test_nat(self):
        assert pm._safe_date_str(pd.NaT) == ""

    def test_string_date(self):
        assert pm._safe_date_str("2024-06-01") == "01-Jun-2024"

    def test_invalid_string_no_crash(self):
        assert isinstance(pm._safe_date_str("not-a-date"), str)


# ===========================================================================
# 4. _safe_str
# ===========================================================================

class TestSafeStr:
    def test_normal_string(self):
        assert pm._safe_str("Acme Corp") == "Acme Corp"

    def test_none_returns_fallback(self):
        assert pm._safe_str(None) == "—"

    def test_float_nan_returns_fallback(self):
        assert pm._safe_str(float("nan")) == "—"

    def test_pandas_na_returns_fallback(self):
        assert pm._safe_str(pd.NA) == "—"

    def test_empty_string_returns_fallback(self):
        assert pm._safe_str("") == "—"

    def test_whitespace_returns_fallback(self):
        assert pm._safe_str("   ") == "—"

    def test_custom_fallback(self):
        assert pm._safe_str(None, fallback="N/A") == "N/A"

    def test_number_converted_to_string(self):
        assert pm._safe_str(42) == "42"


# ===========================================================================
# 5. _load_excel
# ===========================================================================

class TestLoadExcel:
    def test_loads_correctly(self, tmp_path):
        path = str(tmp_path / "t.xlsx")
        pd.DataFrame({"A": [1, 2], "B": [3, 4]}).to_excel(path, index=False, engine="openpyxl")
        df = pm._load_excel(path, "Test")
        assert list(df.columns) == ["A", "B"]
        assert len(df) == 2

    def test_columns_uppercased(self, tmp_path):
        path = str(tmp_path / "t.xlsx")
        pd.DataFrame({"item_code": [1], "on_hand": [5]}).to_excel(path, index=False, engine="openpyxl")
        df = pm._load_excel(path, "Test")
        assert "ITEM_CODE" in df.columns
        assert "ON_HAND" in df.columns

    def test_missing_file_raises(self):
        with pytest.raises(FileNotFoundError, match="not found"):
            pm._load_excel("/nonexistent/missing.xlsx", "Missing")


# ===========================================================================
# 6. run_planner - core pipeline
# ===========================================================================

class TestRunPlanner:
    def test_returns_expected_keys(self, excel_dir):
        result = pm.run_planner()
        assert set(result.keys()) == {"summary", "top_orders", "all_orders", "errors"}

    def test_summary_keys(self, excel_dir):
        s = pm.run_planner()["summary"]
        for key in ("total_orders", "fully_filled", "partial",
                    "no_stock", "avg_fill_pct", "total_lines", "bands"):
            assert key in s

    def test_total_orders_count(self, excel_dir):
        assert pm.run_planner()["summary"]["total_orders"] == 2

    def test_total_lines_count(self, excel_dir):
        assert pm.run_planner()["summary"]["total_lines"] == 3

    def test_fill_pct_capped_at_100(self, excel_dir):
        for row in pm.run_planner()["all_orders"]:
            assert row["FILL_PCT"] <= 100.0

    def test_avg_fill_pct_is_float(self, excel_dir):
        assert isinstance(pm.run_planner()["summary"]["avg_fill_pct"], float)

    def test_bands_three_entries(self, excel_dir):
        assert len(pm.run_planner()["summary"]["bands"]) == 3

    def test_bands_pct_sums_to_100(self, excel_dir):
        total = sum(b["pct"] for b in pm.run_planner()["summary"]["bands"])
        assert abs(total - 100.0) < 0.2

    def test_top_n_respected(self, excel_dir):
        assert len(pm.run_planner(top_n=1)["top_orders"]) == 1

    def test_all_orders_status_values(self, excel_dir):
        for row in pm.run_planner()["all_orders"]:
            assert row["STATUS"] in ("Ready", "Partial", "Low Stock")

    def test_dates_pre_converted_to_strings(self, excel_dir):
        for row in pm.run_planner()["all_orders"]:
            assert isinstance(row["ORDERED_DATE"], str)

    def test_order_qty_is_int(self, excel_dir):
        for row in pm.run_planner()["all_orders"]:
            assert isinstance(row["ORDER_QTY"], int)

    def test_stock_on_hand_is_int(self, excel_dir):
        for row in pm.run_planner()["all_orders"]:
            assert isinstance(row["STOCK_ON_HAND"], int)

    def test_unmatched_item_produces_warning(self, tmp_path, excel_dir):
        orders = pd.DataFrame({
            "ORDER_NUMBER": ["ORD-X"],
            "ITEM_CODE":    ["NO-MATCH"],
            "ORDER_QTY":    [10],
        })
        _write_excel(tmp_path, orders, _make_stock())
        result = pm.run_planner()
        assert len(result["errors"]) > 0
        assert "no matching stock" in result["errors"][0].lower()


# ===========================================================================
# 7. run_planner - error handling
# ===========================================================================

class TestRunPlannerErrors:
    def test_missing_orders_file(self, tmp_path):
        pm._cfg.ORDERS_FILE = str(tmp_path / "GONE_orders.xlsx")
        pm._cfg.STOCK_FILE  = str(tmp_path / "GONE_stock.xlsx")
        with pytest.raises(FileNotFoundError):
            pm.run_planner()

    def test_missing_required_order_column(self, tmp_path):
        bad = pd.DataFrame({"ORDER_NUMBER": ["O1"], "ITEM_CODE": ["A"]})
        _write_excel(tmp_path, bad, _make_stock())
        with pytest.raises(ValueError, match="missing columns"):
            pm.run_planner()

    def test_missing_required_stock_column(self, tmp_path):
        bad_stock = pd.DataFrame({"ITEM_CODE": ["A"]})
        _write_excel(tmp_path, _make_orders(), bad_stock)
        with pytest.raises(ValueError, match="missing columns"):
            pm.run_planner()


# ===========================================================================
# 8. Edge cases
# ===========================================================================

class TestEdgeCases:
    def test_none_account_name_becomes_dash(self, tmp_path):
        orders = _make_orders(ACCOUNT_NAME=[None, None, "Beta Ltd"])
        _write_excel(tmp_path, orders, _make_stock())
        names = [r["ACCOUNT_NAME"] for r in pm.run_planner()["all_orders"]]
        assert "—" in names

    def test_nan_description_becomes_dash(self, tmp_path):
        orders = _make_orders(DESCRIPTION=[float("nan"), "Widget B", "Widget A"])
        _write_excel(tmp_path, orders, _make_stock())
        descs = [r["DESCRIPTION"] for r in pm.run_planner()["all_orders"]]
        assert "—" in descs

    def test_item_code_case_insensitive_match(self, tmp_path):
        orders = pd.DataFrame({
            "ORDER_NUMBER": ["ORD-1"],
            "ITEM_CODE":    ["item-a"],
            "ORDER_QTY":    [10],
        })
        stock = pd.DataFrame({"ITEM_CODE": ["ITEM-A"], "ON_HAND": [10]})
        _write_excel(tmp_path, orders, stock)
        result = pm.run_planner()
        assert result["all_orders"][0]["FILL_PCT"] == 100.0
        assert result["errors"] == []

    def test_zero_order_qty_no_crash(self, tmp_path):
        orders = _make_orders(ORDER_QTY=[0, 5, 20])
        _write_excel(tmp_path, orders, _make_stock())
        assert pm.run_planner() is not None

    def test_duplicate_stock_rows_aggregated(self, tmp_path):
        orders = pd.DataFrame({
            "ORDER_NUMBER": ["ORD-1"],
            "ITEM_CODE":    ["ITEM-A"],
            "ORDER_QTY":    [20],
        })
        stock = pd.DataFrame({
            "ITEM_CODE": ["ITEM-A", "ITEM-A"],
            "ON_HAND":   [12,       10],
        })
        _write_excel(tmp_path, orders, stock)
        result = pm.run_planner()
        assert result["all_orders"][0]["FILL_PCT"] == 100.0
        assert result["errors"] == []
