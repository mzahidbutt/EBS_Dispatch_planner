"""
services/allocation_service.py
Order Allocation Engine

Handles reserving stock to orders locally:
- Reads orders + stock from Excel files
- Allocates min(ON_HAND, ORDER_QTY) per item line
- Deducts allocated qty from exports/stock.xlsx
- Appends allocation records to exports/allocations.xlsx

Data layer boundary:
  _read_allocations_df()  / _write_allocations_df(df)  → swap these for SQLite later
  _read_stock_df()        / _write_stock_df(df)         → stock read/write isolated here
"""

import logging
from datetime import datetime

import pandas as pd
import config.settings as _cfg

logger = logging.getLogger(__name__)

ALLOCATIONS_COLUMNS = [
    "ORDER_NUMBER",
    "ITEM_CODE",
    "ALLOCATED_QTY",
    "ALLOCATED_AT",
    "ALLOCATED_BY",
]


# ---------------------------------------------------------------------------
# Internal data-layer helpers  (swap these two pairs for SQLite migration)
# ---------------------------------------------------------------------------

def _read_allocations_df() -> pd.DataFrame:
    """Read allocations.xlsx into a DataFrame. Returns empty DF if file absent."""
    try:
        df = pd.read_excel(_cfg.ALLOCATIONS_FILE, engine="openpyxl")
        df.columns = [str(c).strip().upper() for c in df.columns]
        return df
    except FileNotFoundError:
        return pd.DataFrame(columns=ALLOCATIONS_COLUMNS)
    except Exception as e:
        logger.error("Failed to read allocations file: %s", e)
        return pd.DataFrame(columns=ALLOCATIONS_COLUMNS)


def _write_allocations_df(df: pd.DataFrame) -> None:
    """Write DataFrame to allocations.xlsx."""
    import os
    os.makedirs(os.path.dirname(_cfg.ALLOCATIONS_FILE), exist_ok=True)
    with pd.ExcelWriter(_cfg.ALLOCATIONS_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Allocations")


def _read_stock_df() -> pd.DataFrame:
    """Read stock.xlsx into a DataFrame."""
    try:
        df = pd.read_excel(_cfg.STOCK_FILE, engine="openpyxl")
        df.columns = [str(c).strip().upper() for c in df.columns]
        return df
    except FileNotFoundError:
        raise FileNotFoundError("stock.xlsx not found. Please fetch stock first.")


def _write_stock_df(df: pd.DataFrame) -> None:
    """Write updated stock DataFrame back to stock.xlsx."""
    with pd.ExcelWriter(_cfg.STOCK_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Stock")


# ---------------------------------------------------------------------------
# Internal stock update helper
# ---------------------------------------------------------------------------

def _update_stock_on_hand(item_code: str, qty_delta: float) -> None:
    """
    Adjust ON_HAND for item_code in stock.xlsx by qty_delta.
    Negative delta = deduct (allocation). Positive delta = restore (deallocation).
    Clamps ON_HAND to >= 0.
    """
    stock_df = _read_stock_df()
    stock_df["ITEM_CODE"] = stock_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    stock_df["ON_HAND"] = pd.to_numeric(stock_df["ON_HAND"], errors="coerce").fillna(0)

    mask = stock_df["ITEM_CODE"] == item_code.strip().upper()
    if not mask.any():
        logger.warning("Item %s not found in stock.xlsx — skipping stock update", item_code)
        return

    stock_df.loc[mask, "ON_HAND"] = (stock_df.loc[mask, "ON_HAND"] + qty_delta).clip(lower=0)
    _write_stock_df(stock_df)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def has_active_allocations() -> bool:
    """Return True if allocations.xlsx has at least one record."""
    df = _read_allocations_df()
    return not df.empty


def clear_all_allocations() -> dict:
    """
    Empty allocations.xlsx — write a headers-only file.
    Called automatically when stock is re-fetched from Oracle,
    and available manually via /api/clear-allocations.

    Returns dict: { ok, cleared_count, message }
    """
    existing = _read_allocations_df()
    cleared_count = len(existing)

    empty = pd.DataFrame(columns=ALLOCATIONS_COLUMNS)
    _write_allocations_df(empty)

    logger.info("Cleared %d allocation record(s) from allocations.xlsx", cleared_count)
    return {
        "ok": True,
        "cleared_count": cleared_count,
        "message": f"{cleared_count} allocation(s) cleared.",
    }


def get_allocations() -> list[dict]:
    """Return all allocation records as a list of dicts."""
    df = _read_allocations_df()
    if df.empty:
        return []
    # Normalise ALLOCATED_AT to string for templates
    if "ALLOCATED_AT" in df.columns:
        df["ALLOCATED_AT"] = df["ALLOCATED_AT"].apply(
            lambda v: v.strftime("%d-%b-%Y %H:%M") if hasattr(v, "strftime") else str(v)
        )
    return df.to_dict(orient="records")


def get_allocated_order_numbers() -> set:
    """Return the set of ORDER_NUMBERs that have been allocated."""
    df = _read_allocations_df()
    if df.empty or "ORDER_NUMBER" not in df.columns:
        return set()
    return set(df["ORDER_NUMBER"].astype(str).str.strip().unique())


def get_allocatable_orders() -> list[dict]:
    """
    Read orders + stock, return a list of order-level dicts showing
    stock coverage. Only includes orders where at least one item has ON_HAND > 0.
    Already-allocated orders are flagged with is_allocated=True.
    """
    try:
        orders_df = pd.read_excel(_cfg.ORDERS_FILE, engine="openpyxl")
        orders_df.columns = [str(c).strip().upper() for c in orders_df.columns]
    except FileNotFoundError:
        raise FileNotFoundError("orders.xlsx not found. Please fetch orders first.")

    stock_df = _read_stock_df()

    # Clean
    orders_df["ORDER_QTY"] = pd.to_numeric(orders_df["ORDER_QTY"], errors="coerce").fillna(0)
    stock_df["ON_HAND"] = pd.to_numeric(stock_df["ON_HAND"], errors="coerce").fillna(0)
    orders_df["ITEM_CODE"] = orders_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    stock_df["ITEM_CODE"] = stock_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    orders_df["ORDER_NUMBER"] = orders_df["ORDER_NUMBER"].astype(str).str.strip()

    # Aggregate stock
    stock_agg = (
        stock_df
        .groupby("ITEM_CODE", as_index=False)["ON_HAND"]
        .sum()
        .rename(columns={"ON_HAND": "STOCK_ON_HAND"})
    )

    # Merge
    merged = orders_df.merge(stock_agg, on="ITEM_CODE", how="left")
    merged["STOCK_ON_HAND"] = merged["STOCK_ON_HAND"].fillna(0)

    already_allocated = get_allocated_order_numbers()

    # Aggregate to order level
    agg_dict = {
        "TOTAL_ORDER_QTY": ("ORDER_QTY", "sum"),
        "TOTAL_ON_HAND": ("STOCK_ON_HAND", "sum"),
        "LINE_COUNT": ("ITEM_CODE", "count"),
        "LINES_WITH_STOCK": ("STOCK_ON_HAND", lambda x: (x > 0).sum()),
    }
    if "ACCOUNT_NAME" in merged.columns:
        agg_dict["ACCOUNT_NAME"] = ("ACCOUNT_NAME", "first")
    if "ORDERED_DATE" in merged.columns:
        agg_dict["ORDERED_DATE"] = ("ORDERED_DATE", "first")

    order_summary = merged.groupby("ORDER_NUMBER", as_index=False).agg(**agg_dict)

    # Only orders where at least one line has stock
    order_summary = order_summary[order_summary["LINES_WITH_STOCK"] > 0].copy()

    # Fill %
    order_summary["FILL_PCT"] = order_summary.apply(
        lambda r: round(
            min(r["TOTAL_ON_HAND"] / r["TOTAL_ORDER_QTY"] * 100, 100.0), 1
        ) if r["TOTAL_ORDER_QTY"] > 0 else 0.0,
        axis=1,
    )

    order_summary["IS_ALLOCATED"] = order_summary["ORDER_NUMBER"].isin(already_allocated)

    # Safe date string
    if "ORDERED_DATE" in order_summary.columns:
        order_summary["ORDERED_DATE"] = order_summary["ORDERED_DATE"].apply(
            lambda v: v.strftime("%d-%b-%Y") if hasattr(v, "strftime") else (
                "" if pd.isna(v) else str(v)
            )
        )

    # Safe account name
    if "ACCOUNT_NAME" in order_summary.columns:
        order_summary["ACCOUNT_NAME"] = order_summary["ACCOUNT_NAME"].fillna("—")

    order_summary["TOTAL_ORDER_QTY"] = order_summary["TOTAL_ORDER_QTY"].astype(int)
    order_summary["TOTAL_ON_HAND"] = order_summary["TOTAL_ON_HAND"].round(0).astype(int)
    order_summary["LINE_COUNT"] = order_summary["LINE_COUNT"].astype(int)
    order_summary["LINES_WITH_STOCK"] = order_summary["LINES_WITH_STOCK"].astype(int)

    return order_summary.sort_values("ORDER_NUMBER").to_dict(orient="records")


def allocate_order(order_number: str, allocated_by: str = "system") -> dict:
    """
    Allocate stock to an order.
    - For each order line: allocates min(ON_HAND, ORDER_QTY)
    - Deducts from stock.xlsx
    - Appends records to allocations.xlsx

    Returns dict: { ok, allocated_lines, message }
    """
    order_number = str(order_number).strip()

    # Guard: already allocated?
    if order_number in get_allocated_order_numbers():
        return {"ok": False, "message": f"Order {order_number} is already allocated."}

    # Load orders
    try:
        orders_df = pd.read_excel(_cfg.ORDERS_FILE, engine="openpyxl")
        orders_df.columns = [str(c).strip().upper() for c in orders_df.columns]
    except FileNotFoundError:
        return {"ok": False, "message": "orders.xlsx not found."}

    orders_df["ORDER_NUMBER"] = orders_df["ORDER_NUMBER"].astype(str).str.strip()
    orders_df["ITEM_CODE"] = orders_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    orders_df["ORDER_QTY"] = pd.to_numeric(orders_df["ORDER_QTY"], errors="coerce").fillna(0)

    order_lines = orders_df[orders_df["ORDER_NUMBER"] == order_number]
    if order_lines.empty:
        return {"ok": False, "message": f"Order {order_number} not found in orders.xlsx."}

    # Load current stock
    stock_df = _read_stock_df()
    stock_df["ITEM_CODE"] = stock_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    stock_df["ON_HAND"] = pd.to_numeric(stock_df["ON_HAND"], errors="coerce").fillna(0)

    stock_agg = (
        stock_df
        .groupby("ITEM_CODE", as_index=False)["ON_HAND"]
        .sum()
        .rename(columns={"ON_HAND": "STOCK_ON_HAND"})
    )
    stock_map = dict(zip(stock_agg["ITEM_CODE"], stock_agg["STOCK_ON_HAND"]))

    now = datetime.now()
    new_records = []
    allocated_lines = 0
    skipped_lines = 0
    total_lines = len(order_lines)

    for _, line in order_lines.iterrows():
        item = line["ITEM_CODE"]
        order_qty = float(line["ORDER_QTY"])
        on_hand = float(stock_map.get(item, 0))

        if on_hand <= 0 or order_qty <= 0:
            skipped_lines += 1
            continue  # skip lines with no stock or no demand

        alloc_qty = min(on_hand, order_qty)

        # Deduct from stock.xlsx
        _update_stock_on_hand(item, -alloc_qty)

        new_records.append({
            "ORDER_NUMBER": order_number,
            "ITEM_CODE": item,
            "ALLOCATED_QTY": int(alloc_qty),
            "ALLOCATED_AT": now,
            "ALLOCATED_BY": allocated_by,
        })
        allocated_lines += 1

    if not new_records:
        return {"ok": False, "message": f"No stock available for any line in order {order_number}."}

    # Append to allocations.xlsx
    existing = _read_allocations_df()
    new_df = pd.DataFrame(new_records)
    combined = pd.concat([existing, new_df], ignore_index=True)
    _write_allocations_df(combined)

    partial = skipped_lines > 0
    if partial:
        message = (
            f"Order {order_number} partially allocated — "
            f"{allocated_lines} of {total_lines} line(s) reserved. "
            f"{skipped_lines} line(s) had no stock."
        )
    else:
        message = f"Order {order_number} fully allocated — {allocated_lines} item(s) reserved."

    logger.info(
        "Allocated order %s: %d/%d lines (skipped=%d)",
        order_number, allocated_lines, total_lines, skipped_lines,
    )
    return {
        "ok": True,
        "allocated_lines": allocated_lines,
        "total_lines": total_lines,
        "skipped_lines": skipped_lines,
        "partial": partial,
        "message": message,
    }


def deallocate_order(order_number: str) -> dict:
    """
    Reverse an allocation:
    - Restores ON_HAND in stock.xlsx
    - Removes records from allocations.xlsx

    Returns dict: { ok, message }
    """
    order_number = str(order_number).strip()

    alloc_df = _read_allocations_df()
    if alloc_df.empty or "ORDER_NUMBER" not in alloc_df.columns:
        return {"ok": False, "message": "No allocations found."}

    alloc_df["ORDER_NUMBER"] = alloc_df["ORDER_NUMBER"].astype(str).str.strip()
    order_allocs = alloc_df[alloc_df["ORDER_NUMBER"] == order_number]

    if order_allocs.empty:
        return {"ok": False, "message": f"Order {order_number} has no active allocation."}

    # Restore stock for each allocated line
    for _, row in order_allocs.iterrows():
        item = str(row["ITEM_CODE"]).strip().upper()
        qty = float(row["ALLOCATED_QTY"])
        _update_stock_on_hand(item, +qty)

    # Remove from allocations
    remaining = alloc_df[alloc_df["ORDER_NUMBER"] != order_number].reset_index(drop=True)
    _write_allocations_df(remaining)

    lines_restored = len(order_allocs)
    logger.info("Deallocated order %s: %d lines restored", order_number, lines_restored)
    return {
        "ok": True,
        "message": f"Order {order_number} deallocated — {lines_restored} item(s) returned to stock.",
    }


def get_allocation_summary_for_order(order_number: str) -> list[dict]:
    """Return allocation line details for a single order."""
    df = _read_allocations_df()
    if df.empty or "ORDER_NUMBER" not in df.columns:
        return []
    df["ORDER_NUMBER"] = df["ORDER_NUMBER"].astype(str).str.strip()
    rows = df[df["ORDER_NUMBER"] == str(order_number).strip()]
    if rows.empty:
        return []
    if "ALLOCATED_AT" in rows.columns:
        rows = rows.copy()
        rows["ALLOCATED_AT"] = rows["ALLOCATED_AT"].apply(
            lambda v: v.strftime("%d-%b-%Y %H:%M") if hasattr(v, "strftime") else str(v)
        )
    return rows.to_dict(orient="records")
