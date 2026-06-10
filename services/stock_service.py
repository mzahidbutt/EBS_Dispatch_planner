"""
services/stock_service.py
Stock Ledger Service

Provides a before/after allocation view of inventory by combining:
  - exports/stock.xlsx  →  ORIGINAL_ON_HAND (set at fetch time) + ON_HAND (live)
  - exports/allocations.xlsx  →  which orders consumed each item

Key computed columns:
  ALLOCATED  = ORIGINAL_ON_HAND - ON_HAND
  UTIL_PCT   = ALLOCATED / ORIGINAL_ON_HAND * 100
"""

import logging
import pandas as pd
import config.settings as _cfg

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _read_stock() -> pd.DataFrame:
    try:
        df = pd.read_excel(_cfg.STOCK_FILE, engine="openpyxl")
        df.columns = [str(c).strip().upper() for c in df.columns]
        df["ON_HAND"] = pd.to_numeric(df["ON_HAND"], errors="coerce").fillna(0)
        df["ITEM_CODE"] = df["ITEM_CODE"].astype(str).str.strip().str.upper()

        # Graceful fallback: if ORIGINAL_ON_HAND missing (stock fetched before v1.2)
        # treat current ON_HAND as original (no allocations deducted yet)
        if "ORIGINAL_ON_HAND" not in df.columns:
            df["ORIGINAL_ON_HAND"] = df["ON_HAND"]
            logger.warning(
                "stock.xlsx missing ORIGINAL_ON_HAND — using ON_HAND as baseline. "
                "Re-fetch stock from Oracle to set the true original."
            )
        else:
            df["ORIGINAL_ON_HAND"] = pd.to_numeric(
                df["ORIGINAL_ON_HAND"], errors="coerce"
            ).fillna(df["ON_HAND"])

        return df
    except FileNotFoundError:
        raise FileNotFoundError("stock.xlsx not found. Please fetch stock first.")


def _read_allocations() -> pd.DataFrame:
    try:
        df = pd.read_excel(_cfg.ALLOCATIONS_FILE, engine="openpyxl")
        df.columns = [str(c).strip().upper() for c in df.columns]
        df["ITEM_CODE"] = df["ITEM_CODE"].astype(str).str.strip().str.upper()
        df["ORDER_NUMBER"] = df["ORDER_NUMBER"].astype(str).str.strip()
        df["ALLOCATED_QTY"] = pd.to_numeric(df["ALLOCATED_QTY"], errors="coerce").fillna(0)
        return df
    except FileNotFoundError:
        return pd.DataFrame(columns=["ORDER_NUMBER", "ITEM_CODE", "ALLOCATED_QTY"])


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def get_stock_ledger() -> dict:
    """
    Return full stock ledger combining stock.xlsx + allocations.xlsx.

    Returns
    -------
    dict with keys:
      rows       : list of dicts — one row per item/subinventory
      summary    : dict — KPI totals
    """
    stock_df = _read_stock()
    alloc_df = _read_allocations()

    # Build allocation map: item_code -> { total_allocated, order_numbers }
    alloc_map = {}
    if not alloc_df.empty and "ITEM_CODE" in alloc_df.columns:
        for item, grp in alloc_df.groupby("ITEM_CODE"):
            alloc_map[item] = {
                "total_allocated": float(grp["ALLOCATED_QTY"].sum()),
                "order_numbers": sorted(grp["ORDER_NUMBER"].unique().tolist()),
            }

    rows = []
    for _, row in stock_df.iterrows():
        item = row["ITEM_CODE"]
        original = float(row["ORIGINAL_ON_HAND"])
        current  = float(row["ON_HAND"])

        # Allocated = what has been deducted from this specific row
        # We compute it as ORIGINAL - CURRENT (per row, not from alloc_df)
        # alloc_df is used only to show which orders consumed this item
        allocated_qty = max(0.0, original - current)

        util_pct = round(allocated_qty / original * 100, 1) if original > 0 else 0.0

        # Status
        if allocated_qty == 0:
            status = "Available"
            status_class = "success"
        elif current <= 0:
            status = "Fully Consumed"
            status_class = "danger"
        else:
            status = "Partially Allocated"
            status_class = "warning"

        alloc_info = alloc_map.get(item, {})

        rows.append({
            "ITEM_CODE":         item,
            "DESCRIPTION":       str(row.get("DESCRIPTION", "—")).strip() or "—",
            "ORGANIZATION_NAME": str(row.get("ORGANIZATION_NAME", "—")).strip() or "—",
            "SUBINVENTORY_CODE": str(row.get("SUBINVENTORY_CODE", "—")).strip() or "—",
            "ORIGINAL_ON_HAND":  int(round(original)),
            "ON_HAND":           int(round(current)),
            "ALLOCATED":         int(round(allocated_qty)),
            "UTIL_PCT":          util_pct,
            "ALLOCATED_TO":      ", ".join(alloc_info.get("order_numbers", [])) or "—",
            "STATUS":            status,
            "STATUS_CLASS":      status_class,
        })

    # KPI summary
    total_items     = len(rows)
    allocated_items = sum(1 for r in rows if r["ALLOCATED"] > 0)
    consumed_items  = sum(1 for r in rows if r["ON_HAND"] <= 0 and r["ORIGINAL_ON_HAND"] > 0)
    total_original  = sum(r["ORIGINAL_ON_HAND"] for r in rows)
    total_current   = sum(r["ON_HAND"] for r in rows)
    total_allocated = sum(r["ALLOCATED"] for r in rows)
    avg_util        = round(
        sum(r["UTIL_PCT"] for r in rows) / total_items, 1
    ) if total_items else 0.0

    summary = {
        "total_items":     total_items,
        "allocated_items": allocated_items,
        "consumed_items":  consumed_items,
        "available_items": total_items - allocated_items,
        "total_original":  int(total_original),
        "total_current":   int(total_current),
        "total_allocated": int(total_allocated),
        "avg_util_pct":    avg_util,
    }

    logger.info(
        "Stock ledger: %d rows | Allocated=%d Consumed=%d Avg util=%.1f%%",
        total_items, allocated_items, consumed_items, avg_util,
    )

    return {"rows": rows, "summary": summary}


def get_item_stock_snapshot(item_codes: list[str]) -> dict:
    """
    Return per-item stock detail for a given list of item codes.
    Used by the allocation page to show a pre/post preview per order line.

    Returns
    -------
    dict: { item_code -> { original, current, allocated, status } }
    """
    if not item_codes:
        return {}

    stock_df = _read_stock()
    codes = {str(c).strip().upper() for c in item_codes}

    snapshot = {}
    for _, row in stock_df.iterrows():
        item = row["ITEM_CODE"]
        if item not in codes:
            continue

        original = float(row["ORIGINAL_ON_HAND"])
        current  = float(row["ON_HAND"])
        allocated = max(0.0, original - current)

        if item not in snapshot:
            snapshot[item] = {
                "original":  0.0,
                "current":   0.0,
                "allocated": 0.0,
            }

        # Aggregate across sub-inventories
        snapshot[item]["original"]  += original
        snapshot[item]["current"]   += current
        snapshot[item]["allocated"] += allocated

    # Round and add status
    result = {}
    for item, data in snapshot.items():
        orig = int(round(data["original"]))
        curr = int(round(data["current"]))
        alloc = int(round(data["allocated"]))
        result[item] = {
            "original":  orig,
            "current":   curr,
            "allocated": alloc,
            "status": (
                "no_stock" if curr <= 0
                else "partial"   if orig > curr
                else "available"
            ),
        }

    return result
