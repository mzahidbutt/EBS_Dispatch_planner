"""
services/planner_service.py
Dispatch Planner Engine - Core business logic.

Pipeline:
  1. Load orders.xlsx + stock.xlsx
  2. Validate required columns
  3. Clean & normalise numeric + item code columns
  4. Aggregate stock by ITEM_CODE (sum across sub-inventories)
  5. Left-join orders with stock (unmatched -> ON_HAND = 0)
  6. Calculate FILL_PCT per order line
  7. Aggregate to order-level summary
  8. Build KPI summary + distribution bands
  9. Return top_orders, all_orders, summary
"""

import logging
import pandas as pd
import config.settings as _cfg   # module-level import keeps file paths patchable

logger = logging.getLogger(__name__)

FILL_FULL    = 100.0
FILL_PARTIAL = 50.0


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _load_excel(filepath, label):
    try:
        df = pd.read_excel(filepath, engine="openpyxl")
        df.columns = [str(c).strip().upper() for c in df.columns]
        logger.info("Loaded %s: %d rows, cols=%s", label, len(df), list(df.columns))
        return df
    except FileNotFoundError:
        raise FileNotFoundError(
            f"{label} file not found at '{filepath}'. "
            "Please fetch the data first."
        )
    except Exception as e:
        raise RuntimeError(f"Failed to read {label} file: {e}")


def _safe_pct(on_hand, order_qty):
    try:
        if float(order_qty) <= 0:
            return 0.0
        return round(min(float(on_hand) / float(order_qty) * 100, 100.0), 1)
    except (TypeError, ValueError, ZeroDivisionError):
        return 0.0


def _status_label(fill_pct):
    if fill_pct >= FILL_FULL:
        return "Ready"
    elif fill_pct >= FILL_PARTIAL:
        return "Partial"
    return "Low Stock"


def _safe_date_str(val):
    """Convert any date/NaT/None to a display string, safe for templates."""
    try:
        if val is None:
            return ""
        if pd.isna(val):
            return ""
        ts = pd.Timestamp(val)
        return ts.strftime("%d-%b-%Y")
    except Exception:
        return ""


def _safe_str(val, fallback="—"):
    """Convert any value (including pandas NaN/None) to a safe string."""
    try:
        if val is None:
            return fallback
        if pd.isna(val):
            return fallback
        s = str(val).strip()
        return s if s else fallback
    except Exception:
        return fallback


# ---------------------------------------------------------------------------
# Main engine
# ---------------------------------------------------------------------------

def run_planner(top_n=10):
    """
    Execute the full dispatch planning calculation.

    Returns
    -------
    dict with keys: summary, top_orders, all_orders, errors
    """
    errors = []

    # 1. Load  (read paths from module at call-time so patching works in tests)
    orders_df = _load_excel(_cfg.ORDERS_FILE, "Orders")
    stock_df  = _load_excel(_cfg.STOCK_FILE,  "Stock")

    # 2. Validate columns
    required_orders = {"ORDER_NUMBER", "ITEM_CODE", "ORDER_QTY"}
    required_stock  = {"ITEM_CODE", "ON_HAND"}
    missing_o = required_orders - set(orders_df.columns)
    missing_s = required_stock  - set(stock_df.columns)
    if missing_o:
        raise ValueError(f"orders.xlsx is missing columns: {missing_o}")
    if missing_s:
        raise ValueError(f"stock.xlsx is missing columns: {missing_s}")

    # 3. Clean numerics
    orders_df["ORDER_QTY"] = pd.to_numeric(orders_df["ORDER_QTY"], errors="coerce").fillna(0)
    stock_df["ON_HAND"]    = pd.to_numeric(stock_df["ON_HAND"],    errors="coerce").fillna(0)

    # 4. Normalise ITEM_CODE
    orders_df["ITEM_CODE"] = orders_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    stock_df["ITEM_CODE"]  = stock_df["ITEM_CODE"].astype(str).str.strip().str.upper()

    # 5. Aggregate stock by ITEM_CODE
    stock_agg = (
        stock_df
        .groupby("ITEM_CODE", as_index=False)["ON_HAND"]
        .sum()
        .rename(columns={"ON_HAND": "STOCK_ON_HAND"})
    )
    logger.info("Aggregated stock: %d unique item codes", len(stock_agg))

    # 6. Left-join
    merged = orders_df.merge(stock_agg, on="ITEM_CODE", how="left")
    merged["STOCK_ON_HAND"] = merged["STOCK_ON_HAND"].fillna(0)

    unmatched = merged[merged["STOCK_ON_HAND"] == 0]["ITEM_CODE"].nunique()
    if unmatched > 0:
        errors.append(f"{unmatched} item code(s) had no matching stock record - shown as 0.")

    # 7. Fill % per line
    merged["FILL_PCT"] = merged.apply(
        lambda r: _safe_pct(r["STOCK_ON_HAND"], r["ORDER_QTY"]), axis=1
    )
    merged["STATUS"] = merged["FILL_PCT"].apply(_status_label)

    # 8. Build all_orders (convert dates to safe strings here)
    detail_cols = [c for c in [
        "ORDER_NUMBER", "ORDERED_DATE", "ACCOUNT_NAME",
        "ITEM_CODE", "DESCRIPTION", "ORDER_QTY",
        "STOCK_ON_HAND", "FILL_PCT", "STATUS"
    ] if c in merged.columns]

    all_orders_raw = (
        merged[detail_cols]
        .sort_values(["ORDER_NUMBER", "ITEM_CODE"])
        .to_dict(orient="records")
    )

    # Sanitise each record for safe template rendering
    all_orders = []
    for row in all_orders_raw:
        row["ORDERED_DATE"]  = _safe_date_str(row.get("ORDERED_DATE"))
        row["ACCOUNT_NAME"]  = _safe_str(row.get("ACCOUNT_NAME"))
        row["DESCRIPTION"]   = _safe_str(row.get("DESCRIPTION"))
        row["ORDER_QTY"]     = int(row.get("ORDER_QTY", 0))
        row["STOCK_ON_HAND"] = int(row.get("STOCK_ON_HAND", 0))
        all_orders.append(row)

    # 9. Aggregate to order level
    agg_dict = {
        "TOTAL_ORDER_QTY": ("ORDER_QTY",     "sum"),
        "TOTAL_ON_HAND":   ("STOCK_ON_HAND", "sum"),
        "LINE_COUNT":      ("ITEM_CODE",      "count"),
        "FILL_PCT":        ("FILL_PCT",        "mean"),
    }
    if "ACCOUNT_NAME" in merged.columns:
        agg_dict["ACCOUNT_NAME"] = ("ACCOUNT_NAME", "first")
    if "ORDERED_DATE" in merged.columns:
        agg_dict["ORDERED_DATE"] = ("ORDERED_DATE", "first")

    order_summary = merged.groupby("ORDER_NUMBER", as_index=False).agg(**agg_dict)
    order_summary["FILL_PCT"]        = order_summary["FILL_PCT"].round(1)
    order_summary["TOTAL_ON_HAND"]   = order_summary["TOTAL_ON_HAND"].round(0).astype(int)
    order_summary["TOTAL_ORDER_QTY"] = order_summary["TOTAL_ORDER_QTY"].astype(int)
    order_summary["STATUS"]          = order_summary["FILL_PCT"].apply(_status_label)

    # Sanitise order summary
    top_orders_raw = (
        order_summary
        .sort_values("FILL_PCT", ascending=False)
        .head(top_n)
        .to_dict(orient="records")
    )
    top_orders = []
    for row in top_orders_raw:
        row["ORDERED_DATE"] = _safe_date_str(row.get("ORDERED_DATE"))
        row["ACCOUNT_NAME"] = _safe_str(row.get("ACCOUNT_NAME"))
        top_orders.append(row)

    # 10. KPI Summary
    total_orders = len(order_summary)
    fully_filled = int((order_summary["FILL_PCT"] >= FILL_FULL).sum())
    partial      = int(((order_summary["FILL_PCT"] >= FILL_PARTIAL) &
                        (order_summary["FILL_PCT"] <  FILL_FULL)).sum())
    no_stock     = int((order_summary["FILL_PCT"] < FILL_PARTIAL).sum())
    avg_fill     = round(float(order_summary["FILL_PCT"].mean()), 1) if total_orders else 0.0
    total_lines  = len(merged)

    bands = [
        {"label": "100% - Fully Fillable",  "count": fully_filled,
         "color": "success",
         "pct": round(fully_filled / total_orders * 100, 1) if total_orders else 0},
        {"label": "50-99% - Partial Fill",  "count": partial,
         "color": "warning",
         "pct": round(partial / total_orders * 100, 1) if total_orders else 0},
        {"label": "0-49% - Low / No Stock", "count": no_stock,
         "color": "danger",
         "pct": round(no_stock / total_orders * 100, 1) if total_orders else 0},
    ]

    summary = {
        "total_orders": total_orders,
        "fully_filled": fully_filled,
        "partial":      partial,
        "no_stock":     no_stock,
        "avg_fill_pct": avg_fill,
        "total_lines":  total_lines,
        "bands":        bands,
    }

    logger.info(
        "Planner: %d orders | Ready=%d Partial=%d NoStock=%d | Avg=%.1f%%",
        total_orders, fully_filled, partial, no_stock, avg_fill
    )

    return {"summary": summary, "top_orders": top_orders,
            "all_orders": all_orders, "errors": errors}


# ---------------------------------------------------------------------------
# Phase 3 — Merged Groups Planner
# ---------------------------------------------------------------------------

def _prorata_allocate(group_df, merged_df):
    """
    For each item in merged_df, split available stock back to each order
    proportional to its share of merged demand.

    Returns list of dicts:
      { order_id, item_code, demand, allocated, fill_pct }
    """
    rows = []
    for _, item_row in merged_df.iterrows():
        item       = item_row["ITEM_CODE"]
        stock_avail = float(item_row["STOCK_ON_HAND"])
        merged_qty  = float(item_row["MERGED_QTY"])

        item_lines = group_df[group_df["ITEM_CODE"] == item]
        for _, line in item_lines.iterrows():
            demand = float(line["ORDER_QTY"])
            if merged_qty > 0:
                allocated = round(demand / merged_qty * stock_avail, 2)
            else:
                allocated = 0.0
            fill_pct = round(min(allocated / demand * 100, 100.0), 1) if demand > 0 else 0.0
            rows.append({
                "order_id":  str(int(line["ORDER_NUMBER"])),
                "item_code": item,
                "demand":    int(demand),
                "allocated": int(round(allocated)),
                "fill_pct":  fill_pct,
            })
    return rows


def run_merged_groups_planner(merge_groups: dict) -> dict:
    """
    Run stock check for multiple merge groups.

    Parameters
    ----------
    merge_groups : dict
        { "Merge 1": ["660600312", "660600368"], "Merge 2": ["660600278"], ... }

    Returns
    -------
    dict with key "groups": list of per-group result dicts
    """
    if not merge_groups:
        raise ValueError("No merge groups provided.")

    # Load and prepare data (same pattern as run_planner)
    orders_df = _load_excel(_cfg.ORDERS_FILE, "Orders")
    stock_df  = _load_excel(_cfg.STOCK_FILE,  "Stock")

    # Validate columns
    required_orders = {"ORDER_NUMBER", "ITEM_CODE", "ORDER_QTY"}
    required_stock  = {"ITEM_CODE", "ON_HAND"}
    missing_o = required_orders - set(orders_df.columns)
    missing_s = required_stock  - set(stock_df.columns)
    if missing_o:
        raise ValueError(f"orders.xlsx missing columns: {missing_o}")
    if missing_s:
        raise ValueError(f"stock.xlsx missing columns: {missing_s}")

    # Clean
    orders_df["ORDER_QTY"]  = pd.to_numeric(orders_df["ORDER_QTY"], errors="coerce").fillna(0)
    stock_df["ON_HAND"]     = pd.to_numeric(stock_df["ON_HAND"],    errors="coerce").fillna(0)
    orders_df["ITEM_CODE"]  = orders_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    stock_df["ITEM_CODE"]   = stock_df["ITEM_CODE"].astype(str).str.strip().str.upper()
    orders_df["ORDER_NUMBER"] = orders_df["ORDER_NUMBER"].astype(str).str.strip()

    # Aggregate stock across sub-inventories
    stock_agg = (
        stock_df
        .groupby("ITEM_CODE", as_index=False)["ON_HAND"]
        .sum()
        .rename(columns={"ON_HAND": "STOCK_ON_HAND"})
    )

    all_order_nums = set(orders_df["ORDER_NUMBER"].unique())
    group_results  = []

    for group_name, order_ids in merge_groups.items():
        # Normalise order ids to strings (strip .0 from numeric upload)
        order_ids_str = [str(o).strip().replace(".0", "") for o in order_ids]

        # Warn about any IDs not in orders file
        warnings = []
        missing  = [o for o in order_ids_str if o not in all_order_nums]
        if missing:
            warnings.append(f"Order(s) not found in orders.xlsx: {', '.join(missing)}")

        # Filter orders to this group
        group_df = orders_df[orders_df["ORDER_NUMBER"].isin(order_ids_str)].copy()

        if group_df.empty:
            group_results.append({
                "name":             group_name,
                "order_ids":        order_ids_str,
                "overall_fill_pct": 0.0,
                "warnings":         warnings + ["No matching orders found in orders.xlsx."],
                "items":            [],
                "per_order_cols":   [],
            })
            continue

        # Unique order IDs actually present (in display order)
        present_orders = sorted(group_df["ORDER_NUMBER"].unique(),
                                key=lambda x: order_ids_str.index(x) if x in order_ids_str else 99)

        # Sum demand per item across all orders in group
        demand_agg = (
            group_df
            .groupby("ITEM_CODE", as_index=False)
            .agg(
                MERGED_QTY=("ORDER_QTY", "sum"),
                DESCRIPTION=("DESCRIPTION", "first") if "DESCRIPTION" in group_df.columns else ("ITEM_CODE", "first"),
            )
        )

        # Join stock
        merged = demand_agg.merge(stock_agg, on="ITEM_CODE", how="left")
        merged["STOCK_ON_HAND"] = merged["STOCK_ON_HAND"].fillna(0)

        # Item-level fill %
        merged["FILL_PCT"] = merged.apply(
            lambda r: _safe_pct(r["STOCK_ON_HAND"], r["MERGED_QTY"]), axis=1
        )

        # Pro-rata allocation per order
        alloc_rows = _prorata_allocate(group_df, merged)

        # Build per-item result with per-order allocation columns
        items = []
        for _, item_row in merged.iterrows():
            item_code   = item_row["ITEM_CODE"]
            item_allocs = [r for r in alloc_rows if r["item_code"] == item_code]
            # Build ordered per-order allocation
            per_order = []
            for oid in present_orders:
                match = next((r for r in item_allocs if r["order_id"] == oid), None)
                per_order.append({
                    "order_id":  oid,
                    "demand":    match["demand"]    if match else 0,
                    "allocated": match["allocated"] if match else 0,
                })

            items.append({
                "item_code":   item_code,
                "description": _safe_str(item_row.get("DESCRIPTION", "")),
                "merged_qty":  int(item_row["MERGED_QTY"]),
                "stock":       int(item_row["STOCK_ON_HAND"]),
                "fill_pct":    float(item_row["FILL_PCT"]),
                "per_order":   per_order,
            })

        # Group-level weighted fill %
        total_demand = sum(i["merged_qty"] for i in items)
        if total_demand > 0:
            overall_fill = round(
                sum(i["fill_pct"] * i["merged_qty"] for i in items) / total_demand, 1
            )
        else:
            overall_fill = 0.0

        group_results.append({
            "name":             group_name,
            "order_ids":        present_orders,
            "overall_fill_pct": overall_fill,
            "warnings":         warnings,
            "items":            items,
            "per_order_cols":   present_orders,
        })

        logger.info(
            "Group '%s': %d orders, %d items, overall fill=%.1f%%",
            group_name, len(present_orders), len(items), overall_fill
        )

    return {"groups": group_results}
