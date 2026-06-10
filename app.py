"""
app.py
Dispatch Planner Agent - Flask Application Entry Point
"""

import os
import logging
from datetime import datetime
from flask import Flask, render_template, request, jsonify, flash, redirect, url_for, session
from config.settings import FLASK_SECRET_KEY, FLASK_DEBUG, ORDERS_FILE, STOCK_FILE
from db.connector import get_server_list, test_connection
from db.fetcher import fetch_orders as db_fetch_orders
from db.fetcher import fetch_stock as db_fetch_stock
from services.export_service import save_dataframe_to_excel
from services.planner_service import run_planner, run_merged_groups_planner
from services.allocation_service import (
    get_allocatable_orders,
    allocate_order,
    deallocate_order,
    get_allocations,
    has_active_allocations,
    clear_all_allocations,
)
from services.stock_service import get_stock_ledger, get_item_stock_snapshot

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s - %(message)s",
)
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.secret_key = FLASK_SECRET_KEY


def _file_info(filepath):
    """Return (exists: bool, last_modified: str|None, size_str: str|None)."""
    if not os.path.exists(filepath):
        return False, None, None
    ts = os.path.getmtime(filepath)
    modified = datetime.fromtimestamp(ts).strftime("%d-%b-%Y %H:%M")
    size_kb = os.path.getsize(filepath) / 1024
    return True, modified, f"{size_kb:.1f} KB"


# ---------------------------------------------------------------------------
# Route: Home - Data Fetch UI
# ---------------------------------------------------------------------------
@app.route("/", methods=["GET"])
def index():
    servers = get_server_list()
    orders_exists, orders_ts, orders_size = _file_info(ORDERS_FILE)
    stock_exists,  stock_ts,  stock_size  = _file_info(STOCK_FILE)

    # Read org name from stock.xlsx if available
    stock_org = None
    if stock_exists:
        try:
            import pandas as pd
            _sdf = pd.read_excel(STOCK_FILE, usecols=["ORGANIZATION_NAME"], nrows=1, engine="openpyxl")
            if not _sdf.empty:
                stock_org = str(_sdf["ORGANIZATION_NAME"].iloc[0]).strip()
        except Exception:
            pass

    return render_template(
        "index.html",
        servers=servers,
        orders_ready=orders_exists,
        orders_ts=orders_ts,
        orders_size=orders_size,
        stock_ready=stock_exists,
        stock_ts=stock_ts,
        stock_size=stock_size,
        stock_org=stock_org,
    )


# ---------------------------------------------------------------------------
# Route: Fetch Orders
# ---------------------------------------------------------------------------
@app.route("/fetch-orders", methods=["POST"])
def fetch_orders():
    server        = request.form.get("server", "").strip()
    fetch_mode    = request.form.get("fetch_mode", "date_range")
    start_date    = request.form.get("start_date", "").strip()
    end_date      = request.form.get("end_date", "").strip()
    order_numbers = request.form.get("order_numbers", "").strip()

    if not server:
        flash("Please select a server.", "danger")
        return redirect(url_for("index"))

    try:
        logger.info(f"Fetch orders: server={server} mode={fetch_mode}")
        df = db_fetch_orders(
            server_name=server,
            fetch_mode=fetch_mode,
            start_date=start_date or None,
            end_date=end_date or None,
            order_numbers=order_numbers or None,
        )
        if df.empty:
            flash("Query returned no orders for the selected criteria.", "warning")
            return redirect(url_for("index"))

        ok, result = save_dataframe_to_excel(df, "orders.xlsx", sheet_name="Orders")
        if not ok:
            flash(f"Data fetched but failed to save Excel: {result}", "danger")
            return redirect(url_for("index"))

        # Auto-clear allocations — order lines may have changed
        cleared = clear_all_allocations()
        alloc_msg = (
            f" {cleared['cleared_count']} previous allocation(s) cleared."
            if cleared["cleared_count"] > 0 else ""
        )
        flash(
            f"Orders re-fetched — {len(df):,} rows saved to orders.xlsx.{alloc_msg}",
            "success",
        )

    except ValueError as e:
        flash(f"Validation Error: {e}", "danger")
    except Exception as e:
        logger.error(f"fetch_orders error: {e}")
        flash(f"Oracle Error: {e}", "danger")

    return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# Route: Fetch Inventory Stock
# ---------------------------------------------------------------------------
@app.route("/fetch-stock", methods=["POST"])
def fetch_stock():
    server = request.form.get("server", "").strip()

    if not server:
        flash("Please select a server.", "danger")
        return redirect(url_for("index"))

    try:
        logger.info(f"Fetch stock: server={server}")
        df = db_fetch_stock(server_name=server)

        if df.empty:
            flash("Query returned no stock records.", "warning")
            return redirect(url_for("index"))

        # Preserve original Oracle ON_HAND before any allocation adjustments
        import pandas as _pd
        df.columns = [str(c).strip().upper() for c in df.columns]
        if "ON_HAND" in df.columns:
            df["ORIGINAL_ON_HAND"] = df["ON_HAND"]

        ok, result = save_dataframe_to_excel(df, "stock.xlsx", sheet_name="Stock")
        if not ok:
            flash(f"Data fetched but failed to save Excel: {result}", "danger")
            return redirect(url_for("index"))

        # Auto-clear allocations — stock has been reset to Oracle values
        cleared = clear_all_allocations()
        alloc_msg = (
            f" {cleared['cleared_count']} previous allocation(s) cleared."
            if cleared["cleared_count"] > 0 else ""
        )
        flash(
            f"Stock re-fetched — {len(df):,} rows saved to stock.xlsx.{alloc_msg}",
            "success",
        )

    except Exception as e:
        logger.error(f"fetch_stock error: {e}")
        flash(f"Oracle Error: {e}", "danger")

    return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# Route: Dispatch Planner Dashboard
# ---------------------------------------------------------------------------
@app.route("/dispatch", methods=["GET"])
def dispatch():
    if not os.path.exists(ORDERS_FILE) or not os.path.exists(STOCK_FILE):
        flash("Both orders.xlsx and stock.xlsx must be fetched before running the planner.", "warning")
        return redirect(url_for("index"))

    try:
        result = run_planner(top_n=20)
        for warn in result.get("errors", []):
            flash(warn, "warning")

        return render_template(
            "dashboard.html",
            summary=result["summary"],
            top_orders=result["top_orders"],
            all_orders=result["all_orders"],
            now=datetime.now().strftime("%d-%b-%Y %H:%M"),
        )

    except (FileNotFoundError, ValueError) as e:
        flash(str(e), "danger")
        return redirect(url_for("index"))
    except Exception as e:
        logger.error(f"Planner engine error: {e}")
        flash(f"Planner Error: {e}", "danger")
        return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# API: Server List JSON
# ---------------------------------------------------------------------------
@app.route("/api/servers", methods=["GET"])
def api_servers():
    return jsonify({"servers": get_server_list()})


# ---------------------------------------------------------------------------
# API: Test Connection JSON
# ---------------------------------------------------------------------------
@app.route("/api/test-connection", methods=["POST"])
def api_test_connection():
    server = request.json.get("server", "")
    if not server:
        return jsonify({"ok": False, "message": "No server specified."}), 400
    ok, message = test_connection(server)
    return jsonify({"ok": ok, "message": message})


# ---------------------------------------------------------------------------
# Route: Merged Groups Stock Check (Phase 3)
# ---------------------------------------------------------------------------
@app.route("/dispatch/merged-groups", methods=["POST"])
def dispatch_merged_groups():
    """Run stock check for merge groups stored in session."""
    data         = request.get_json(silent=True) or {}
    merge_groups = data.get("merge_groups") or session.get("merge_groups", {})

    if not merge_groups:
        return jsonify({"ok": False, "message": "No merge groups defined. Build groups first."}), 400

    if not os.path.exists(ORDERS_FILE) or not os.path.exists(STOCK_FILE):
        return jsonify({"ok": False, "message": "orders.xlsx or stock.xlsx not found. Fetch data first."}), 400

    try:
        result = run_merged_groups_planner(merge_groups)
        # Save groups to session in case they came from POST body
        session["merge_groups"] = merge_groups
        logger.info("Merged groups planner: %d groups processed", len(result["groups"]))
        return jsonify({"ok": True, "result": result})

    except (FileNotFoundError, ValueError) as e:
        return jsonify({"ok": False, "message": str(e)}), 400
    except Exception as e:
        logger.error("Merged groups planner error: %s", e)
        return jsonify({"ok": False, "message": f"Planner error: {e}"}), 500


# ---------------------------------------------------------------------------
# API: Merge Groups — Save / Load (Phase 2)
# ---------------------------------------------------------------------------
@app.route("/api/merge-groups", methods=["GET"])
def api_get_merge_groups():
    """Return currently stored merge groups from Flask session."""
    groups = session.get("merge_groups", {})
    return jsonify({"ok": True, "merge_groups": groups})


@app.route("/api/merge-groups", methods=["POST"])
def api_save_merge_groups():
    """Save merge groups dict to Flask session."""
    data   = request.get_json(silent=True) or {}
    groups = data.get("merge_groups", {})

    if not isinstance(groups, dict):
        return jsonify({"ok": False, "message": "merge_groups must be an object."}), 400
    for name, orders in groups.items():
        if not isinstance(orders, list) or not all(isinstance(o, str) for o in orders):
            return jsonify({"ok": False, "message": f"Group '{name}' must contain a list of order number strings."}), 400

    session["merge_groups"] = groups
    logger.info("Merge groups saved to session: %s", list(groups.keys()))
    return jsonify({"ok": True, "saved": len(groups), "groups": list(groups.keys())})


# ---------------------------------------------------------------------------
# Route: Stock Ledger Page
# ---------------------------------------------------------------------------
@app.route("/stock", methods=["GET"])
def stock():
    if not os.path.exists(STOCK_FILE):
        flash("stock.xlsx not found. Please fetch stock from Oracle first.", "warning")
        return redirect(url_for("index"))

    try:
        ledger = get_stock_ledger()
        return render_template(
            "stock.html",
            rows=ledger["rows"],
            summary=ledger["summary"],
            now=datetime.now().strftime("%d-%b-%Y %H:%M"),
        )
    except (FileNotFoundError, ValueError) as e:
        flash(str(e), "danger")
        return redirect(url_for("index"))
    except Exception as e:
        logger.error("Stock ledger error: %s", e)
        flash(f"Error loading stock ledger: {e}", "danger")
        return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# Route: Order Allocation Page
# ---------------------------------------------------------------------------
@app.route("/allocate", methods=["GET"])
def allocate():
    if not os.path.exists(ORDERS_FILE) or not os.path.exists(STOCK_FILE):
        flash("Both orders.xlsx and stock.xlsx must be fetched before using the allocator.", "warning")
        return redirect(url_for("index"))

    try:
        orders = get_allocatable_orders()
        allocations = get_allocations()

        # Build a summary per allocated order for the allocated section
        from services.allocation_service import get_allocation_summary_for_order
        allocated_order_nums = {a["ORDER_NUMBER"] for a in allocations}
        allocated_summaries = {}
        for onum in allocated_order_nums:
            allocated_summaries[onum] = get_allocation_summary_for_order(onum)

        # Build per-order item stock snapshots for the expandable preview
        import pandas as pd
        orders_df = pd.read_excel(ORDERS_FILE, engine="openpyxl")
        orders_df.columns = [str(c).strip().upper() for c in orders_df.columns]
        orders_df["ORDER_NUMBER"] = orders_df["ORDER_NUMBER"].astype(str).str.strip()
        orders_df["ITEM_CODE"] = orders_df["ITEM_CODE"].astype(str).str.strip().str.upper()
        orders_df["ORDER_QTY"] = pd.to_numeric(orders_df["ORDER_QTY"], errors="coerce").fillna(0)

        # Build order -> lines mapping for template
        order_lines_map = {}
        for _, row in orders_df.iterrows():
            onum = str(row["ORDER_NUMBER"])
            if onum not in order_lines_map:
                order_lines_map[onum] = []
            order_lines_map[onum].append({
                "item_code":   row["ITEM_CODE"],
                "description": str(row.get("DESCRIPTION", "—")).strip() or "—",
                "order_qty":   int(row["ORDER_QTY"]),
            })

        # Get stock snapshot for all unique item codes
        all_items = orders_df["ITEM_CODE"].unique().tolist()
        stock_snapshot = get_item_stock_snapshot(all_items)

        return render_template(
            "allocate.html",
            orders=orders,
            allocations=allocations,
            allocated_summaries=allocated_summaries,
            order_lines_map=order_lines_map,
            stock_snapshot=stock_snapshot,
            now=datetime.now().strftime("%d-%b-%Y %H:%M"),
        )
    except (FileNotFoundError, ValueError) as e:
        flash(str(e), "danger")
        return redirect(url_for("index"))
    except Exception as e:
        logger.error("Allocation page error: %s", e)
        flash(f"Error loading allocation page: {e}", "danger")
        return redirect(url_for("index"))


# ---------------------------------------------------------------------------
# API: Allocate Order
# ---------------------------------------------------------------------------
@app.route("/api/allocate", methods=["POST"])
def api_allocate():
    data = request.get_json(silent=True) or {}
    order_number = str(data.get("order_number", "")).strip()

    if not order_number:
        return jsonify({"ok": False, "message": "order_number is required."}), 400

    try:
        result = allocate_order(order_number)
        return jsonify(result)
    except Exception as e:
        logger.error("Allocate order error: %s", e)
        return jsonify({"ok": False, "message": str(e)}), 500


# ---------------------------------------------------------------------------
# API: Deallocate Order
# ---------------------------------------------------------------------------
@app.route("/api/deallocate", methods=["POST"])
def api_deallocate():
    data = request.get_json(silent=True) or {}
    order_number = str(data.get("order_number", "")).strip()

    if not order_number:
        return jsonify({"ok": False, "message": "order_number is required."}), 400

    try:
        result = deallocate_order(order_number)
        return jsonify(result)
    except Exception as e:
        logger.error("Deallocate order error: %s", e)
        return jsonify({"ok": False, "message": str(e)}), 500


# ---------------------------------------------------------------------------
# API: Clear All Allocations
# ---------------------------------------------------------------------------
@app.route("/api/clear-allocations", methods=["POST"])
def api_clear_allocations():
    try:
        result = clear_all_allocations()
        return jsonify(result)
    except Exception as e:
        logger.error("Clear allocations error: %s", e)
        return jsonify({"ok": False, "message": str(e)}), 500


if __name__ == "__main__":
    app.run(debug=FLASK_DEBUG, host="0.0.0.0", port=5000)
