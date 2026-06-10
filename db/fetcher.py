"""
db/fetcher.py
Query executor for Dispatch Planner Agent.

Responsibilities:
  - Read SQL from templates/sql/*.sql files
  - Execute against Oracle via cx_Oracle connection
  - Return results as pandas DataFrame
  - Handle date-range mode AND order-number mode for orders fetch
"""

import os
import logging
import pandas as pd
import cx_Oracle
from datetime import datetime
from db.connector import get_connection
from config.settings import SQL_DIR

logger = logging.getLogger(__name__)


# ── Helper: load SQL file ─────────────────────────────────────────────────────

def _load_sql(filename: str) -> str:
    """Read and return the contents of a .sql file from templates/sql/."""
    path = os.path.join(SQL_DIR, filename)
    if not os.path.exists(path):
        raise FileNotFoundError(f"SQL file not found: {path}")
    with open(path, "r", encoding="utf-8") as f:
        return f.read()


# ── Helper: execute query → DataFrame ────────────────────────────────────────

def _execute_query(
    conn: cx_Oracle.Connection,
    sql: str,
    params: dict | None = None,
) -> pd.DataFrame:
    """
    Execute a SQL statement and return results as a DataFrame.

    Parameters
    ----------
    conn   : cx_Oracle.Connection
    sql    : str   — SQL string (may contain :bind_variable placeholders)
    params : dict  — bind variables, e.g. {"p_start_date": date_obj}

    Returns
    -------
    pd.DataFrame  (empty DataFrame on zero rows — never raises for empty result)
    """
    cursor = conn.cursor()
    try:
        if params:
            cursor.execute(sql, params)
        else:
            cursor.execute(sql)

        columns = [col[0].upper() for col in cursor.description]
        rows = cursor.fetchall()
        logger.info(f"Query returned {len(rows)} rows, {len(columns)} columns.")
        return pd.DataFrame(rows, columns=columns)

    finally:
        cursor.close()


# ── Public: Fetch Orders ──────────────────────────────────────────────────────

def fetch_orders(
    server_name: str,
    fetch_mode: str,            # "date_range" | "order_numbers"
    start_date: str | None = None,   # "YYYY-MM-DD"
    end_date:   str | None = None,   # "YYYY-MM-DD"
    order_numbers: str | None = None,  # comma-separated string
) -> pd.DataFrame:
    """
    Fetch sales orders from Oracle.

    Modes
    -----
    fetch_mode = "date_range"    → uses :p_start_date / :p_end_date bind vars
    fetch_mode = "order_numbers" → injects ORDER_NUMBER IN (...) clause

    Returns
    -------
    pd.DataFrame with columns:
      ORDER_NUMBER, ORDERED_DATE, ACCOUNT_NUMBER, ACCOUNT_NAME,
      ITEM_CODE, DESCRIPTION, CRV_TYPE, LINE_TYPE, ORDER_QTY
    """
    sql = _load_sql("orders_query.sql")
    conn = get_connection(server_name)

    try:
        if fetch_mode == "date_range":
            # Validate dates
            if not start_date or not end_date:
                raise ValueError("Start Date and End Date are required for Date Range mode.")
            try:
                dt_start = datetime.strptime(start_date, "%Y-%m-%d")
                dt_end   = datetime.strptime(end_date,   "%Y-%m-%d")
            except ValueError:
                raise ValueError(f"Invalid date format. Expected YYYY-MM-DD, got '{start_date}' / '{end_date}'.")

            if dt_start > dt_end:
                raise ValueError("Start Date must be on or before End Date.")

            params = {
                "p_start_date": dt_start,
                "p_end_date":   dt_end,
            }
            logger.info(f"Fetching orders [{server_name}] from {start_date} to {end_date}")
            df = _execute_query(conn, sql, params)

        elif fetch_mode == "order_numbers":
            # Parse and validate order number list
            if not order_numbers or not order_numbers.strip():
                raise ValueError("At least one Order Number is required.")

            nums = [n.strip() for n in order_numbers.split(",") if n.strip()]
            if not nums:
                raise ValueError("No valid order numbers found after parsing.")

            # Validate each order number
            invalid = [n for n in nums if not n.isdigit()]
            if invalid:
                raise ValueError(
                    f"Invalid order number(s): {', '.join(invalid)}. "
                    "Order numbers must be numeric."
                )


            # Replace the date-range WHERE clause with an IN clause
            # The base SQL uses BETWEEN :p_start_date AND :p_end_date — swap it out
            # Use unquoted literals so Oracle doesn't attempt implicit string→number cast
            in_list = ", ".join(nums)
            sql_modified = sql.replace(
                "AND ORDERED_DATE BETWEEN :p_start_date AND :p_end_date",
                f"AND ORDER_NUMBER IN ({in_list})",
            )
            logger.info(f"Fetching orders [{server_name}] by order numbers: {nums}")
            df = _execute_query(conn, sql_modified)

        else:
            raise ValueError(f"Unknown fetch_mode: '{fetch_mode}'. Expected 'date_range' or 'order_numbers'.")

        # Ensure ORDER_QTY is numeric
        if "ORDER_QTY" in df.columns:
            df["ORDER_QTY"] = pd.to_numeric(df["ORDER_QTY"], errors="coerce").fillna(0)

        return df

    finally:
        conn.close()


# ── Public: Fetch Inventory Stock ─────────────────────────────────────────────

def fetch_stock(server_name: str) -> pd.DataFrame:
    """
    Fetch current on-hand inventory stock from Oracle.

    Returns
    -------
    pd.DataFrame with columns:
      ORGANIZATION_NAME, ITEM_CODE, DESCRIPTION, SUBINVENTORY_CODE, ON_HAND
    """
    sql = _load_sql("stock_query.sql")
    conn = get_connection(server_name)

    try:
        logger.info(f"Fetching stock [{server_name}]")
        df = _execute_query(conn, sql)

        # Ensure ON_HAND is numeric
        if "ON_HAND" in df.columns:
            df["ON_HAND"] = pd.to_numeric(df["ON_HAND"], errors="coerce").fillna(0)

        return df

    finally:
        conn.close()
