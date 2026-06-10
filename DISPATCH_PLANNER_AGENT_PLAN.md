# Dispatch Planner Agent — Project Plan

**Project:** Dispatch Planner Agent
**Author:** Muhammad Zahid
**Date:** 2026-05-22
**Stack:** Python · Flask · cx_Oracle · OpenPyXL · UV (package manager)

---

## Overview

The Dispatch Planner Agent is a Python-based web application that connects to an Oracle ERP database, extracts Sales Orders and Inventory On-Hand stock data, and presents an interactive dispatch fulfilment dashboard. The system helps planners instantly see which orders can be fulfilled based on current stock levels.

---

## Architecture Summary

```
┌─────────────────────────────────────────────────────────┐
│                    Flask Web UI                          │
│  ┌──────────────┐  ┌──────────────┐  ┌───────────────┐  │
│  │ Server Select│  │ Data Fetch   │  │ Dispatch Plnr │  │
│  │    (LOV)     │  │  Buttons     │  │  Dashboard    │  │
│  └──────┬───────┘  └──────┬───────┘  └───────┬───────┘  │
└─────────┼────────────────┼───────────────────┼──────────┘
          │                │                   │
          ▼                ▼                   ▼
   .env Config      Oracle DB (SQL)      Excel Files
   (multi-server)   Views/Statements     (Orders + Stock)
                         │
              ┌──────────┴───────────┐
              │  cx_Oracle Connector │
              │  (instantclient)     │
              └──────────────────────┘
```

---

## Technology Stack

| Component        | Technology                          |
|-----------------|--------------------------------------|
| Language         | Python 3.11+                        |
| Web Framework    | Flask                               |
| DB Connector     | cx_Oracle (Thick Client)            |
| Oracle Client    | Instant Client 19.29 (Windows)      |
| Excel I/O        | OpenPyXL                            |
| Environment Mgmt | python-dotenv                       |
| Package Manager  | UV                                  |
| UI Styling       | Bootstrap 5 (CDN)                   |
| Templating       | Jinja2 (Flask default)              |

---

## Project Structure

```
Dispatch_Planner/
│
├── .env                        # Oracle connection settings (all servers)
├── pyproject.toml              # UV project & dependency manifest
├── uv.lock                     # UV lockfile
│
├── app.py                      # Flask application entry point
│
├── config/
│   └── settings.py             # Load & parse .env, expose server configs
│
├── db/
│   ├── connector.py            # cx_Oracle connection factory (thick mode)
│   └── fetcher.py              # Execute queries, return DataFrames
│
├── templates/
│   ├── index.html              # Main Flask UI page
│   ├── dashboard.html          # Dispatch Planner dashboard
│   ├── sql/
│   │   ├── orders_query.sql    # Orders SQL statement / View reference
│   │   └── stock_query.sql     # Inventory On-Hand SQL statement / View
│
├── exports/
│   ├── orders.xlsx             # Generated Orders export
│   └── stock.xlsx              # Generated Inventory export
│
├── services/
│   ├── export_service.py       # Save DataFrames to Excel
│   └── planner_service.py      # Merge orders + stock, calculate %
│
└── static/
    └── css/
        └── style.css           # Custom dashboard styling
```

---

## Stage 1 — Oracle Data Extraction + Flask UI

### 1.1 Oracle Connection Settings (.env)

The `.env` file holds connection details for **multiple Oracle servers**. Each server is prefixed with a unique key so the user can select from a list-of-values (LOV) in the UI.

```env
# ── Oracle Instant Client Path ──────────────────────────────
ORACLE_CLIENT_PATH=C:\instantclient\instantclient_19_29

# ── Server: PROD ─────────────────────────────────────────────
SERVER_PROD_HOST=192.168.3.80
SERVER_PROD_PORT=1521
SERVER_PROD_SID=prod
SERVER_PROD_USER=apps
SERVER_PROD_PASSWORD=apps

# ── Server: UAT (example second server) ──────────────────────
SERVER_UAT_HOST=192.168.3.90
SERVER_UAT_PORT=1521
SERVER_UAT_SID=uat
SERVER_UAT_USER=apps
SERVER_UAT_PASSWORD=apps

# ── Add more servers following the same SERVER_<NAME>_ prefix pattern
```

### 1.2 Connection Factory (db/connector.py)

- Initialises `cx_Oracle` in **Thick Client** mode pointing to `ORACLE_CLIENT_PATH`.
- Dynamically reads all `SERVER_*` prefixed entries from `.env` to build the server LOV.
- Exposes `get_connection(server_name: str) -> cx_Oracle.Connection`.

```python
# Key logic (pseudocode)
import cx_Oracle, os
from dotenv import load_dotenv

load_dotenv()
cx_Oracle.init_oracle_client(lib_dir=os.getenv("ORACLE_CLIENT_PATH"))

def list_servers():
    """Return list of server names from .env (e.g. ['PROD', 'UAT'])"""

def get_connection(server_name):
    host     = os.getenv(f"SERVER_{server_name}_HOST")
    port     = os.getenv(f"SERVER_{server_name}_PORT")
    sid      = os.getenv(f"SERVER_{server_name}_SID")
    user     = os.getenv(f"SERVER_{server_name}_USER")
    password = os.getenv(f"SERVER_{server_name}_PASSWORD")
    dsn      = cx_Oracle.makedsn(host, port, sid=sid)
    return cx_Oracle.connect(user, password, dsn)
```

### 1.3 SQL Query Files (templates/sql/)

SQL statements are stored as plain `.sql` files so they can be edited without touching Python code.

**`templates/sql/orders_query.sql`**
```sql
-- Orders query: accepts :start_date, :end_date bind variables
-- OR :order_numbers as a comma-separated list (handled in Python)
SELECT
    OOH.ORDER_NUMBER,
    OOH.ORDERED_DATE,
    OOH.SOLD_TO_ORG_ID       AS ACCOUNT_NUMBER,
    HCA.ACCOUNT_NAME,
    OOL.ORDERED_ITEM          AS ITEM_CODE,
    MSI.DESCRIPTION,
    OOL.ATTRIBUTE1            AS CRV_TYPE,
    OOL.LINE_TYPE_ID          AS LINE_TYPE,
    OOL.ORDERED_QUANTITY      AS ORDER_QTY
FROM
    OE_ORDER_HEADERS_ALL  OOH,
    OE_ORDER_LINES_ALL    OOL,
    HZ_CUST_ACCOUNTS      HCA,
    MTL_SYSTEM_ITEMS_B    MSI
WHERE
    OOH.HEADER_ID         = OOL.HEADER_ID
    AND OOH.SOLD_TO_ORG_ID = HCA.CUST_ACCOUNT_ID
    AND OOL.INVENTORY_ITEM_ID = MSI.INVENTORY_ITEM_ID
    AND MSI.ORGANIZATION_ID   = 101  -- adjust org as needed
    AND OOH.ORDERED_DATE BETWEEN :start_date AND :end_date
    -- Uncomment below for specific order numbers:
    -- AND OOH.ORDER_NUMBER IN (<order_numbers_placeholder>)
ORDER BY
    OOH.ORDER_NUMBER, OOL.LINE_NUMBER
```

**`templates/sql/stock_query.sql`**
```sql
-- Inventory On-Hand stock query
SELECT
    MP.ORGANIZATION_CODE   AS ORGANIZATION_NAME,
    MSI.SEGMENT1           AS ITEM_CODE,
    MSI.DESCRIPTION,
    MOQD.SUBINVENTORY_CODE,
    SUM(MOQD.PRIMARY_TRANSACTION_QUANTITY) AS ON_HAND
FROM
    MTL_ONHAND_QUANTITIES_DETAIL MOQD,
    MTL_SYSTEM_ITEMS_B            MSI,
    MTL_PARAMETERS                MP
WHERE
    MOQD.INVENTORY_ITEM_ID = MSI.INVENTORY_ITEM_ID
    AND MOQD.ORGANIZATION_ID   = MSI.ORGANIZATION_ID
    AND MOQD.ORGANIZATION_ID   = MP.ORGANIZATION_ID
GROUP BY
    MP.ORGANIZATION_CODE,
    MSI.SEGMENT1,
    MSI.DESCRIPTION,
    MOQD.SUBINVENTORY_CODE
ORDER BY
    MSI.SEGMENT1
```

### 1.4 Data Fetcher (db/fetcher.py)

- Reads the appropriate `.sql` file.
- Executes query with bind variables via `cx_Oracle`.
- Returns a `pandas.DataFrame`.

### 1.5 Export Service (services/export_service.py)

- Saves DataFrame to `exports/orders.xlsx` or `exports/stock.xlsx`.
- Uses `openpyxl` with auto-column width and header formatting.

### 1.6 Flask UI — Data Fetch Page (templates/index.html)

**Controls provided:**

| Control | Type | Purpose |
|---------|------|---------|
| Server Select | `<select>` dropdown (LOV) | Choose Oracle server from `.env` list |
| Fetch Mode | Radio buttons | `Date Range` or `Order Numbers` |
| Start Date / End Date | Date pickers | Active when `Date Range` selected |
| Order Numbers | Textarea | Active when `Order Numbers` selected (comma-separated) |
| Fetch Orders button | Submit button | Runs orders query → saves `orders.xlsx` |
| Fetch Inventory button | Submit button | Runs stock query → saves `stock.xlsx` |
| Status banner | Alert div | Shows success / error feedback |

---

## Stage 2 — Excel File Specifications

### 2.1 Orders Excel (exports/orders.xlsx)

| Column | Source | Description |
|--------|--------|-------------|
| `ORDER_NUMBER` | `OOH.ORDER_NUMBER` | Sales order number |
| `ORDERED_DATE` | `OOH.ORDERED_DATE` | Date order was placed |
| `ACCOUNT_NUMBER` | `OOH.SOLD_TO_ORG_ID` | Customer account ID |
| `ACCOUNT_NAME` | `HCA.ACCOUNT_NAME` | Customer name |
| `ITEM_CODE` | `OOL.ORDERED_ITEM` | Ordered item code |
| `DESCRIPTION` | `MSI.DESCRIPTION` | Item description |
| `CRV_TYPE` | `OOL.ATTRIBUTE1` | CRV type attribute |
| `LINE_TYPE` | `OOL.LINE_TYPE_ID` | Order line type |
| `ORDER_QTY` | `OOL.ORDERED_QUANTITY` | Quantity ordered |

### 2.2 Stock Excel (exports/stock.xlsx)

| Column | Source | Description |
|--------|--------|-------------|
| `ORGANIZATION_NAME` | `MP.ORGANIZATION_CODE` | Warehouse/org name |
| `ITEM_CODE` | `MSI.SEGMENT1` | Item code (matches orders) |
| `DESCRIPTION` | `MSI.DESCRIPTION` | Item description |
| `SUBINVENTORY_CODE` | `MOQD.SUBINVENTORY_CODE` | Sub-inventory location |
| `ON_HAND` | `SUM(MOQD.PRIMARY_TRANSACTION_QUANTITY)` | Available quantity |

---

## Stage 3 — Dispatch Planner Engine + Dashboard

### 3.1 Planner Service Logic (services/planner_service.py)

**Step-by-step processing:**

1. **Load** `exports/orders.xlsx` → `orders_df`
2. **Load** `exports/stock.xlsx` → `stock_df`
3. **Aggregate stock** by `ITEM_CODE` (sum `ON_HAND` across all sub-inventories):
   ```python
   stock_agg = stock_df.groupby("ITEM_CODE")["ON_HAND"].sum().reset_index()
   ```
4. **Merge** orders with aggregated stock on `ITEM_CODE` (left join → missing stock = 0):
   ```python
   merged = orders_df.merge(stock_agg, on="ITEM_CODE", how="left")
   merged["ON_HAND"] = merged["ON_HAND"].fillna(0)
   ```
5. **Calculate fulfillment percentage** per order line:
   ```python
   merged["FULFILLMENT_PCT"] = (
       merged["ON_HAND"] / merged["ORDER_QTY"] * 100
   ).clip(upper=100).round(2)
   ```
6. **Aggregate per order** (ORDER_NUMBER level):
   ```python
   order_summary = merged.groupby("ORDER_NUMBER").agg(
       TOTAL_ORDER_QTY=("ORDER_QTY", "sum"),
       TOTAL_ON_HAND=("ON_HAND", "sum"),
       FULFILLMENT_PCT=("FULFILLMENT_PCT", "mean")
   ).reset_index()
   ```
7. **Top N orders** by fulfilment percentage (configurable: Top 5 / Top 10).

### 3.2 Dashboard Output (templates/dashboard.html)

The Flask dashboard renders the following panels using Bootstrap 5:

#### Panel 1 — Summary KPI Cards
```
┌─────────────────┐  ┌─────────────────┐  ┌─────────────────┐
│  Total Orders   │  │  Fully Filled   │  │  Avg Fill Rate  │
│     [count]     │  │    [count]      │  │    [xx.x%]      │
└─────────────────┘  └─────────────────┘  └─────────────────┘

┌─────────────────┐  ┌─────────────────┐
│  Items w/ Stock │  │ Items No Stock  │
│    [count]      │  │    [count]      │
└─────────────────┘  └─────────────────┘
```

#### Panel 2 — Fulfilment Distribution Chart
- Bootstrap progress bars showing fulfilment bands:
  - 🟢 100% (Fully Fillable)
  - 🟡 50–99% (Partially Fillable)
  - 🔴 0–49% (Low / No Stock)

#### Panel 3 — Top 5 / Top 10 Orders Ready to Dispatch

| ORDER_NUMBER | ACCOUNT_NAME | TOTAL_QTY | ON_HAND | FILL % | Status |
|---|---|---|---|---|---|
| 12345 | Customer A | 100 | 100 | 100% | ✅ Ready |
| 12346 | Customer B | 200 | 180 | 90% | 🟡 Partial |

Toggle buttons: **Top 5** | **Top 10** (JS filter, no page reload)

#### Panel 4 — Full Order Detail Table
Searchable, sortable table of all orders with fulfilment status colour coding.

### 3.3 Flask Routes (app.py)

| Route | Method | Action |
|-------|--------|--------|
| `/` | GET | Render data fetch page (index.html) |
| `/fetch-orders` | POST | Run orders SQL, save Excel, return status |
| `/fetch-stock` | POST | Run stock SQL, save Excel, return status |
| `/dispatch` | GET/POST | Run planner engine, render dashboard |
| `/api/servers` | GET | Return server list as JSON (for LOV) |

---

## Environment Setup (UV)

### Installation Steps

```bash
# 1. Install UV (if not already installed)
powershell -c "irm https://astral.sh/uv/install.ps1 | iex"

# 2. Create project
uv init dispatch_planner
cd dispatch_planner

# 3. Add dependencies
uv add flask
uv add cx_Oracle
uv add openpyxl
uv add pandas
uv add python-dotenv

# 4. Run the app
uv run python app.py
```

### pyproject.toml (UV manifest)

```toml
[project]
name = "dispatch-planner"
version = "1.0.0"
description = "Dispatch Planner Agent — Oracle ERP Order Fulfillment Dashboard"
requires-python = ">=3.11"
dependencies = [
    "flask>=3.0",
    "cx_Oracle>=8.3",
    "openpyxl>=3.1",
    "pandas>=2.2",
    "python-dotenv>=1.0",
]

[build-system]
requires = ["hatchling"]
build-backend = "hatchling.build"
```

---

## Oracle Instant Client Configuration

| Setting | Value |
|---------|-------|
| Client Path | `C:\instantclient\instantclient_19_29` |
| Host | `192.168.3.80` |
| Port | `1521` |
| SID | `prod` |
| Username | `apps` |
| Password | `apps` |

> **Note:** cx_Oracle must be initialised in **Thick Client** mode on Windows:
> ```python
> cx_Oracle.init_oracle_client(lib_dir=r"C:\instantclient\instantclient_19_29")
> ```
> This must be called **once** before any connection is made.

---

## Development Phases & Milestones

| Phase | Description | Deliverable |
|-------|-------------|-------------|
| **Phase 1** | Project scaffold + UV setup + .env config | Runnable skeleton app |
| **Phase 2** | cx_Oracle connector + multi-server LOV | `db/connector.py` working |
| **Phase 3** | SQL files + data fetcher + Excel export | Orders & Stock `.xlsx` files generated |
| **Phase 4** | Flask UI — Fetch page (index.html) | Functional data fetch UI |
| **Phase 5** | Planner engine — merge + % calculation | `planner_service.py` working |
| **Phase 6** | Dashboard UI (Bootstrap 5) | `dashboard.html` with KPIs, charts, tables |
| **Phase 7** | Integration testing + error handling | Stable end-to-end flow |
| **Phase 8** | Polish — loading spinners, alerts, validation | Production-ready UI |

---

## Error Handling Strategy

- **DB Connection errors** → Flash message in UI with Oracle error code
- **Empty result sets** → Warning banner: "No orders found for selected criteria"
- **Missing Excel files** → Dispatch Planner button disabled until both files exist
- **Stock not found** → `ON_HAND = 0`, `FULFILLMENT_PCT = 0%`, flagged in red
- **Invalid date range** → Client-side + server-side validation

---

## Security Considerations

- `.env` file must be in `.gitignore` — never commit credentials
- Oracle passwords stored only in `.env`, never hardcoded
- Flask runs in **debug=False** in production
- Consider adding basic HTTP authentication for the Flask UI if deployed on a network

---

## Future Enhancements (Post v1.0)

- Email dispatch notification with fulfilment summary PDF
- Scheduled auto-fetch (cron/Windows Task Scheduler)
- Historical trend charts (weekly fill rate over time)
- Export dashboard to PDF/Excel
- Multi-organisation support (filter by org in dashboard)
- User authentication (Flask-Login)

---

## Stage 4 — Order Allocation Feature (v1.1)

### Overview

A new `/allocate` page allows planners to **reserve (allocate) stock to orders**. When an order is allocated:
- Stock is deducted from `exports/stock.xlsx` locally (Oracle is never written to).
- The allocation record is saved to `exports/allocations.xlsx` for audit/history.
- The dispatch planner dashboard automatically reflects the reduced stock on next run.

> **Design principle:** All reads/writes to allocations and stock are isolated behind two internal functions per file (`_read_allocations_df` / `_write_allocations_df` and `_update_stock_on_hand`), making a future migration from Excel to SQLite a localised change.

---

### 4.1 New File — `exports/allocations.xlsx`

Auto-created on first allocation. Columns:

| Column | Type | Description |
|--------|------|-------------|
| `ORDER_NUMBER` | string | Sales order number |
| `ITEM_CODE` | string | Item code allocated |
| `ALLOCATED_QTY` | int | Quantity allocated from stock |
| `ALLOCATED_AT` | datetime | Timestamp of allocation |
| `ALLOCATED_BY` | string | Reserved for future user auth |

---

### 4.2 New Service — `services/allocation_service.py`

| Function | Description |
|----------|-------------|
| `get_allocatable_orders()` | Reads orders + stock, returns orders that have at least one item with ON_HAND > 0 and are not already fully allocated |
| `allocate_order(order_number)` | For each order line: allocates `min(ON_HAND, ORDER_QTY)`, deducts from `stock.xlsx`, appends to `allocations.xlsx` |
| `get_allocations()` | Reads and returns all saved allocation records |
| `deallocate_order(order_number)` | Reverses allocation: restores ON_HAND in `stock.xlsx`, removes records from `allocations.xlsx` |
| `_read_allocations_df()` | Internal: reads `allocations.xlsx` → DataFrame (swap here for SQLite later) |
| `_write_allocations_df(df)` | Internal: writes DataFrame → `allocations.xlsx` (swap here for SQLite later) |
| `_update_stock_on_hand(item_code, qty_delta)` | Internal: reads `stock.xlsx`, adjusts ON_HAND for item, writes back |

---

### 4.3 New Template — `templates/allocate.html`

**Section 1 — Available Orders (ready to allocate)**
- Table showing orders where stock covers at least one line
- Columns: `ORDER_NUMBER`, `ACCOUNT_NAME`, `ORDERED_DATE`, `LINE_COUNT`, `STOCK_COVERAGE`
- "Reserve" button per order (disabled if already allocated or all items have zero stock)

**Section 2 — Allocated Orders**
- Table of orders already allocated
- Columns: `ORDER_NUMBER`, `ACCOUNT_NAME`, `ALLOCATED_AT`, `ITEMS_ALLOCATED`
- "Undo" button to reverse allocation

**Flash messages** for success/error on every action.

---

### 4.4 Modified Files

| File | Change |
|------|--------|
| `config/settings.py` | Add `ALLOCATIONS_FILE = os.path.join(EXPORTS_DIR, "allocations.xlsx")` |
| `app.py` | Add 3 new routes (see below) |
| `templates/index.html` | Add nav link to `/allocate` |

---

### 4.5 New Routes in `app.py`

| Route | Method | Action |
|-------|--------|--------|
| `/allocate` | GET | Render allocation page with available + allocated orders |
| `/api/allocate` | POST | Allocate an order — JSON `{ "order_number": "..." }` |
| `/api/deallocate` | POST | Undo an allocation — JSON `{ "order_number": "..." }` |

---

### 4.6 Stock Re-fetch Warning

When user attempts to re-fetch stock from Oracle while `allocations.xlsx` exists and has records, the app flashes:

> ⚠️ *"Active allocations exist. Re-fetching stock will overwrite local allocation adjustments. Consider clearing allocations first."*

This is a **warning only** — the user can still proceed.

---

### 4.7 Project Structure Update

```
exports/
├── orders.xlsx          # Fetched from Oracle
├── stock.xlsx           # Fetched from Oracle (ON_HAND updated after allocation)
└── allocations.xlsx     # NEW — allocation audit log (auto-created)

services/
├── export_service.py
├── planner_service.py
└── allocation_service.py   # NEW

templates/
├── index.html
├── dashboard.html
└── allocate.html           # NEW
```

---

### 4.8 Development Phases

| Phase | Description | Deliverable |
|-------|-------------|-------------|
| **Phase 9** | `config/settings.py` — add `ALLOCATIONS_FILE` | Settings updated |
| **Phase 10** | `services/allocation_service.py` — all functions | Allocation engine |
| **Phase 11** | `app.py` — add 3 routes + stock re-fetch warning | Routes wired |
| **Phase 12** | `templates/allocate.html` — full UI | Allocation page |
| **Phase 13** | `templates/index.html` — nav link | Navigation updated |
| **Phase 14** | End-to-end test: allocate → check stock.xlsx → check allocations.xlsx | Verified flow |

---

## Stage 5 — Stock Visibility: Before & After Allocation (v1.2)

### Overview

Currently `stock.xlsx` only holds `ON_HAND` which is silently reduced on allocation — users have no reference point for what stock looked like originally. This stage adds full before/after stock visibility via:

1. A new `ORIGINAL_ON_HAND` column saved at Oracle fetch time (never modified after that)
2. A new `/stock` page — full stock ledger showing Original, Allocated, and Remaining qty per item
3. Per-item stock snapshot inside expanded order rows on the `/allocate` page

---

### 5.1 The Stock Data Model

#### Current (v1.1)

| ITEM_CODE | ON_HAND |
|---|---|
| ITEM-001 | 300 |

`ON_HAND` is reduced on allocation — original value is lost.

#### New (v1.2)

| ITEM_CODE | ORIGINAL_ON_HAND | ON_HAND | ALLOCATED |
|---|---|---|---|
| ITEM-001 | 500 | 300 | 200 (computed) |
| ITEM-002 | 100 | 100 | 0 |
| ITEM-003 | 80 | 0 | 80 |

- **`ORIGINAL_ON_HAND`** — set once when Oracle stock is fetched, never touched again
- **`ON_HAND`** — live current available qty, decreases on allocate, increases on undo
- **`ALLOCATED`** — computed column: `ORIGINAL_ON_HAND - ON_HAND` (not stored, derived at read time)

#### Re-fetch behaviour

When user re-fetches stock from Oracle, both `ORIGINAL_ON_HAND` and `ON_HAND` are reset to fresh Oracle values. All allocation deductions are cleared from stock (allocation records in `allocations.xlsx` remain for audit).

---

### 5.2 Changes to `services/export_service.py`

When saving `stock.xlsx`, if `ORIGINAL_ON_HAND` column does not already exist, copy `ON_HAND` into it. If it does exist (re-fetch scenario), overwrite it with the fresh Oracle `ON_HAND`.

```python
# Pseudocode
if "ORIGINAL_ON_HAND" not in df.columns:
    df["ORIGINAL_ON_HAND"] = df["ON_HAND"]
else:
    df["ORIGINAL_ON_HAND"] = df["ON_HAND"]   # reset on re-fetch
```

This ensures `ORIGINAL_ON_HAND` is always equal to Oracle ON_HAND at fetch time.

---

### 5.3 New Route — `/stock` (Stock Ledger Page)

**What it shows:**

A full item-level stock ledger with three key columns plus search and filter.

| Column | Source | Description |
|---|---|---|
| `ITEM_CODE` | `stock.xlsx` | Item identifier |
| `DESCRIPTION` | `stock.xlsx` | Item description |
| `ORGANIZATION_NAME` | `stock.xlsx` | Warehouse / org |
| `ORIGINAL_ON_HAND` | `stock.xlsx` | Stock at last Oracle fetch |
| `ON_HAND` (Remaining) | `stock.xlsx` | Current available after allocations |
| `ALLOCATED` | Computed | `ORIGINAL_ON_HAND - ON_HAND` |
| `ALLOCATED_TO` | `allocations.xlsx` | Order numbers that consumed this item |
| `UTILISATION %` | Computed | `ALLOCATED / ORIGINAL_ON_HAND * 100` |

**Filters on page:**
- Search by item code or description
- Toggle: Show All / Show Allocated Only / Show Fully Consumed

**Visual indicators:**
- Green row → no allocation (ON_HAND = ORIGINAL_ON_HAND)
- Orange row → partially allocated
- Red row → fully consumed (ON_HAND = 0)

---

### 5.4 Per-Item Snapshot on `/allocate` Page

When a user expands an order row (clicks the chevron), the detail panel shows each item line with:

| Item Code | Description | Order Qty | Stock (Original) | Stock (Remaining) | Will Allocate | Status |
|---|---|---|---|---|---|---|
| ITEM-001 | Widget A | 50 | 500 | 300 | 50 | ✅ Full |
| ITEM-002 | Widget B | 200 | 100 | 100 | 100 | ⚠️ Partial |
| ITEM-003 | Widget C | 30 | 0 | 0 | 0 | ❌ No Stock |

This gives the planner a clear preview of what will happen **before** they click Reserve.

For already-allocated orders, the same panel shows what **was** allocated vs what the order demanded.

---

### 5.5 Files to Create / Modify

| File | Change |
|---|---|
| `services/export_service.py` | Add `ORIGINAL_ON_HAND` column when saving stock |
| `services/stock_service.py` | **NEW** — `get_stock_ledger()` function returning per-item original/current/allocated/orders |
| `templates/stock.html` | **NEW** — Stock ledger page |
| `app.py` | Add `GET /stock` route |
| `templates/allocate.html` | Add per-item expandable stock snapshot (pre-allocation preview + post-allocation detail) |
| `templates/index.html` | Add "Stock" nav link |
| `templates/dashboard.html` | Add "Stock" nav link |

---

### 5.6 New Service — `services/stock_service.py`

| Function | Description |
|---|---|
| `get_stock_ledger()` | Reads `stock.xlsx`, computes ALLOCATED = ORIGINAL_ON_HAND - ON_HAND, joins with `allocations.xlsx` to show which orders consumed each item. Returns list of dicts. |
| `get_item_stock_snapshot(item_codes)` | Returns stock detail for a specific list of item codes — used by the allocate page to show per-item preview for an order |

---

### 5.7 Development Phases

| Phase | Description | Deliverable |
|---|---|---|
| **Phase 15** | `services/export_service.py` — add `ORIGINAL_ON_HAND` on stock save | Stock preserves original |
| **Phase 16** | `services/stock_service.py` — `get_stock_ledger()` + `get_item_stock_snapshot()` | Stock service |
| **Phase 17** | `app.py` — add `GET /stock` route | Route wired |
| **Phase 18** | `templates/stock.html` — full stock ledger UI | Stock ledger page |
| **Phase 19** | `templates/allocate.html` — add expandable per-item stock snapshot | Allocation page enhanced |
| **Phase 20** | Navigation — add Stock link to index.html + dashboard.html | Navigation updated |
| **Phase 21** | End-to-end verify: fetch → allocate → stock page shows before/after | Verified |

---

## Stage 6 — Allocation Reset on Stock Re-fetch (v1.3)

### Overview

When stock is re-fetched from Oracle, `stock.xlsx` is overwritten with fresh Oracle values. Previously, `allocations.xlsx` was left untouched — creating an inconsistent state where the allocation page still showed "Allocated" orders even though stock had been fully reset. This stage makes re-fetch and allocation state stay in sync.

---

### 6.1 The Inconsistency Problem

| File | After Re-fetch (Before Fix) | After Re-fetch (After Fix) |
|---|---|---|
| `stock.xlsx` ON_HAND | Reset to Oracle values ✅ | Reset to Oracle values ✅ |
| `stock.xlsx` ORIGINAL_ON_HAND | Reset to Oracle values ✅ | Reset to Oracle values ✅ |
| `allocations.xlsx` | **Still holds old records ❌** | **Cleared automatically ✅** |
| Allocation page | Shows stale allocated orders ❌ | Shows empty allocated section ✅ |
| Stock ledger | ALLOCATED = 0 (correct) but contradicts allocation page ❌ | ALLOCATED = 0, allocation page matches ✅ |

---

### 6.2 Changes to `services/allocation_service.py`

Add one new public function:

```python
def clear_all_allocations() -> dict:
    """
    Empty allocations.xlsx (write headers-only file).
    Returns { ok, message, cleared_count }
    """
```

---

### 6.3 Changes to `app.py` — `fetch_stock` route

**Remove:** The pre-fetch `⚠️ warning` flash (warns before action but user can't cancel from a form POST).

**Add after** saving stock.xlsx:
```python
cleared = clear_all_allocations()
flash(
    f"Stock re-fetched from Oracle — {len(df):,} rows saved. "
    f"{cleared['cleared_count']} allocation(s) cleared.",
    "success"
)
```

Single combined success flash replaces separate warning + success messages.

---

### 6.4 New Route — `POST /api/clear-allocations`

Allows manual reset from the allocation page without needing a re-fetch.

```
POST /api/clear-allocations
Response: { ok, message, cleared_count }
```

---

### 6.5 Changes to `templates/allocate.html`

Add a **"Clear All Allocations"** button in the Allocated Orders card header (only shown when allocated orders exist). Calls `POST /api/clear-allocations` via fetch, shows toast, then reloads page.

---

### 6.6 Development Phases

| Phase | Description | Deliverable |
|---|---|---|
| **Phase 22** | `allocation_service.py` — add `clear_all_allocations()` | Clear function |
| **Phase 23** | `app.py` — update `fetch_stock` route + add `/api/clear-allocations` | Routes updated |
| **Phase 24** | `templates/allocate.html` — add Clear All button | UI updated |
| **Phase 25** | Verify: re-fetch → allocations cleared → page shows empty | Verified |

---

---

## Stage 7 — Reset Allocations on Orders Re-fetch (v1.4)

### Overview

Re-fetching Orders from Oracle overwrites `orders.xlsx` with fresh data. Any existing allocations in `allocations.xlsx` now reference stale order lines — quantities may have changed or lines may no longer exist. This stage applies the same auto-clear behaviour already implemented for stock re-fetch (Stage 6) to the orders re-fetch route.

### The Inconsistency (Before Fix)

| Trigger | stock.xlsx | allocations.xlsx | State |
|---|---|---|---|
| Re-fetch Stock | Reset to Oracle ✅ | Cleared ✅ (Stage 6) | Consistent |
| Re-fetch Orders | Unchanged | **Not cleared ❌** | Inconsistent |

### Change

**`app.py` — `fetch_orders` route only:**
- After saving `orders.xlsx` → call `clear_all_allocations()`
- Single combined flash message: *"Orders re-fetched — {n} rows saved. {m} allocation(s) cleared."*
- No new routes, services, or templates required

### Development Phases

| Phase | Description | Deliverable |
|---|---|---|
| **Phase 26** | `app.py` — update `fetch_orders` to auto-clear allocations after save | Consistent reset on both re-fetch triggers |

---

*End of Plan — Dispatch Planner Agent v1.4*
