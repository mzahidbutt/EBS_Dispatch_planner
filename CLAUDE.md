# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

**Run the app:**
```bash
uv run python app.py
# or double-click run.bat on Windows
```

**Pre-flight check (validates env, Oracle client, SQL files, packages):**
```bash
uv run python startup_check.py
```

**Run all tests:**
```bash
uv run pytest
```

**Run a single test file or test:**
```bash
uv run pytest tests/test_planner_service.py
uv run pytest tests/test_planner_service.py::TestRunPlanner::test_total_orders_count
```

**Add a dependency:**
```bash
uv add <package>
```

## Architecture

The app is a Flask web UI that fetches data from Oracle ERP and computes dispatch fulfilment. There are two phases: **data fetch** and **planning**.

### Data flow

1. User selects a server (from `.env`) and triggers a fetch on `/fetch-orders` or `/fetch-stock`.
2. `db/connector.py` initialises the cx_Oracle Thick Client (once, via a module-level guard) and opens a connection using server config read from `.env` via `config/settings.py`.
3. `db/fetcher.py` loads a SQL file from `templates/sql/`, executes it with bind variables, and returns a `pandas.DataFrame`.
4. `services/export_service.py` writes the DataFrame to `exports/orders.xlsx` or `exports/stock.xlsx` with openpyxl formatting.
5. On `/dispatch`, `services/planner_service.py` reads both Excel files, aggregates stock by `ITEM_CODE`, left-joins with orders, computes `FILL_PCT` per line and per order, then returns a summary dict to `templates/dashboard.html`.

### Multi-server configuration

Servers are discovered dynamically at runtime. Any `.env` entry matching `SERVER_<NAME>_HOST` registers a server. `config/settings.py::list_servers()` scans `os.environ` for this pattern. `db/connector.py::get_server_list()` enriches the list with host/port/SID for display in the UI dropdown.

To add a new server, add five `.env` entries:
```
SERVER_UAT_HOST=...
SERVER_UAT_PORT=1521
SERVER_UAT_SID=...
SERVER_UAT_USER=...
SERVER_UAT_PASSWORD=...
```

### Orders fetch modes

`db/fetcher.py::fetch_orders()` supports two modes controlled by the `fetch_mode` parameter:
- `date_range` — uses `:p_start_date` / `:p_end_date` bind variables in `orders_query.sql`.
- `order_numbers` — does a string replacement on the SQL to swap the `BETWEEN` clause for an `IN (...)` clause before execution.

### Planner engine

`services/planner_service.py::run_planner()` reads file paths from `config.settings` at **call time** (not import time), which is what makes the `pytest` fixture patching work (`pm._cfg.ORDERS_FILE = ...`). Keep this pattern when adding new file-path dependencies to the planner.

Fill status thresholds are module-level constants (`FILL_FULL = 100.0`, `FILL_PARTIAL = 50.0`).

### Test setup

Tests in `tests/test_planner_service.py` stub out Oracle entirely — `tests/conftest.py` installs the stubs so `cx_Oracle` and `config.settings` are never called live. The `excel_dir` fixture writes real Excel files to `tmp_path` and patches `pm._cfg.ORDERS_FILE` / `pm._cfg.STOCK_FILE`, restoring originals on teardown.

### Key file locations

| Purpose | Path |
|---|---|
| Environment / server config | `.env` |
| Oracle connection factory | `db/connector.py` |
| SQL templates | `templates/sql/orders_query.sql`, `templates/sql/stock_query.sql` |
| Planner engine | `services/planner_service.py` |
| Generated Excel outputs | `exports/orders.xlsx`, `exports/stock.xlsx` |
| Flask routes | `app.py` |
