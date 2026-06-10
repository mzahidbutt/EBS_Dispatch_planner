"""
tests/conftest.py
Session-level setup for the Dispatch Planner test suite.

- Disables .pyc bytecode writing so stale cache files never mask source edits.
- Stubs out cx_Oracle and config.settings so Oracle is never required in tests.
"""

import os
import sys
import types

# Prevent Python from writing / reading .pyc files during the test session.
# This must happen before any project modules are imported.
os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
sys.dont_write_bytecode = True


def _stub_dependencies():
    """Install lightweight stubs for cx_Oracle and config.settings."""
    if "cx_Oracle" not in sys.modules:
        cx_stub = types.ModuleType("cx_Oracle")
        cx_stub.init_oracle_client = lambda lib_dir=None: None
        cx_stub.makedsn = lambda host, port, sid: f"{host}:{port}/{sid}"
        cx_stub.connect  = lambda *a, **kw: None
        sys.modules["cx_Oracle"] = cx_stub

    if "config.settings" not in sys.modules:
        cfg_stub        = types.ModuleType("config.settings")
        cfg_stub.ORDERS_FILE = "/tmp/dp_test/orders.xlsx"
        cfg_stub.STOCK_FILE  = "/tmp/dp_test/stock.xlsx"
        cfg_pkg         = types.ModuleType("config")
        sys.modules["config"]          = cfg_pkg
        sys.modules["config.settings"] = cfg_stub


_stub_dependencies()
