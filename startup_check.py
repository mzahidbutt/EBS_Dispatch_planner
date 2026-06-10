"""
startup_check.py
Pre-flight validation for Dispatch Planner Agent.
Run this once before launching app.py to confirm the environment is ready.

Usage:
    uv run python startup_check.py
"""

import sys
import os

PASS  = "[PASS]"
FAIL  = "[FAIL]"
WARN  = "[WARN]"
INFO  = "[INFO]"

errors = []
warnings = []

print("=" * 58)
print("  Dispatch Planner Agent - Startup Check")
print("=" * 58)

# ------------------------------------------------------------------
# 1. Python version
# ------------------------------------------------------------------
major, minor = sys.version_info[:2]
if major == 3 and minor >= 11:
    print(f"{PASS} Python {major}.{minor} (>= 3.11 required)")
else:
    print(f"{FAIL} Python {major}.{minor} - requires 3.11+")
    errors.append("Python version too old")

# ------------------------------------------------------------------
# 2. Required packages
# ------------------------------------------------------------------
packages = {
    "flask":      "Flask",
    "cx_Oracle":  "cx_Oracle",
    "openpyxl":   "openpyxl",
    "pandas":     "pandas",
    "dotenv":     "python-dotenv",
}

for module, pkg_name in packages.items():
    try:
        __import__(module)
        print(f"{PASS} Package '{pkg_name}' installed")
    except ImportError:
        print(f"{FAIL} Package '{pkg_name}' NOT installed  ->  run: uv add {pkg_name}")
        errors.append(f"Missing package: {pkg_name}")

# ------------------------------------------------------------------
# 3. .env file present
# ------------------------------------------------------------------
env_path = os.path.join(os.path.dirname(__file__), ".env")
if os.path.exists(env_path):
    print(f"{PASS} .env file found")
else:
    print(f"{FAIL} .env file missing - create it from the project plan")
    errors.append(".env file missing")

# ------------------------------------------------------------------
# 4. Oracle Instant Client path
# ------------------------------------------------------------------
try:
    from dotenv import load_dotenv
    load_dotenv(env_path)
    client_path = os.getenv("ORACLE_CLIENT_PATH", "")
    if os.path.isdir(client_path):
        print(f"{PASS} Oracle Instant Client found: {client_path}")
    else:
        print(f"{FAIL} Oracle Instant Client NOT found at: '{client_path}'")
        print(f"       Expected: C:\\instantclient\\instantclient_19_29")
        errors.append("Oracle Instant Client path invalid")
except Exception as e:
    print(f"{WARN} Could not check Oracle client path: {e}")
    warnings.append(str(e))

# ------------------------------------------------------------------
# 5. Server config in .env
# ------------------------------------------------------------------
try:
    from config.settings import list_servers, get_server_config
    servers = list_servers()
    if servers:
        print(f"{PASS} Server config found: {servers}")
        for s in servers:
            cfg = get_server_config(s)
            print(f"{INFO}   {s}: {cfg['host']}:{cfg['port']}/{cfg['sid']} (user={cfg['user']})")
    else:
        print(f"{FAIL} No SERVER_<NAME>_HOST entries found in .env")
        errors.append("No Oracle server configured in .env")
except Exception as e:
    print(f"{FAIL} Could not load server config: {e}")
    errors.append(str(e))

# ------------------------------------------------------------------
# 6. SQL files present
# ------------------------------------------------------------------
sql_files = ["templates/sql/orders_query.sql", "templates/sql/stock_query.sql"]
for sf in sql_files:
    path = os.path.join(os.path.dirname(__file__), sf)
    if os.path.exists(path):
        size = os.path.getsize(path)
        print(f"{PASS} SQL file: {sf} ({size} bytes)")
    else:
        print(f"{FAIL} SQL file missing: {sf}")
        errors.append(f"Missing SQL file: {sf}")

# ------------------------------------------------------------------
# 7. Exports folder writable
# ------------------------------------------------------------------
try:
    from config.settings import EXPORTS_DIR
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    test_file = os.path.join(EXPORTS_DIR, ".write_test")
    with open(test_file, "w") as f:
        f.write("test")
    os.remove(test_file)
    print(f"{PASS} Exports folder writable: {EXPORTS_DIR}")
except Exception as e:
    print(f"{FAIL} Exports folder not writable: {e}")
    errors.append(str(e))

# ------------------------------------------------------------------
# 8. cx_Oracle Thick Client init (no connection needed)
# ------------------------------------------------------------------
try:
    import cx_Oracle
    client_path = os.getenv("ORACLE_CLIENT_PATH", "")
    if os.path.isdir(client_path):
        cx_Oracle.init_oracle_client(lib_dir=client_path)
        print(f"{PASS} cx_Oracle Thick Client initialised OK")
    else:
        print(f"{WARN} Skipping cx_Oracle init - client path not found")
        warnings.append("cx_Oracle init skipped")
except Exception as e:
    print(f"{WARN} cx_Oracle init: {e}")
    warnings.append(str(e))

# ------------------------------------------------------------------
# Summary
# ------------------------------------------------------------------
print()
print("=" * 58)
if not errors:
    print(f"  RESULT: READY - {len(warnings)} warning(s)")
    print()
    print("  Start the app with:")
    print("    uv run python app.py")
    print()
    print("  Then open: http://localhost:5000")
else:
    print(f"  RESULT: {len(errors)} error(s) must be fixed before starting")
    for e in errors:
        print(f"    - {e}")
print("=" * 58)

sys.exit(1 if errors else 0)
