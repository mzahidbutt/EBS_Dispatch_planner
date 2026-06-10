"""
config/settings.py
Loads all configuration from .env and exposes helpers for
Oracle server discovery and connection parameters.
"""

import os
from dotenv import load_dotenv

# Load .env from project root (one level up from config/)
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
load_dotenv(os.path.join(BASE_DIR, ".env"))


# ── Oracle Instant Client ─────────────────────────────────────────────────────
ORACLE_CLIENT_PATH: str = os.getenv("ORACLE_CLIENT_PATH", r"C:\instantclient\instantclient_19_29")

# ── Flask ─────────────────────────────────────────────────────────────────────
FLASK_SECRET_KEY: str = os.getenv("FLASK_SECRET_KEY", "change-me")
FLASK_DEBUG: bool = os.getenv("FLASK_DEBUG", "True").lower() == "true"

# ── Exports folder ────────────────────────────────────────────────────────────
EXPORTS_DIR: str = os.path.join(BASE_DIR, "exports")
ORDERS_FILE: str = os.path.join(EXPORTS_DIR, "orders.xlsx")
STOCK_FILE: str = os.path.join(EXPORTS_DIR, "stock.xlsx")
ALLOCATIONS_FILE: str = os.path.join(EXPORTS_DIR, "allocations.xlsx")

# ── SQL templates folder ──────────────────────────────────────────────────────
SQL_DIR: str = os.path.join(BASE_DIR, "templates", "sql")


def list_servers() -> list[str]:
    """
    Scan .env for all SERVER_<NAME>_HOST entries and return the
    list of server names (e.g. ['PROD', 'UAT']).
    """
    servers = []
    for key in os.environ:
        if key.startswith("SERVER_") and key.endswith("_HOST"):
            # Extract the name portion: SERVER_PROD_HOST → PROD
            name = key[len("SERVER_"):-len("_HOST")]
            servers.append(name)
    return sorted(servers)


def get_server_config(server_name: str) -> dict:
    """
    Return connection parameters for the given server name.
    Raises ValueError if the server is not found in .env.
    """
    prefix = f"SERVER_{server_name.upper()}_"
    host = os.getenv(f"{prefix}HOST")
    port = os.getenv(f"{prefix}PORT")
    sid  = os.getenv(f"{prefix}SID")
    user = os.getenv(f"{prefix}USER")
    pwd  = os.getenv(f"{prefix}PASSWORD")

    if not all([host, port, sid, user, pwd]):
        raise ValueError(
            f"Incomplete configuration for server '{server_name}'. "
            f"Check your .env file for {prefix}HOST/PORT/SID/USER/PASSWORD."
        )

    return {
        "host":     host,
        "port":     int(port),
        "sid":      sid,
        "user":     user,
        "password": pwd,
    }
