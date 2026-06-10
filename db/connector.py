"""
db/connector.py
Oracle cx_Oracle Thick Client connector for Dispatch Planner Agent.

Responsibilities:
  - Initialise Oracle Thick Client (once, on first import)
  - Build DSN strings from .env server configs
  - Expose get_connection(server_name) → cx_Oracle.Connection
  - Expose test_connection(server_name) → (bool, str) for UI feedback
"""

import cx_Oracle
import logging
from config.settings import ORACLE_CLIENT_PATH, list_servers, get_server_config

logger = logging.getLogger(__name__)

# ── Thick Client Initialisation (run exactly once) ────────────────────────────
_client_initialised = False


def _init_oracle_client() -> None:
    """
    Initialise cx_Oracle in Thick Client mode.
    Must be called before any connection is attempted.
    Safe to call multiple times — only runs once.
    """
    global _client_initialised
    if _client_initialised:
        return
    try:
        cx_Oracle.init_oracle_client(lib_dir=ORACLE_CLIENT_PATH)
        _client_initialised = True
        logger.info(f"Oracle Thick Client initialised from: {ORACLE_CLIENT_PATH}")
    except Exception as e:
        logger.error(f"Failed to initialise Oracle Thick Client: {e}")
        raise RuntimeError(
            f"Oracle Instant Client could not be loaded from '{ORACLE_CLIENT_PATH}'.\n"
            f"Ensure instantclient_19_29 exists at that path.\n"
            f"Original error: {e}"
        )


def get_connection(server_name: str) -> cx_Oracle.Connection:
    """
    Return a live cx_Oracle connection for the given server name.

    Parameters
    ----------
    server_name : str
        Server key as defined in .env  (e.g. 'PROD', 'UAT').

    Returns
    -------
    cx_Oracle.Connection

    Raises
    ------
    RuntimeError   – if Thick Client cannot be initialised
    ValueError     – if server_name is not found in .env
    cx_Oracle.Error – on DB connection failure
    """
    _init_oracle_client()

    cfg = get_server_config(server_name)   # raises ValueError if missing

    dsn = cx_Oracle.makedsn(
        host=cfg["host"],
        port=cfg["port"],
        sid=cfg["sid"],
    )

    logger.info(f"Connecting to Oracle [{server_name}] → {cfg['host']}:{cfg['port']}/{cfg['sid']}")

    conn = cx_Oracle.connect(
        user=cfg["user"],
        password=cfg["password"],
        dsn=dsn,
        encoding="UTF-8",
    )

    logger.info(f"Connection established [{server_name}] — Oracle version: {conn.version}")
    return conn


def test_connection(server_name: str) -> tuple[bool, str]:
    """
    Attempt a connection and immediately close it.
    Used by the Flask UI to give instant feedback.

    Returns
    -------
    (True,  "Connected — Oracle x.x.x.x")   on success
    (False, "<error message>")               on failure
    """
    try:
        conn = get_connection(server_name)
        version = conn.version
        conn.close()
        return True, f"Connected — Oracle {version}"
    except RuntimeError as e:
        return False, f"Client Error: {e}"
    except ValueError as e:
        return False, f"Config Error: {e}"
    except cx_Oracle.DatabaseError as e:
        error_obj, = e.args
        return False, f"DB Error [{error_obj.code}]: {error_obj.message.strip()}"
    except Exception as e:
        return False, f"Unexpected Error: {e}"


def get_server_list() -> list[dict]:
    """
    Return a list of server dicts for rendering in Flask select dropdowns.

    Label format: "<DISPLAY_LABEL> -> <NAME>"
    Display label comes from SERVER_<NAME>_LABEL in .env; falls back to the name itself.

    Returns
    -------
    [{"name": "PROD", "label": "Procon Server -> PROD"}, ...]
    """
    import os
    result = []
    for name in list_servers():
        display = os.getenv(f"SERVER_{name.upper()}_LABEL", name)
        try:
            get_server_config(name)   # validate config is complete
            result.append({
                "name":  name,
                "label": f"{display} -> {name}",
            })
        except ValueError:
            result.append({"name": name, "label": f"{display} -> {name}  (config incomplete)"})
    return result
