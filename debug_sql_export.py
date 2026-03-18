# debug_sql_export.py
import os, sys, json
from pathlib import Path
import pandas as pd

from typing import Optional, Tuple, Any

SQL_PROBE_COUNT = "SELECT COUNT(1) FROM incidentmanagement$incidentshadow WITH (NOLOCK);"
SQL_TOP5 = """
SELECT TOP 5
    number AS [Nummer],
    createddatetime AS [Erstellt am],
    lastmodifieddatetime AS [Geändert am],
    [state] AS [Status],
    incidentownerteam AS [Besitzendes Team],
    requestername AS [Antragstellende],
    alternativerequestername AS [Alternativ Antragstellende],
    [descriptionplain] AS [Beschreibung],
    lastmodifiedby AS [Geändert von],
    incidentowner AS [Besitzende],
    [check] AS [zu prüfen],
    linkurl AS [Deep Link]
FROM incidentmanagement$incidentshadow WITH (NOLOCK)
WHERE [state] NOT IN ('Cancelled', 'Draft', 'Closed', 'Resolved')
ORDER BY createddatetime DESC;
""".strip()

def load_config():
    base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
    cfg_path = base / "config.json"
    print(f"[Info] config.json: {cfg_path}")
    if not cfg_path.exists():
        print("[FEHLER] config.json fehlt.")
        sys.exit(1)
    return json.loads(cfg_path.read_text(encoding="utf-8"))

def pick_driver():
    import pyodbc
    drivers = pyodbc.drivers()
    print(f"[Info] ODBC-Treiber: {drivers}")
    for c in ("ODBC Driver 18 for SQL Server", "ODBC Driver 17 for SQL Server"):
        if c in drivers: return c
    return None

def build_conn_str(cfg_sql: dict, driver: str) -> str:
    inst_raw = cfg_sql.get("instance") or ""           # Guard gegen None
    inst_short = inst_raw.rsplit("\\", 1)[-1] if inst_raw else ""
    server_name = cfg_sql.get("server", "")
    listener = cfg_sql.get("listener")

    if listener:
        server = listener
    elif inst_short:
        server = f"{server_name}\\{inst_short}"
    else:
        server = server_name

    enc = 'yes' if cfg_sql.get("encrypt", True) else 'no'
    tsc = 'yes' if cfg_sql.get("trust_server_certificate", True) else 'no'
    timeout = int(cfg_sql.get("timeout_sec", 30))
    return (
        f"DRIVER={{{driver}}};SERVER={server};DATABASE={cfg_sql['database']};"
        f"UID={cfg_sql['username']};PWD={cfg_sql['password']};"
        f"Encrypt={enc};TrustServerCertificate={tsc};Connection Timeout={timeout}"
    )

def redact(cs: str) -> str:
    parts = []
    for p in cs.split(";"):
        parts.append("PWD=***" if p.upper().startswith("PWD=") else p)
    return ";".join(parts)

def main():
    cfg = load_config()
    dl_dir = Path(os.path.expandvars(cfg.get("download_dir", str(Path.home() / "Downloads"))))
    dl_dir.mkdir(parents=True, exist_ok=True)
    out_name = cfg.get("sx_export_filename", "sx-export.xlsx")

    # 1) Vorinitialisieren, damit df/total garantiert gebunden sind (Pylance-freundlich)
    df: pd.DataFrame = pd.DataFrame()
    total: int = 0

    try:
        import pyodbc
    except Exception as e:
        print(f"[FEHLER] pyodbc fehlt: {e}")
        sys.exit(1)

    driver = pick_driver() or "ODBC Driver 18 for SQL Server"
    cs = build_conn_str(cfg["sql"], driver)
    print(f"[Info] ConnStr   : {redact(cs)}")

    try:
        with pyodbc.connect(cs) as conn:
            conn.timeout = int(cfg["sql"].get("timeout_sec", 30))
            print("[OK] DB-Verbindung steht.")

            cur = conn.cursor()
            cur.execute(SQL_PROBE_COUNT)

            # 2) fetchone typ-sicher (Optional[Tuple[Any, ...]])
            res = cur.fetchone()
            if res is None:
                print("[WARN] Keine Zeilen gefunden — COUNT liefert nichts.")
                total = 0
            else:
                total = int(res[0])
            print(f"[OK] COUNT: {total}")

            # 3) df sicher befüllen
            df = pd.read_sql_query(SQL_TOP5, conn)
            print(f"[OK] TOP5: {len(df)} Zeilen, Spalten: {list(df.columns)}")

    except Exception as e:
        print(f"[FEHLER] DB-Query: {e}")
        sys.exit(1)

    test_path = dl_dir / "ExportedData_TEST.xlsx"
    try:
        df.to_excel(test_path, index=False)
        print(f"[OK] Test-Export geschrieben: {test_path}")
    except Exception as e:
        print(f"[FEHLER] Schreiben Test-Export: {e}")
        sys.exit(1)

    real_path = dl_dir / out_name
    if real_path.exists():
        print(f"[Info] Übersprungen, existiert bereits: {real_path}")
    else:
        df.to_excel(real_path, index=False)
        print(f"[OK] Export geschrieben: {real_path}")

if __name__ == "__main__":
    main()
