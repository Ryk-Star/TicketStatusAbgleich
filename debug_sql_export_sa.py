# debug_sql_export_sa.py
# Smoke-Test für SQLAlchemy + pyodbc (mssql+pyodbc via odbc_connect)
import os, sys, json, tempfile
from pathlib import Path
from urllib.parse import quote_plus
import time
from shutil import move

import pandas as pd
from sqlalchemy import create_engine, text

SQL_PROBE_COUNT = "SELECT COUNT(1) FROM incidentmanagement$incidentshadow WITH (NOLOCK);"
SQL_TOP5 = """
SELECT TOP 5
    number AS [Nummer],
    createddatetime AS [Erstellt am],
    lastmodifieddatetime AS [Geändert am],
    CASE
        WHEN [state] IN ('_New') THEN N'Neu'
        WHEN [state] IN ('InProgress', 'In Progress') THEN N'In Bearbeitung'
        WHEN [state] IN ('OnHold', 'On Hold') THEN N'Zurückgestellt'
        WHEN [state] IN ('Resolved') THEN N'Gelöst'
        WHEN [state] IN ('Closed') THEN N'Geschlossen'
        WHEN [state] IN ('Cancelled') THEN N'Abgebrochen'
        WHEN [state] IN ('Draft') THEN N'Entwurf'
        ELSE [state]
    END AS [Status],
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


def load_config() -> dict:
    base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
    cfg = base / "config.json"
    print(f"[Info] config.json: {cfg}")
    if not cfg.exists():
        print("[FEHLER] config.json fehlt.")
        sys.exit(1)
    return json.loads(cfg.read_text(encoding="utf-8"))


def resolve_server(sql_cfg: dict) -> str:
    listener = sql_cfg.get("listener")
    if listener:
        return str(listener)
    server_name = sql_cfg.get("server", "")
    inst_raw = sql_cfg.get("instance") or ""
    inst_short = inst_raw.rsplit("\\", 1)[-1] if inst_raw else ""
    return f"{server_name}\\{inst_short}" if inst_short else server_name


def build_odbc_conn_str(sql_cfg: dict) -> str:
    server = resolve_server(sql_cfg)
    driver = sql_cfg.get("driver") or "ODBC Driver 18 for SQL Server"
    enc = "yes" if sql_cfg.get("encrypt", True) else "no"
    tsc = "yes" if sql_cfg.get("trust_server_certificate", True) else "no"
    timeout = int(sql_cfg.get("timeout_sec", 30))
    return (
        f"DRIVER={{{driver}}};"
        f"SERVER={server};"
        f"DATABASE={sql_cfg['database']};"
        f"UID={sql_cfg['username']};"
        f"PWD={sql_cfg['password']};"
        f"Encrypt={enc};TrustServerCertificate={tsc};"
        f"Connection Timeout={timeout}"
    )


def make_engine(sql_cfg: dict):
    odbc_cs = build_odbc_conn_str(sql_cfg)
    odbc_cs_enc = quote_plus(odbc_cs)  # URL-encode für odbc_connect
    url = f"mssql+pyodbc:///?odbc_connect={odbc_cs_enc}"
    # pre_ping = stabil bei wiederholten Läufen
    return create_engine(url, pool_pre_ping=True, fast_executemany=False)


from sqlalchemy import create_engine
from urllib.parse import quote_plus

def make_engine_sql_login(cfg_sql: dict):
    # Server zusammensetzen (listener ohne Backslash ODER server\instance)
    listener = (cfg_sql.get("listener") or "").strip()
    server_name = (cfg_sql.get("server") or "").strip()
    instance = (cfg_sql.get("instance") or "").strip()
    if listener:
        server = listener            # Achtung: kein "\Instanz" am Listener!
    elif instance:
        inst_short = instance.rsplit("\\", 1)[-1]
        server = f"{server_name}\\{inst_short}"
    else:
        server = server_name

    driver = (cfg_sql.get("driver") or "ODBC Driver 18 for SQL Server").replace(" ", "+")
    uid = cfg_sql["username"]
    pwd = cfg_sql["password"]
    db  = cfg_sql["database"]

    # DSN-less URL, alle ODBC-Optionen als Query-Parameter (werden korrekt gemappt)
    # Wichtig: keine "Connection Timeout" mehr – wenn nötig, LoginTimeout nutzen.
    url = (
        f"mssql+pyodbc://{quote_plus(uid)}:{quote_plus(pwd)}@{server}/{db}"
        f"?driver={driver}&Encrypt=yes&TrustServerCertificate=yes&LoginTimeout=30"
    )
    return create_engine(url, pool_pre_ping=True, fast_executemany=False)

def main():
    cfg = load_config()
    dl_dir = Path(os.path.expandvars(cfg.get("download_dir", str(Path.home() / "Downloads"))))
    dl_dir.mkdir(parents=True, exist_ok=True)
    out_name = cfg.get("sx_export_filename", "ExportedData.xlsx")

    # Test-Dateiname (z. B. ExportedData_TEST.xlsx)
    stem = Path(out_name).stem
    suffix = Path(out_name).suffix or ".xlsx"
    test_path = dl_dir / f"{stem}_TEST{suffix}"

    # Engine & Verbindung
    engine = make_engine_sql_login(cfg["sql"])    # engine = make_engine(cfg["sql"])
    print("[Info] Engine erstellt.")

    with engine.connect() as con:
        # COUNT (Skalar)
        print("[Info] COUNT-Probe …")
        total = con.execute(text(SQL_PROBE_COUNT)).scalar_one_or_none()
        total = int(total or 0)
        print(f"[OK] COUNT: {total}")

        # TOP5 lesen (pandas bekommt eine SQLAlchemy-Connection -> keine Warnung)
        print("[Info] TOP5-Abfrage …")
        df = pd.read_sql_query(text(SQL_TOP5), con)
        print(f"[OK] TOP5: {len(df)} Zeilen, Spalten: {list(df.columns)}")

    # Test-Excel IMMER schreiben (überschreibt evtl. alte Testdatei)
    print(f"[Info] schreibe Test-Export: {test_path}")
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp_path = Path(tmp.name)
    try:
        df.to_excel(tmp_path, index=False)
        try:
            # falls Datei schon existiert, zuerst löschen
            if test_path.exists():
                try:
                    test_path.unlink()
                except PermissionError:
                    print("[WARN] Zieldatei gesperrt, warte kurz ...")
                    time.sleep(2)
                    test_path.unlink(missing_ok=True)
            move(tmp_path, test_path)
        except PermissionError as e:
            # Fallback: alternative Zieldatei schreiben
            alt_path = test_path.with_name(f"{test_path.stem}_NEW{test_path.suffix}")
            print(f"[WARN] Zugriff verweigert → schreibe stattdessen: {alt_path}")
            move(tmp_path, alt_path)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass

    print("[OK] Test-Export geschrieben.")
    # Optional: produktive Funktion aufrufen (schreibt nur, wenn Zieldatei fehlt)
    try:
        from SQLExport import export_sx_from_sql
        real = export_sx_from_sql(cfg, log=print)
        print(f"[Info] export_sx_from_sql(cfg) Ergebnis: {real}")
    except Exception as e:
        print(f"[WARN] export_sx_from_sql(cfg) nicht ausgeführt: {e}")


if __name__ == "__main__":
    main()
