# SQLExport.py – finale Version (SQLAlchemy + sichere Schreiblogik)
from __future__ import annotations
import os
import tempfile
import time
from pathlib import Path
from urllib.parse import quote_plus
from shutil import move

import pandas as pd
from sqlalchemy import create_engine, text


SQL_QUERY = """
SELECT
    'BST' AS [Typ],
    number AS [Nummer],
    createddatetime AS [Erstellt am],
    lastmodifieddatetime AS [Geändert am],
    CASE
        WHEN [state] IN ('Waiting_Approval') THEN N'Auf Genehmigung warten'
        WHEN [state] IN ('Rejected') THEN N'Abgelehnt'
        WHEN [state] IN ('Postponed') THEN N'Zurückgestellt'
        WHEN [state] IN ('In_Progress') THEN N'In Bearbeitung'
        WHEN [state] IN ('Completed') THEN N'Erledigt'
        WHEN [state] IN ('Closed') THEN N'Geschlossen'
        WHEN [state] IN ('Cancelled') THEN N'Abgebrochen'
        ELSE [state]
    END AS [Status],
    requestownerteam AS [Besitzendes Team],
    requestername AS [Antragstellende],
    alternativerequestername AS [Alternativ Antragstellende],
    [descriptionplain] AS [Beschreibung],
    lastmodifiedby AS [Geändert von],
    requestowner AS [Besitzende],
    [check] AS [zu prüfen],
    linkurl AS [Deep Link]
FROM requestfulfilment$requestshadow WITH (NOLOCK)
WHERE [state] NOT IN ('Cancelled', 'Closed', 'Completed', 'Rejected')

UNION ALL

SELECT
    'TCK' AS [Typ],
    number AS [Nummer],
    createddatetime AS [Erstellt am],
    lastmodifieddatetime AS [Geändert am],
    CASE
        WHEN [state] IN ('_New') THEN N'Neu'
        WHEN [state] IN ('InProgress', 'In Progress') THEN N'In Bearbeitung'
        WHEN [state] IN ('OnHold', 'On Hold', 'Pending') THEN N'Zurückgestellt'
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

ORDER BY [Erstellt am] DESC;
""".strip()


def _resolve_server(sql_cfg: dict) -> str:
    """Bevorzugt Listener; sonst server\\instance (nur letzter Teil der Instanz)."""
    listener = (sql_cfg.get("listener") or "").strip()
    if listener:
        # Achtung: Listener nie mit '\Instanz'!
        return listener
    server_name = (sql_cfg.get("server") or "").strip()
    inst_raw = (sql_cfg.get("instance") or "").strip()
    inst_short = inst_raw.rsplit("\\", 1)[-1] if inst_raw else ""
    return f"{server_name}\\{inst_short}" if inst_short else server_name


def _build_engine(sql_cfg: dict):
    """Erstellt eine SQLAlchemy Engine für Windows-Auth (trusted_connection) oder SQL-Login."""
    server = _resolve_server(sql_cfg)
    driver = (sql_cfg.get("driver") or "ODBC Driver 18 for SQL Server").replace(" ", "+")
    db = sql_cfg["database"]

    # Prüfen ob Windows-Auth (trusted) oder SQL-Login
    username = sql_cfg.get("username")
    password = sql_cfg.get("password")

    if username and password:
        # SQL-Login (UID/PWD)
        url = (
            f"mssql+pyodbc://{quote_plus(username)}:{quote_plus(password)}@{server}/{db}"
            f"?driver={driver}&Encrypt=yes&TrustServerCertificate=yes&LoginTimeout=30"
        )
    else:
        # Windows-Auth (Trusted Connection)
        url = (
            f"mssql+pyodbc://@{server}/{db}"
            f"?driver={driver}&trusted_connection=yes&Encrypt=yes&TrustServerCertificate=yes&LoginTimeout=30"
        )

    return create_engine(url, pool_pre_ping=True, fast_executemany=False)


def _safe_write_excel(df: pd.DataFrame, out_path: Path, log=print):
    """Robuste Excel-Schreibroutine mit Retry und Fallback."""
    suffix = out_path.suffix or ".xlsx"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp_path = Path(tmp.name)
    try:
        df.to_excel(tmp_path, index=False)
        # wenn Datei existiert, versuchen zu löschen
        if out_path.exists():
            try:
                out_path.unlink()
            except PermissionError:
                log(f"[WARN] {out_path.name} gesperrt – warte 2s …")
                time.sleep(2)
                try:
                    out_path.unlink(missing_ok=True)
                except Exception:
                    alt = out_path.with_name(f"{out_path.stem}_NEW{out_path.suffix}")
                    log(f"[WARN] Zugriff verweigert → schreibe stattdessen: {alt}")
                    move(tmp_path, alt)
                    return alt
        move(tmp_path, out_path)
        return out_path
    finally:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass


def export_sx_from_sql(cfg: dict, log=print) -> Path | None:
    """
    Führt das SQL-Statement aus und schreibt das Ergebnis als Excel **nur**,
    wenn die Zieldatei noch nicht existiert (um "Version (1)" zu vermeiden).
    """
    # Zielpfad bestimmen
    dl_dir = Path(os.path.expandvars(cfg.get("download_dir", str(Path.home() / "Downloads"))))
    dl_dir.mkdir(parents=True, exist_ok=True)
    out_name = cfg.get("sx_export_filename", "ExportedData.xlsx")
    out_file = dl_dir / out_name

    if out_file.exists():
        log(f"[Info] Export übersprungen: Datei existiert bereits → {out_file}")
        return None

    log("[Info] Erstelle SQLAlchemy Engine …")
    engine = _build_engine(cfg["sql"])

    log("[Info] Führe SQL-Abfrage aus …")
    with engine.connect() as con:
        df = pd.read_sql_query(text(SQL_QUERY), con)
        log(f"[OK] {len(df)} Zeilen geladen.")

    log(f"[Info] Schreibe Datei: {out_file}")
    final_path = _safe_write_excel(df, out_file, log=log)

    log("[OK] SQL-Export abgeschlossen.")
    return final_path
