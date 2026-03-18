import os
import shutil
import time
from pathlib import Path
import sys
import pandas as pd
import html
import re
from datetime import datetime, timedelta
from ExportFileMove import verschiebe_exports
from openpyxl import load_workbook
from typing import cast
from openpyxl.worksheet.worksheet import Worksheet

EXE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
RES_DIR = Path(getattr(sys, "_MEIPASS", EXE_DIR))


def print_safe(*args, **kwargs):
    try:
        print(*args, **kwargs)
    except Exception:
        pass


def sortiere_nach_ampel_und_datum(df: pd.DataFrame) -> pd.DataFrame:
    if "Ampel" not in df.columns:
        return df

    if "_erstellt_dt" not in df.columns:
        src = df["Erstellt am"] if "Erstellt am" in df.columns else pd.Series(pd.NaT, index=df.index)
        df["_erstellt_dt"] = pd.to_datetime(src, errors="coerce") 

    ampel_norm = df["Ampel"].astype(str).str.strip().str.upper()
    rang = {"ROT": 0, "ORANGE": 1, "GELB": 2, "GRUEN": 3, "": 4}
    df["__farbe"] = ampel_norm.map(rang).fillna(5)

    # Sortierung: Ampel-Rang + Datum (älteste zuerst wie bisher)
    df = df.sort_values(
        by=["__farbe", "_erstellt_dt"],
        ascending=[True, True],
        na_position="last",
        kind="mergesort",
    ).drop(columns="__farbe")

    return df


def bereinige_beschreibung(text):
    if not isinstance(text, str):
        return ""
    muster = r"^FELD\s*\n?\s*FELDWERT\s*[:\-\u2013]*\s*"
    return re.sub(muster, '', text, flags=re.IGNORECASE).replace("\n", " ").replace("\r", " ")

def linkify_incident(val, erstellt_am, ampel, incident_links_dict):
    if pd.isna(val):
        return ""
    
    ticket = str(val).strip().replace(".0", "")
    link = incident_links_dict.get(ticket)
    symbol = ""

    # Symbol ergänzen bei GRUEN und älter als 7 Tage
    if ampel == "GRUEN":
        try:
            erstellt_dt = pd.to_datetime(erstellt_am, errors="coerce")
            if (pd.Timestamp.now() - erstellt_dt).days >= 7:
                symbol = "   ⌛ "  
        except Exception:
            pass

    if link:
        return f'<a href="{link}" target="_blank" style="color:blue; text-decoration:underline">{ticket}</a>{symbol}'
    return f"{ticket}{symbol}"


def lese_incident_links(pfad):
    wb = load_workbook(pfad, read_only=False, data_only=True)
    ws = wb.active
    if ws is None:
        wb.close()
        return{}
    links = {}
    
    ws = cast(Worksheet, ws) # für Pylance
    for row in ws.iter_rows(min_row=2):
        nummer_zelle = row[0]  # 'Incident #' ist Spalte A (0-indexiert = 1)
        if hasattr(nummer_zelle, 'hyperlink') and nummer_zelle.hyperlink and nummer_zelle.value:
            nummer = str(nummer_zelle.value).strip().replace(".0", "")
            links[nummer] = nummer_zelle.hyperlink.target
    wb.close()

    return links

def wait_for_stable_file(p: Path, tries: int = 10, sleep_s: float = 0.3) -> None:
    last_size = -1
    for _ in range(tries):
        if not p.exists():
            time.sleep(sleep_s)
            continue
        try:
            size = p.stat().st_size
            if size > 0 and size == last_size:
                return
            last_size = size
        except Exception:
            pass
        time.sleep(sleep_s)
    # Wenn wir hier landen: trotzdem weiter probieren, aber mit besserer Fehlermeldung
    raise RuntimeError(f"Datei nicht stabil/leer: {p}")


def generiere_html_abgleich(hide_columns=None, rename_columns=None, reorder_columns=None):
    verschiebe_exports()
    data_dir = EXE_DIR / "Data"
    template_path = RES_DIR / "templates" / "abgleich_template.html"

    if not template_path.exists():
        print_safe(f"❌ HTML-Template nicht gefunden: {template_path}")
        return

    html_template = template_path.read_text(encoding="utf-8")

    ca_path = data_dir / "ca-export.xlsx"

    wait_for_stable_file(ca_path)
    wait_for_stable_file(data_dir / "sx-export.xlsx")

    df_ca = pd.read_excel(ca_path, dtype={'Incident #': str}, engine="openpyxl")
    df_sx = pd.read_excel(data_dir / "sx-export.xlsx",  engine="openpyxl")


    df_sx = df_sx[['Nummer', 'Status', 'Erstellt am', 'Antragstellende', 'Alternativ Antragstellende', 'Besitzendes Team', 'Besitzende', 'Beschreibung', 'Deep Link']].rename(columns={
        'Nummer': 'ID',
        'Status': 'Status_sx'
    })

    incident_links_dict = lese_incident_links(ca_path)

    df_ca = df_ca[['External System Ticket', 'Incident #', 'Status', 'Last Mod.', 'Group', 'Assignee']].rename(columns={
        'External System Ticket': 'ID',
        'Incident #': 'Incident_ca',
        'Status': 'Status_ca',
        'Last Mod.': 'Last_modified',
        'Group': 'group_ca',
        'Assignee': 'assignee_ca'
    })

    def extract_id(val: str) -> str:
        """Extrahiert die Haupt-ID (z. B. 'INC12345' oder Zahlenfolge) aus einem beliebigen String."""
        if not isinstance(val, str):
            val = str(val)
        val = val.strip()
        if not val:
            return ""
        # Beispiel: erlaubt alphanumerische IDs, optional mit Bindestrich
        m = re.search(r'[A-Z]{0,3}-?\d+', val.upper())
        return m.group(0) if m else val.strip()

    df_ca['ID'] = df_ca['ID'].astype(str).map(extract_id)
    df_sx['ID'] = df_sx['ID'].astype(str).map(extract_id)

    df_ca = df_ca[df_ca['ID'] != '']
    df_sx = df_sx[df_sx['ID'] != '']

    gruppen_mapping = {
        "97B096C47DC6B1429850725C98DC91D2": "PDAG IT Service Management",
        "F532F6BC408B1645A6DEEFC59FB2BC19": "PDAG IT Customer Support",
        "BD8C86C663280D47BFE1B48B04526E79": "PDAG IT Management",
        "C90A3E00DFFEE34E84893BE408AB25E1": "PDAG IT ORBIS",
        "74624FFE51B1B642B2AEB08B4A22030B": "Service Desk",
        "7D00534CBF8C9F4D8C43DCAE4F319BE5": "Service Desk 1st Level Datacenter",
        "B8D3AB90B3CFF443A9C4C4196F363687": "Service Desk 1st Level Network",
        "2E8023DF90209E47B23172D5182A6E22": "Service Desk 1st Level Workplace",
        "1307EAE1CF705343B69463B49AFD1E90": "Service Desk 1st Level Enterprise Application Services",
        "D8DFB512B7748E449F3FCF2EBDAB92C6": "Service Desk 1st Level Medical Application Services",
        "8EC59C85DC66FC44BF7EF997EB9195D7": "Service Desk 1st Level Business Application & Integration Services",
        "F913E93B7B3C5340BD95723FE9D65128": "Network Services 2nd",
        "455AC5CAD4AC1D45978A68E04F2B1C95": "Datacenter Services 2nd",
        "BBAB1F37735E1442AF13B2F8B6F4361B": "Workplace Services 2nd",
        "E1BB868B2D7691448319AA837B3792ED": "Enterprise Application Services",
        "72FD91D6005F654282428F3CFBDB31CF": "Medical Application Services",
        "EAF6B2AC63C7EE4FB0F2B19D2DC650AE": "MBG IT Management",
        "475B4A74AF1459418D9C0BC8D89EB7FD": "CMDB Administration",
        "7992577DBE006540A21810D052D58246": "Security Operation Center",
        "8997FA64169A2A48BB2A1A32163E46B6": "Security Office",
        "7B72A5660FBAE14ABDA1A8B45086674A": "Customer Support",
        "AAF0BFF8E9F9EB4B9C0CF9396C743BDF": "Project Management",
        "E788E271C48EC64881257144B52A207C": "Customer Management",
        "2DB939353A4675458BBC188FBE270F81": "External Supplier (Faigle)"
    }
    df_ca['group_ca'] = df_ca['group_ca'].replace(gruppen_mapping)

    df_merged = pd.merge(df_ca, df_sx, on='ID', how='right')

    # Spalten bereinigen für Ampel-Logik
    df_merged["Status_ca"] = df_merged["Status_ca"].astype(str).str.strip()
    df_merged["Status_sx"] = df_merged["Status_sx"].astype(str).str.strip()
    df_merged["Besitzendes Team"] = df_merged["Besitzendes Team"].fillna("").astype(str).str.strip()
    df_merged["group_ca"] = df_merged["group_ca"].fillna("").astype(str).str.strip()


    # ID mit Deep Link verknüpfen, falls vorhanden
    if "ID" in df_merged.columns and "Deep Link" in df_merged.columns:
        df_merged["ID"] = df_merged.apply(
            lambda row: (
                f'<a href="{row["Deep Link"]}" target="_blank" class="idlink">{row["ID"]}</a>'
                if isinstance(row["Deep Link"], str) and row["Deep Link"].strip() != ""
                else row["ID"]
            ),
            axis=1
        )


    # Ampel-Wert berechnen
    def status_farbe(row):
        sx = row['Status_sx']
        sx_owner = row.get('Besitzendes Team', '')
        ca = row['Status_ca']
        ca_group = row['group_ca']

        if pd.isna(ca) or str(ca).strip() == '':
            if sx in ['Neu', 'Zurückgestellt', 'In Bearbeitung'] and sx_owner in ['On-Site Support PDAG', 'Service Center PDAG', 'SpeaKING PDAG']:
                return 'GELB'
            else:
                return 'ROT'

        if ca in ['Hold', 'Assigned to Group', 'Work In Progress'] and \
            sx in ['In Bearbeitung', 'Zurückgestellt'] and \
            sx_owner == 'Service Desk HINT' and \
            not row['group_ca'].endswith('PDAG'):
            return 'GRUEN'
        elif ca in ['Assigned to Group', 'Work In Progress', 'nan', ''] and \
            ca_group in ['PDAG IT Customer Support', 'PDAG IT Service Management', ''] and \
            sx in ['In Bearbeitung', 'Zurückgestellt', 'Neu'] and \
            sx_owner in ['On-Site Support PDAG', 'Service Center PDAG', 'IBI-care PDAG', 'ORBIS PDAG', 'IAM PDAG', 'rexx PDAG']:
            return 'GELB'
        elif ca in ['Assigned to Group', 'Open', 'Fixed'] and \
            ca_group not in ['PDAG IT Service Management', 'ORBIS PDAG', 'IAM PDAG', 'rexx PDAG'] and \
            sx in ['Neu', 'In Bearbeitung'] and \
            sx_owner == 'Service Desk HINT':
            return 'ORANGE'
        else:
            return 'ROT'

    df_merged['Ampel'] = df_merged.apply(status_farbe, axis=1)
    df_merged['Ampel'] = pd.Categorical(df_merged['Ampel'], categories=['ROT', 'ORANGE', 'GELB', 'GRUEN'], ordered=True)

    # Beschreibung bereinigen
    if "Beschreibung" in df_merged.columns:
        df_merged["Beschreibung"] = df_merged["Beschreibung"].apply(bereinige_beschreibung)

    # Sortieren nach Ampel und Datum
    df_merged = sortiere_nach_ampel_und_datum(df_merged)

    # Anzeigeformat (nach Sortierung!)
    if "_erstellt_dt" in df_merged.columns:
        df_merged["Erstellt am"] = (
            df_merged["_erstellt_dt"]
            .dt.strftime("%d.%m.%Y %H:%M:%S") # type: ignore
            .fillna("")
        )

    if "Last_modified" in df_merged.columns:
        df_merged["Last_modified"] = (
            pd.to_datetime(df_merged["Last_modified"], errors="coerce")
            .dt.strftime("%d.%m.%Y %H:%M:%S")
            .fillna("")
        )


    # Incident_ca verlinken und ggf. Symbol setzen
    if "Incident_ca" in df_merged.columns:
        df_merged["Incident_ca"] = df_merged.apply(
            lambda row: linkify_incident(
                row["Incident_ca"], 
                row.get("_erstellt_dt"), 
                row.get("Ampel"), 
                incident_links_dict
            ), axis=1
        )

    # HTML-Kopie für die Ausgabe
    #df_html = df_merged.copy()
    #df_html["Incident_ca"] = df_merged["Incident_ca"]

    SAFE_HTML_COLS = {"ID", "Incident_ca"}

    sichtbare_max = 100
    def tooltip_html(text):
        s = "" if text is None else str(text)
        if s.lstrip().startswith("<a "):
            return s
        
        if pd.isna(text) or str(text).strip() in ['nan', 'NaT']:
            return ""
        plain = html.escape(str(text).replace("\n", " ").replace("\r", " ").strip())
        short = plain[:sichtbare_max] + ("..." if len(plain) > sichtbare_max else "")
        return f'<span title="{plain}" style="user-select: text;">{short}</span>'

#    for col in df_html.columns:
#        if col in SAFE_HTML_COLS or col == "Ampel":
#            continue
#        df_html[col] = df_html[col].apply(tooltip_html)

    if rename_columns:
        df_merged.rename(columns=rename_columns, inplace=True)

    if reorder_columns:
        available_cols = [col for col in reorder_columns if col in df_merged.columns]
        df_merged = df_merged[available_cols + [col for col in df_merged.columns if col not in available_cols]]

    farben = {
        'GRUEN': '#C6EFCE',
        'GELB': '#FFEB9C',
        'ORANGE': '#F4B084',
        'ROT': '#FFC7CE'
    }

    def as_display(val) -> str:
    # fängt NaN/NaT/None ab UND auch string "nan"/"NaT"
        if val is None or pd.isna(val):
            return ""
        s = str(val).strip()
        if s.lower() in {"nan", "nat", "none"}:
            return ""
        return s

    def _fmt(ts: float|None) -> str:
        if not ts: 
            return "–"
        return datetime.fromtimestamp(ts).strftime("%d.%m.%Y %H:%M")
    
    def _age_color(ts: float | None) -> str:
        """Gibt CSS-Farbe zurück, falls Datei älter als 24h"""
        if not ts:
            return "color:#999;"  # grau für "–"
        age = datetime.now() - datetime.fromtimestamp(ts)
        if age > timedelta(hours=4):
            return "color:#d17b00;font-weight:600;"  # orange, markiert
        elif age > timedelta(hours=1):
            return "color:#b68b00;"  # leicht gelblich
        return "color:#2b3a42;"  # normal (dunkelgrau/blau)

    
    hide_columns = list(hide_columns or ["Ampel", "Deep Link"])
    hide = set(hide_columns or []) | {"Ampel"}

    if "_erstellt_dt" not in hide_columns:
        hide_columns.append("_erstellt_dt")

    # Wunschreihenfolge zuerst, dann alles andere hinten anhängen
    if reorder_columns:
        sichtbare_spalten = [c for c in reorder_columns if c in df_merged.columns and c not in hide]
    else:
        sichtbare_spalten = [c for c in df_merged.columns if c not in hide]

    # 2) View-DF in exakt dieser Reihenfolge
    df_view = df_merged.loc[:, sichtbare_spalten]

    row_styles = [
        f" style='background-color:{farben.get(a, '')}'" if a in farben else ""
        for a in df_merged["Ampel"].astype(str).tolist()
    ]


   # Header
    th_html = "".join(f"<th>{html.escape(str(col))}</th>" for col in df_view.columns)

    # Rows (position-based, garantiert synchron)
    rows_parts: list[str] = []
    for i in range(len(df_view)):
        row = df_view.iloc[i]
        cells = []
        for col in df_view.columns:
            val = row[col]
            s = as_display(val)

            if col in SAFE_HTML_COLS and s.lstrip().startswith("<a "):
                cell_html = s
            elif col == "Beschreibung" and s:
                cell_html = f'<span title="{html.escape(s)}">{html.escape(s)}</span>'
            else:
                cell_html = html.escape(s)

            cells.append(f"<td>{cell_html}</td>")

        rows_parts.append(f"<tr{row_styles[i]}>" + "".join(cells) + "</tr>")

    rows_html = "\n".join(rows_parts)

    zaehlung = {
        "korrekt zugewiesen": (df_merged["Ampel"] == "GRUEN").sum(),
        "Support PDAG":       (df_merged["Ampel"] == "GELB").sum(),
        "Aufmerksamkeit nötig": (df_merged["Ampel"] == "ORANGE").sum(),
        "unklar/falsch":       (df_merged["Ampel"] == "ROT").sum()
    
    }


    datenstand = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    grenze = datetime.now() - timedelta(days=7)

    # --- Overdue korrekt (immer mit datetime, nicht mit Anzeige-String) ---
    if "_erstellt_dt" not in df_merged.columns:
        src = df_merged["Erstellt am"] if "Erstellt am" in df_merged.columns else pd.Series(pd.NaT, index=df_merged.index)
        df_merged["_erstellt_dt"] = pd.to_datetime(src, errors="coerce")

    mask_overdue = (
        (df_merged["Ampel"] == "GRUEN")
        & df_merged["_erstellt_dt"].notna()
        & (df_merged["_erstellt_dt"] <= grenze)
    )
    overdue_count = int(mask_overdue.sum())
    # ---------------------------------------------------------------




    # 🕒 Ermittel die Timestamps der letzten Exporte
    base_path = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
    data_dir = base_path / "Data"

    sx_path = data_dir / "sx-export.xlsx"
    ca_path = data_dir / "ca-export.xlsx"

    sx_time = _fmt(sx_path.stat().st_mtime) if sx_path.exists() else "–"
    ca_time = _fmt(ca_path.stat().st_mtime) if ca_path.exists() else "–"
    stand_time   = datetime.now().strftime("%d.%m.%Y %H:%M")

    if hide_columns:
        df_merged.drop(columns=[col for col in hide_columns if col in df_merged.columns], inplace=True)
    #    df_html.drop(columns=[col for col in hide_columns if col in df_html.columns], inplace=True)

    legende_html = "<b>Legende:</b> " + "".join([
        f"<span style='display:inline-block;width:20px;height:20px;background:{farbe};"
        f"margin-right:6px;border:1px solid #ccc'></span>{text} ({anzahl})&nbsp;&nbsp;&nbsp;"
        for farbe, text, anzahl in [
            ("#C6EFCE", "✓ korrekt zugewiesen (GRUEN)", zaehlung.get("korrekt zugewiesen", 0)),
            ("#FFEB9C", "🕒 Support PDAG (GELB)", zaehlung.get("Support PDAG", 0)),
            ("#F4B084", "⚠ Aufmerksamkeit nötig (ORANGE)", zaehlung.get("Aufmerksamkeit nötig", 0)),
            ("#FFC7CE", "✘ unklar/falsch (ROT)", zaehlung.get("unklar/falsch", 0))
        ]
    ])

    legende_html += (
        "<span style='opacity:.5'>&nbsp;|&nbsp;</span>"
        f"<span style='font-weight:600; font-size:1.2rem;'>⌛</span> "
        f"<span style='font-weight:600'>{overdue_count} überfällige Tickets</span>"
    )

    sx_style = _age_color(sx_path.stat().st_mtime if sx_path.exists() else None)
    ca_style = _age_color(ca_path.stat().st_mtime if ca_path.exists() else None)

    export_info_html = f"""
    <div class="meta">
    <div class="exports">
        <span class="icon">🗂</span><span class="label">SX:</span> <span style="{sx_style}">{sx_time}
        &nbsp;|&nbsp;
        <span class="icon">📎</span><span class="label">CA:</span> <span style="{ca_style}">{ca_time}
    </div>
    <div class="stand">
        <span class="label">Stand:</span> {stand_time}
    </div>
    </div>
    """

    output_html = (
        html_template
        .replace("<!--TH-->", th_html)
        .replace("<!--TABELLE-->", rows_html)
        .replace("<!--LEGENDE-->", legende_html)
        .replace("<!--DATENSTAND-->", export_info_html)
    )


    (data_dir / "status_abgleich.html").write_text(output_html, encoding="utf-8")
