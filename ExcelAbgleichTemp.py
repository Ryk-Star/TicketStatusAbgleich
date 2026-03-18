import os
import shutil
import time
from pathlib import Path
import sys
import pandas as pd
import html
import re
from datetime import datetime
from ExportFileMove import verschiebe_exports


EXE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
RES_DIR = Path(getattr(sys, "_MEIPASS", EXE_DIR))

def print_safe(*args, **kwargs):
    try:
        print(*args, **kwargs)
    except Exception:
        pass

def sortiere_nach_ampel_und_datum(df):
    if "Ampel" in df.columns and "Erstellt am" in df.columns:
        df["Erstellt am"] = pd.to_datetime(df["Erstellt am"], errors='coerce')
        farb_reihenfolge = {"Rot": 0, "Orange": 1, "Gelb": 2, "Grün": 3, "": 4, None: 5}
        df["__farbe"] = df["Ampel"].map(farb_reihenfolge).fillna(99)
        df = df.sort_values(by=["__farbe", "Erstellt am"], ascending=[True, True])
        df.drop(columns=["__farbe"], inplace=True)
    return df

def bereinige_beschreibung(text):
    if not isinstance(text, str):
        return ""
    muster = r"^FELD\s*\n?\s*FELDWERT\s*[:\-\u2013]*\s*"
    return re.sub(muster, '', text, flags=re.IGNORECASE).replace("\n", " ").replace("\r", " ")

def generiere_html_abgleich(hide_columns=None, rename_columns=None, reorder_columns=None):
    verschiebe_exports()
    template_path = RES_DIR / "templates" / "abgleich_template.html"
    data_dir = EXE_DIR / "Data"
    data_dir.mkdir(parents=True, exist_ok=True)

    if not template_path.exists():
        print_safe(f"❌ HTML-Template nicht gefunden: {template_path}")
        return

    html_template = template_path.read_text(encoding="utf-8")

    df_ca = pd.read_excel(data_dir / "ca-export.xlsx")
    df_sx = pd.read_excel(data_dir / "sx-export.xlsx")

    df_ca = df_ca[['External System Ticket', 'Incident #', 'Status', 'Last Mod.', 'Group', 'Assignee']].rename(columns={
        'External System Ticket': 'ID',
        'Incident #': 'Incident_ca',
        'Status': 'Status_ca',
        'Last Mod.': 'Last_modified',
        'Group': 'group',
        'Assignee': 'assignee'
    })

    if "Nummer" in df_sx.columns and "Deep Link" in df_sx.columns:
        df_sx["Nummer"] = df_sx.apply(
            lambda row: f'<a href="{row["Deep Link"]}" target="_blank">{row["Nummer"]}</a>'
            if pd.notna(row["Deep Link"]) else row["Nummer"],
            axis=1
        )

    df_sx = df_sx[['Nummer', 'Status', 'Erstellt am', 'Antragstellende', 'Alternativ Antragstellende', 'Besitzendes Team', 'Besitzende', 'Beschreibung']].rename(columns={
        'Nummer': 'ID',
        'Status': 'Status_sx'
    })

    df_ca['ID'] = df_ca['ID'].astype(str).str.strip()
    df_sx['ID'] = df_sx['ID'].astype(str).str.strip()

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
        "8997FA64169A2A48BB2A1A32163E46B6": "Security Office",    
        "7B72A5660FBAE14ABDA1A8B45086674A": "Customer Support",
        "AAF0BFF8E9F9EB4B9C0CF9396C743BDF": "Project Management",
        "E788E271C48EC64881257144B52A207C": "Customer Management",
        "2DB939353A4675458BBC188FBE270F81": "External Supplier (Faigle)"
    }
    df_ca['group'] = df_ca['group'].replace(gruppen_mapping)

    df_merged = pd.merge(df_ca, df_sx, on='ID', how='right')

    if "Beschreibung" in df_merged.columns:
        df_merged["Beschreibung"] = df_merged["Beschreibung"].apply(bereinige_beschreibung)

    def status_farbe(row):
        ca = row['Status_ca']
        sx = str(row['Status_sx']).strip()
        sx_owner = row.get('Besitzendes Team', '')

        if pd.isna(ca) or str(ca).strip() == '':
            if sx in ['Neu', 'Zurückgestellt', 'In Bearbeitung'] and sx_owner in ['On-Site Support PDAG', 'Service Center PDAG']:
                return 'GELB'
            else:
                return 'ROT'

        ca = str(ca).strip()

        if ca in ['Hold', 'Assigned to Group', 'Work In Progress'] and sx == 'In Bearbeitung' and sx_owner == 'Service Desk HINT' and not row['group'].startswith('PDAG'):
            return 'GRUEN'
        elif ca == 'Assigned to Group' and sx in ['In Bearbeitung', 'Zurückgestellt'] and sx_owner in ['On-Site Support PDAG', 'Service Center', 'Triage PDAG']:
            return 'GELB'
        elif ca in ['Assigned to Group', 'Open'] and sx == 'Neu' and sx_owner == 'Service Desk HINT':
            return 'ORANGE'
        else:
            return 'ROT'

    df_merged['Ampel'] = df_merged.apply(status_farbe, axis=1)
    df_merged['Ampel'] = pd.Categorical(df_merged['Ampel'], categories=['ROT', 'ORANGE', 'GELB', 'GRUEN'], ordered=True)

    if rename_columns:
        df_merged.rename(columns=rename_columns, inplace=True)

    if reorder_columns:
        available_cols = [col for col in reorder_columns if col in df_merged.columns]
        df_merged = df_merged[available_cols + [col for col in df_merged.columns if col not in available_cols]]

    if hide_columns:
        df_merged.drop(columns=[col for col in hide_columns if col in df_merged.columns], inplace=True)

    df_merged = sortiere_nach_ampel_und_datum(df_merged)
  
    sichtbare_max = 100
    def tooltip_html(text):
        if pd.isna(text) or str(text).strip() in ['nan', 'NaT']:
            return ""
        plain = html.escape(str(text).replace("\n", " ").replace("\r", " ").strip())
        short = plain[:sichtbare_max] + ("..." if len(plain) > sichtbare_max else "")
        return f'<span title="{plain}" style="user-select: text;">{short}</span>'
    
    farben = {
        'GRUEN': '#C6EFCE',
        'GELB': '#FFEB9C',
        'ORANGE': '#F4B084',
        'ROT': '#FFC7CE'
    }

    df_html = df_merged.copy()
    df_html = df_html.applymap(tooltip_html) # type: ignore

    def zeilenstil(row):
        farbe = row.get("Ampel", "")
        return f" style='background-color:{farben.get(farbe, '')}'" if farbe in farben else ""

    th_html = "".join(f"<th>{html.escape(col)}</th>" for col in df_html.columns)
    rows_html = "\n".join(
        f"<tr>" + "".join(f"<td>{val}</td>" for val in row) + "</tr>"
        for row in df_html.itertuples(index=False, name=None)
    )

    datenstand = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    legende_html = "<b>Legende:</b> " + "".join([
        f"<span style='display:inline-block;width:20px;height:20px;background:{farbe};margin-right:6px;border:1px solid #ccc'></span>{text}&nbsp;&nbsp;&nbsp;"
        for farbe, text in [
            ("#C6EFCE", "✓ korrekt zugewiesen (GRUEN)"),
            ("#FFEB9C", "🕒 Support PDAG (GELB)"),
            ("#F4B084", "⚠ Aufmerksamkeit nötig (ORANGE)"),
            ("#FFC7CE", "✘ unklar/falsch (ROT)")
        ]
    ])
    
    output_html = html_template.replace("<!--TH-->", th_html).replace("<!--TABELLE-->", rows_html).replace("<!--DATENSTAND-->", datenstand).replace("<!--LEGENDE-->", legende_html)

    (data_dir / "status_abgleich.html").write_text(output_html, encoding="utf-8") 





    for col in df_merged.columns:
        if col in ["Beschreibung", "Last_modified", "Erstellt am", "assignee", "Besitzende", "Antragstellende", "Benutzer", "Besitzendes Team", "group"]:
            if col in ["Last_modified", "Erstellt am"]:
                df_merged[col] = pd.to_datetime(df_merged[col], errors='coerce').dt.strftime("%Y-%m-%d %H:%M")
            df_merged[col] = df_merged[col].apply(tooltip_html)
        elif col == "Incident_ca":
            df_merged[col] = df_merged[col].apply(lambda x: str(int(float(x))) if str(x).strip().replace('.', '', 1).isdigit() else "")
        else:
            df_merged[col] = df_merged[col].apply(lambda x: str(x).strip() if str(x).strip() not in ['nan', 'NaT'] else "")

    farben = {
        'GRUEN': '#C6EFCE',
        'GELB': '#FFEB9C',
        'ORANGE': '#F4B084',
        'ROT': '#FFC7CE'
    }

    def zeile_html(row):
        bg = farben.get(row.get('Ampel', ''), '#FFFFFF')
        return f"<tr style='background-color: {bg};'>" + ''.join(f"<td>{val}</td>" for val in row.drop(labels='Ampel', errors='ignore').values) + "</tr>"

    tabellen_html = "\n".join([zeile_html(row) for _, row in df_merged.iterrows()])
    kopf = "".join(f"<th>{col}</th>" for col in df_merged.columns if col != 'Ampel')
    stand = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


    html_template = (RES_DIR / "templates/abgleich_template.html").read_text(encoding="utf-8")
    html_fertig = html_template.replace("<!--TH-->", kopf).replace("<!--TABELLE-->", tabellen_html).replace("<!--DATENSTAND-->", stand)
    Path("Data/status_abgleich.html").write_text(html_fertig, encoding="utf-8")

