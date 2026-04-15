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

AUSGEBLENDETE_BESITZENDE_TEAMS = {
    "Betriebe PDAG (CAMPOS)",
    "Test SITSM",
}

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
    rang = {"ROT": 0, "ORANGE": 1, "GELB": 2, "GRUEN": 3, "HELLBLAU": 4, "PUCE": 5, "": 6}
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


def linkify_ca_ticket(val, erstellt_am, ampel, ca_ticket_links_dict):
    if pd.isna(val):
        return ""

    ticket = str(val).strip().replace(".0", "")
    link = ca_ticket_links_dict.get(ticket)
    symbol = ""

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


def lese_ca_ticket_links(pfad):
    wb = load_workbook(pfad, read_only=False, data_only=True)
    ws = wb.active
    if ws is None:
        wb.close()
        return {}

    links = {}
    ws = cast(Worksheet, ws)

    for row in ws.iter_rows(min_row=2):
        nummer_zelle = row[0]  # aktuell erste Spalte im CA-Export
        if hasattr(nummer_zelle, 'hyperlink') and nummer_zelle.hyperlink and nummer_zelle.value:
            nummer = str(nummer_zelle.value).strip().replace(".0", "")
            links[nummer] = nummer_zelle.hyperlink.target

    wb.close()
    return links

# ---- Kompatibilitäts-Wrapper - alte Incident Funktionen 
def linkify_incident(val, erstellt_am, ampel, incident_links_dict):
    return linkify_ca_ticket(val, erstellt_am, ampel, incident_links_dict)

def lese_incident_links(pfad):
    return lese_ca_ticket_links(pfad)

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


def lade_rohdaten():
    data_dir = EXE_DIR / "Data"
    template_path = RES_DIR / "templates" / "abgleich_template.html"
    ca_path = data_dir / "ca-export.xlsx"
    sx_path = data_dir / "sx-export.xlsx"

    if not template_path.exists():
        raise FileNotFoundError(f"HTML-Template nicht gefunden: {template_path}")

    wait_for_stable_file(ca_path)
    wait_for_stable_file(sx_path)

    html_template = template_path.read_text(encoding="utf-8")
    df_ca = pd.read_excel(ca_path, dtype={"Number #": str}, engine="openpyxl")
    df_sx = pd.read_excel(sx_path, engine="openpyxl")

    return {
        "data_dir": data_dir,
        "ca_path": ca_path,
        "sx_path": sx_path,
        "html_template": html_template,
        "df_ca": df_ca,
        "df_sx": df_sx,
    }


def extract_id(val: str) -> str:
    if not isinstance(val, str):
        val = str(val)
    val = val.strip()
    if not val:
        return ""
    m = re.search(r"[A-Z]{0,3}-?\d+", val.upper())
    return m.group(0) if m else val.strip()

def finde_spalte(df: pd.DataFrame, kandidaten: list[str], feldname: str) -> str:
    vorhandene = {str(c).strip().lower(): c for c in df.columns}
    for kandidat in kandidaten:
        key = kandidat.strip().lower()
        if key in vorhandene:
            return vorhandene[key]
    raise KeyError(f"Keine passende Spalte für {feldname} gefunden. Erwartet eine von: {kandidaten}")


def normalisiere_und_merge_incidents(df_ca: pd.DataFrame, df_sx: pd.DataFrame, ca_path: Path):
    df_ca = df_ca.copy()
    df_sx = df_sx.copy()
    df_ca.columns = [str(c).strip() for c in df_ca.columns]

    ca_external_col = finde_spalte(df_ca, ["External System Ticket"], "CA-Externe Ticketnummer")
    ca_ticket_col = finde_spalte(df_ca, ["Number #", "Incident #"], "CA-Ticketnummer")
    ca_type_col = finde_spalte(df_ca, ["Type", "type"], "CA-Typ")
    ca_status_col = finde_spalte(df_ca, ["Status"], "CA-Status")
    ca_lastmod_col = finde_spalte(df_ca, ["Last Mod."], "CA Last Mod.")
    ca_group_col = finde_spalte(df_ca, ["Group"], "CA Group")
    ca_assignee_col = finde_spalte(df_ca, ["Assignee"], "CA Assignee")

    df_sx = df_sx[[
        "Nummer", "Status", "Erstellt am", "Antragstellende",
        "Alternativ Antragstellende", "Besitzendes Team", "Besitzende",
        "Beschreibung", "Deep Link"
    ]].rename(columns={
        "Nummer": "ID",
        "Status": "Status_sx"
    }).copy()

    # Ausgeblendete Teams ausfiltern
    df_sx["Besitzendes Team"] = (
        df_sx["Besitzendes Team"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df_sx = df_sx[
        ~df_sx["Besitzendes Team"].isin(AUSGEBLENDETE_BESITZENDE_TEAMS)
    ].copy()

    df_sx["ID"] = df_sx["ID"].astype(str).str.strip()
    df_sx = df_sx[df_sx["ID"].str.upper().str.startswith("TCK", na=False)]

    ca_ticket_links_dict = lese_ca_ticket_links(ca_path)

    df_ca_inc = df_ca[[
        ca_type_col, ca_external_col, ca_ticket_col, ca_status_col,
        ca_lastmod_col, ca_group_col, ca_assignee_col
    ]].rename(columns={
        ca_type_col: "Type",
        ca_external_col: "ID",
        ca_ticket_col: "Ticket_ca",
        ca_status_col: "Status_ca",
        ca_lastmod_col: "Last_modified",
        ca_group_col: "group_ca",
        ca_assignee_col: "assignee_ca"
    }).copy()

    df_ca_inc["Type"] = df_ca_inc["Type"].fillna("").astype(str).str.strip()
    df_ca_inc = df_ca_inc[df_ca_inc["Type"].str.lower() == "incident"]

    df_ca_inc["ID"] = df_ca_inc["ID"].astype(str).map(extract_id)
    df_sx["ID"] = df_sx["ID"].astype(str).map(extract_id)

    df_ca_inc = df_ca_inc[df_ca_inc["ID"] != ""]
    df_sx = df_sx[df_sx["ID"] != ""]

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

    if "group_ca" in df_ca.columns:
        df_ca_inc["group_ca"] = df_ca_inc["group_ca"].replace(gruppen_mapping)

    df_merged = pd.merge(df_ca_inc, df_sx, on="ID", how="right")
    df_merged["Incident_ca"] = df_merged["Ticket_ca"]

    return df_merged, ca_ticket_links_dict


def normalisiere_und_merge_requests(df_ca: pd.DataFrame, df_sx: pd.DataFrame, ca_path: Path):
    df_ca = df_ca.copy()
    df_sx = df_sx.copy()
    df_ca.columns = [str(c).strip() for c in df_ca.columns]

    ca_external_col = finde_spalte(df_ca, ["External System Ticket"], "CA-Externe Ticketnummer")
    ca_ticket_col = finde_spalte(df_ca, ["Number #", "Request #"], "CA-Ticketnummer")
    ca_type_col = finde_spalte(df_ca, ["Type", "type"], "CA-Typ")
    ca_status_col = finde_spalte(df_ca, ["Status"], "CA-Status")
    ca_lastmod_col = finde_spalte(df_ca, ["Last Mod."], "CA Last Mod.")
    ca_group_col = finde_spalte(df_ca, ["Group"], "CA Group")
    ca_assignee_col = finde_spalte(df_ca, ["Assignee"], "CA Assignee")
    ca_customer_col = finde_spalte(df_ca, ["Customer"], "CA Customer")

    df_sx_req = df_sx[[
        "Nummer", "Status", "Erstellt am", "Antragstellende",
        "Alternativ Antragstellende", "Besitzendes Team", "Besitzende",
        "Beschreibung", "Deep Link"
    ]].rename(columns={
        "Nummer": "ID",
        "Status": "Status_sx"
    }).copy()

    # Ausgeblendete Teams ausfiltern
    df_sx_req["Besitzendes Team"] = (
        df_sx_req["Besitzendes Team"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    df_sx_req = df_sx_req[
        ~df_sx_req["Besitzendes Team"].isin(AUSGEBLENDETE_BESITZENDE_TEAMS)
    ].copy()


     # DEBUG BST Dateien?
    print_safe(f"[REQ] SX Spalten: {list(df_sx.columns)}")
    print_safe(f"[REQ] SX Nummer roh Beispiele: {df_sx['Nummer'].astype(str).head(10).tolist()}")
    print_safe(f"[REQ] SX gesamt: {len(df_sx)}")


    df_sx_req["ID"] = df_sx_req["ID"].astype(str).str.strip()
    df_sx_req = df_sx_req[df_sx_req["ID"].str.upper().str.startswith("BST", na=False)]

    ca_ticket_links_dict = lese_ca_ticket_links(ca_path)

    df_ca_req = df_ca[[
        ca_type_col, ca_external_col, ca_ticket_col, ca_status_col,
        ca_lastmod_col, ca_group_col, ca_assignee_col, ca_customer_col
    ]].rename(columns={
        ca_type_col: "Type",
        ca_external_col: "ID",
        ca_ticket_col: "Ticket_ca",
        ca_status_col: "Status_ca",
        ca_lastmod_col: "Last_modified",
        ca_group_col: "group_ca",
        ca_assignee_col: "assignee_ca",
        ca_customer_col: "Customer",
    }).copy()

    df_ca_req["Type"] = df_ca_req["Type"].fillna("").astype(str).str.strip()
    df_ca_req = df_ca_req[df_ca_req["Type"].str.lower() == "request"].copy()

    df_ca_req["Customer"] = (
        df_ca_req["Customer"]
        .fillna("")
        .astype(str)
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
    )

    print_safe(f"[REQ] CA Requests vor Customer-Filter: {len(df_ca_req)}")
    print_safe(f"[REQ] Customer Beispiele: {df_ca_req['Customer'].head(10).tolist()}")

    mask_sb_pag = df_ca_req["Customer"].str.contains(
        r"\bSB\s*PAG\b",
        case=False,
        na=False,
        regex=True
    )

    print_safe(f"[REQ] CA Requests mit Customer=SB PAG: {int(mask_sb_pag.sum())}")

    df_ca_req = df_ca_req[~mask_sb_pag].copy()

    print_safe(f"[REQ] CA Requests nach Customer-Filter: {len(df_ca_req)}")


    df_ca_req["ID"] = df_ca_req["ID"].fillna("").astype(str).str.strip()
    df_ca_req = df_ca_req[df_ca_req["ID"].str.upper().str.startswith("BST", na=False)].copy()

    
    df_ca_req["Type"] = df_ca_req["Type"].fillna("").astype(str).str.strip()
    df_ca_req = df_ca_req[df_ca_req["Type"].str.lower() == "request"]

    df_ca_req["ID"] = df_ca_req["ID"].astype(str).map(extract_id)
    df_sx_req["ID"] = df_sx_req["ID"].astype(str).map(extract_id)

    df_ca_req = df_ca_req[df_ca_req["ID"] != ""]
    df_sx_req = df_sx_req[df_sx_req["ID"] != ""]

    # DEBUG BST Dateien?
    print_safe(f"[REQ] SX nur BST: {len(df_sx_req)}")
    print_safe(f"[REQ] SX BST Beispiele: {df_sx_req['ID'].astype(str).head(10).tolist()}")
    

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

    if "group_ca" in df_ca_req.columns:
        df_ca_req["group_ca"] = df_ca_req["group_ca"].replace(gruppen_mapping)

    df_merged = pd.merge(df_ca_req, df_sx_req, on="ID", how="right")
    df_merged["Ticket_ca"] = df_merged["Ticket_ca"].fillna("")
    df_merged["Incident_ca"] = df_merged["Ticket_ca"]  # Kompatibilität
    df_merged["ticket_typ"] = "Request"

    return df_merged, ca_ticket_links_dict


def status_farbe_incident(row):
    sx = row["Status_sx"]
    sx_owner = row.get("Besitzendes Team", "")
    ca = row["Status_ca"]
    ca_group = row["group_ca"]

    if pd.isna(ca) or str(ca).strip() == "":
        if sx in ["Neu", "Zurückgestellt", "In Bearbeitung"] and sx_owner in ["On-Site Support PDAG", "Service Center PDAG", "SpeaKING PDAG"]:
            return "GELB"
        return "ROT"

    if ca in ["Hold", "Assigned to Group", "Work In Progress"] and \
       sx in ["In Bearbeitung", "Zurückgestellt"] and \
       sx_owner == "Service Desk HINT" and \
       not str(ca_group).endswith("PDAG"):
        return "GRUEN"
    elif ca in ["Assigned to Group", "Work In Progress", "nan", ""] and \
         ca_group in ["PDAG IT Customer Support", "PDAG IT Service Management", ""] and \
         sx in ["In Bearbeitung", "Zurückgestellt", "Neu"] and \
         sx_owner in ["On-Site Support PDAG", "Service Center PDAG", "IBI-care PDAG", "ORBIS PDAG", "IAM PDAG", "rexx PDAG"]:
        return "GELB"
    elif ca in ["Assigned to Group", "Open", "Fixed"] and \
         ca_group not in ["PDAG IT Service Management", "ORBIS PDAG", "IAM PDAG", "rexx PDAG"] and \
         sx in ["Neu", "In Bearbeitung"] and \
         sx_owner == "Service Desk HINT":
        return "ORANGE"
    return "ROT"

def status_farbe_request(row):
    ca = str(row.get("Status_ca", "")).strip()
    sx = str(row.get("Status_sx", "")).strip()
    ca_group = str(row.get("group_ca", "")).strip()
    sx_owner = str(row.get("Besitzendes Team", "")).strip()

    # ROT:
    if (
        ca in ["Assigned to Group", "Fixed"]
        and sx == "In Bearbeitung"
        and ca_group == "Service Desk"
    ):
        return "ROT"

    # ORANGE:
    elif (
        sx in ["Zurückgestellt", "Open"]
        and ca_group == "Order Management"
        and sx_owner == "Service Desk HINT"
    ):
        return "ORANGE"

    # GELB:
    elif (
        sx == "Zurückgestellt"
        and ca_group == "Order Management"   
        and sx_owner == "On-Site Support PDAG"
    ):
        return "GELB"

    # GRUEN:
    elif (
        ca in ["Work In Progress", "Assigned to Group", "Hold"]
        and sx in ["In Bearbeitung"] 
        and sx_owner in ["Service Center PDAG", "Service Desk HINT"]
    ):
        return "GRUEN"
    
    # HELLBLAU:
    elif (
        sx in ["Auf Genehmigung warten"]
        # and ca_group == ""
        
    ):
        return "HELLBLAU"

    # PUCE:
    return "PUCE"






def berechne_abgleich(df_merged, ca_ticket_links_dict, status_farbe_fn):
    df_merged = df_merged.copy()

    df_merged["Status_ca"] = df_merged["Status_ca"].astype(str).str.strip()
    df_merged["Status_sx"] = df_merged["Status_sx"].astype(str).str.strip()
    df_merged["Besitzendes Team"] = df_merged["Besitzendes Team"].fillna("").astype(str).str.strip()
    df_merged["group_ca"] = df_merged["group_ca"].fillna("").astype(str).str.strip()

    if "ID" in df_merged.columns and "Deep Link" in df_merged.columns:
        df_merged["ID"] = df_merged.apply(
            lambda row: (
                f'<a href="{row["Deep Link"]}" target="_blank" class="idlink">{row["ID"]}</a>'
                if isinstance(row["Deep Link"], str) and row["Deep Link"].strip() != ""
                else row["ID"]
            ),
            axis=1
        )

    df_merged["Ampel"] = df_merged.apply(status_farbe_fn, axis=1)
    df_merged["Ampel"] = pd.Categorical(
        df_merged["Ampel"],
        categories=["ROT", "ORANGE", "GELB", "GRUEN", "HELLBLAU", "PUCE"],
        ordered=True
    )

    if "Beschreibung" in df_merged.columns:
        df_merged["Beschreibung"] = df_merged["Beschreibung"].apply(bereinige_beschreibung)

    df_merged = sortiere_nach_ampel_und_datum(df_merged)

    if "_erstellt_dt" in df_merged.columns:
        df_merged["Erstellt am"] = (
            df_merged["_erstellt_dt"].dt.strftime("%d.%m.%Y %H:%M:%S").fillna("")
        )
    if "Last_modified" in df_merged.columns:
        df_merged["Last_modified"] = (
            pd.to_datetime(df_merged["Last_modified"], errors="coerce")
            .dt.strftime("%d.%m.%Y %H:%M:%S")
            .fillna("")
        )
    if "Ticket_ca" in df_merged.columns:
        df_merged["Ticket_ca"] = df_merged.apply(
            lambda row: linkify_ca_ticket(
                row["Ticket_ca"],
                row.get("_erstellt_dt"),
                row.get("Ampel"),
                ca_ticket_links_dict
            ),
            axis=1
        )
        df_merged["Incident_ca"] = df_merged["Ticket_ca"]

    return df_merged

def berechne_abgleich_incidents(df_merged, ca_ticket_links_dict):
    return berechne_abgleich(df_merged, ca_ticket_links_dict, status_farbe_incident)

def berechne_abgleich_requests(df_merged, ca_ticket_links_dict):
    return berechne_abgleich(df_merged, ca_ticket_links_dict, status_farbe_request)


def baue_legende_html(ticket_typ: str) -> str:
    if ticket_typ == "request":
        return """
        <div class="legend">
            <span class="legend-item"><span class="dot rot"></span> Rot = zu Prüfen</span>
            <span class="legend-item"><span class="dot gelb"></span> Gelb = On-Site Support PDAG</span>
            <span class="legend-item"><span class="dot gruen"></span> Grün = In Bearbeitung HINT</span>
            <span class="legend-item"><span class="dot hellblau"></span> Hellblau = Auf Genehmigung warten</span>
            <span class="legend-item"><span class="dot puce"></span> Puce = In Bearbeitung HINT</span>
        </div>
        """
    else:
        return """
        <div class="legend">
            <span class="legend-item"><span class="dot rot"></span> Rot = kritische Abweichung</span>
            <span class="legend-item"><span class="dot orange"></span> Orange = Übergangszustand</span>
            <span class="legend-item"><span class="dot gelb"></span> Gelb = teilweise korrekt</span>
            <span class="legend-item"><span class="dot gruen"></span> Grün = Status konsistent</span>
        </div>
        """

def render_html_datei(
    df_merged: pd.DataFrame,
    html_template: str,
    data_dir: Path,
    hide_columns=None,
    rename_columns=None,
    reorder_columns=None,
    output_filename="status_abgleich.html",
    ticket_typ="incident",
):
    SAFE_HTML_COLS = {"ID", "Ticket_ca", "Incident_ca"}

    df_merged = df_merged.copy()

    if rename_columns:
        df_merged = df_merged.rename(columns=rename_columns)

    if reorder_columns:
        available_cols = [col for col in reorder_columns if col in df_merged.columns]
        df_merged = df_merged[available_cols + [col for col in df_merged.columns if col not in available_cols]]

    # ab hier deinen bestehenden Render-Code nahezu unverändert übernehmen
    # farben, as_display, _fmt, _age_color, hide_columns, sichtbare_spalten,
    # rows_html, zaehlung, overdue_count, export_info_html, output_html, write_text ...
    farben = {
        'GRUEN': '#C6EFCE',
        'GELB': '#FFEB9C',
        'ORANGE': '#F4B084',
        'ROT': '#FFC7CE',
        'HELLBLAU': '#D9E1F2',
        'PUCE': '#CC8899',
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
        "unklar/falsch":       (df_merged["Ampel"] == "ROT").sum(),
        "Aufmerksamkeit nötig": (df_merged["Ampel"] == "ORANGE").sum(),
        "Support PDAG":       (df_merged["Ampel"] == "GELB").sum(),
        "korrekt zugewiesen": (df_merged["Ampel"] == "GRUEN").sum(),
        # Requests:
        "zu Prüfen":          (df_merged["Ampel"] == "ROT").sum(),
        "Order Management":   (df_merged["Ampel"] == "ORANGE").sum(),
        "On-Site Support PDAG": (df_merged["Ampel"] == "GELB").sum(),
        "In Bearbeitung HINT": (df_merged["Ampel"] == "GRUEN").sum() + (df_merged["Ampel"] == "PUCE").sum(),
        "Auf Genehmigung warten": (df_merged["Ampel"] == "HELLBLAU").sum(),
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
        drop_cols = [col for col in hide_columns if col in df_merged.columns]
        if drop_cols:
            df_merged = df_merged.drop(columns=drop_cols)
    # df_merged.drop(columns=[col for col in hide_columns if col in df_merged.columns], inplace=True)
    # df_html.drop(columns=[col for col in hide_columns if col in df_html.columns], inplace=True)

    if ticket_typ == "request":
        legende_html = "<b>Legende Bestellungen:</b> " + "".join([
            f"<span style='display:inline-block;width:20px;height:20px;background:{farbe};"
            f"margin-right:6px;border:1px solid #ccc'></span>{text} ({anzahl})&nbsp;&nbsp;&nbsp;"
            for farbe, text, anzahl in [
                ("#FFC7CE", "zu Prüfen", zaehlung.get("zu Prüfen", 0)),
                ("#F4B084", "Order Management", zaehlung.get("Order Management", 0)),
                ("#FFEB9C", "On-Site Support PDAG", zaehlung.get("On-Site Support PDAG", 0)),
                ("#C6EFCE", "In Bearbeitung HINT", zaehlung.get("In Bearbeitung HINT", 0)),              
                ("#D9E1F2", "Auf Genehmigung warten", zaehlung.get("Auf Genehmigung warten", 0)),
                ("#CC8899", "In Bearbeitung HINT", zaehlung.get("In Bearbeitung HINT", 0)),            
            ]
        ])
    else:
        legende_html = "<b>Legende Störungen:</b> " + "".join([
            f"<span style='display:inline-block;width:20px;height:20px;background:{farbe};"
            f"margin-right:6px;border:1px solid #ccc'></span>{text} ({anzahl})&nbsp;&nbsp;&nbsp;"
            for farbe, text, anzahl in [
                ("#FFC7CE", "✘ unklar/falsch (ROT)", zaehlung.get("unklar/falsch", 0)),
                ("#F4B084", "⚠ Aufmerksamkeit nötig (ORANGE)", zaehlung.get("Aufmerksamkeit nötig", 0)),
                ("#FFEB9C", "🕒 Support PDAG (GELB)", zaehlung.get("Support PDAG", 0)),
                ("#C6EFCE", "✓ korrekt zugewiesen (GRUEN)", zaehlung.get("korrekt zugewiesen", 0)),                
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

    (data_dir / output_filename).write_text(output_html, encoding="utf-8")


def generiere_html_abgleich(hide_columns=None, rename_columns=None, reorder_columns=None):
    verschiebe_exports()

    try:
        roh = lade_rohdaten()
    except Exception as e:
        print_safe(f"❌ Fehler beim Laden der Rohdaten: {e}")
        return

    try:
        df_merged, ca_ticket_links_dict = normalisiere_und_merge_incidents(
            roh["df_ca"], roh["df_sx"], roh["ca_path"]
        )
        df_merged = berechne_abgleich_incidents(df_merged, ca_ticket_links_dict)
        render_html_datei(
            df_merged=df_merged,
            html_template=roh["html_template"],
            data_dir=roh["data_dir"],
            hide_columns=hide_columns,
            rename_columns=rename_columns,
            reorder_columns=reorder_columns,
            output_filename="status_abgleich.html",
            ticket_typ="incident",
        )
    except Exception as e:
        print_safe(f"❌ Fehler beim Erzeugen des HTML-Abgleichs: {e}")
        raise    


def generiere_html_abgleich_requests(hide_columns=None, rename_columns=None, reorder_columns=None):
    verschiebe_exports()

    try:
        roh = lade_rohdaten()
    except Exception as e:
        print_safe(f"❌ Fehler beim Laden der Rohdaten für Requests: {e}")
        return

    try:
        df_merged, ca_ticket_links_dict = normalisiere_und_merge_requests(
            roh["df_ca"], roh["df_sx"], roh["ca_path"]
        )
        df_merged = berechne_abgleich_requests(df_merged, ca_ticket_links_dict)

        render_html_datei(
            df_merged=df_merged,
            html_template=roh["html_template"],
            data_dir=roh["data_dir"],
            hide_columns=hide_columns,
            rename_columns=rename_columns,
            reorder_columns=reorder_columns,
            output_filename="status_abgleich_requests.html",
            ticket_typ="request",
        )
    except Exception as e:
        print_safe(f"❌ Fehler beim Erzeugen des Request-HTML-Abgleichs: {e}")
        raise