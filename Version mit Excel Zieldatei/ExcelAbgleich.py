import pandas as pd
import os
import re
import time
import tkinter as tk
from tkinter import messagebox
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from ExportFileMove import verschiebe_exports
from pathlib import Path

def ist_datei_offen(pfad):
    try:
        with open(pfad, "a"):
            return False
    except PermissionError:
        return True

def bereinige_beschreibung(text):
    if not isinstance(text, str):
        return text
    muster = r"^FELD\s*\n?\s*FELDWERT\s*[:\-\u2013]*\s*"
    return re.sub(muster, '', text, flags=re.IGNORECASE)

def spalte_ausblenden(ws, spaltenname):
    for col in ws.iter_cols(min_row=1, max_row=1):
        if col[0].value == spaltenname:
            spaltenbuchstabe = get_column_letter(col[0].column)
            ws.column_dimensions[spaltenbuchstabe].hidden = True
            break

def status_farbe(row):
    ca = row['Status_ca']
    sx = str(row['Status_sx']).strip()
    sx_owner = row['Besitzendes Team']

    if pd.isna(ca) or str(ca).strip() == '':
        if sx in ['Neu', 'Zurückgestellt', 'In Bearbeitung'] and sx_owner in ['On-Site Support PDAG', 'Service Center PDAG']:
            return 'GELB'
        else:
            return 'ROT'

    ca = str(ca).strip()
    if ca in ['Hold', 'Assigned to Group', 'Work In Progress'] and sx == 'In Bearbeitung' and sx_owner == 'Service Desk HINT':
        return 'GRUEN'
    elif ca == 'Assigned to Group' and sx in ['In Bearbeitung', 'Zurückgestellt'] and sx_owner in ['On-Site Support PDAG', 'Service Center', 'Triage PDAG']:
        return 'GELB'
    elif ca in ['Assigned to Group', 'Open'] and sx == 'Neu' and sx_owner == 'Service Desk HINT':
        return 'ORANGE'
    else:
        return 'ROT'

def apply_excel_formatting(ws, df_merged, export_path):
    farben = {
        'GRUEN': PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
        'GELB': PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
        'ORANGE': PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid"),
        'ROT': PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
    }

    header = {cell.value: cell.column_letter for cell in ws[1]}
    zu_färben = [
        'ID', 'Incident_ca', 'Status_ca', 'Last_modified', 'group', 'assignee', 'Status_sx',
        'Erstellt am', 'Antragstellende', 'Alternativ Antragstellende', 'Besitzendes Team',
        'Besitzende', 'Beschreibung'
    ]

    ampel_col = header.get('Ampel')
    if ampel_col:
        for row in range(2, ws.max_row + 1):
            farbe = ws[f'{ampel_col}{row}'].value
            if farbe in farben:
                for spalte in zu_färben:
                    col_letter = header.get(spalte)
                    if col_letter:
                        ws[f'{col_letter}{row}'].fill = farben[farbe]

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        header_name = col[0].value
        if header_name == "Beschreibung":
            ws.column_dimensions[col_letter].width = 100
            for cell in col[1:]:
                cell.alignment = Alignment(wrap_text=True)
            continue
        max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
        ws.column_dimensions[col_letter].width = max_length + 2

    ws.auto_filter.ref = ws.dimensions
    ws.auto_filter.add_filter_column(2, ['In Bearbeitung', 'Neu', 'Zurückgestellt'])

    beschreibung_idx = None
    id_idx = None
    for col in ws.iter_cols(min_row=1, max_row=1):
        if col[0].value == "Beschreibung":
            beschreibung_idx = col[0].column
        if col[0].value == "ID":
            id_idx = col[0].column

    if beschreibung_idx and id_idx:
        beschreibung_spalte = get_column_letter(beschreibung_idx)
        id_spalte = get_column_letter(id_idx)
        sichtbare_max = 100
        for row in range(2, ws.max_row + 1):
            beschreibungszelle = ws[f"{beschreibung_spalte}{row}"]
            id_zelle = ws[f"{id_spalte}{row}"]
            raw_text = beschreibungszelle.value
            if not raw_text:
                continue
            text = str(raw_text).replace('\n', ' ').replace('\r', ' ').strip()
            if len(text) > sichtbare_max:
                id_zelle.comment = Comment(text, "System", width=500, height=300)
            else:
                id_zelle.comment = Comment(text, "System", width=300, height=120)
        ws.delete_cols(beschreibung_idx)

    spalte_ausblenden(ws, "Ampel")
    wb = ws.parent
    wb.save(export_path)

def main():
    verschiebe_exports()
    export_path = Path("Data/status_abgleich.xlsx")

    if ist_datei_offen(export_path):
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Datei geöffnet", f"Die Datei '{export_path.name}' ist noch geöffnet.")
        return

    df_ca = pd.read_excel("Data/ca-export.xlsx")
    df_sx = pd.read_excel("Data/sx-export.xlsx")

    df_ca = df_ca[['External System Ticket', 'Incident #', 'Status', 'Last Mod.', 'Group', 'Assignee']]
    df_ca = df_ca.rename(columns={
        'External System Ticket': 'ID', 'Incident #': 'Incident_ca', 'Status': 'Status_ca',
        'Last Mod.': 'Last_modified', 'Group': 'group', 'Assignee': 'assignee'
    })

    df_sx = df_sx[['Nummer', 'Status', 'Erstellt am', 'Antragstellende', 'Alternativ Antragstellende',
                   'Besitzendes Team', 'Besitzende', 'Beschreibung']].rename(columns={'Nummer': 'ID', 'Status': 'Status_sx'})

    gruppen_mapping = { ... }  # <- wie gehabt

    df_ca = df_ca[df_ca['ID'].notna() & (df_ca['ID'].astype(str).str.strip() != '')]
    df_sx = df_sx[df_sx['ID'].notna() & (df_sx['ID'].astype(str).str.strip() != '')]
    df_ca['group'] = df_ca['group'].replace(gruppen_mapping)

    df_merged = pd.merge(df_ca, df_sx, on='ID', how='right')

    if "Beschreibung" in df_merged.columns:
        df_merged["Beschreibung"] = df_merged["Beschreibung"].apply(bereinige_beschreibung)

    df_merged = df_merged[df_merged['ID'].notna() & (df_merged['ID'].astype(str).str.strip() != '')]
    df_merged['Ampel'] = df_merged.apply(status_farbe, axis=1)
    df_merged = df_merged[df_merged['Ampel'].isin(['GRUEN', 'GELB', 'ORANGE', 'ROT'])]
    df_merged['Ampel'] = pd.Categorical(df_merged['Ampel'], categories=['ROT', 'ORANGE', 'GELB', 'GRUEN'], ordered=True)
    df_merged = df_merged.sort_values('Ampel')

    df_merged.to_excel(export_path, index=False)
    wb = load_workbook(export_path)
    ws = wb.active
    apply_excel_formatting(ws, df_merged, export_path)

    if not ist_datei_offen(export_path) and export_path.exists():
        time.sleep(1)
        os.startfile(export_path)

if __name__ == "__main__":
    main()
