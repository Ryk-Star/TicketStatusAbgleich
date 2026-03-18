import os
import shutil
from pathlib import Path

# 0. Neueste Exportdateien aus dem Download-Verzeichnis verschieben


def verschiebe_exports():
    # ⇨ Benutzer-Download-Ordner
    DOWNLOAD_DIR = str(Path.home() / "Downloads")
    ZIEL_DIR = r"C:/Users/pagwryk/OneDrive - PDAG/Projekte/TicketStatusAbgleich/Data"

    # ⇨ Suchmuster und neue Zielnamen
    dateimuster = {
        "export": "ca-export.xlsx",
        "ExportedData": "sx-export.xlsx"
    }

    # ⇨ Alle .xlsx-Dateien im Download-Ordner durchsuchen
    alle_dateien = list(Path(DOWNLOAD_DIR).glob("*.xlsx"))

    for prefix, zielname in dateimuster.items():
        # Nur passende Dateien finden
        passende_dateien = [f for f in alle_dateien if f.name.startswith(prefix)]
        if not passende_dateien:
            print(f"⚠️ Keine Datei mit Präfix '{prefix}' gefunden.")
            continue

        # Neueste passende Datei bestimmen
        neueste = max(passende_dateien, key=lambda f: f.stat().st_mtime)
        zielpfad = Path(ZIEL_DIR) / zielname

        # Datei verschieben (nicht kopieren!)
        try:
            shutil.move(str(neueste), str(zielpfad))
            print(f"✅ Verschoben: {neueste.name} → {zielpfad.name}")
        except FileNotFoundError as e:
            print(f"❌ Fehler beim Verschieben: {e}")

