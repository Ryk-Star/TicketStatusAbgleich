import os
import shutil
import time
import sys
from pathlib import Path


def print_safe(*args, **kwargs):
    try:
        print(*args, **kwargs)
    except Exception:
        pass

def verschiebe_exports():
    DOWNLOAD_DIR = Path.home() / "Downloads"
    
    # ⇨ Zielverzeichnis relativ zur ausführbaren Datei (auch im .exe-Kontext gültig)
    if getattr(sys, 'frozen', False):
        BASE_DIR = Path(sys._MEIPASS)  # nur gültig bei PyInstaller
        ZIEL_DIR = Path(sys.executable).parent / "Data"
    else:
        ZIEL_DIR = Path(__file__).parent / "Data"

    ZIEL_DIR.mkdir(parents=True, exist_ok=True)

    dateimuster = {
        "export": "ca-export.xlsx",
        "ExportedData": "sx-export.xlsx"
    }

    alle_dateien = list(DOWNLOAD_DIR.glob("*.xlsx"))

    for prefix, zielname in dateimuster.items():
        passende_dateien = [f for f in alle_dateien if f.name.startswith(prefix)]
        if not passende_dateien:
            print_safe(f"⚠️ Keine Datei mit Präfix '{prefix}' gefunden.")
            continue

        neueste = max(passende_dateien, key=lambda f: f.stat().st_mtime)
        zielpfad = ZIEL_DIR / zielname

        # Warte bis Datei nicht mehr gesperrt ist (z. B. von Excel)
        for _ in range(10):
            try:
                with open(neueste, "rb") as f:
                    f.read(1)  # Lesetest
                break
            except (OSError, PermissionError):
                time.sleep(0.5)
        else:
            print_safe(f"❌ Datei {neueste.name} ist gesperrt. Vorgang abgebrochen.")
            continue

        try:
            shutil.copy2(neueste, zielpfad)
            os.remove(neueste)
            print_safe(f"✅ Verschoben (kopiert + gelöscht): {neueste.name} → {zielpfad.name}")
        except Exception as e:
            print_safe(f"[NOK] Fehler beim Verschieben: {e}")