from pathlib import Path
from datetime import datetime 
import time
import webview
import threading
import sys, logging, traceback
import io

from SQLExport import export_sx_from_sql
import json, os

import atexit
from pathlib import Path
import json, os

from scheduler import Scheduler
from SQLExport import export_sx_from_sql
# deine bestehenden Importe:
from ExcelAbgleich import generiere_html_abgleich
from ExportFileMove import verschiebe_exports
from helpers_sync import pairwise_move_if_ready, resolve_dirs

EXE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
os.chdir(EXE_DIR)

# erzwingt UTF-8 für die Standardausgabe (auch in der .exe). Damit funktionieren auch Emojis und Umlaute zuverlässig
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# Gemeinsamer Pfad zur HTML-Datei
html_path = Path("Data/status_abgleich.html").resolve()

LOGFILE = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).with_suffix('.log')
logging.basicConfig(filename=str(LOGFILE), level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")

def load_config():
    base_path = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
    cfg_path = base_path / "config.json"
    if cfg_path.exists():
        with open(cfg_path, "r", encoding="utf-8") as f:
            return json.load(f)
    print_safe(f"⚠️ config.json nicht gefunden unter {cfg_path}")
    return {}

def job_sql_export(cfg):
    # schreibt ExportedData.xlsx nur, wenn nicht vorhanden
    export_sx_from_sql(cfg, log=print_safe)

def job_pickup_and_render():
    # holt manuelle Exporte aus Downloads ab und rendert HTML
#    verschiebe_exports()
    generiere_html_abgleich(
        hide_columns=["Ampel"],  # falls du das standardmäßig ausblendest
        # ggf. weitere Parameter wie rename/reorder …
    )

def show_fatal(msg: str):
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk(); root.withdraw()
        messagebox.showerror("Ticket-Abgleich", msg)
    except Exception:
        pass
    finally:
        raise SystemExit(1)

def print_safe(*args, **kwargs):
    try:
        print(*args, **kwargs)
    except Exception:
        pass

def files_ready_in_data(cfg) -> bool:
    _, data = resolve_dirs(cfg)
    return (data / "sx-export.xlsx").exists() and (data / "ca-export.xlsx").exists()

# Orchestrator
def sync_and_render(cfg):
    # 1) sicherstellen, dass ExportedData.xlsx im Download existiert (schreibt nur, wenn fehlt)

    try:
        export_sx_from_sql(cfg, log=print_safe)
    except Exception as e:
        print_safe(f"[WARN] SQL-Export: {e}")

    # 2) beide Dateien nur im Paar verschieben
    moved = pairwise_move_if_ready(cfg, log=print_safe)

    # 3) rendern nur, wenn beide im Data liegen
    if files_ready_in_data(cfg):
        generiere_html_abgleich(
            hide_columns=["Ampel", "Deep Link"],
            rename_columns={"Alternativ Antragstellende": "Benutzer"},
            reorder_columns=[
                "ID", "Incident_ca", "Status_ca", "Status_sx", "group_ca", "Besitzendes Team", "assignee_ca", "Besitzende",
                "Erstellt am", "Last_modified", "Antragstellende", "Benutzer", "Beschreibung"]
        )
        print_safe("[OK] Render: HTML aktualisiert")
    else:
        print_safe("[Info] Render übersprungen (Dateipaar nicht komplett)")

def autorefresh(window, interval=300):

    while True:
        try:
            generiere_html_abgleich(
                hide_columns=["Ampel", "Deep Link"],
                rename_columns={"Alternativ Antragstellende": "Benutzer"},
                reorder_columns=[
                    "ID", "Incident_ca", "Status_ca", "Status_sx", "group_ca", "Besitzendes Team", "assignee_ca", "Besitzende",
                    "Erstellt am", "Last_modified", "Antragstellende", "Benutzer", "Beschreibung"]
            )
            # Sicherstellen, dass Datei fertig geschrieben ist
            for _ in range(10):
                if html_path.exists() and html_path.stat().st_size > 0:
                    break
                time.sleep(0.1)
            else:
                print_safe("⚠️ HTML-Datei wurde nicht rechtzeitig gefunden oder ist leer.")
                continue

            html_content = html_path.read_text(encoding="utf-8")
            print_safe("[VIEWER] Lade aktualisierten Inhalt direkt in Fenster.")
            window.load_html(html_content)

        except Exception as e:
            print_safe(f"❌ Fehler beim Aktualisieren: {e}")

        time.sleep(interval)

def main():
    cfg = load_config()

    # ---- Scheduler: EIN Job, der alles orchestriert ----
    sched = Scheduler(log=print_safe)


    # Intervall aus config (Default 3 Min)
    interval = int(cfg.get("interval_minutes", {}).get("sync_and_render", 3)) * 60

    # Lesbar ohne lambda
    def job_sync_and_render():
        sync_and_render(cfg)   # macht: SQL-Freshness -> pairwise_move_if_ready -> render

    sched.add_job(job_sync_and_render, every_seconds=interval, name="Sync+Render")

    # Scheduler starten und beim Beenden sauber stoppen
    sched.start_all()
    atexit.register(sched.stop_all)
    print_safe(f"[Scheduler] gestartet: Sync+Render alle {interval//60} min")

    # ---- Einmal direkt beim Start (optional, damit UI schnell da ist) ----
    job_sync_and_render()

    # ---- HTML laden und Fenster öffnen ----
    for _ in range(20):
        if html_path.exists() and html_path.stat().st_size > 0:
            break
        time.sleep(0.1)
    else:
        print_safe("❌ HTML-Datei konnte nicht geladen werden.")
        sys.exit(1)

    html_content = html_path.read_text(encoding="utf-8")
    print_safe("[START] Lade Vorschau mit Direktinhalt aus Datei")
    window = webview.create_window("Ticketstatus-Vorschau", html=html_content, width=1920, height=1080)

    # automatisches Reload der Webview
    threading.Thread(target=autorefresh, args=(window,), daemon=True).start()

    # ---- GUI starten (Mainloop) ----
    webview.start()


if __name__ == '__main__':
    try:
        main()
    except SystemExit:
        raise SystemExit(1)
    except Exception as e:
        logging.exception("Unerwarteter Fehler beim Start")
        tb = "".join(traceback.format_exception(e))
        show_fatal(f"Unerwarteter Fehler:\n{e}\n\nDetails in Log:\n{LOGFILE}")

