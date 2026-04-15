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
from ExcelAbgleich import generiere_html_abgleich, generiere_html_abgleich_requests 
from ExportFileMove import verschiebe_exports
from helpers_sync import pairwise_move_if_ready, resolve_dirs

EXE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
os.chdir(EXE_DIR)

DATA_DIR = EXE_DIR / "Data"
INCIDENT_HTML = DATA_DIR / "status_abgleich.html"
REQUESTS_HTML = DATA_DIR / "status_abgleich_requests.html"
VIEWER_INDEX = DATA_DIR / "viewer_index.html"

AKTIVE_ANSICHT = "incident"
ACTIVE_VIEW_FILE = DATA_DIR / "active_view.txt"

COMMON_RENDER_KWARGS = {
    "hide_columns": ["Ampel", "Deep Link"],
    "rename_columns": {"Alternativ Antragstellende": "Benutzer"},
    "reorder_columns": [
        "ID", "Incident_ca", "Status_ca", "Status_sx", "group_ca", "Besitzendes Team", "assignee_ca", "Besitzende",
        "Erstellt am", "Last_modified", "Antragstellende", "Benutzer", "Beschreibung"
    ]
}

# erzwingt UTF-8 für die Standardausgabe (auch in der .exe). Damit funktionieren auch Emojis und Umlaute zuverlässig
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# Gemeinsamer Pfad zur HTML-Datei
viewer_path = VIEWER_INDEX.resolve()


LOGFILE = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).with_suffix('.log')
logging.basicConfig(filename=str(LOGFILE), level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s")

'''
def lese_aktive_ansicht():
    if ACTIVE_VIEW_FILE.exists():
        wert = ACTIVE_VIEW_FILE.read_text(encoding="utf-8").strip().lower()
        if wert in ("incident", "request"):
            return wert
    return "incident"

def schreibe_aktive_ansicht(wert: str):
    if wert not in ("incident", "request"):
        wert = "incident"
    ACTIVE_VIEW_FILE.write_text(wert, encoding="utf-8")
'''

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

def schreibe_viewer_index(data_dir):
    html = """<!DOCTYPE html>
<html lang="de">
<head>
  <meta charset="utf-8">
  <title>Ticketstatus Abgleich</title>
  <style>
    body {
      margin: 0;
      font-family: Arial, sans-serif;
      background: #f5f6f8;
    }
    .topbar {
      display: flex;
      align-items: center;
      gap: 12px;
      padding: 10px 16px;
      background: #1f4e79;
      color: white;
      font-size: 14px;
    }
    .topbar label {
      font-weight: bold;
    }
    .topbar select {
      padding: 4px 8px;
      font-size: 14px;
    }
    iframe {
      width: 100%;
      height: calc(100vh - 52px);
      border: none;
      background: white;
    }
  </style>
</head>
<body>
  <div class="topbar">
    <label for="ansicht">Ansicht:</label>
    <select id="ansicht" onchange="wechselAnsicht()">
      <option value="status_abgleich.html">Störungen</option>
      <option value="status_abgleich_requests.html">Bestellungen</option>
    </select>
  </div>

  <iframe id="contentFrame"></iframe>

  <script>
    function aktuelleAnsicht() {
      return localStorage.getItem("ticketstatus_ansicht") || "status_abgleich.html";
    }

    function ladeAnsicht(datei) {
      const ts = new Date().getTime();
      document.getElementById("contentFrame").src = datei + "?v=" + ts;
    }

    function wechselAnsicht() {
      const auswahl = document.getElementById("ansicht").value;
      localStorage.setItem("ticketstatus_ansicht", auswahl);
      ladeAnsicht(auswahl);
    }

    window.onload = function() {
      const ansicht = aktuelleAnsicht();
      document.getElementById("ansicht").value = ansicht;
      ladeAnsicht(ansicht);
    };
  </script>
</body>
</html>
"""
    (data_dir / "viewer_index.html").write_text(html, encoding="utf-8")


def warte_auf_datei(path: Path, versuche: int = 20, delay: float = 0.1) -> bool:
    for _ in range(versuche):
        if path.exists() and path.stat().st_size > 0:
            return True
        time.sleep(delay)
    else:
        print_safe("⚠️ HTML-Datei wurde nicht rechtzeitig gefunden oder ist leer.")

    return False


def erstelle_window():
    if not warte_auf_datei(VIEWER_INDEX):
        print_safe("❌ viewer_index.html konnte nicht geladen werden.")
        sys.exit(1)

    return webview.create_window(
        "Ticketstatus-Vorschau",
        VIEWER_INDEX.as_uri(),
        width=1920,
        height=1080
    )


def aktualisiere_abgleiche():
    print_safe("[Render] Erzeuge Incident- und Request-HTML ...")
    generiere_html_abgleich(**COMMON_RENDER_KWARGS)
    generiere_html_abgleich_requests(**COMMON_RENDER_KWARGS)
    schreibe_viewer_index(DATA_DIR)
    print_safe("[Render] Viewer-Index aktualisiert")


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
    try:
        export_sx_from_sql(cfg, log=print_safe)
    except Exception as e:
        print_safe(f"[WARN] SQL-Export: {e}")

    try:
        pairwise_move_if_ready(cfg, log=print_safe)
    except Exception as e:
        print_safe(f"[WARN] Pairwise-Move: {e}")

    if files_ready_in_data(cfg):
        aktualisiere_abgleiche()
        print_safe("[OK] Render: HTML aktualisiert")
    else:
        print_safe("[Info] Render übersprungen (Dateipaar nicht komplett)")


def lade_viewer_in_window(window):
    if not warte_auf_datei(VIEWER_INDEX):
        print_safe("⚠️ viewer_index.html wurde nicht rechtzeitig gefunden oder ist leer.")
        return False

    print_safe("[VIEWER] Lade viewer_index.html neu.")
    window.load_url(VIEWER_INDEX.as_uri())
    return True


def autorefresh(window, interval=300):
    while True:
        try:
            aktualisiere_abgleiche()
            print_safe("[Viewer] HTML-Dateien aktualisiert.")
            window.load_url(VIEWER_INDEX.as_uri())
        except Exception as e:
            print_safe(f"❌ Fehler beim Aktualisieren: {e}")

        time.sleep(interval)


def main():
    cfg = load_config()

    sched = Scheduler(log=print_safe)
    interval = int(cfg.get("interval_minutes", {}).get("sync_and_render", 3)) * 60

    def job_sync_and_render():
        sync_and_render(cfg)

    sched.add_job(job_sync_and_render, every_seconds=interval, name="Sync+Render")
    sched.start_all()
    atexit.register(sched.stop_all)

    print_safe(f"[Scheduler] gestartet: Sync+Render alle {interval//60} min")

    job_sync_and_render()

    window = erstelle_window()
    threading.Thread(target=autorefresh, args=(window, interval), daemon=True).start()

    webview.start()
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

