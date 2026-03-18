# helpers_sync.py
from __future__ import annotations
import os, time, shutil
from pathlib import Path
from typing import Tuple

def _is_unlocked(p: Path) -> bool:
    if not p.exists():
        return False
    try:
        with open(p, "rb"):
            return True
    except Exception:
        return False

def resolve_dirs(cfg) -> Tuple[Path, Path]:
    dl = Path(os.path.expandvars(cfg.get("download_dir", str(Path.home() / "Downloads"))))
    data_dir_cfg = cfg.get("data_dir", "")
    if data_dir_cfg:
        data = Path(os.path.expandvars(data_dir_cfg))
    else:
        import sys
        base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
        data = base / "Data"
    data.mkdir(parents=True, exist_ok=True)
    dl.mkdir(parents=True, exist_ok=True)
    return dl, data

def pairwise_move_if_ready(cfg, log=print) -> bool:
    """
    Holt **beide** Exporte *gleichzeitig* aus Downloads und legt sie im Data-Ordner ab:
      ExportedData.xlsx  →  sx-export.xlsx
      export.xlsx        →  ca-export.xlsx
    Nur wenn beide vorhanden & nicht gesperrt. Gibt True zurück, wenn verschoben.
    """
    dl, data = resolve_dirs(cfg)
    sx_name = cfg.get("sx_export_filename", "ExportedData.xlsx")
    ca_name = cfg.get("ca_export_filename", "export.xlsx")

    sx_dl = dl / sx_name
    ca_dl = dl / ca_name

    if not (sx_dl.exists() and ca_dl.exists()):
        log(f"[Info] Pairing: noch nicht komplett (sx={sx_dl.exists()}, ca={ca_dl.exists()})")
        return False

    # kleine Retry-Schleife bei Locks (Excel/OneDrive)
    for _ in range(3):
        if _is_unlocked(sx_dl) and _is_unlocked(ca_dl):
            break
        log("[Info] Pairing: Dateien gesperrt, retry in 2s …")
        time.sleep(2)
    else:
        log("[WARN] Pairing: weiterhin gesperrt – überspringe Zyklus")
        return False

    sx_dst = data / "sx-export.xlsx"
    ca_dst = data / "ca-export.xlsx"
    tmp_sx = sx_dst.with_suffix(".xlsx.part")
    tmp_ca = ca_dst.with_suffix(".xlsx.part")

    shutil.move(str(sx_dl), str(tmp_sx))
    shutil.move(str(ca_dl), str(tmp_ca))

    os.replace(tmp_sx, sx_dst)
    os.replace(tmp_ca, ca_dst)

    log(f"[OK] Pairing: {sx_dst.name} & {ca_dst.name} aktualisiert")
    return True
