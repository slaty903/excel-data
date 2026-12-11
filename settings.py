# -*- coding: utf-8 -*-
"""Small JSON settings store.

Keys: app_logo_path (home page), proforma_logo_path (Excel/PDF output),
notes (proforma footer part 1) and notes2 (proforma footer part 2).
The old single "logo_path" key is migrated to both logo fields on load.
"""
import json
from pathlib import Path

from db import default_db_path

DEFAULT_NOTES = (
    "باتوجه به نوسانات بازار قیمت ها به صورت روزانه میباشد\n"
    "متراژ کابل و داکت و ... بصورت پیش فرض میباشد؛ در صورت اضافه شدن "
    "با مبلغ واحد اضافه می گردد."
)

# Footer part 2 is optional and starts empty.
DEFAULT_NOTES2 = ""


def _path():
    return Path(default_db_path()).parent / "settings.json"


def load():
    cfg = {"app_logo_path": "", "proforma_logo_path": "",
           "notes": DEFAULT_NOTES, "notes2": DEFAULT_NOTES2}
    try:
        stored = json.loads(_path().read_text(encoding="utf-8"))
    except Exception:
        stored = {}
    # Backward migration: one old logo applied to both places.
    old_logo = stored.pop("logo_path", "")
    cfg.update(stored)
    if old_logo:
        cfg["app_logo_path"] = cfg.get("app_logo_path") or old_logo
        cfg["proforma_logo_path"] = cfg.get("proforma_logo_path") or old_logo
    return cfg


def save(cfg):
    p = _path()
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2),
                 encoding="utf-8")
