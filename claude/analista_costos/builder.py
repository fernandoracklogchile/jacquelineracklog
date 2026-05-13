"""Builder: transform parsed records into the master DataFrame."""
from __future__ import annotations

import pandas as pd

from claude.analista_costos.models import ProjectRecord


# Months in order — drives sorting of the consolidated sheet
_MES_ORDER = [
    "ENERO 2026", "FEBRERO 2026", "MARZO 2026", "ABRIL 2026",
    "MAYO 2026", "JUNIO 2026", "JULIO 2026", "AGOSTO 2026",
    "SEPTIEMBRE 2026", "OCTUBRE 2026", "NOVIEMBRE 2026", "DICIEMBRE 2026",
]


def normalize_producto(raw: str) -> str:
    """Normalize a producto string from the folder name to a clean code.

    Mapping rules:
    - RS / AR / ACC pass through unchanged
    - 'ALT <code>' → '<code>' (alternative versions of the same product)
    - Compound codes like RS-AR are preserved
    - Anything else → 'OTRO' (quality.py will flag)
    """
    if raw is None:
        return "OTRO"
    s = raw.strip().upper()
    if s in {"RS", "AR", "ACC"}:
        return s
    if s.startswith("ALT "):
        rest = s[4:].strip()
        if rest in {"RS", "AR", "ACC"}:
            return rest
    # Compound codes like "RS-AR" — keep if all parts are canonical
    if "-" in s:
        parts = [p.strip() for p in s.split("-")]
        if all(p in {"RS", "AR", "ACC"} for p in parts):
            return "-".join(parts)
    return "OTRO"
