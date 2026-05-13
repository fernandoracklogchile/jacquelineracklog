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


def build_row(rec: ProjectRecord) -> dict:
    """Convert a single ProjectRecord into a flat dict with the 13
    master columns."""
    precio = rec.precio_venta_vendedor
    costo = rec.costo_total or 0.0
    if precio is not None:
        ganancia = precio - costo
        margen = ganancia / precio if precio > 0 else ""
        estado = "Facturado"
    else:
        ganancia = 0
        margen = ""
        estado = "Pendiente venta"

    return {
        "Mes": rec.mes,
        "Proyecto": rec.proyecto or rec.cliente,
        "Cliente": rec.cliente,
        "Producto": normalize_producto(rec.producto_raw),
        "NV": rec.nv_folder,
        "Vendedor": rec.vendedor or "",
        "Costo total": rec.costo_total,
        "Precio venta": rec.precio_venta_vendedor,
        "Descuento (%)": rec.descuento_pct if rec.descuento_pct is not None else "",
        "Ganancia": ganancia,
        "Margen %": margen,
        "Estado": estado,
        "Archivo origen": str(rec.archivo_origen),
    }


_MASTER_COLUMNS = [
    "Mes", "Proyecto", "Cliente", "Producto", "NV", "Vendedor",
    "Costo total", "Precio venta", "Descuento (%)", "Ganancia",
    "Margen %", "Estado", "Archivo origen",
]


def _mes_sort_key(mes: str) -> int:
    try:
        return _MES_ORDER.index(mes)
    except ValueError:
        return 999  # unknown months sort to the end


def _nv_sort_key(nv: str):
    """Sort numeric NVs first (ascending), then non-numeric alphabetically."""
    try:
        return (0, int(nv))
    except (ValueError, TypeError):
        return (1, str(nv))


def build_maestra(records: list[ProjectRecord]) -> pd.DataFrame:
    """Build the 13-column master DataFrame from parsed records.

    Always returns a DataFrame with the canonical columns even if empty,
    sorted by Mes (cronological) then by NV (numeric first)."""
    rows = [build_row(r) for r in records]
    df = pd.DataFrame(rows, columns=_MASTER_COLUMNS)
    if df.empty:
        return df
    df["_mes_sort"] = df["Mes"].map(_mes_sort_key)
    df["_nv_sort"] = df["NV"].map(_nv_sort_key)
    df = df.sort_values(by=["_mes_sort", "_nv_sort"]).reset_index(drop=True)
    df = df.drop(columns=["_mes_sort", "_nv_sort"])
    return df
