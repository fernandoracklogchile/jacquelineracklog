"""Parser: read a project xlsx and its folder context → ProjectRecord."""
import re
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from claude.analista_costos.models import ProjectRecord


@dataclass
class FolderInfo:
    mes: str
    nv_folder: str
    cliente: str
    producto_raw: str


_FOLDER_RE = re.compile(
    r"^NV\s+(?P<nv>\d+|XXX)\s*-\s*(?P<cliente>[^(]+?)\s*\((?P<producto>[^)]+)\)"
)


def parse_folder_info(xlsx_path: Path) -> FolderInfo:
    """Extract mes/NV/cliente/producto from the path to a project xlsx.

    Expects layout: .../COSTO PROYECTOS 2026/<N>. <MES YYYY>/NV <num> - <CLIENTE> (<PROD>)/<file>.xlsx
    """
    folder = xlsx_path.parent.name
    month_folder = xlsx_path.parent.parent.name

    # Mes: strip leading "N. "
    m = re.match(r"^\d+\.\s*(.+)$", month_folder)
    if not m:
        raise ValueError(f"No se pudo parsear el mes del folder: {month_folder!r}")
    mes = m.group(1).strip()

    fm = _FOLDER_RE.match(folder)
    if not fm:
        raise ValueError(f"No se pudo parsear el folder de proyecto: {folder!r}")

    return FolderInfo(
        mes=mes,
        nv_folder=fm.group("nv"),
        cliente=fm.group("cliente").strip(),
        producto_raw=fm.group("producto").strip(),
    )


_LABEL_COSTO = "COSTO FINAL PROYECTO + CIF"
_LABEL_PRECIO_LISTA = "PRECIO VENTA (SIN DESCUENTO)"
_LABEL_PRECIO_VENDEDOR = "PRECIO VENTA VENDEDOR"
_LABEL_GANANCIA = "GANANCIA"
_LABEL_PROYECTO = "Proyecto:"
_LABEL_NV = "Nv:"
_LABEL_VENDEDOR = "Vendedor:"
_LABEL_CIF = "CIF:"
_LABEL_GA = "G.A"


def _find_label_value(ws, label: str, min_numeric: float = 0.0):
    """Find a cell whose stripped string starts with `label`, then return
    the first numeric value in the same row whose magnitude exceeds
    `min_numeric`. Returns None if not found."""
    label_upper = label.upper()
    for row in ws.iter_rows(values_only=True):
        for j, cell in enumerate(row):
            if cell is None:
                continue
            s = str(cell).strip().upper()
            if s.startswith(label_upper):
                for v in row[j + 1:]:
                    if isinstance(v, (int, float)) and abs(v) > min_numeric:
                        return float(v)
                return None
    return None


def _find_label_string(ws, label: str):
    """Like _find_label_value but returns the first non-empty cell value
    (string or number) after the label cell on the same row."""
    label_upper = label.upper()
    for row in ws.iter_rows(values_only=True):
        for j, cell in enumerate(row):
            if cell is None:
                continue
            s = str(cell).strip().upper()
            if s.startswith(label_upper):
                for v in row[j + 1:]:
                    if v not in (None, ""):
                        return v
                return None
    return None


def _normalize_str(s) -> str | None:
    """Trim and collapse internal whitespace (tabs, repeated spaces)."""
    if s is None:
        return None
    return re.sub(r"\s+", " ", str(s)).strip()


def extract_xlsx_summary(xlsx_path: Path) -> dict:
    """Read the COSTO PROY sheet of a project xlsx and return a dict of
    economic fields. Missing fields are None (not exceptions)."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if "COSTO PROY" not in wb.sheetnames:
        raise ValueError(f"El xlsx no tiene hoja 'COSTO PROY': {xlsx_path}")
    ws = wb["COSTO PROY"]

    proyecto_raw = _find_label_string(ws, _LABEL_PROYECTO)
    nv_raw = _find_label_string(ws, _LABEL_NV)
    vendedor_raw = _find_label_string(ws, _LABEL_VENDEDOR)

    return {
        "proyecto": _normalize_str(proyecto_raw) if proyecto_raw is not None else None,
        "nv_xlsx": str(nv_raw).strip() if nv_raw is not None else None,
        "vendedor": str(vendedor_raw).strip() if vendedor_raw is not None else None,
        "cif": _find_label_value(ws, _LABEL_CIF),
        "ga": _find_label_value(ws, _LABEL_GA),
        "costo_total": _find_label_value(ws, _LABEL_COSTO, min_numeric=1000.0),
        "precio_venta_lista": _find_label_value(ws, _LABEL_PRECIO_LISTA, min_numeric=1000.0),
        "precio_venta_vendedor": _find_label_value(ws, _LABEL_PRECIO_VENDEDOR, min_numeric=1000.0),
        "ganancia_xlsx": _find_label_value(ws, _LABEL_GANANCIA, min_numeric=-1e12),
    }


def parse_project_xlsx(path: Path) -> ProjectRecord:
    """Parse a project xlsx given its full path. Combines folder info
    + xlsx summary into a ProjectRecord. Raises if folder layout is
    unparseable or COSTO PROY sheet missing."""
    folder = parse_folder_info(path)
    summary = extract_xlsx_summary(path)
    return ProjectRecord(
        mes=folder.mes,
        nv_folder=folder.nv_folder,
        cliente=folder.cliente,
        producto_raw=folder.producto_raw,
        archivo_origen=path,
        proyecto=summary["proyecto"],
        nv_xlsx=summary["nv_xlsx"],
        vendedor=summary["vendedor"],
        cif=summary["cif"],
        ga=summary["ga"],
        costo_total=summary["costo_total"],
        precio_venta_lista=summary["precio_venta_lista"],
        precio_venta_vendedor=summary["precio_venta_vendedor"],
        ganancia_xlsx=summary["ganancia_xlsx"],
    )
