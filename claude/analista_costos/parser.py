"""Parser: read a project xlsx and its folder context → ProjectRecord."""
import re
from dataclasses import dataclass
from pathlib import Path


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
