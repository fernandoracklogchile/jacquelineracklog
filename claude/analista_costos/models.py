"""Data models for analista-costos pipeline."""
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Literal, Optional


@dataclass
class ProjectRecord:
    """One row of source data — one xlsx file's worth of project info."""
    # Required (always derivable from folder name + path)
    mes: str
    nv_folder: str
    cliente: str
    producto_raw: str
    archivo_origen: Path

    # Optional (from inside the xlsx — None if not present)
    proyecto: Optional[str] = None
    nv_xlsx: Optional[str] = None
    vendedor: Optional[str] = None
    fecha_ingreso_nv: Optional[date] = None
    fecha_fabricacion_inicio: Optional[date] = None
    fecha_fabricacion_fin: Optional[date] = None
    cif: Optional[float] = None
    ga: Optional[float] = None
    costo_total: Optional[float] = None
    precio_venta_lista: Optional[float] = None
    precio_venta_vendedor: Optional[float] = None
    descuento_pct: Optional[float] = None
    ganancia_xlsx: Optional[float] = None


@dataclass
class Anomaly:
    """One data-quality finding to report."""
    severidad: Literal["ERROR", "WARN", "INFO"]
    tipo: str
    nv: str
    archivo: Path
    mensaje: str
    detalle: Optional[str] = None
