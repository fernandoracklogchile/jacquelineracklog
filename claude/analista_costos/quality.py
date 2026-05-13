"""Detect data-quality anomalies in parsed ProjectRecords."""
from __future__ import annotations

from collections import defaultdict

from claude.analista_costos.builder import normalize_producto
from claude.analista_costos.models import Anomaly, ProjectRecord


def detect_anomalies(records: list[ProjectRecord]) -> list[Anomaly]:
    """Run all anomaly checks against the records and return findings."""
    out: list[Anomaly] = []
    for rec in records:
        out.extend(_check_record(rec))
    out.extend(_check_duplicates(records))
    return out


def _check_record(rec: ProjectRecord) -> list[Anomaly]:
    findings: list[Anomaly] = []

    # ERROR: NV ausente
    if rec.nv_folder.upper() == "XXX" or not rec.nv_folder.strip():
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="NV_AUSENTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Folder sin NV asignado: {rec.archivo_origen.parent.name}",
        ))

    # ERROR: Costo faltante
    if rec.costo_total is None:
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="COSTO_FALTANTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="No se encontró 'COSTO FINAL PROYECTO + CIF' en el xlsx",
        ))

    # WARN: NV mismatch
    if rec.nv_xlsx is not None and rec.nv_folder != "XXX":
        if str(rec.nv_xlsx).strip() != str(rec.nv_folder).strip():
            findings.append(Anomaly(
                severidad="WARN",
                tipo="NV_MISMATCH",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"NV difiere: folder={rec.nv_folder} xlsx={rec.nv_xlsx}",
            ))

    # WARN: Ganancia calculada diverge de la del xlsx
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.ganancia_xlsx is not None
    ):
        calc = rec.precio_venta_vendedor - rec.costo_total
        if abs(calc - rec.ganancia_xlsx) > 1.0:
            findings.append(Anomaly(
                severidad="WARN",
                tipo="GANANCIA_DIVERGE",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"Ganancia calc={calc:.2f} xlsx={rec.ganancia_xlsx:.2f}",
            ))

    # WARN: Producto no normalizado
    if normalize_producto(rec.producto_raw) == "OTRO":
        findings.append(Anomaly(
            severidad="WARN",
            tipo="PRODUCTO_NO_NORMALIZADO",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Producto '{rec.producto_raw}' no mapea a RS/AR/ACC",
        ))

    # WARN: Margen negativo
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.precio_venta_vendedor - rec.costo_total < 0
    ):
        findings.append(Anomaly(
            severidad="WARN",
            tipo="MARGEN_NEGATIVO",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Pérdida: costo={rec.costo_total:.2f} precio={rec.precio_venta_vendedor:.2f}",
        ))

    # INFO: Sin Precio Venta cargado
    if rec.costo_total is not None and rec.precio_venta_vendedor is None:
        findings.append(Anomaly(
            severidad="INFO",
            tipo="SIN_PRECIO_VENTA",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="Costo cargado pero Precio Venta vacío (Ganancia=0 por convención)",
        ))

    # INFO: Margen bajo (estrictamente entre 0 y 0.10)
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.precio_venta_vendedor > 0
    ):
        ganancia = rec.precio_venta_vendedor - rec.costo_total
        margen = ganancia / rec.precio_venta_vendedor
        if 0 < margen < 0.10:
            findings.append(Anomaly(
                severidad="INFO",
                tipo="MARGEN_BAJO",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"Margen bajo: {margen:.2%}",
            ))

    return findings


def _check_duplicates(records: list[ProjectRecord]) -> list[Anomaly]:
    """Flag folders that contain multiple xlsx with different costo_total."""
    by_folder: dict = defaultdict(list)
    for rec in records:
        by_folder[rec.archivo_origen.parent].append(rec)
    findings: list[Anomaly] = []
    for folder, recs in by_folder.items():
        if len(recs) > 1:
            costos = {r.costo_total for r in recs}
            if len(costos) > 1:
                files = ", ".join(r.archivo_origen.name for r in recs)
                findings.append(Anomaly(
                    severidad="WARN",
                    tipo="XLSX_DUPLICADO",
                    nv=recs[0].nv_folder,
                    archivo=folder,
                    mensaje=f"Folder con {len(recs)} xlsx con costos distintos: {files}",
                ))
    return findings
