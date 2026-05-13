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

    return findings


def _check_duplicates(records: list[ProjectRecord]) -> list[Anomaly]:
    """Stub for now — implemented in T12."""
    return []
