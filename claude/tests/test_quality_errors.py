from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="X",
        producto_raw="RS",
        archivo_origen=Path("/x/y.xlsx"),
        proyecto="X",
        nv_xlsx="1460",
        costo_total=100.0,
        precio_venta_vendedor=150.0,
        ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_nv_ausente_when_folder_says_xxx():
    rec = _rec(nv_folder="XXX")
    anomalies = detect_anomalies([rec])
    types = [a.tipo for a in anomalies]
    assert "NV_AUSENTE" in types
    nv_anom = next(a for a in anomalies if a.tipo == "NV_AUSENTE")
    assert nv_anom.severidad == "ERROR"


def test_costo_faltante_when_costo_total_none():
    rec = _rec(costo_total=None)
    anomalies = detect_anomalies([rec])
    types = [a.tipo for a in anomalies]
    assert "COSTO_FALTANTE" in types
    a = next(x for x in anomalies if x.tipo == "COSTO_FALTANTE")
    assert a.severidad == "ERROR"


def test_no_anomalies_for_clean_record():
    """A clean record with matching NV, valid costo, valid precio should
    produce NO anomalies."""
    rec = _rec()
    anomalies = detect_anomalies([rec])
    # margen 0.33 > 0.10, NVs match, precio present → zero anomalies expected.
    assert anomalies == []
