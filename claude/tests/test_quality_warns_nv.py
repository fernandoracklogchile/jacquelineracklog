from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026", nv_folder="1469", cliente="X", producto_raw="RS",
        archivo_origen=Path("/x/y.xlsx"),
        proyecto="X", nv_xlsx="1460",  # mismatch by default
        costo_total=100.0, precio_venta_vendedor=150.0, ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_nv_mismatch_detected():
    """Folder NV differs from xlsx internal NV."""
    rec = _rec(nv_folder="1469", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "NV_MISMATCH")
    assert a.severidad == "WARN"
    assert "1469" in a.mensaje and "1460" in a.mensaje


def test_no_nv_mismatch_when_equal():
    rec = _rec(nv_folder="1460", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "NV_MISMATCH" for a in findings)


def test_no_nv_mismatch_when_xlsx_nv_none():
    """If xlsx has no NV field, don't flag — there's nothing to compare."""
    rec = _rec(nv_folder="1460", nv_xlsx=None)
    findings = detect_anomalies([rec])
    assert all(a.tipo != "NV_MISMATCH" for a in findings)


def test_ganancia_diverge_detected():
    """Calculated ganancia (precio - costo) differs from xlsx ganancia by > 1 peso."""
    rec = _rec(
        nv_folder="1460", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=200.0,  # calc = 100
        ganancia_xlsx=120.0,                              # xlsx says 120
    )
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "GANANCIA_DIVERGE")
    assert a.severidad == "WARN"


def test_ganancia_diverge_within_tolerance_ok():
    """Difference under 1 peso is rounding noise, not an anomaly."""
    rec = _rec(
        nv_folder="1460", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=200.0,
        ganancia_xlsx=100.5,
    )
    findings = detect_anomalies([rec])
    assert all(a.tipo != "GANANCIA_DIVERGE" for a in findings)


def test_no_ganancia_check_when_xlsx_value_missing():
    rec = _rec(ganancia_xlsx=None, nv_folder="1460", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "GANANCIA_DIVERGE" for a in findings)
