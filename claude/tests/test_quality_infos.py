from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026", nv_folder="1460", cliente="X", producto_raw="RS",
        archivo_origen=Path("/x/foo/y.xlsx"),
        proyecto="X", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=150.0, ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_sin_precio_venta_info():
    rec = _rec(precio_venta_vendedor=None, ganancia_xlsx=None)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "SIN_PRECIO_VENTA")
    assert a.severidad == "INFO"


def test_margen_bajo_threshold():
    """Margen estrictamente entre 0 y 0.10 → INFO MARGEN_BAJO."""
    # margen = (105 - 100) / 105 = 0.0476 → bajo
    rec = _rec(costo_total=100.0, precio_venta_vendedor=105.0, ganancia_xlsx=5.0)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "MARGEN_BAJO")
    assert a.severidad == "INFO"


def test_margen_exact_threshold_not_low():
    """Margen exactly 0.10 should NOT trigger MARGEN_BAJO."""
    # ganancia / precio = 10 / 100 = 0.10 → NOT low (strict <)
    rec = _rec(costo_total=90.0, precio_venta_vendedor=100.0, ganancia_xlsx=10.0)
    findings = detect_anomalies([rec])
    assert all(a.tipo != "MARGEN_BAJO" for a in findings)


def test_margen_negativo_not_also_margen_bajo():
    """A negative margin is MARGEN_NEGATIVO, not MARGEN_BAJO."""
    rec = _rec(costo_total=200.0, precio_venta_vendedor=150.0, ganancia_xlsx=-50.0)
    findings = detect_anomalies([rec])
    types = {a.tipo for a in findings}
    assert "MARGEN_NEGATIVO" in types
    assert "MARGEN_BAJO" not in types
