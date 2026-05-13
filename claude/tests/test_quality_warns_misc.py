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


def test_xlsx_duplicado_when_same_folder_different_cost():
    """Two xlsx in the same folder with different costo_total → duplicate WARN."""
    folder = Path("/x/foo")
    r1 = _rec(archivo_origen=folder / "a.xlsx", costo_total=100.0)
    r2 = _rec(archivo_origen=folder / "b.xlsx", costo_total=200.0)
    findings = detect_anomalies([r1, r2])
    dups = [a for a in findings if a.tipo == "XLSX_DUPLICADO"]
    assert len(dups) >= 1
    assert dups[0].severidad == "WARN"


def test_no_duplicate_when_single_xlsx_in_folder():
    folder = Path("/x/foo")
    r1 = _rec(archivo_origen=folder / "a.xlsx")
    findings = detect_anomalies([r1])
    assert all(a.tipo != "XLSX_DUPLICADO" for a in findings)


def test_producto_no_normalizado():
    """Folder producto that doesn't map to RS/AR/ACC."""
    rec = _rec(producto_raw="PORTABOBINAS")
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "PRODUCTO_NO_NORMALIZADO")
    assert a.severidad == "WARN"
    assert "PORTABOBINAS" in a.mensaje


def test_producto_normalized_no_anomaly():
    rec = _rec(producto_raw="ALT RS")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "PRODUCTO_NO_NORMALIZADO" for a in findings)


def test_margen_negativo():
    """Ganancia < 0 → WARN MARGEN_NEGATIVO."""
    rec = _rec(costo_total=200.0, precio_venta_vendedor=150.0, ganancia_xlsx=-50.0)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "MARGEN_NEGATIVO")
    assert a.severidad == "WARN"


def test_no_margen_negativo_when_positive():
    rec = _rec()
    findings = detect_anomalies([rec])
    assert all(a.tipo != "MARGEN_NEGATIVO" for a in findings)
