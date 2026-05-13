from pathlib import Path

import pytest

from claude.analista_costos.builder import build_row
from claude.analista_costos.models import ProjectRecord


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("/x/foo.xlsx"),
        proyecto="KAYA UNITE",
        nv_xlsx="1460",
        vendedor="MB",
        costo_total=34_579_424.65,
        precio_venta_vendedor=41_556_924.0,
        ganancia_xlsx=6_977_499.35,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_row_has_all_13_columns():
    row = build_row(_rec())
    expected = {
        "Mes", "Proyecto", "Cliente", "Producto", "NV", "Vendedor",
        "Costo total", "Precio venta", "Descuento (%)", "Ganancia",
        "Margen %", "Estado", "Archivo origen",
    }
    assert set(row.keys()) == expected


def test_ganancia_calculated_from_precio_minus_costo():
    row = build_row(_rec(costo_total=100.0, precio_venta_vendedor=150.0))
    assert row["Ganancia"] == pytest.approx(50.0)


def test_ganancia_zero_when_no_precio():
    row = build_row(_rec(precio_venta_vendedor=None))
    assert row["Ganancia"] == 0
    assert row["Estado"] == "Pendiente venta"


def test_estado_facturado_when_precio_present():
    row = build_row(_rec())
    assert row["Estado"] == "Facturado"


def test_margen_as_decimal():
    row = build_row(_rec(costo_total=80.0, precio_venta_vendedor=100.0))
    # ganancia=20, margen=20/100=0.20
    assert row["Margen %"] == pytest.approx(0.20)


def test_margen_empty_when_no_precio():
    row = build_row(_rec(precio_venta_vendedor=None))
    assert row["Margen %"] == ""


def test_producto_normalized():
    row = build_row(_rec(producto_raw="ALT RS"))
    assert row["Producto"] == "RS"


def test_nv_from_folder_not_xlsx():
    """NV column always comes from the folder name (not xlsx internal)."""
    row = build_row(_rec(nv_folder="1469", nv_xlsx="1460"))
    assert row["NV"] == "1469"


def test_archivo_origen_relative():
    row = build_row(_rec(archivo_origen=Path("/x/y/z.xlsx")))
    # Stored as string, full path or just name — let's use just file name + parent
    assert "z.xlsx" in row["Archivo origen"]
