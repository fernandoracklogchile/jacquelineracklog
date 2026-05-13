from pathlib import Path
import pytest

from claude.analista_costos.parser import parse_project_xlsx


def test_parses_complete_project(folder_canonical):
    """folder_canonical is a fixture placing canonical_xlsx in a
    properly-named folder under .../1. ENERO 2026/NV 1460 - KAYA UNITE (ALT RS)/"""
    rec = parse_project_xlsx(folder_canonical)
    assert rec.mes == "ENERO 2026"
    assert rec.nv_folder == "1460"
    assert rec.cliente == "KAYA UNITE"
    assert rec.producto_raw == "ALT RS"
    assert rec.proyecto == "KAYA UNITE"
    assert rec.nv_xlsx == "1460"
    assert rec.costo_total == pytest.approx(34_579_424.65)
    assert rec.precio_venta_vendedor == pytest.approx(41_556_924.0)
    assert rec.ganancia_xlsx == pytest.approx(6_977_499.35)
    assert rec.archivo_origen == folder_canonical
