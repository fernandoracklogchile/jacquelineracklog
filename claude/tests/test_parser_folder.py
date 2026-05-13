from pathlib import Path
import pytest

from claude.analista_costos.parser import parse_folder_info, FolderInfo


def test_parses_canonical_folder():
    p = Path("/some/COSTO PROYECTOS 2026/1. ENERO 2026/NV 1460 - KAYA UNITE (ALT RS)/file.xlsx")
    info = parse_folder_info(p)
    assert info.mes == "ENERO 2026"
    assert info.nv_folder == "1460"
    assert info.cliente == "KAYA UNITE"
    assert info.producto_raw == "ALT RS"


def test_parses_folder_with_compound_cliente():
    p = Path("/x/2. FEBRERO 2026/NV 1476 - JPC SPA (RS) - EXTRA FPG/y.xlsx")
    info = parse_folder_info(p)
    assert info.mes == "FEBRERO 2026"
    assert info.nv_folder == "1476"
    # Cliente is what's between first " - " and first " (": "JPC SPA"
    assert info.cliente == "JPC SPA"
    assert info.producto_raw == "RS"


def test_parses_folder_without_nv():
    p = Path("/x/2. FEBRERO 2026/NV XXX - EPIROC (PILAR)/y.xlsx")
    info = parse_folder_info(p)
    assert info.nv_folder == "XXX"
    assert info.cliente == "EPIROC"
    assert info.producto_raw == "PILAR"


def test_raises_on_unparseable_folder():
    p = Path("/x/2. FEBRERO 2026/RANDOM FOLDER NAME/y.xlsx")
    with pytest.raises(ValueError, match="No se pudo parsear"):
        parse_folder_info(p)
