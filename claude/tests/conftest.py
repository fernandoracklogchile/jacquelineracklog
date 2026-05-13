"""Pytest fixtures: programmatic xlsx generators for parser tests.

These avoid coupling tests to the real data files. Each fixture writes a
temporary xlsx with a `COSTO PROY` sheet containing the marker labels and
values the parser looks for.
"""
from pathlib import Path

import openpyxl
import pytest


def _build_costo_proy_xlsx(
    path: Path,
    *,
    proyecto: str = "TEST PROYECTO",
    nv: str | int = 9999,
    cif: float = 10000.0,
    ga: float = 5000.0,
    costo_final: float | None = 1_000_000.0,
    precio_lista: float | None = 2_000_000.0,
    precio_vendedor: float | None = 1_500_000.0,
    ganancia: float | None = 500_000.0,
    vendedor: str | None = "MB",
) -> Path:
    """Build a minimal xlsx mimicking the real `COSTO PROY` layout.

    Labels are placed in column C (or similar) and values in the same row but
    a few columns over — to mirror that real files don't keep values in fixed
    cell positions. The parser must find by label content, not coordinate.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"

    # Header rows: label in col C, value in col D
    ws.cell(row=2, column=3, value="Proyecto:")
    ws.cell(row=2, column=4, value=proyecto)
    ws.cell(row=3, column=3, value="Nv:")
    ws.cell(row=3, column=4, value=nv)
    ws.cell(row=6, column=6, value="CIF:")
    ws.cell(row=6, column=7, value=cif)
    ws.cell(row=7, column=6, value="G.A")
    ws.cell(row=7, column=7, value=ga)
    if vendedor is not None:
        ws.cell(row=4, column=3, value="Vendedor:")
        ws.cell(row=4, column=4, value=vendedor)

    # Bottom summary rows — values far to the right (column 52 in real files)
    if costo_final is not None:
        ws.cell(row=125, column=47, value="COSTO FINAL PROYECTO + CIF")
        ws.cell(row=125, column=52, value=costo_final)
    if precio_lista is not None:
        ws.cell(row=127, column=47, value="PRECIO VENTA (SIN DESCUENTO)")
        ws.cell(row=127, column=52, value=precio_lista)
    if precio_vendedor is not None:
        ws.cell(row=129, column=47, value="PRECIO VENTA VENDEDOR")
        ws.cell(row=129, column=52, value=precio_vendedor)
    if ganancia is not None:
        ws.cell(row=131, column=47, value="GANANCIA ")
        ws.cell(row=131, column=52, value=ganancia)

    wb.save(path)
    return path


@pytest.fixture
def canonical_xlsx_path(tmp_path):
    """A well-formed xlsx with all fields populated."""
    return _build_costo_proy_xlsx(
        tmp_path / "canonical.xlsx",
        proyecto="KAYA UNITE",
        nv=1460,
        costo_final=34_579_424.65,
        precio_lista=69_158_849.30,
        precio_vendedor=41_556_924.0,
        ganancia=6_977_499.35,
    )


@pytest.fixture
def no_precio_xlsx_path(tmp_path):
    """Xlsx with cost loaded but no Precio Venta Vendedor."""
    return _build_costo_proy_xlsx(
        tmp_path / "no_precio.xlsx",
        proyecto="LGMG",
        nv=1473,
        costo_final=8_911_340.23,
        precio_lista=None,
        precio_vendedor=None,
        ganancia=None,
    )


@pytest.fixture
def nv_mismatch_xlsx_path(tmp_path):
    """Xlsx whose internal NV differs from what the folder name says.

    The caller is responsible for placing this in a folder named with a
    different NV — the fixture only controls the xlsx contents.
    """
    return _build_costo_proy_xlsx(
        tmp_path / "nv_mismatch.xlsx",
        proyecto="KAYA UNITE (EXTENSION)",
        nv=1460,  # folder will be named 1469
        costo_final=852_015.40,
        precio_vendedor=2_016_180.0,
        ganancia=1_164_164.60,
    )


def _build_np_costo_proy_xlsx(
    path: Path,
    *,
    proyecto: str = "TEST NP",
    nv: str | int = 9999,
    costo_total: float = 1_500_000.0,
    precio_real: float = 2_100_000.0,
    ganancia_materiales: float = 600_000.0,
) -> Path:
    """Build a minimal NP-format xlsx with COSTO + CIF + GASTOS, PRECIO VENTA
    REAL (DCTO: X%), and GANANCIA MATERIALES labels — the alternate format
    used in 'Nota de Pedido' files."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"
    ws.cell(row=2, column=3, value="Proyecto:")
    ws.cell(row=2, column=4, value=proyecto)
    ws.cell(row=3, column=3, value="Nv:")
    ws.cell(row=3, column=4, value=nv)
    # NP-specific labels
    ws.cell(row=41, column=45, value="COSTO + CIF + GASTOS")
    ws.cell(row=41, column=50, value=costo_total)
    ws.cell(row=43, column=45, value="PRECIO VENTA ESTIMADO")
    ws.cell(row=43, column=50, value=precio_real * 1.5)  # estimado higher than real
    ws.cell(row=45, column=45, value="PRECIO VENTA REAL (DCTO: 30%)")
    ws.cell(row=45, column=50, value=precio_real)
    ws.cell(row=47, column=45, value="GANANCIA MATERIALES ")
    ws.cell(row=47, column=50, value=ganancia_materiales)
    wb.save(path)
    return path


@pytest.fixture
def np_xlsx_path(tmp_path):
    """An NP-format xlsx — used by NV folders that have 'Nota de Pedido'
    files instead of (or in addition to) the canonical NV cost analysis."""
    return _build_np_costo_proy_xlsx(
        tmp_path / "np.xlsx",
        proyecto="FPG SPA",
        nv=1466,
        costo_total=1_527_713.60,
        precio_real=2_174_843.0,
        ganancia_materiales=647_129.40,
    )


@pytest.fixture
def folder_canonical(tmp_path, canonical_xlsx_path):
    """A folder with the canonical project xlsx inside, named per convention."""
    folder = tmp_path / "1. ENERO 2026" / "NV 1460 - KAYA UNITE (ALT RS)"
    folder.mkdir(parents=True)
    target = folder / "NV 1460 - KAYA UNITE (ALT RS).xlsx"
    target.write_bytes(canonical_xlsx_path.read_bytes())
    return target
