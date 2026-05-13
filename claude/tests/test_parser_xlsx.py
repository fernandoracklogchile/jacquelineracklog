import openpyxl
import pytest

from claude.analista_costos.parser import extract_xlsx_summary


def test_extracts_canonical_fields(canonical_xlsx_path):
    summary = extract_xlsx_summary(canonical_xlsx_path)
    assert summary["proyecto"] == "KAYA UNITE"
    assert summary["nv_xlsx"] == "1460"
    assert summary["costo_total"] == pytest.approx(34_579_424.65)
    assert summary["precio_venta_vendedor"] == pytest.approx(41_556_924.0)
    assert summary["ganancia_xlsx"] == pytest.approx(6_977_499.35)


def test_no_precio_returns_none(no_precio_xlsx_path):
    summary = extract_xlsx_summary(no_precio_xlsx_path)
    assert summary["costo_total"] == pytest.approx(8_911_340.23)
    assert summary["precio_venta_vendedor"] is None
    assert summary["ganancia_xlsx"] is None


def test_missing_costo_proy_sheet_raises(tmp_path):
    """If the xlsx has no COSTO PROY sheet, raise."""
    p = tmp_path / "bad.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Other"
    wb.save(p)
    with pytest.raises(ValueError, match="COSTO PROY"):
        extract_xlsx_summary(p)


def test_label_in_different_position(tmp_path):
    """Parser finds labels by content, not fixed coordinate."""
    p = tmp_path / "shifted.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"
    # Put labels in unusual positions
    ws.cell(row=10, column=5, value="Proyecto:")
    ws.cell(row=10, column=6, value="FOO")
    ws.cell(row=200, column=20, value="COSTO FINAL PROYECTO + CIF")
    ws.cell(row=200, column=30, value=123456.0)
    wb.save(p)
    summary = extract_xlsx_summary(p)
    assert summary["proyecto"] == "FOO"
    assert summary["costo_total"] == pytest.approx(123456.0)


def test_returns_none_for_missing_labels(tmp_path):
    """Missing labels → None, no exception."""
    p = tmp_path / "minimal.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "COSTO PROY"
    wb.save(p)
    summary = extract_xlsx_summary(p)
    assert summary["proyecto"] is None
    assert summary["costo_total"] is None
    assert summary["precio_venta_vendedor"] is None


def test_extracts_from_np_format(np_xlsx_path):
    """NP files use different labels (COSTO + CIF + GASTOS, PRECIO VENTA REAL,
    GANANCIA MATERIALES). The parser should extract from these aliases."""
    summary = extract_xlsx_summary(np_xlsx_path)
    assert summary["proyecto"] == "FPG SPA"
    assert summary["costo_total"] == pytest.approx(1_527_713.60)
    assert summary["precio_venta_vendedor"] == pytest.approx(2_174_843.0)
    assert summary["ganancia_xlsx"] == pytest.approx(647_129.40)


def _build_min(tmp_path, name, labels_and_values):
    """Helper: build a minimal xlsx with just the given (label, value) pairs
    in COSTO PROY. Labels in column A, values in column B."""
    p = tmp_path / name
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"
    for i, (label, value) in enumerate(labels_and_values, start=1):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=2, value=value)
    wb.save(p)
    return p


def test_costo_with_typo_no_space_before_cif(tmp_path):
    """Real file has 'COSTO FINAL PROYECTO +CIF + GA' (typo, no space)."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("COSTO FINAL PROYECTO +CIF + GA", 450_943.66),
    ])
    assert extract_xlsx_summary(p)["costo_total"] == pytest.approx(450_943.66)


def test_costo_without_cif_suffix(tmp_path):
    """Real file has 'COSTO FINAL PROYECTO ' (no + CIF suffix)."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("COSTO FINAL PROYECTO ", 2_655_347.73),
    ])
    assert extract_xlsx_summary(p)["costo_total"] == pytest.approx(2_655_347.73)


def test_costo_with_gb_suffix(tmp_path):
    """Real file has 'COSTO + CIF + GB' (different gastos abbreviation)."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("COSTO + CIF + GB", 2_085_225.78),
    ])
    assert extract_xlsx_summary(p)["costo_total"] == pytest.approx(2_085_225.78)


def test_precio_with_dcto_pct_picked_over_sin_descuento(tmp_path):
    """When both list price and discounted price exist, return the discounted one."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("PRECIO VENTA S/DESCUENTO", 4_170_451.56),
        ("PRECIO VENTA (20% DCTO)", 4_003_252.0),
    ])
    summary = extract_xlsx_summary(p)
    assert summary["precio_venta_vendedor"] == pytest.approx(4_003_252.0)
    assert summary["precio_venta_lista"] == pytest.approx(4_170_451.56)


def test_precio_bare_label_used_when_no_specific(tmp_path):
    """File with only 'PRECIO VENTA' (bare) — that's the vendedor price."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("PRECIO VENTA", 2_633_080.0),
    ])
    assert extract_xlsx_summary(p)["precio_venta_vendedor"] == pytest.approx(2_633_080.0)


def test_sin_descuento_not_picked_as_vendedor(tmp_path):
    """If only 'PRECIO VENTA (SIN DESCUENTO)' exists, vendedor must be None
    (it's a list price, not actual sell price)."""
    p = _build_min(tmp_path, "a.xlsx", [
        ("PRECIO VENTA (SIN DESCUENTO)", 1_000_000.0),
    ])
    summary = extract_xlsx_summary(p)
    assert summary["precio_venta_vendedor"] is None
    assert summary["precio_venta_lista"] == pytest.approx(1_000_000.0)
