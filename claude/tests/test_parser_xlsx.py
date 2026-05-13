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
