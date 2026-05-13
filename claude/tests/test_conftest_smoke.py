"""Smoke tests verifying the conftest fixture builders produce valid xlsx."""
import openpyxl


def test_canonical_xlsx_fixture(canonical_xlsx_path):
    wb = openpyxl.load_workbook(canonical_xlsx_path, data_only=True)
    assert "COSTO PROY" in wb.sheetnames
    ws = wb["COSTO PROY"]
    # Has the marker labels we'll search for
    found = {str(c.value) for row in ws.iter_rows() for c in row if c.value}
    assert any("Proyecto:" in s for s in found)
    assert any("COSTO FINAL" in s for s in found)
    assert any("PRECIO VENTA VENDEDOR" in s for s in found)
    assert any("GANANCIA" in s.upper() for s in found)


def test_no_precio_xlsx_fixture(no_precio_xlsx_path):
    wb = openpyxl.load_workbook(no_precio_xlsx_path, data_only=True)
    ws = wb["COSTO PROY"]
    found = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    # Has costo but no precio venta value
    assert any(isinstance(v, (int, float)) and v > 100_000 for v in found)


def test_nv_mismatch_xlsx_fixture(nv_mismatch_xlsx_path):
    wb = openpyxl.load_workbook(nv_mismatch_xlsx_path, data_only=True)
    ws = wb["COSTO PROY"]
    found = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    # NV inside xlsx is 1460 even though caller will name folder 1469
    assert 1460 in found or "1460" in [str(v) for v in found]
