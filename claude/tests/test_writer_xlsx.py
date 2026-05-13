import openpyxl
import pandas as pd

from claude.analista_costos.writer import write_maestra_xlsx


def _sample_df():
    return pd.DataFrame([
        {"Mes": "ENERO 2026", "Proyecto": "A", "Cliente": "A", "Producto": "RS",
         "NV": "1460", "Vendedor": "MB", "Costo total": 100.0, "Precio venta": 150.0,
         "Descuento (%)": "", "Ganancia": 50.0, "Margen %": 0.333, "Estado": "Facturado",
         "Archivo origen": "/x/a.xlsx"},
        {"Mes": "FEBRERO 2026", "Proyecto": "B", "Cliente": "B", "Producto": "AR",
         "NV": "1473", "Vendedor": "JB", "Costo total": 200.0, "Precio venta": None,
         "Descuento (%)": "", "Ganancia": 0, "Margen %": "", "Estado": "Pendiente venta",
         "Archivo origen": "/x/b.xlsx"},
    ])


def test_creates_consolidado_and_monthly_sheets(tmp_path):
    out = tmp_path / "Maestra 2026.xlsx"
    write_maestra_xlsx(_sample_df(), out)
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert "Consolidado" in wb.sheetnames
    assert "ENERO 2026" in wb.sheetnames
    assert "FEBRERO 2026" in wb.sheetnames
    # No empty months if there's no data
    assert "MARZO 2026" not in wb.sheetnames


def test_consolidado_has_all_rows(tmp_path):
    out = tmp_path / "m.xlsx"
    write_maestra_xlsx(_sample_df(), out)
    wb = openpyxl.load_workbook(out)
    ws = wb["Consolidado"]
    # Header row + 2 data rows
    assert ws.max_row == 3


def test_monthly_sheet_has_only_that_month_rows(tmp_path):
    out = tmp_path / "m.xlsx"
    write_maestra_xlsx(_sample_df(), out)
    wb = openpyxl.load_workbook(out)
    ws_enero = wb["ENERO 2026"]
    # Header + 1 enero row
    assert ws_enero.max_row == 2
    # Find the NV column index and check it's 1460
    header = [c.value for c in ws_enero[1]]
    nv_col = header.index("NV") + 1
    assert ws_enero.cell(row=2, column=nv_col).value == "1460"


def test_empty_dataframe_creates_only_consolidado(tmp_path):
    out = tmp_path / "m.xlsx"
    write_maestra_xlsx(pd.DataFrame(columns=[
        "Mes", "Proyecto", "Cliente", "Producto", "NV", "Vendedor",
        "Costo total", "Precio venta", "Descuento (%)", "Ganancia",
        "Margen %", "Estado", "Archivo origen",
    ]), out)
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Consolidado"]
