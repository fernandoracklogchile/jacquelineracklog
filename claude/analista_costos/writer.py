"""Writer: persist DataFrame and anomalies to CSV + xlsx."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from claude.analista_costos.models import Anomaly


def write_proyectos_csv(df: pd.DataFrame, path: Path) -> None:
    """Write the master DataFrame to CSV. UTF-8 BOM + `;` separator for
    Chilean Excel compatibility."""
    df.to_csv(path, sep=";", encoding="utf-8-sig", index=False)


def write_anomalias_csv(anomalias: list[Anomaly], path: Path) -> None:
    """Write anomalies to CSV. Always produces the same columns even if empty."""
    rows = [
        {
            "severidad": a.severidad,
            "tipo": a.tipo,
            "nv": a.nv,
            "archivo": str(a.archivo),
            "mensaje": a.mensaje,
            "detalle": a.detalle or "",
        }
        for a in anomalias
    ]
    df = pd.DataFrame(rows, columns=["severidad", "tipo", "nv", "archivo", "mensaje", "detalle"])
    df.to_csv(path, sep=";", encoding="utf-8-sig", index=False)


import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def _write_sheet(wb, sheet_name: str, df: pd.DataFrame) -> None:
    """Write a DataFrame into a new sheet with header formatting."""
    ws = wb.create_sheet(sheet_name)
    # Header
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
    # Data
    for _, row in df.iterrows():
        ws.append([
            (None if (isinstance(v, float) and pd.isna(v)) else v)
            for v in row.tolist()
        ])
    # Number formats
    for col_idx, col_name in enumerate(df.columns, start=1):
        letter = get_column_letter(col_idx)
        if col_name in ("Costo total", "Precio venta", "Ganancia"):
            for cell in ws[letter][1:]:
                cell.number_format = "#,##0"
        elif col_name == "Margen %":
            for cell in ws[letter][1:]:
                cell.number_format = "0.0%"
    # Freeze header + approximate column widths
    ws.freeze_panes = "A2"
    for col_idx, col_name in enumerate(df.columns, start=1):
        max_len = max(
            [len(str(col_name))]
            + [len(str(v)) for v in df.iloc[:, col_idx - 1].tolist()][:200]
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 50)


def write_maestra_xlsx(df: pd.DataFrame, path: Path) -> None:
    """Write the master xlsx: Consolidado + one sheet per month present in df."""
    wb = openpyxl.Workbook()
    # Remove the default empty sheet
    wb.remove(wb.active)

    _write_sheet(wb, "Consolidado", df)

    for mes in df["Mes"].drop_duplicates().tolist() if not df.empty else []:
        sub = df[df["Mes"] == mes].reset_index(drop=True)
        _write_sheet(wb, mes, sub)

    wb.save(path)
