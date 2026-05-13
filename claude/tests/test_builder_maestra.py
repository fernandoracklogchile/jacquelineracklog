from pathlib import Path

import pandas as pd
import pytest

from claude.analista_costos.builder import build_maestra
from claude.analista_costos.models import ProjectRecord


def _rec(mes, nv, cliente="X", producto="RS", costo=100.0, precio=150.0):
    return ProjectRecord(
        mes=mes,
        nv_folder=nv,
        cliente=cliente,
        producto_raw=producto,
        archivo_origen=Path(f"/x/{nv}.xlsx"),
        proyecto=cliente,
        nv_xlsx=nv,
        vendedor="MB",
        costo_total=costo,
        precio_venta_vendedor=precio,
    )


def test_returns_dataframe_with_13_columns():
    df = build_maestra([_rec("ENERO 2026", "1460")])
    assert isinstance(df, pd.DataFrame)
    assert df.shape == (1, 13)


def test_empty_records_returns_empty_dataframe():
    df = build_maestra([])
    assert df.shape == (0, 13)
    assert "Ganancia" in df.columns


def test_sorted_by_mes_then_nv():
    recs = [
        _rec("MARZO 2026", "1500"),
        _rec("ENERO 2026", "1462"),
        _rec("ENERO 2026", "1460"),
        _rec("FEBRERO 2026", "1473"),
    ]
    df = build_maestra(recs)
    assert df["Mes"].tolist() == [
        "ENERO 2026", "ENERO 2026", "FEBRERO 2026", "MARZO 2026"
    ]
    # Within Enero, sorted by NV ascending
    assert df.iloc[0]["NV"] == "1460"
    assert df.iloc[1]["NV"] == "1462"


def test_nv_xxx_sorts_last():
    """Non-numeric NV (like 'XXX') should sort after numeric NVs in the same month."""
    recs = [
        _rec("FEBRERO 2026", "XXX"),
        _rec("FEBRERO 2026", "1473"),
    ]
    df = build_maestra(recs)
    assert df["NV"].tolist() == ["1473", "XXX"]
