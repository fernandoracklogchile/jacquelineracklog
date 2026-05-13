from pathlib import Path

import pandas as pd

from claude.analista_costos.models import Anomaly
from claude.analista_costos.writer import (
    write_proyectos_csv,
    write_anomalias_csv,
)


def test_write_proyectos_csv_roundtrip(tmp_path):
    df = pd.DataFrame([
        {"Mes": "ENERO 2026", "NV": "1460", "Ganancia": 100.5},
        {"Mes": "FEBRERO 2026", "NV": "1473", "Ganancia": -50.0},
    ])
    out = tmp_path / "proyectos.csv"
    write_proyectos_csv(df, out)
    assert out.exists()

    df2 = pd.read_csv(out, sep=";", encoding="utf-8-sig")
    assert df2.shape == (2, 3)


def test_write_anomalias_csv(tmp_path):
    anoms = [
        Anomaly(severidad="WARN", tipo="NV_MISMATCH", nv="1469",
                archivo=Path("/x/y.xlsx"), mensaje="folder=1469 xlsx=1460"),
        Anomaly(severidad="ERROR", tipo="COSTO_FALTANTE", nv="1500",
                archivo=Path("/x/z.xlsx"), mensaje="missing"),
    ]
    out = tmp_path / "anomalias.csv"
    write_anomalias_csv(anoms, out)
    assert out.exists()
    df = pd.read_csv(out, sep=";", encoding="utf-8-sig")
    assert set(df.columns) >= {"severidad", "tipo", "nv", "archivo", "mensaje"}
    assert len(df) == 2


def test_write_anomalias_csv_empty(tmp_path):
    """Empty anomaly list still produces a header-only CSV."""
    out = tmp_path / "anomalias.csv"
    write_anomalias_csv([], out)
    assert out.exists()
    df = pd.read_csv(out, sep=";", encoding="utf-8-sig")
    assert list(df.columns) == ["severidad", "tipo", "nv", "archivo", "mensaje", "detalle"]
    assert len(df) == 0
