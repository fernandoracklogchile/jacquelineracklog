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
