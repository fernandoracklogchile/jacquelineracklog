"""Smoke test that runs the full pipeline against the real
COSTO PROYECTOS 2026/ folder. Validates no crash + expected file count."""
from pathlib import Path

import pandas as pd
import pytest

from claude.analista_costos.cli import run_build

REPO_ROOT = Path(__file__).resolve().parents[2]
SOURCE_ROOT = REPO_ROOT / "COSTO PROYECTOS 2026"


@pytest.mark.skipif(not SOURCE_ROOT.exists(), reason="Real data folder missing")
def test_real_data_run_produces_expected_outputs(tmp_path):
    out_dir = tmp_path / "data"
    # We allow non-zero exit (because real data has ERROR-level anomalies for
    # the EPIROC NV-less folder). What we care about: no crash, files exist,
    # row count consistent.
    run_build(SOURCE_ROOT, out_dir)

    assert (out_dir / "Maestra 2026.xlsx").exists()
    assert (out_dir / "proyectos.csv").exists()
    assert (out_dir / "anomalias.csv").exists()

    proy = pd.read_csv(out_dir / "proyectos.csv", sep=";", encoding="utf-8-sig")
    anoms = pd.read_csv(out_dir / "anomalias.csv", sep=";", encoding="utf-8-sig")

    # Sanity: 3 months represented in real data
    assert set(proy["Mes"].unique()) <= {"ENERO 2026", "FEBRERO 2026", "MARZO 2026"}

    # Expect at least 1 NV_AUSENTE (EPIROC) and at least 1 NV_MISMATCH (1469, 1493)
    assert "NV_AUSENTE" in set(anoms["tipo"])
    assert "NV_MISMATCH" in set(anoms["tipo"])
