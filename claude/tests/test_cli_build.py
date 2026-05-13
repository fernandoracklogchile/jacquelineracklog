"""CLI smoke test using a tiny synthetic project tree."""
import shutil
from pathlib import Path

import pytest

from claude.analista_costos.cli import run_build


def _seed_project_tree(root: Path, canonical_xlsx: Path) -> Path:
    """Create a minimal COSTO PROYECTOS 2026/ tree with one project."""
    folder = root / "COSTO PROYECTOS 2026" / "1. ENERO 2026" / "NV 1460 - KAYA UNITE (ALT RS)"
    folder.mkdir(parents=True)
    target = folder / "NV 1460 - KAYA UNITE (ALT RS).xlsx"
    shutil.copy(canonical_xlsx, target)
    return root


def test_run_build_produces_three_files(tmp_path, canonical_xlsx_path):
    root = _seed_project_tree(tmp_path, canonical_xlsx_path)
    out_dir = root / "data"
    exit_code = run_build(source_root=root / "COSTO PROYECTOS 2026", output_dir=out_dir)
    assert exit_code == 0
    assert (out_dir / "Maestra 2026.xlsx").exists()
    assert (out_dir / "proyectos.csv").exists()
    assert (out_dir / "anomalias.csv").exists()


def test_run_build_returns_nonzero_on_error(tmp_path):
    """If there are ERRORs, exit code is non-zero."""
    folder = tmp_path / "COSTO PROYECTOS 2026" / "1. ENERO 2026" / "NV XXX - EPIROC (PILAR)"
    folder.mkdir(parents=True)
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.title = "COSTO PROY"
    wb.save(folder / "x.xlsx")
    exit_code = run_build(
        source_root=tmp_path / "COSTO PROYECTOS 2026",
        output_dir=tmp_path / "data",
    )
    assert exit_code != 0
