import shutil
from pathlib import Path

from claude.analista_costos.cli import run_validate, run_build


def _seed_two_months(root: Path, canonical_xlsx: Path):
    for month, nv in [("1. ENERO 2026", "1460"), ("2. FEBRERO 2026", "1473")]:
        folder = root / "COSTO PROYECTOS 2026" / month / f"NV {nv} - X (RS)"
        folder.mkdir(parents=True)
        shutil.copy(canonical_xlsx, folder / f"NV {nv} - X (RS).xlsx")


def test_validate_only_does_not_write_maestra(tmp_path, canonical_xlsx_path):
    _seed_two_months(tmp_path, canonical_xlsx_path)
    out_dir = tmp_path / "data"
    exit_code = run_validate(
        source_root=tmp_path / "COSTO PROYECTOS 2026",
        output_dir=out_dir,
    )
    # Only anomalias.csv is written
    assert (out_dir / "anomalias.csv").exists()
    assert not (out_dir / "Maestra 2026.xlsx").exists()
    assert not (out_dir / "proyectos.csv").exists()
    assert exit_code == 0


def test_build_with_month_filter(tmp_path, canonical_xlsx_path):
    _seed_two_months(tmp_path, canonical_xlsx_path)
    out_dir = tmp_path / "data"
    exit_code = run_build(
        source_root=tmp_path / "COSTO PROYECTOS 2026",
        output_dir=out_dir,
        only_month="FEBRERO 2026",
    )
    assert exit_code == 0
    import openpyxl
    wb = openpyxl.load_workbook(out_dir / "Maestra 2026.xlsx")
    assert "FEBRERO 2026" in wb.sheetnames
    assert "ENERO 2026" not in wb.sheetnames
