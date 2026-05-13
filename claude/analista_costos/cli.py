"""Command-line entry point for analista-costos."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from claude.analista_costos.builder import build_maestra
from claude.analista_costos.parser import parse_project_xlsx
from claude.analista_costos.quality import detect_anomalies
from claude.analista_costos.writer import (
    write_anomalias_csv,
    write_maestra_xlsx,
    write_proyectos_csv,
)


def _find_project_xlsx(source_root: Path) -> list[Path]:
    """Walk source_root/<N>. <MES>/<NV folder>/*.xlsx and return all xlsx paths."""
    out: list[Path] = []
    if not source_root.exists():
        return out
    for month_dir in sorted(source_root.iterdir()):
        if not month_dir.is_dir():
            continue
        for project_dir in sorted(month_dir.iterdir()):
            if not project_dir.is_dir():
                continue
            for f in sorted(project_dir.glob("*.xlsx")):
                if f.name.lower().startswith("maestra"):
                    continue
                out.append(f)
    return out


def run_build(
    source_root: Path,
    output_dir: Path,
    only_month: str | None = None,
) -> int:
    """Build the master spreadsheet and CSVs. Returns exit code."""
    output_dir.mkdir(parents=True, exist_ok=True)

    xlsx_paths = _find_project_xlsx(source_root)
    if only_month is not None:
        xlsx_paths = [p for p in xlsx_paths if only_month in p.parent.parent.name]
    print(f"[1/4] Buscando xlsx en {source_root}/ ... {len(xlsx_paths)} archivos")

    records = []
    parse_errors = 0
    for p in xlsx_paths:
        try:
            records.append(parse_project_xlsx(p))
        except ValueError as e:
            print(f"  ✗ {p}: {e}")
            parse_errors += 1
    print(f"[2/4] Parseando proyectos ............................... {len(records)}/{len(xlsx_paths)}")

    anomalies = detect_anomalies(records)
    n_err = sum(1 for a in anomalies if a.severidad == "ERROR")
    n_warn = sum(1 for a in anomalies if a.severidad == "WARN")
    n_info = sum(1 for a in anomalies if a.severidad == "INFO")
    print(f"[3/4] Detectando anomalías .............................. {len(anomalies)} hallazgos")
    print(f"       └─ {n_err} ERROR, {n_warn} WARN, {n_info} INFO  (detalle → {output_dir.name}/anomalias.csv)")

    bad_files = {a.archivo for a in anomalies if a.severidad == "ERROR"}
    valid_records = [r for r in records if r.archivo_origen not in bad_files]
    df = build_maestra(valid_records)

    maestra_path = output_dir / "Maestra 2026.xlsx"
    proyectos_path = output_dir / "proyectos.csv"
    anomalias_path = output_dir / "anomalias.csv"
    write_maestra_xlsx(df, maestra_path)
    write_proyectos_csv(df, proyectos_path)
    write_anomalias_csv(anomalies, anomalias_path)

    print("[4/4] Escribiendo salidas ...")
    sheets = 1 + (df["Mes"].nunique() if not df.empty else 0)
    print(f"       ✓ {maestra_path}          ({sheets} hoja(s))")
    print(f"       ✓ {proyectos_path}              ({len(df)} filas válidas)")
    print(f"       ✓ {anomalias_path}              ({len(anomalies)} hallazgos)")

    if not df.empty:
        total_ganancia = df["Ganancia"].sum()
        print()
        print("Resumen económico:")
        print(f"  Ganancia YTD acumulada:  ${total_ganancia:,.0f}")
        if df["Mes"].nunique() > 1:
            best_mes = df.groupby("Mes")["Ganancia"].sum().idxmax()
            print(f"  Mejor mes:               {best_mes}")
        n_loss = (df["Ganancia"] < 0).sum()
        print(f"  Proyectos con pérdida:   {n_loss}")

    return 0 if (n_err == 0 and parse_errors == 0) else 1


def run_validate(source_root: Path, output_dir: Path) -> int:
    """Run quality checks only — write anomalias.csv, skip maestra + proyectos."""
    output_dir.mkdir(parents=True, exist_ok=True)

    xlsx_paths = _find_project_xlsx(source_root)
    records = []
    for p in xlsx_paths:
        try:
            records.append(parse_project_xlsx(p))
        except ValueError as e:
            print(f"  ✗ {p}: {e}")

    anomalies = detect_anomalies(records)
    write_anomalias_csv(anomalies, output_dir / "anomalias.csv")
    print(f"{len(anomalies)} hallazgos escritos a {output_dir / 'anomalias.csv'}")
    n_err = sum(1 for a in anomalies if a.severidad == "ERROR")
    return 0 if n_err == 0 else 1


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="analista_costos")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--build", action="store_true", help="Build maestra + CSVs")
    group.add_argument("--validate-only", action="store_true", help="Only run quality checks")
    parser.add_argument(
        "--source", type=Path, default=Path("COSTO PROYECTOS 2026"),
        help="Carpeta raíz con los meses",
    )
    parser.add_argument(
        "--output", type=Path, default=Path("data"), help="Carpeta de salida"
    )
    parser.add_argument(
        "--month", type=str, default=None,
        help="Procesar solo el mes indicado (ej: 'MARZO 2026')",
    )
    args = parser.parse_args(argv)

    if args.build:
        return run_build(args.source, args.output, only_month=args.month)
    if args.validate_only:
        return run_validate(args.source, args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
