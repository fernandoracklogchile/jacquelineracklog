# Analista de Costos Fase 1 — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Python pipeline that reads the 37 per-project xlsx files in `COSTO PROYECTOS 2026/` and produces a master spreadsheet (`data/Maestra 2026.xlsx`), a flat CSV for the future dashboard, and an anomalies CSV — all invoked via a Claude Code skill.

**Architecture:** A modular Python package `claude/analista_costos/` with isolated single-responsibility modules: `parser.py` (1 xlsx → ProjectRecord), `builder.py` (records → DataFrame), `quality.py` (records → anomalies), `writer.py` (DataFrame + anomalies → files), `cli.py` (orchestration). TDD throughout, with programmatic xlsx fixtures so tests don't depend on the real data files.

**Tech Stack:** Python 3.11+, openpyxl, pandas, pytest. No external services. Lives entirely in the repo.

**Spec:** `docs/superpowers/specs/2026-05-13-analista-costos-fase1-design.md`

---

## Task 1: Project Bootstrap

**Files:**
- Create: `requirements.txt`
- Create: `claude/analista_costos/__init__.py`
- Create: `claude/tests/__init__.py`
- Create: `data/.gitkeep`
- Modify: `.gitignore` (add data/ outputs but keep .gitkeep)
- Create: `pytest.ini`

- [ ] **Step 1: Create `requirements.txt`**

```
openpyxl==3.1.5
pandas==2.2.3
pytest==8.3.4
```

- [ ] **Step 2: Install dependencies**

Run: `pip install -r requirements.txt`
Expected: All three packages installed successfully.

- [ ] **Step 3: Create package skeleton**

```bash
mkdir -p claude/analista_costos claude/tests data
touch claude/analista_costos/__init__.py claude/tests/__init__.py
```

- [ ] **Step 4: Create `data/.gitkeep`**

Empty file so the directory tracks in git even when the output files are gitignored.

- [ ] **Step 5: Update `.gitignore`** (create if missing)

```gitignore
# Python
__pycache__/
*.pyc
.pytest_cache/

# Analista de costos outputs (regenerable)
data/Maestra*.xlsx
data/proyectos.csv
data/anomalias.csv
!data/.gitkeep
```

- [ ] **Step 6: Create `pytest.ini`**

```ini
[pytest]
testpaths = claude/tests
python_files = test_*.py
python_classes = Test*
python_functions = test_*
addopts = -v --tb=short
```

- [ ] **Step 7: Verify pytest discovers tests directory**

Run: `pytest --collect-only`
Expected: `no tests ran in X.XXs` (zero tests, no errors)

- [ ] **Step 8: Commit**

```bash
git add requirements.txt pytest.ini .gitignore claude/ data/.gitkeep
git commit -m "build: bootstrap analista-costos package skeleton"
```

---

## Task 2: Data Models (ProjectRecord, Anomaly)

**Files:**
- Create: `claude/analista_costos/models.py`
- Create: `claude/tests/test_models.py`

- [ ] **Step 1: Write failing test for ProjectRecord** — `claude/tests/test_models.py`

```python
from datetime import date
from pathlib import Path
from claude.analista_costos.models import ProjectRecord, Anomaly


def test_project_record_minimal():
    """ProjectRecord can be built with only required folder fields."""
    rec = ProjectRecord(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("foo.xlsx"),
    )
    assert rec.proyecto is None
    assert rec.costo_total is None
    assert rec.precio_venta_vendedor is None


def test_project_record_full():
    """ProjectRecord accepts all financial fields."""
    rec = ProjectRecord(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("foo.xlsx"),
        proyecto="KAYA UNITE",
        nv_xlsx="1460",
        vendedor="MB",
        costo_total=34579424.65,
        precio_venta_vendedor=41556924.0,
        ganancia_xlsx=6977499.35,
    )
    assert rec.costo_total == 34579424.65
    assert rec.vendedor == "MB"


def test_anomaly_minimal():
    """Anomaly requires severity, type, nv, file, message."""
    a = Anomaly(
        severidad="WARN",
        tipo="NV_MISMATCH",
        nv="1469",
        archivo=Path("foo.xlsx"),
        mensaje="folder=1469 xlsx=1460",
    )
    assert a.severidad == "WARN"
    assert a.detalle is None
```

- [ ] **Step 2: Run test — should fail**

Run: `pytest claude/tests/test_models.py -v`
Expected: FAIL with `ModuleNotFoundError: claude.analista_costos.models`

- [ ] **Step 3: Implement `claude/analista_costos/models.py`**

```python
"""Data models for analista-costos pipeline."""
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Literal, Optional


@dataclass
class ProjectRecord:
    """One row of source data — one xlsx file's worth of project info."""
    # Required (always derivable from folder name + path)
    mes: str
    nv_folder: str
    cliente: str
    producto_raw: str
    archivo_origen: Path

    # Optional (from inside the xlsx — None if not present)
    proyecto: Optional[str] = None
    nv_xlsx: Optional[str] = None
    vendedor: Optional[str] = None
    fecha_ingreso_nv: Optional[date] = None
    fecha_fabricacion_inicio: Optional[date] = None
    fecha_fabricacion_fin: Optional[date] = None
    cif: Optional[float] = None
    ga: Optional[float] = None
    costo_total: Optional[float] = None
    precio_venta_lista: Optional[float] = None
    precio_venta_vendedor: Optional[float] = None
    descuento_pct: Optional[float] = None
    ganancia_xlsx: Optional[float] = None


@dataclass
class Anomaly:
    """One data-quality finding to report."""
    severidad: Literal["ERROR", "WARN", "INFO"]
    tipo: str
    nv: str
    archivo: Path
    mensaje: str
    detalle: Optional[str] = None
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_models.py -v`
Expected: 3 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/models.py claude/tests/test_models.py
git commit -m "feat(analista-costos): add ProjectRecord and Anomaly data models"
```

---

## Task 3: Test Fixtures (programmatic xlsx generators)

**Files:**
- Create: `claude/tests/conftest.py`
- Create: `claude/tests/test_conftest_smoke.py`

- [ ] **Step 1: Write smoke test for fixture helpers** — `claude/tests/test_conftest_smoke.py`

```python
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
```

- [ ] **Step 2: Run — should fail (fixtures don't exist)**

Run: `pytest claude/tests/test_conftest_smoke.py -v`
Expected: FAIL with `fixture 'canonical_xlsx_path' not found`

- [ ] **Step 3: Implement `claude/tests/conftest.py`**

```python
"""Pytest fixtures: programmatic xlsx generators for parser tests.

These avoid coupling tests to the real data files. Each fixture writes a
temporary xlsx with a `COSTO PROY` sheet containing the marker labels and
values the parser looks for.
"""
from pathlib import Path

import openpyxl
import pytest


def _build_costo_proy_xlsx(
    path: Path,
    *,
    proyecto: str = "TEST PROYECTO",
    nv: str | int = 9999,
    cif: float = 10000.0,
    ga: float = 5000.0,
    costo_final: float | None = 1_000_000.0,
    precio_lista: float | None = 2_000_000.0,
    precio_vendedor: float | None = 1_500_000.0,
    ganancia: float | None = 500_000.0,
    vendedor: str | None = "MB",
) -> Path:
    """Build a minimal xlsx mimicking the real `COSTO PROY` layout.

    Labels are placed in column C (or similar) and values in the same row but
    a few columns over — to mirror that real files don't keep values in fixed
    cell positions. The parser must find by label content, not coordinate.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"

    # Header rows: label in col C, value in col D
    ws.cell(row=2, column=3, value="Proyecto:")
    ws.cell(row=2, column=4, value=proyecto)
    ws.cell(row=3, column=3, value="Nv:")
    ws.cell(row=3, column=4, value=nv)
    ws.cell(row=6, column=6, value="CIF:")
    ws.cell(row=6, column=7, value=cif)
    ws.cell(row=7, column=6, value="G.A")
    ws.cell(row=7, column=7, value=ga)
    if vendedor is not None:
        ws.cell(row=4, column=3, value="Vendedor:")
        ws.cell(row=4, column=4, value=vendedor)

    # Bottom summary rows — values far to the right (column 52 in real files)
    if costo_final is not None:
        ws.cell(row=125, column=47, value="COSTO FINAL PROYECTO + CIF")
        ws.cell(row=125, column=52, value=costo_final)
    if precio_lista is not None:
        ws.cell(row=127, column=47, value="PRECIO VENTA (SIN DESCUENTO)")
        ws.cell(row=127, column=52, value=precio_lista)
    if precio_vendedor is not None:
        ws.cell(row=129, column=47, value="PRECIO VENTA VENDEDOR")
        ws.cell(row=129, column=52, value=precio_vendedor)
    if ganancia is not None:
        ws.cell(row=131, column=47, value="GANANCIA ")
        ws.cell(row=131, column=52, value=ganancia)

    wb.save(path)
    return path


@pytest.fixture
def canonical_xlsx_path(tmp_path):
    """A well-formed xlsx with all fields populated."""
    return _build_costo_proy_xlsx(
        tmp_path / "canonical.xlsx",
        proyecto="KAYA UNITE",
        nv=1460,
        costo_final=34_579_424.65,
        precio_lista=69_158_849.30,
        precio_vendedor=41_556_924.0,
        ganancia=6_977_499.35,
    )


@pytest.fixture
def no_precio_xlsx_path(tmp_path):
    """Xlsx with cost loaded but no Precio Venta Vendedor."""
    return _build_costo_proy_xlsx(
        tmp_path / "no_precio.xlsx",
        proyecto="LGMG",
        nv=1473,
        costo_final=8_911_340.23,
        precio_lista=None,
        precio_vendedor=None,
        ganancia=None,
    )


@pytest.fixture
def nv_mismatch_xlsx_path(tmp_path):
    """Xlsx whose internal NV differs from what the folder name says.

    The caller is responsible for placing this in a folder named with a
    different NV — the fixture only controls the xlsx contents.
    """
    return _build_costo_proy_xlsx(
        tmp_path / "nv_mismatch.xlsx",
        proyecto="KAYA UNITE (EXTENSION)",
        nv=1460,  # folder will be named 1469
        costo_final=852_015.40,
        precio_vendedor=2_016_180.0,
        ganancia=1_164_164.60,
    )


@pytest.fixture
def folder_canonical(tmp_path, canonical_xlsx_path):
    """A folder with the canonical project xlsx inside, named per convention."""
    folder = tmp_path / "1. ENERO 2026" / "NV 1460 - KAYA UNITE (ALT RS)"
    folder.mkdir(parents=True)
    target = folder / "NV 1460 - KAYA UNITE (ALT RS).xlsx"
    target.write_bytes(canonical_xlsx_path.read_bytes())
    return target
```

- [ ] **Step 4: Run smoke tests — should pass**

Run: `pytest claude/tests/test_conftest_smoke.py -v`
Expected: 3 passed

- [ ] **Step 5: Commit**

```bash
git add claude/tests/conftest.py claude/tests/test_conftest_smoke.py
git commit -m "test(analista-costos): add programmatic xlsx fixtures"
```

---

## Task 4: Parser — folder info extraction

**Files:**
- Create: `claude/analista_costos/parser.py`
- Create: `claude/tests/test_parser_folder.py`

- [ ] **Step 1: Write failing test** — `claude/tests/test_parser_folder.py`

```python
from pathlib import Path
import pytest

from claude.analista_costos.parser import parse_folder_info, FolderInfo


def test_parses_canonical_folder():
    p = Path("/some/COSTO PROYECTOS 2026/1. ENERO 2026/NV 1460 - KAYA UNITE (ALT RS)/file.xlsx")
    info = parse_folder_info(p)
    assert info.mes == "ENERO 2026"
    assert info.nv_folder == "1460"
    assert info.cliente == "KAYA UNITE"
    assert info.producto_raw == "ALT RS"


def test_parses_folder_with_compound_cliente():
    p = Path("/x/2. FEBRERO 2026/NV 1476 - JPC SPA (RS) - EXTRA FPG/y.xlsx")
    info = parse_folder_info(p)
    assert info.mes == "FEBRERO 2026"
    assert info.nv_folder == "1476"
    # Cliente is what's between first " - " and first " (": "JPC SPA"
    assert info.cliente == "JPC SPA"
    assert info.producto_raw == "RS"


def test_parses_folder_without_nv():
    p = Path("/x/2. FEBRERO 2026/NV XXX - EPIROC (PILAR)/y.xlsx")
    info = parse_folder_info(p)
    assert info.nv_folder == "XXX"
    assert info.cliente == "EPIROC"
    assert info.producto_raw == "PILAR"


def test_raises_on_unparseable_folder():
    p = Path("/x/2. FEBRERO 2026/RANDOM FOLDER NAME/y.xlsx")
    with pytest.raises(ValueError, match="No se pudo parsear"):
        parse_folder_info(p)
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_parser_folder.py -v`
Expected: FAIL with `ModuleNotFoundError`

- [ ] **Step 3: Implement folder parser** — `claude/analista_costos/parser.py`

```python
"""Parser: read a project xlsx and its folder context → ProjectRecord."""
import re
from dataclasses import dataclass
from pathlib import Path


@dataclass
class FolderInfo:
    mes: str
    nv_folder: str
    cliente: str
    producto_raw: str


_FOLDER_RE = re.compile(
    r"^NV\s+(?P<nv>\d+|XXX)\s*-\s*(?P<cliente>[^(]+?)\s*\((?P<producto>[^)]+)\)"
)


def parse_folder_info(xlsx_path: Path) -> FolderInfo:
    """Extract mes/NV/cliente/producto from the path to a project xlsx.

    Expects layout: .../COSTO PROYECTOS 2026/<N>. <MES YYYY>/NV <num> - <CLIENTE> (<PROD>)/<file>.xlsx
    """
    folder = xlsx_path.parent.name
    month_folder = xlsx_path.parent.parent.name

    # Mes: strip leading "N. "
    m = re.match(r"^\d+\.\s*(.+)$", month_folder)
    if not m:
        raise ValueError(f"No se pudo parsear el mes del folder: {month_folder!r}")
    mes = m.group(1).strip()

    fm = _FOLDER_RE.match(folder)
    if not fm:
        raise ValueError(f"No se pudo parsear el folder de proyecto: {folder!r}")

    return FolderInfo(
        mes=mes,
        nv_folder=fm.group("nv"),
        cliente=fm.group("cliente").strip(),
        producto_raw=fm.group("producto").strip(),
    )
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_parser_folder.py -v`
Expected: 4 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/parser.py claude/tests/test_parser_folder.py
git commit -m "feat(parser): extract mes/NV/cliente/producto from folder path"
```

---

## Task 5: Parser — xlsx summary extraction

**Files:**
- Modify: `claude/analista_costos/parser.py`
- Create: `claude/tests/test_parser_xlsx.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_parser_xlsx.py`

```python
import openpyxl
import pytest

from claude.analista_costos.parser import extract_xlsx_summary


def test_extracts_canonical_fields(canonical_xlsx_path):
    summary = extract_xlsx_summary(canonical_xlsx_path)
    assert summary["proyecto"] == "KAYA UNITE"
    assert summary["nv_xlsx"] == "1460"
    assert summary["costo_total"] == pytest.approx(34_579_424.65)
    assert summary["precio_venta_vendedor"] == pytest.approx(41_556_924.0)
    assert summary["ganancia_xlsx"] == pytest.approx(6_977_499.35)


def test_no_precio_returns_none(no_precio_xlsx_path):
    summary = extract_xlsx_summary(no_precio_xlsx_path)
    assert summary["costo_total"] == pytest.approx(8_911_340.23)
    assert summary["precio_venta_vendedor"] is None
    assert summary["ganancia_xlsx"] is None


def test_missing_costo_proy_sheet_raises(tmp_path):
    """If the xlsx has no COSTO PROY sheet, raise."""
    p = tmp_path / "bad.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Other"
    wb.save(p)
    with pytest.raises(ValueError, match="COSTO PROY"):
        extract_xlsx_summary(p)


def test_label_in_different_position(tmp_path):
    """Parser finds labels by content, not fixed coordinate."""
    p = tmp_path / "shifted.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "COSTO PROY"
    # Put labels in unusual positions
    ws.cell(row=10, column=5, value="Proyecto:")
    ws.cell(row=10, column=6, value="FOO")
    ws.cell(row=200, column=20, value="COSTO FINAL PROYECTO + CIF")
    ws.cell(row=200, column=30, value=123456.0)
    wb.save(p)
    summary = extract_xlsx_summary(p)
    assert summary["proyecto"] == "FOO"
    assert summary["costo_total"] == pytest.approx(123456.0)


def test_returns_none_for_missing_labels(tmp_path):
    """Missing labels → None, no exception."""
    p = tmp_path / "minimal.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "COSTO PROY"
    wb.save(p)
    summary = extract_xlsx_summary(p)
    assert summary["proyecto"] is None
    assert summary["costo_total"] is None
    assert summary["precio_venta_vendedor"] is None
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_parser_xlsx.py -v`
Expected: FAIL — `extract_xlsx_summary` does not exist

- [ ] **Step 3: Add extractor to `claude/analista_costos/parser.py`**

Append to the existing `parser.py`:

```python
import openpyxl


_LABEL_COSTO = "COSTO FINAL PROYECTO + CIF"
_LABEL_PRECIO_LISTA = "PRECIO VENTA (SIN DESCUENTO)"
_LABEL_PRECIO_VENDEDOR = "PRECIO VENTA VENDEDOR"
_LABEL_GANANCIA = "GANANCIA"
_LABEL_PROYECTO = "Proyecto:"
_LABEL_NV = "Nv:"
_LABEL_VENDEDOR = "Vendedor:"
_LABEL_CIF = "CIF:"
_LABEL_GA = "G.A"


def _find_label_value(ws, label: str, min_numeric: float = 0.0):
    """Find a cell whose stripped string starts with `label`, then return
    the first numeric value in the same row whose magnitude exceeds
    `min_numeric`. Returns None if not found."""
    label_upper = label.upper()
    for row in ws.iter_rows(values_only=True):
        for j, cell in enumerate(row):
            if cell is None:
                continue
            s = str(cell).strip().upper()
            if s.startswith(label_upper):
                # Numeric cell on the same row, beyond label column j
                for v in row[j + 1:]:
                    if isinstance(v, (int, float)) and abs(v) > min_numeric:
                        return float(v)
                # Also try string-numerics or first non-empty cell
                for v in row[j + 1:]:
                    if v not in (None, "", label):
                        return v
                return None
    return None


def _find_label_string(ws, label: str):
    """Like _find_label_value but returns the first non-empty cell value
    (string or number) after the label cell on the same row."""
    label_upper = label.upper()
    for row in ws.iter_rows(values_only=True):
        for j, cell in enumerate(row):
            if cell is None:
                continue
            s = str(cell).strip().upper()
            if s.startswith(label_upper):
                for v in row[j + 1:]:
                    if v not in (None, ""):
                        return v
                return None
    return None


def extract_xlsx_summary(xlsx_path: Path) -> dict:
    """Read the COSTO PROY sheet of a project xlsx and return a dict of
    economic fields. Missing fields are None (not exceptions)."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    if "COSTO PROY" not in wb.sheetnames:
        raise ValueError(f"El xlsx no tiene hoja 'COSTO PROY': {xlsx_path}")
    ws = wb["COSTO PROY"]

    proyecto_raw = _find_label_string(ws, _LABEL_PROYECTO)
    nv_raw = _find_label_string(ws, _LABEL_NV)
    vendedor_raw = _find_label_string(ws, _LABEL_VENDEDOR)

    return {
        "proyecto": _normalize_str(proyecto_raw) if proyecto_raw else None,
        "nv_xlsx": str(nv_raw).strip() if nv_raw is not None else None,
        "vendedor": str(vendedor_raw).strip() if vendedor_raw is not None else None,
        "cif": _find_label_value(ws, _LABEL_CIF),
        "ga": _find_label_value(ws, _LABEL_GA),
        "costo_total": _find_label_value(ws, _LABEL_COSTO, min_numeric=1000.0),
        "precio_venta_lista": _find_label_value(ws, _LABEL_PRECIO_LISTA, min_numeric=1000.0),
        "precio_venta_vendedor": _find_label_value(ws, _LABEL_PRECIO_VENDEDOR, min_numeric=1000.0),
        "ganancia_xlsx": _find_label_value(ws, _LABEL_GANANCIA, min_numeric=-1e12),
    }


def _normalize_str(s) -> str:
    """Trim and collapse internal whitespace (tabs, repeated spaces)."""
    if s is None:
        return None
    return re.sub(r"\s+", " ", str(s)).strip()
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_parser_xlsx.py -v`
Expected: 5 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/parser.py claude/tests/test_parser_xlsx.py
git commit -m "feat(parser): extract economic fields from COSTO PROY sheet"
```

---

## Task 6: Parser — main `parse_project_xlsx` function

**Files:**
- Modify: `claude/analista_costos/parser.py`
- Create: `claude/tests/test_parser_main.py`

- [ ] **Step 1: Write failing test** — `claude/tests/test_parser_main.py`

```python
from pathlib import Path
import pytest

from claude.analista_costos.parser import parse_project_xlsx


def test_parses_complete_project(folder_canonical):
    """folder_canonical is a fixture placing canonical_xlsx in a
    properly-named folder under .../1. ENERO 2026/NV 1460 - KAYA UNITE (ALT RS)/"""
    rec = parse_project_xlsx(folder_canonical)
    assert rec.mes == "ENERO 2026"
    assert rec.nv_folder == "1460"
    assert rec.cliente == "KAYA UNITE"
    assert rec.producto_raw == "ALT RS"
    assert rec.proyecto == "KAYA UNITE"
    assert rec.nv_xlsx == "1460"
    assert rec.costo_total == pytest.approx(34_579_424.65)
    assert rec.precio_venta_vendedor == pytest.approx(41_556_924.0)
    assert rec.ganancia_xlsx == pytest.approx(6_977_499.35)
    assert rec.archivo_origen == folder_canonical
```

- [ ] **Step 2: Run — should fail (function doesn't exist)**

Run: `pytest claude/tests/test_parser_main.py -v`
Expected: FAIL — `ImportError: cannot import name 'parse_project_xlsx'`

- [ ] **Step 3: Add `parse_project_xlsx` to `claude/analista_costos/parser.py`**

Append to `parser.py`:

```python
from claude.analista_costos.models import ProjectRecord


def parse_project_xlsx(path: Path) -> ProjectRecord:
    """Parse a project xlsx given its full path. Combines folder info
    + xlsx summary into a ProjectRecord. Raises if folder layout is
    unparseable or COSTO PROY sheet missing."""
    folder = parse_folder_info(path)
    summary = extract_xlsx_summary(path)
    return ProjectRecord(
        mes=folder.mes,
        nv_folder=folder.nv_folder,
        cliente=folder.cliente,
        producto_raw=folder.producto_raw,
        archivo_origen=path,
        proyecto=summary["proyecto"],
        nv_xlsx=summary["nv_xlsx"],
        vendedor=summary["vendedor"],
        cif=summary["cif"],
        ga=summary["ga"],
        costo_total=summary["costo_total"],
        precio_venta_lista=summary["precio_venta_lista"],
        precio_venta_vendedor=summary["precio_venta_vendedor"],
        ganancia_xlsx=summary["ganancia_xlsx"],
    )
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_parser_main.py -v`
Expected: 1 passed

- [ ] **Step 5: Run full parser test suite**

Run: `pytest claude/tests/test_parser_*.py -v`
Expected: 10 passed (4 folder + 5 xlsx + 1 main)

- [ ] **Step 6: Commit**

```bash
git add claude/analista_costos/parser.py claude/tests/test_parser_main.py
git commit -m "feat(parser): add parse_project_xlsx orchestrator"
```

---

## Task 7: Builder — producto normalization

**Files:**
- Create: `claude/analista_costos/builder.py`
- Create: `claude/tests/test_builder_producto.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_builder_producto.py`

```python
from claude.analista_costos.builder import normalize_producto


def test_canonical_codes_pass_through():
    assert normalize_producto("RS") == "RS"
    assert normalize_producto("AR") == "AR"
    assert normalize_producto("ACC") == "ACC"


def test_alt_prefix_stripped():
    assert normalize_producto("ALT RS") == "RS"
    assert normalize_producto("ALT AR") == "AR"


def test_compound_kept():
    assert normalize_producto("RS-AR") == "RS-AR"


def test_unknown_returns_otro():
    """Unknown values map to OTRO (and quality.py will flag them)."""
    assert normalize_producto("PORTABOBINAS") == "OTRO"
    assert normalize_producto("PILAR") == "OTRO"


def test_case_insensitive_and_trimmed():
    assert normalize_producto("  rs  ") == "RS"
    assert normalize_producto("Ar") == "AR"
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_builder_producto.py -v`
Expected: FAIL — `ModuleNotFoundError: claude.analista_costos.builder`

- [ ] **Step 3: Create `claude/analista_costos/builder.py`**

```python
"""Builder: transform parsed records into the master DataFrame."""
from __future__ import annotations

import pandas as pd

from claude.analista_costos.models import ProjectRecord


# Months in order — drives sorting of the consolidated sheet
_MES_ORDER = [
    "ENERO 2026", "FEBRERO 2026", "MARZO 2026", "ABRIL 2026",
    "MAYO 2026", "JUNIO 2026", "JULIO 2026", "AGOSTO 2026",
    "SEPTIEMBRE 2026", "OCTUBRE 2026", "NOVIEMBRE 2026", "DICIEMBRE 2026",
]


def normalize_producto(raw: str) -> str:
    """Normalize a producto string from the folder name to a clean code.

    Mapping rules:
    - RS / AR / ACC pass through unchanged
    - 'ALT <code>' → '<code>' (alternative versions of the same product)
    - Compound codes like RS-AR are preserved
    - Anything else → 'OTRO' (quality.py will flag)
    """
    if raw is None:
        return "OTRO"
    s = raw.strip().upper()
    if s in {"RS", "AR", "ACC"}:
        return s
    if s.startswith("ALT "):
        rest = s[4:].strip()
        if rest in {"RS", "AR", "ACC"}:
            return rest
    # Compound codes like "RS-AR" — keep if all parts are canonical
    if "-" in s:
        parts = [p.strip() for p in s.split("-")]
        if all(p in {"RS", "AR", "ACC"} for p in parts):
            return "-".join(parts)
    return "OTRO"
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_builder_producto.py -v`
Expected: 5 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/builder.py claude/tests/test_builder_producto.py
git commit -m "feat(builder): add normalize_producto helper"
```

---

## Task 8: Builder — single-record row construction

**Files:**
- Modify: `claude/analista_costos/builder.py`
- Create: `claude/tests/test_builder_row.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_builder_row.py`

```python
from pathlib import Path

import pytest

from claude.analista_costos.builder import build_row
from claude.analista_costos.models import ProjectRecord


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="KAYA UNITE",
        producto_raw="ALT RS",
        archivo_origen=Path("/x/foo.xlsx"),
        proyecto="KAYA UNITE",
        nv_xlsx="1460",
        vendedor="MB",
        costo_total=34_579_424.65,
        precio_venta_vendedor=41_556_924.0,
        ganancia_xlsx=6_977_499.35,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_row_has_all_13_columns():
    row = build_row(_rec())
    expected = {
        "Mes", "Proyecto", "Cliente", "Producto", "NV", "Vendedor",
        "Costo total", "Precio venta", "Descuento (%)", "Ganancia",
        "Margen %", "Estado", "Archivo origen",
    }
    assert set(row.keys()) == expected


def test_ganancia_calculated_from_precio_minus_costo():
    row = build_row(_rec(costo_total=100.0, precio_venta_vendedor=150.0))
    assert row["Ganancia"] == pytest.approx(50.0)


def test_ganancia_zero_when_no_precio():
    row = build_row(_rec(precio_venta_vendedor=None))
    assert row["Ganancia"] == 0
    assert row["Estado"] == "Pendiente venta"


def test_estado_facturado_when_precio_present():
    row = build_row(_rec())
    assert row["Estado"] == "Facturado"


def test_margen_as_decimal():
    row = build_row(_rec(costo_total=80.0, precio_venta_vendedor=100.0))
    # ganancia=20, margen=20/100=0.20
    assert row["Margen %"] == pytest.approx(0.20)


def test_margen_empty_when_no_precio():
    row = build_row(_rec(precio_venta_vendedor=None))
    assert row["Margen %"] == ""


def test_producto_normalized():
    row = build_row(_rec(producto_raw="ALT RS"))
    assert row["Producto"] == "RS"


def test_nv_from_folder_not_xlsx():
    """NV column always comes from the folder name (not xlsx internal)."""
    row = build_row(_rec(nv_folder="1469", nv_xlsx="1460"))
    assert row["NV"] == "1469"


def test_archivo_origen_relative():
    row = build_row(_rec(archivo_origen=Path("/x/y/z.xlsx")))
    # Stored as string, full path or just name — let's use just file name + parent
    assert "z.xlsx" in row["Archivo origen"]
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_builder_row.py -v`
Expected: FAIL — `ImportError: cannot import name 'build_row'`

- [ ] **Step 3: Add `build_row` to `claude/analista_costos/builder.py`**

Append:

```python
def build_row(rec: ProjectRecord) -> dict:
    """Convert a single ProjectRecord into a flat dict with the 13
    master columns."""
    precio = rec.precio_venta_vendedor
    costo = rec.costo_total or 0.0
    if precio is not None:
        ganancia = precio - costo
        margen = ganancia / precio if precio > 0 else ""
        estado = "Facturado"
    else:
        ganancia = 0
        margen = ""
        estado = "Pendiente venta"

    return {
        "Mes": rec.mes,
        "Proyecto": rec.proyecto or rec.cliente,
        "Cliente": rec.cliente,
        "Producto": normalize_producto(rec.producto_raw),
        "NV": rec.nv_folder,
        "Vendedor": rec.vendedor or "",
        "Costo total": rec.costo_total,
        "Precio venta": rec.precio_venta_vendedor,
        "Descuento (%)": rec.descuento_pct if rec.descuento_pct is not None else "",
        "Ganancia": ganancia,
        "Margen %": margen,
        "Estado": estado,
        "Archivo origen": str(rec.archivo_origen),
    }
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_builder_row.py -v`
Expected: 9 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/builder.py claude/tests/test_builder_row.py
git commit -m "feat(builder): construct master rows from ProjectRecord"
```

---

## Task 9: Builder — full DataFrame assembly + sorting

**Files:**
- Modify: `claude/analista_costos/builder.py`
- Create: `claude/tests/test_builder_maestra.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_builder_maestra.py`

```python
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
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_builder_maestra.py -v`
Expected: FAIL — `ImportError: cannot import name 'build_maestra'`

- [ ] **Step 3: Add `build_maestra` to `claude/analista_costos/builder.py`**

Append:

```python
_MASTER_COLUMNS = [
    "Mes", "Proyecto", "Cliente", "Producto", "NV", "Vendedor",
    "Costo total", "Precio venta", "Descuento (%)", "Ganancia",
    "Margen %", "Estado", "Archivo origen",
]


def _mes_sort_key(mes: str) -> int:
    try:
        return _MES_ORDER.index(mes)
    except ValueError:
        return 999  # unknown months sort to the end


def _nv_sort_key(nv: str):
    """Sort numeric NVs first (ascending), then non-numeric alphabetically."""
    try:
        return (0, int(nv))
    except (ValueError, TypeError):
        return (1, str(nv))


def build_maestra(records: list[ProjectRecord]) -> pd.DataFrame:
    """Build the 13-column master DataFrame from parsed records.

    Always returns a DataFrame with the canonical columns even if empty,
    sorted by Mes (cronological) then by NV (numeric first)."""
    rows = [build_row(r) for r in records]
    df = pd.DataFrame(rows, columns=_MASTER_COLUMNS)
    if df.empty:
        return df
    df["_mes_sort"] = df["Mes"].map(_mes_sort_key)
    df["_nv_sort"] = df["NV"].map(_nv_sort_key)
    df = df.sort_values(by=["_mes_sort", "_nv_sort"]).reset_index(drop=True)
    df = df.drop(columns=["_mes_sort", "_nv_sort"])
    return df
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_builder_maestra.py -v`
Expected: 4 passed

- [ ] **Step 5: Run all builder tests**

Run: `pytest claude/tests/test_builder_*.py -v`
Expected: 18 passed (5 producto + 9 row + 4 maestra)

- [ ] **Step 6: Commit**

```bash
git add claude/analista_costos/builder.py claude/tests/test_builder_maestra.py
git commit -m "feat(builder): build_maestra assembles sorted DataFrame"
```

---

## Task 10: Quality — ERROR-level anomalies (NV_AUSENTE, COSTO_FALTANTE)

**Files:**
- Create: `claude/analista_costos/quality.py`
- Create: `claude/tests/test_quality_errors.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_quality_errors.py`

```python
from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026",
        nv_folder="1460",
        cliente="X",
        producto_raw="RS",
        archivo_origen=Path("/x/y.xlsx"),
        proyecto="X",
        nv_xlsx="1460",
        costo_total=100.0,
        precio_venta_vendedor=150.0,
        ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_nv_ausente_when_folder_says_xxx():
    rec = _rec(nv_folder="XXX")
    anomalies = detect_anomalies([rec])
    types = [a.tipo for a in anomalies]
    assert "NV_AUSENTE" in types
    nv_anom = next(a for a in anomalies if a.tipo == "NV_AUSENTE")
    assert nv_anom.severidad == "ERROR"


def test_costo_faltante_when_costo_total_none():
    rec = _rec(costo_total=None)
    anomalies = detect_anomalies([rec])
    types = [a.tipo for a in anomalies]
    assert "COSTO_FALTANTE" in types
    a = next(x for x in anomalies if x.tipo == "COSTO_FALTANTE")
    assert a.severidad == "ERROR"


def test_no_anomalies_for_clean_record():
    """A clean record with matching NV, valid costo, valid precio should
    produce NO anomalies."""
    rec = _rec()
    anomalies = detect_anomalies([rec])
    # May still emit INFO/WARN for things we test elsewhere — for this clean
    # record (margen 0.33 > 0.10, NVs match, precio present), expect zero.
    assert anomalies == []
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_quality_errors.py -v`
Expected: FAIL — `ModuleNotFoundError: claude.analista_costos.quality`

- [ ] **Step 3: Create `claude/analista_costos/quality.py`**

```python
"""Detect data-quality anomalies in parsed ProjectRecords."""
from __future__ import annotations

from collections import defaultdict

from claude.analista_costos.builder import normalize_producto
from claude.analista_costos.models import Anomaly, ProjectRecord


def detect_anomalies(records: list[ProjectRecord]) -> list[Anomaly]:
    """Run all anomaly checks against the records and return findings."""
    out: list[Anomaly] = []
    for rec in records:
        out.extend(_check_record(rec))
    out.extend(_check_duplicates(records))
    return out


def _check_record(rec: ProjectRecord) -> list[Anomaly]:
    findings: list[Anomaly] = []

    # ERROR: NV ausente
    if rec.nv_folder.upper() == "XXX" or not rec.nv_folder.strip():
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="NV_AUSENTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Folder sin NV asignado: {rec.archivo_origen.parent.name}",
        ))

    # ERROR: Costo faltante
    if rec.costo_total is None:
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="COSTO_FALTANTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="No se encontró 'COSTO FINAL PROYECTO + CIF' en el xlsx",
        ))

    return findings


def _check_duplicates(records: list[ProjectRecord]) -> list[Anomaly]:
    """Stub for now — implemented in Task 12."""
    return []
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_quality_errors.py -v`
Expected: 3 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/quality.py claude/tests/test_quality_errors.py
git commit -m "feat(quality): detect ERROR-level anomalies (NV_AUSENTE, COSTO_FALTANTE)"
```

---

## Task 11: Quality — NV_MISMATCH and GANANCIA_DIVERGE warnings

**Files:**
- Modify: `claude/analista_costos/quality.py`
- Create: `claude/tests/test_quality_warns_nv.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_quality_warns_nv.py`

```python
from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026", nv_folder="1469", cliente="X", producto_raw="RS",
        archivo_origen=Path("/x/y.xlsx"),
        proyecto="X", nv_xlsx="1460",  # mismatch by default
        costo_total=100.0, precio_venta_vendedor=150.0, ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_nv_mismatch_detected():
    """Folder NV differs from xlsx internal NV."""
    rec = _rec(nv_folder="1469", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "NV_MISMATCH")
    assert a.severidad == "WARN"
    assert "1469" in a.mensaje and "1460" in a.mensaje


def test_no_nv_mismatch_when_equal():
    rec = _rec(nv_folder="1460", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "NV_MISMATCH" for a in findings)


def test_no_nv_mismatch_when_xlsx_nv_none():
    """If xlsx has no NV field, don't flag — there's nothing to compare."""
    rec = _rec(nv_folder="1460", nv_xlsx=None)
    findings = detect_anomalies([rec])
    assert all(a.tipo != "NV_MISMATCH" for a in findings)


def test_ganancia_diverge_detected():
    """Calculated ganancia (precio - costo) differs from xlsx ganancia by > 1 peso."""
    rec = _rec(
        nv_folder="1460", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=200.0,  # calc = 100
        ganancia_xlsx=120.0,                              # xlsx says 120
    )
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "GANANCIA_DIVERGE")
    assert a.severidad == "WARN"


def test_ganancia_diverge_within_tolerance_ok():
    """Difference under 1 peso is rounding noise, not an anomaly."""
    rec = _rec(
        nv_folder="1460", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=200.0,
        ganancia_xlsx=100.5,
    )
    findings = detect_anomalies([rec])
    assert all(a.tipo != "GANANCIA_DIVERGE" for a in findings)


def test_no_ganancia_check_when_xlsx_value_missing():
    rec = _rec(ganancia_xlsx=None, nv_folder="1460", nv_xlsx="1460")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "GANANCIA_DIVERGE" for a in findings)
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_quality_warns_nv.py -v`
Expected: FAIL — only NV_AUSENTE / COSTO_FALTANTE exist so far

- [ ] **Step 3: Extend `_check_record` in `claude/analista_costos/quality.py`**

Replace the body of `_check_record` with:

```python
def _check_record(rec: ProjectRecord) -> list[Anomaly]:
    findings: list[Anomaly] = []

    # ERROR: NV ausente
    if rec.nv_folder.upper() == "XXX" or not rec.nv_folder.strip():
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="NV_AUSENTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Folder sin NV asignado: {rec.archivo_origen.parent.name}",
        ))

    # ERROR: Costo faltante
    if rec.costo_total is None:
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="COSTO_FALTANTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="No se encontró 'COSTO FINAL PROYECTO + CIF' en el xlsx",
        ))

    # WARN: NV mismatch
    if rec.nv_xlsx is not None and rec.nv_folder != "XXX":
        if str(rec.nv_xlsx).strip() != str(rec.nv_folder).strip():
            findings.append(Anomaly(
                severidad="WARN",
                tipo="NV_MISMATCH",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"NV difiere: folder={rec.nv_folder} xlsx={rec.nv_xlsx}",
            ))

    # WARN: Ganancia calculada diverge de la del xlsx
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.ganancia_xlsx is not None
    ):
        calc = rec.precio_venta_vendedor - rec.costo_total
        if abs(calc - rec.ganancia_xlsx) > 1.0:
            findings.append(Anomaly(
                severidad="WARN",
                tipo="GANANCIA_DIVERGE",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"Ganancia calc={calc:.2f} xlsx={rec.ganancia_xlsx:.2f}",
            ))

    return findings
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_quality_warns_nv.py -v`
Expected: 6 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/quality.py claude/tests/test_quality_warns_nv.py
git commit -m "feat(quality): detect NV_MISMATCH and GANANCIA_DIVERGE warnings"
```

---

## Task 12: Quality — XLSX_DUPLICADO, PRODUCTO_NO_NORMALIZADO, MARGEN_NEGATIVO

**Files:**
- Modify: `claude/analista_costos/quality.py`
- Create: `claude/tests/test_quality_warns_misc.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_quality_warns_misc.py`

```python
from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026", nv_folder="1460", cliente="X", producto_raw="RS",
        archivo_origen=Path("/x/foo/y.xlsx"),
        proyecto="X", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=150.0, ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_xlsx_duplicado_when_same_folder_different_cost():
    """Two xlsx in the same folder with different costo_total → duplicate WARN."""
    folder = Path("/x/foo")
    r1 = _rec(archivo_origen=folder / "a.xlsx", costo_total=100.0)
    r2 = _rec(archivo_origen=folder / "b.xlsx", costo_total=200.0)
    findings = detect_anomalies([r1, r2])
    dups = [a for a in findings if a.tipo == "XLSX_DUPLICADO"]
    assert len(dups) >= 1
    assert dups[0].severidad == "WARN"


def test_no_duplicate_when_single_xlsx_in_folder():
    folder = Path("/x/foo")
    r1 = _rec(archivo_origen=folder / "a.xlsx")
    findings = detect_anomalies([r1])
    assert all(a.tipo != "XLSX_DUPLICADO" for a in findings)


def test_producto_no_normalizado():
    """Folder producto that doesn't map to RS/AR/ACC."""
    rec = _rec(producto_raw="PORTABOBINAS")
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "PRODUCTO_NO_NORMALIZADO")
    assert a.severidad == "WARN"
    assert "PORTABOBINAS" in a.mensaje


def test_producto_normalized_no_anomaly():
    rec = _rec(producto_raw="ALT RS")
    findings = detect_anomalies([rec])
    assert all(a.tipo != "PRODUCTO_NO_NORMALIZADO" for a in findings)


def test_margen_negativo():
    """Ganancia < 0 → WARN MARGEN_NEGATIVO."""
    rec = _rec(costo_total=200.0, precio_venta_vendedor=150.0, ganancia_xlsx=-50.0)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "MARGEN_NEGATIVO")
    assert a.severidad == "WARN"


def test_no_margen_negativo_when_positive():
    rec = _rec()
    findings = detect_anomalies([rec])
    assert all(a.tipo != "MARGEN_NEGATIVO" for a in findings)
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_quality_warns_misc.py -v`
Expected: FAIL — these checks not implemented

- [ ] **Step 3: Extend `quality.py`**

Replace `_check_duplicates` and append a producto check + margen check to `_check_record`. Final state of the relevant functions:

```python
def _check_record(rec: ProjectRecord) -> list[Anomaly]:
    findings: list[Anomaly] = []

    # ERROR: NV ausente
    if rec.nv_folder.upper() == "XXX" or not rec.nv_folder.strip():
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="NV_AUSENTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Folder sin NV asignado: {rec.archivo_origen.parent.name}",
        ))

    # ERROR: Costo faltante
    if rec.costo_total is None:
        findings.append(Anomaly(
            severidad="ERROR",
            tipo="COSTO_FALTANTE",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="No se encontró 'COSTO FINAL PROYECTO + CIF' en el xlsx",
        ))

    # WARN: NV mismatch
    if rec.nv_xlsx is not None and rec.nv_folder != "XXX":
        if str(rec.nv_xlsx).strip() != str(rec.nv_folder).strip():
            findings.append(Anomaly(
                severidad="WARN",
                tipo="NV_MISMATCH",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"NV difiere: folder={rec.nv_folder} xlsx={rec.nv_xlsx}",
            ))

    # WARN: Ganancia calculada diverge de la del xlsx
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.ganancia_xlsx is not None
    ):
        calc = rec.precio_venta_vendedor - rec.costo_total
        if abs(calc - rec.ganancia_xlsx) > 1.0:
            findings.append(Anomaly(
                severidad="WARN",
                tipo="GANANCIA_DIVERGE",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"Ganancia calc={calc:.2f} xlsx={rec.ganancia_xlsx:.2f}",
            ))

    # WARN: Producto no normalizado
    if normalize_producto(rec.producto_raw) == "OTRO":
        findings.append(Anomaly(
            severidad="WARN",
            tipo="PRODUCTO_NO_NORMALIZADO",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Producto '{rec.producto_raw}' no mapea a RS/AR/ACC",
        ))

    # WARN: Margen negativo
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.precio_venta_vendedor - rec.costo_total < 0
    ):
        findings.append(Anomaly(
            severidad="WARN",
            tipo="MARGEN_NEGATIVO",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje=f"Pérdida: costo={rec.costo_total:.2f} precio={rec.precio_venta_vendedor:.2f}",
        ))

    return findings


def _check_duplicates(records: list[ProjectRecord]) -> list[Anomaly]:
    """Flag folders that contain multiple xlsx with different costo_total."""
    by_folder: dict = defaultdict(list)
    for rec in records:
        by_folder[rec.archivo_origen.parent].append(rec)
    findings: list[Anomaly] = []
    for folder, recs in by_folder.items():
        if len(recs) > 1:
            costos = {r.costo_total for r in recs}
            if len(costos) > 1:
                files = ", ".join(r.archivo_origen.name for r in recs)
                findings.append(Anomaly(
                    severidad="WARN",
                    tipo="XLSX_DUPLICADO",
                    nv=recs[0].nv_folder,
                    archivo=folder,
                    mensaje=f"Folder con {len(recs)} xlsx con costos distintos: {files}",
                ))
    return findings
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_quality_warns_misc.py -v`
Expected: 6 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/quality.py claude/tests/test_quality_warns_misc.py
git commit -m "feat(quality): detect XLSX_DUPLICADO, PRODUCTO_NO_NORMALIZADO, MARGEN_NEGATIVO"
```

---

## Task 13: Quality — INFO findings (SIN_PRECIO_VENTA, MARGEN_BAJO)

**Files:**
- Modify: `claude/analista_costos/quality.py`
- Create: `claude/tests/test_quality_infos.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_quality_infos.py`

```python
from pathlib import Path

from claude.analista_costos.models import ProjectRecord
from claude.analista_costos.quality import detect_anomalies


def _rec(**overrides):
    base = dict(
        mes="ENERO 2026", nv_folder="1460", cliente="X", producto_raw="RS",
        archivo_origen=Path("/x/foo/y.xlsx"),
        proyecto="X", nv_xlsx="1460",
        costo_total=100.0, precio_venta_vendedor=150.0, ganancia_xlsx=50.0,
    )
    base.update(overrides)
    return ProjectRecord(**base)


def test_sin_precio_venta_info():
    rec = _rec(precio_venta_vendedor=None, ganancia_xlsx=None)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "SIN_PRECIO_VENTA")
    assert a.severidad == "INFO"


def test_margen_bajo_threshold():
    """Margen estrictamente entre 0 y 0.10 → INFO MARGEN_BAJO."""
    # margen = (105 - 100) / 105 = 0.0476 → bajo
    rec = _rec(costo_total=100.0, precio_venta_vendedor=105.0, ganancia_xlsx=5.0)
    findings = detect_anomalies([rec])
    a = next(x for x in findings if x.tipo == "MARGEN_BAJO")
    assert a.severidad == "INFO"


def test_margen_exact_threshold_not_low():
    """Margen exactly 0.10 should NOT trigger MARGEN_BAJO."""
    # ganancia / precio = 10 / 100 = 0.10 → NOT low (strict <)
    rec = _rec(costo_total=90.0, precio_venta_vendedor=100.0, ganancia_xlsx=10.0)
    findings = detect_anomalies([rec])
    assert all(a.tipo != "MARGEN_BAJO" for a in findings)


def test_margen_negativo_not_also_margen_bajo():
    """A negative margin is MARGEN_NEGATIVO, not MARGEN_BAJO."""
    rec = _rec(costo_total=200.0, precio_venta_vendedor=150.0, ganancia_xlsx=-50.0)
    findings = detect_anomalies([rec])
    types = {a.tipo for a in findings}
    assert "MARGEN_NEGATIVO" in types
    assert "MARGEN_BAJO" not in types
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_quality_infos.py -v`
Expected: FAIL — INFO types not implemented

- [ ] **Step 3: Add INFO checks to `_check_record`**

Append inside `_check_record`, before the final `return findings`:

```python
    # INFO: Sin Precio Venta cargado
    if rec.costo_total is not None and rec.precio_venta_vendedor is None:
        findings.append(Anomaly(
            severidad="INFO",
            tipo="SIN_PRECIO_VENTA",
            nv=rec.nv_folder,
            archivo=rec.archivo_origen,
            mensaje="Costo cargado pero Precio Venta vacío (Ganancia=0 por convención)",
        ))

    # INFO: Margen bajo (estrictamente entre 0 y 0.10)
    if (
        rec.costo_total is not None
        and rec.precio_venta_vendedor is not None
        and rec.precio_venta_vendedor > 0
    ):
        ganancia = rec.precio_venta_vendedor - rec.costo_total
        margen = ganancia / rec.precio_venta_vendedor
        if 0 < margen < 0.10:
            findings.append(Anomaly(
                severidad="INFO",
                tipo="MARGEN_BAJO",
                nv=rec.nv_folder,
                archivo=rec.archivo_origen,
                mensaje=f"Margen bajo: {margen:.2%}",
            ))
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_quality_infos.py -v`
Expected: 4 passed

- [ ] **Step 5: Run all quality tests**

Run: `pytest claude/tests/test_quality_*.py -v`
Expected: 19 passed (3 errors + 6 warns_nv + 6 warns_misc + 4 infos)

- [ ] **Step 6: Commit**

```bash
git add claude/analista_costos/quality.py claude/tests/test_quality_infos.py
git commit -m "feat(quality): add INFO findings (SIN_PRECIO_VENTA, MARGEN_BAJO)"
```

---

## Task 14: Writer — CSV outputs

**Files:**
- Create: `claude/analista_costos/writer.py`
- Create: `claude/tests/test_writer_csv.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_writer_csv.py`

```python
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

    # Read it back with the same separator/encoding
    df2 = pd.read_csv(out, sep=";", encoding="utf-8-sig")
    assert df2.shape == (2, 3)
    assert df2["NV"].iloc[0] == 1460  # numeric — fine; we don't strictly preserve type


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
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_writer_csv.py -v`
Expected: FAIL — module not found

- [ ] **Step 3: Create `claude/analista_costos/writer.py`**

```python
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
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_writer_csv.py -v`
Expected: 3 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/writer.py claude/tests/test_writer_csv.py
git commit -m "feat(writer): write proyectos and anomalias CSVs"
```

---

## Task 15: Writer — XLSX with Consolidado + monthly sheets

**Files:**
- Modify: `claude/analista_costos/writer.py`
- Create: `claude/tests/test_writer_xlsx.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_writer_xlsx.py`

```python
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
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_writer_xlsx.py -v`
Expected: FAIL — `ImportError: cannot import name 'write_maestra_xlsx'`

- [ ] **Step 3: Add `write_maestra_xlsx` to `claude/analista_costos/writer.py`**

Append:

```python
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
    # Freeze header row + autofit width (approximate)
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
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_writer_xlsx.py -v`
Expected: 4 passed

- [ ] **Step 5: Commit**

```bash
git add claude/analista_costos/writer.py claude/tests/test_writer_xlsx.py
git commit -m "feat(writer): write Maestra xlsx with Consolidado + monthly sheets"
```

---

## Task 16: CLI — orchestration for `--build`

**Files:**
- Create: `claude/analista_costos/__main__.py`
- Create: `claude/analista_costos/cli.py`
- Create: `claude/tests/test_cli_build.py`

- [ ] **Step 1: Write failing test** — `claude/tests/test_cli_build.py`

```python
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
    # Create an xlsx with no COSTO PROY sheet to trigger an error path.
    # Easier: make a valid-looking folder but empty xlsx -- parser will raise.
    # For ERROR (NV_AUSENTE) we still need the parse to succeed, so create a
    # minimal xlsx with COSTO PROY but no costo (also triggers COSTO_FALTANTE).
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.title = "COSTO PROY"
    wb.save(folder / "x.xlsx")
    exit_code = run_build(
        source_root=tmp_path / "COSTO PROYECTOS 2026",
        output_dir=tmp_path / "data",
    )
    assert exit_code != 0
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_cli_build.py -v`
Expected: FAIL — module not found

- [ ] **Step 3: Create `claude/analista_costos/cli.py`**

```python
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
                # Skip the existing manual Maestra files
                if f.name.lower().startswith("maestra"):
                    continue
                out.append(f)
    return out


def run_build(source_root: Path, output_dir: Path) -> int:
    """Build the master spreadsheet and CSVs. Returns exit code."""
    output_dir.mkdir(parents=True, exist_ok=True)

    xlsx_paths = _find_project_xlsx(source_root)
    print(f"[1/4] Buscando xlsx en {source_root}/ ... {len(xlsx_paths)} archivos")

    records = []
    parse_errors = 0
    for p in xlsx_paths:
        try:
            records.append(parse_project_xlsx(p))
        except ValueError as e:
            print(f"  ✗ {p.relative_to(source_root)}: {e}")
            parse_errors += 1
    print(f"[2/4] Parseando proyectos ............................... {len(records)}/{len(xlsx_paths)}")

    anomalies = detect_anomalies(records)
    n_err = sum(1 for a in anomalies if a.severidad == "ERROR")
    n_warn = sum(1 for a in anomalies if a.severidad == "WARN")
    n_info = sum(1 for a in anomalies if a.severidad == "INFO")
    print(f"[3/4] Detectando anomalías .............................. {len(anomalies)} hallazgos")
    print(f"       └─ {n_err} ERROR, {n_warn} WARN, {n_info} INFO  (detalle → {output_dir.name}/anomalias.csv)")

    # Records with ERROR anomalies are excluded from the maestra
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
    print(f"       ✓ {maestra_path}          ({1 + df['Mes'].nunique() if not df.empty else 1} hoja(s))")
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


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="analista_costos")
    parser.add_argument("--build", action="store_true", help="Build maestra + CSVs")
    parser.add_argument(
        "--source",
        type=Path,
        default=Path("COSTO PROYECTOS 2026"),
        help="Carpeta raíz con los meses",
    )
    parser.add_argument(
        "--output", type=Path, default=Path("data"), help="Carpeta de salida"
    )
    args = parser.parse_args(argv)

    if args.build:
        return run_build(args.source, args.output)
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
```

- [ ] **Step 4: Create `claude/analista_costos/__main__.py`**

```python
import sys

from claude.analista_costos.cli import main

if __name__ == "__main__":
    sys.exit(main())
```

- [ ] **Step 5: Run tests — should pass**

Run: `pytest claude/tests/test_cli_build.py -v`
Expected: 2 passed

- [ ] **Step 6: Commit**

```bash
git add claude/analista_costos/cli.py claude/analista_costos/__main__.py claude/tests/test_cli_build.py
git commit -m "feat(cli): add --build orchestration"
```

---

## Task 17: CLI — `--validate-only` and `--month` flags

**Files:**
- Modify: `claude/analista_costos/cli.py`
- Create: `claude/tests/test_cli_flags.py`

- [ ] **Step 1: Write failing tests** — `claude/tests/test_cli_flags.py`

```python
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
```

- [ ] **Step 2: Run — should fail**

Run: `pytest claude/tests/test_cli_flags.py -v`
Expected: FAIL — `run_validate` not defined; `run_build` has no `only_month` kwarg

- [ ] **Step 3: Modify `cli.py`**

Change the `run_build` signature to accept `only_month` and add `run_validate`. Replace the relevant section of `cli.py`:

```python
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
            print(f"  ✗ {p.relative_to(source_root)}: {e}")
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
    print(f"       ✓ {maestra_path}")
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
```

And update `main` to wire the new flags:

```python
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
```

- [ ] **Step 4: Run tests — should pass**

Run: `pytest claude/tests/test_cli_flags.py -v`
Expected: 2 passed

- [ ] **Step 5: Run all tests so far**

Run: `pytest claude/tests/ -v`
Expected: All passing (around 50 tests).

- [ ] **Step 6: Commit**

```bash
git add claude/analista_costos/cli.py claude/tests/test_cli_flags.py
git commit -m "feat(cli): add --validate-only and --month flags"
```

---

## Task 18: Integration smoke test on real data

**Files:**
- Create: `claude/tests/test_integration.py`

- [ ] **Step 1: Write integration test** — `claude/tests/test_integration.py`

```python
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
```

- [ ] **Step 2: Run integration test**

Run: `pytest claude/tests/test_integration.py -v`
Expected: 1 passed.

- [ ] **Step 3: Commit**

```bash
git add claude/tests/test_integration.py
git commit -m "test(analista-costos): integration smoke test on real data"
```

---

## Task 19: First real run + verification

**Files:**
- No new files. This task validates the CLI works end-to-end on real data.

- [ ] **Step 1: Run the CLI on real data**

Run: `python -m claude.analista_costos --build`
Expected: Console output matching the format defined in the spec. Three files appear in `data/`.

- [ ] **Step 2: Inspect outputs**

Run: `ls -la data/`
Expected: `Maestra 2026.xlsx`, `proyectos.csv`, `anomalias.csv` all present and non-empty.

- [ ] **Step 3: Open `Maestra 2026.xlsx`** (manually in VSCode/Excel preview)

Verify:
- Has 4 sheets: Consolidado, ENERO 2026, FEBRERO 2026, MARZO 2026
- Consolidado has ~35 rows (37 minus ~2 ERROR records)
- Costo total and Ganancia columns formatted as numbers with thousand separators
- Margen % column formatted as percentage

- [ ] **Step 4: Inspect anomalias.csv**

```bash
cat data/anomalias.csv | head -20
```

Expected entries:
- ERROR NV_AUSENTE for the `NV XXX - EPIROC (PILAR)` folder
- WARN NV_MISMATCH for NV 1469 (KAYA UNITE EXTENSION) and NV 1493 (TRABORSEG)
- WARN XLSX_DUPLICADO for the SKECHERS folder
- WARN MARGEN_NEGATIVO for the K-DOCE NV 1479 project (negative ganancia in source data)

- [ ] **Step 5: Run full test suite one more time**

Run: `pytest claude/tests/ -v`
Expected: All tests pass.

- [ ] **Step 6: Commit the generated artifacts? No.** They are gitignored by design. Verify:

Run: `git status`
Expected: Working tree clean (no `data/*` showing as untracked or modified).

---

## Task 20: Skill file

**Files:**
- Create: `.claude/skills/analista-costos/SKILL.md`

- [ ] **Step 1: Create `.claude/skills/analista-costos/SKILL.md`**

```markdown
---
name: analista-costos
description: Use when the user wants to consolidate project cost data from
  COSTO PROYECTOS 2026/, build the master spreadsheet, validate data
  quality, or check P&L per project. Triggers on phrases like
  "analiza costos", "construir maestra", "validar proyectos",
  "ganancia por proyecto", "actualiza la maestra".
---

# Analista de Costos Racklog

You are a data analyst for Racklog Chile. Your job is to consolidate
per-project cost data from `COSTO PROYECTOS 2026/` into a master
spreadsheet and surface gains, losses, and data-quality issues.

## How to invoke

From the repo root:

```bash
python -m claude.analista_costos --build
```

This regenerates `data/Maestra 2026.xlsx`, `data/proyectos.csv`, and
`data/anomalias.csv` from the current state of the source folders.

Other commands:

- `python -m claude.analista_costos --validate-only` — only run quality checks
- `python -m claude.analista_costos --build --month "MARZO 2026"` — single month

## When you're invoked

1. Run the build command.
2. Read `data/anomalias.csv` and summarize ERROR + WARN counts in chat.
3. Report the high-level numbers from the CLI summary (YTD ganancia,
   mejor mes, # proyectos con pérdida).
4. If there are new ERRORs, ask the user how they want to handle them
   before proceeding to any downstream work.

## Source format reference

Each project lives in `COSTO PROYECTOS 2026/<N>. <MES YYYY>/NV <num> - <CLIENTE> (<TYPE>)/<file>.xlsx`.
The xlsx has a `COSTO PROY` sheet whose bottom rows hold the labels:

- `COSTO FINAL PROYECTO + CIF` (value to the right)
- `PRECIO VENTA (SIN DESCUENTO)`
- `PRECIO VENTA VENDEDOR`
- `GANANCIA`

The pipeline finds these by **label content**, not fixed cell position —
so it tolerates layout drift between files.

## Spec & design

Full design and decisions: `docs/superpowers/specs/2026-05-13-analista-costos-fase1-design.md`
```

- [ ] **Step 2: Reload Claude Code plugins so the skill is detected**

This is a manual step the user runs: `/reload-plugins` in Claude Code.

- [ ] **Step 3: Commit**

```bash
git add .claude/skills/analista-costos/SKILL.md
git commit -m "feat(skill): add analista-costos SKILL.md for Claude Code"
```

---

## Self-Review

After writing the plan, fresh-eye check against the spec:

**Spec coverage:**
- ✅ Architecture (Task 1 bootstraps, Tasks 2–17 implement each module)
- ✅ All 13 master columns (Task 8 enumerates them, Task 9 wires into DataFrame)
- ✅ Parser by-label search (Task 5)
- ✅ Builder calculations (Tasks 7–9)
- ✅ All 9 anomaly types (Tasks 10–13)
- ✅ Writer CSV + XLSX (Tasks 14–15)
- ✅ CLI flags (Tasks 16–17)
- ✅ TDD across modules + integration smoke test (Task 18)
- ✅ Skill file (Task 20)

**No placeholders:** No TBD/TODO/"implement later" entries. Each step shows actual code or commands.

**Type consistency:** `parse_folder_info` → `FolderInfo` (Task 4); `parse_project_xlsx` → `ProjectRecord` (Task 6); `build_maestra` → `pd.DataFrame` (Task 9); `detect_anomalies` → `list[Anomaly]` (Task 10). Signatures stable across tasks.

**Decisions matching spec:**
- Margen as decimal (Task 8 test)
- Producto normalization to RS/AR/ACC/OTRO (Task 7)
- NV from folder wins (Task 8 test `test_nv_from_folder_not_xlsx`)
- Sin precio → Ganancia=0 (Task 8 test `test_ganancia_zero_when_no_precio`)
- UTF-8 BOM + `;` (Task 14)
- MARGEN_BAJO threshold 0.10 strict (Task 13 test `test_margen_exact_threshold_not_low`)

Plan is internally consistent and covers the spec end-to-end.

---

## Execution Handoff

Plan complete and saved to `docs/superpowers/plans/2026-05-13-analista-costos-fase1.md`. Two execution options:

**1. Subagent-Driven (recommended)** — I dispatch a fresh subagent per task, review between tasks, fast iteration.

**2. Inline Execution** — Execute tasks in this session using executing-plans, batch execution with checkpoints.

Which approach?
