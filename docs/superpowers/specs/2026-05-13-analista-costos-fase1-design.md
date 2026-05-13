# Analista de Costos — Fase 1: Pipeline de datos + Planilla maestra

**Fecha:** 2026-05-13
**Autor:** comercial@racklog.cl (con asistencia de Claude)
**Estado:** Aprobado para implementación

## Contexto

Racklog Chile mantiene en `COSTO PROYECTOS 2026/` un análisis de costos por
proyecto (un xlsx por proyecto, agrupados en carpetas mensuales). Cada xlsx
calcula el costo final (MAT+MO+CIF+G.A), el precio de venta y la ganancia.

Hoy existe una "Maestra FEBRERO.xlsx" mantenida a mano que consolida los
proyectos del mes. Esto no escala: los archivos crecen, los formatos divergen,
y no hay visibilidad consolidada del año.

## Objetivo de la Fase 1

Construir un pipeline de datos que:

1. Lea automáticamente los 37 xlsx existentes (Enero/Febrero/Marzo 2026).
2. Produzca una planilla maestra consolidada (`data/Maestra 2026.xlsx`).
3. Exporte la data plana en CSV (`data/proyectos.csv`) lista para que un
   dashboard futuro (Fase 3 — Streamlit) la consuma.
4. Detecte y reporte anomalías de datos (`data/anomalias.csv`).

**Fuera de alcance en Fase 1:** informes diarios (Fase 2), dashboard web
(Fase 3), envío por email, persistencia histórica de corridas.

## Arquitectura

```
jacquelineracklog/
├── .claude/skills/analista-costos/
│   └── SKILL.md                      ← Cómo invocar (comandos, triggers)
│
├── claude/analista_costos/           ← Paquete Python (lógica)
│   ├── __init__.py
│   ├── parser.py                     ← Lee 1 xlsx → ProjectRecord
│   ├── builder.py                    ← N ProjectRecord → DataFrame maestra
│   ├── quality.py                    ← Detecta anomalías
│   ├── writer.py                     ← Escribe xlsx + CSVs
│   └── cli.py                        ← Entry point (argparse)
│
├── claude/tests/
│   ├── conftest.py                   ← Fixtures xlsx generados programáticamente
│   ├── test_parser.py
│   ├── test_builder.py
│   ├── test_quality.py
│   ├── test_writer.py
│   └── test_integration.py           ← Smoke test sobre datos reales
│
├── COSTO PROYECTOS 2026/             ← (existe) Fuente de datos
│
├── data/                             ← (nuevo) Salidas
│   ├── Maestra 2026.xlsx
│   ├── proyectos.csv
│   └── anomalias.csv
│
├── docs/superpowers/specs/
│   └── 2026-05-13-analista-costos-fase1-design.md
│
└── requirements.txt                  ← openpyxl, pandas, pytest
```

**Flujo:**

```
[37 xlsx]  →  parser.py  →  list[ProjectRecord]  →  quality.py  →  anomalias
                                                  →  builder.py  →  DataFrame
                                                                 →  writer.py
                                                                 →  data/*
```

## Modelo de datos

La planilla maestra tiene **13 columnas** por proyecto:

| Columna | Origen | Notas |
|---|---|---|
| `Mes` | Nombre del folder mes | "ENERO 2026", "FEBRERO 2026", "MARZO 2026" |
| `Proyecto` | Celda a la derecha de "Proyecto:" en `COSTO PROY` | Strings normalizados (sin tabs ni espacios múltiples) |
| `Cliente` | Parse del nombre del folder: `NV XXXX - <CLIENTE> (...)` | Para agrupar |
| `Producto` | Sufijo `(RS)/(AR)/(ACC)/(...)` del folder, **normalizado a código limpio** | `ALT RS` → `RS`, `RS-AR` → `RS-AR` |
| `NV` | **Nombre del folder** (manda sobre xlsx interno) | String, puede ser "XXX" |
| `Vendedor` | xlsx si existe, sino vacío | "MB", "JB", "JBS", "FCH", "-" |
| `Costo total` | Celda "COSTO FINAL PROYECTO + CIF" | float |
| `Precio venta` | Celda "PRECIO VENTA VENDEDOR" | float o vacío |
| `Descuento (%)` | xlsx si existe | float o "-" |
| `Ganancia` | `Precio venta − Costo total` (calculado) | Si no hay Precio Venta → 0 |
| `Margen %` | `Ganancia / Precio venta` | **Decimal** (0.15 = 15%); vacío si no hay venta |
| `Estado` | Derivado | "Facturado" / "Pendiente venta" |
| `Archivo origen` | Path relativo al xlsx | Para auditoría |

### Convenciones confirmadas

- **Sin Precio Venta:** Ganancia = 0 (igual que la convención existente en Maestra FEBRERO).
- **NV del folder manda** sobre el del xlsx interno. Si difieren → anomalía `NV_MISMATCH`.
- **Varios xlsx en un folder:** una fila por xlsx. Si los nombres coinciden exactamente
  (caso SKECHERS), se reporta como anomalía `XLSX_DUPLICADO` y se usan **ambos** (el
  usuario decide cuál borrar manualmente).
- **Producto normalizado:** mapeo a códigos limpios (`RS`, `AR`, `ACC`, `RS-AR`). Sufijos
  no mapeables (ej. `(PORTABOBINAS)`) → `OTRO`, con anomalía `PRODUCTO_NO_NORMALIZADO`.

## Parser (`parser.py`)

**Interfaz:**

```python
@dataclass
class ProjectRecord:
    # Información del folder
    mes: str
    nv_folder: str
    cliente: str
    producto_raw: str
    archivo_origen: Path

    # Información del xlsx (COSTO PROY)
    proyecto: str | None
    nv_xlsx: str | None
    vendedor: str | None
    fecha_ingreso_nv: date | None
    fecha_fabricacion_inicio: date | None
    fecha_fabricacion_fin: date | None
    cif: float | None
    ga: float | None
    costo_total: float | None
    precio_venta_lista: float | None
    precio_venta_vendedor: float | None
    descuento_pct: float | None
    ganancia_xlsx: float | None         # solo para validación contra cálculo

def parse_project_xlsx(path: Path) -> ProjectRecord: ...
```

**Reglas de extracción:**

- Busca etiquetas por **contenido del string** (`"COSTO FINAL"`, `"PRECIO VENTA VENDEDOR"`,
  `"GANANCIA"`), no por posición fija de celda. Los xlsx tienen el dato en posiciones que varían.
- Para una etiqueta encontrada, el valor es **la primera celda numérica grande** en la misma fila
  (umbral: > 1.000 para evitar capturar índices de fila o "%").
- Lee con `data_only=True` para obtener valores calculados (no fórmulas).
- Si una etiqueta no se encuentra → campo `None`. El parser **no lanza excepción** por campos
  faltantes (eso lo decide `quality.py`).

**Información del folder:**

- `nv_folder` ← regex `NV (\d+|XXX)` del nombre del folder
- `cliente` ← captura entre el guión y el paréntesis
- `producto_raw` ← contenido del último paréntesis
- `mes` ← nombre del folder padre del proyecto

## Builder (`builder.py`)

**Interfaz:**

```python
def build_maestra(records: list[ProjectRecord]) -> pd.DataFrame: ...
```

**Pasos:**

1. Construye una fila por `ProjectRecord` con las 13 columnas.
2. Calcula campos derivados:
   - `Ganancia = Precio venta − Costo total` (si hay precio venta; si no, `0`)
   - `Margen % = Ganancia / Precio venta` (si hay venta y > 0; si no, vacío)
   - `Estado = "Facturado"` si hay precio venta, `"Pendiente venta"` si no
3. Normaliza strings: trim + colapsa whitespace múltiple.
4. Normaliza producto a código limpio (`ALT RS` → `RS`, etc.).
5. Ordena por `Mes` (cronológico) y luego por `NV` ascendente.
6. Devuelve un único DataFrame "plano".

**Restricciones de diseño:**

- No lee ni escribe archivos. Solo transforma `records → DataFrame`.
- No detecta anomalías (responsabilidad de `quality.py`).
- Es la **única fuente de verdad** que el writer usa para generar todas las hojas.

## Quality (`quality.py`)

**Interfaz:**

```python
@dataclass
class Anomaly:
    severidad: Literal["ERROR", "WARN", "INFO"]
    tipo: str
    nv: str
    archivo: Path
    mensaje: str
    detalle: str | None = None

def detect_anomalies(records: list[ProjectRecord]) -> list[Anomaly]: ...
```

**Tipos detectados:**

| Severidad | Tipo | Disparador |
|---|---|---|
| ERROR | `NV_AUSENTE` | Folder se llama "NV XXX" o NV no parseable |
| ERROR | `COSTO_FALTANTE` | No se encontró "COSTO FINAL PROYECTO + CIF" |
| WARN | `NV_MISMATCH` | `nv_folder != nv_xlsx` |
| WARN | `GANANCIA_DIVERGE` | `\|ganancia_calculada − ganancia_xlsx\| > 1` |
| WARN | `XLSX_DUPLICADO` | Mismo folder, múltiples xlsx con costos distintos |
| WARN | `PRODUCTO_NO_NORMALIZADO` | Sufijo del paréntesis no mapea a código limpio |
| WARN | `MARGEN_NEGATIVO` | `Ganancia < 0` |
| INFO | `SIN_PRECIO_VENTA` | Costo cargado pero sin Precio Venta |
| INFO | `MARGEN_BAJO` | `0 < Margen % < 0.10` |

**Política:**

- `quality.py` **nunca rompe el proceso**. Solo reporta.
- Los registros con anomalías `ERROR` se **excluyen** de la maestra (data inválida).
- Los `WARN` e `INFO` se **incluyen** en la maestra (con anomalía reportada aparte).
- El CLI retorna código de salida ≠ 0 si hubo `ERROR`s.

## Writer (`writer.py`)

**Interfaz:**

```python
def write_maestra_xlsx(df: pd.DataFrame, output_path: Path) -> None: ...
def write_proyectos_csv(df: pd.DataFrame, output_path: Path) -> None: ...
def write_anomalias_csv(anomalias: list[Anomaly], output_path: Path) -> None: ...
```

**Maestra XLSX:**

- Hoja `Consolidado`: todos los registros válidos (sin ERROR), todas las columnas.
- Una hoja por mes (`ENERO 2026`, `FEBRERO 2026`, `MARZO 2026`): subset filtrado del consolidado.
- Formato de celdas: montos como número con separador de miles, margen como porcentaje.
- Header en negrita, primera fila congelada.

**CSV:**

- `proyectos.csv`: UTF-8 con BOM (para Excel chileno), separador `;`.
- `anomalias.csv`: UTF-8 con BOM, separador `;`.

## CLI (`cli.py`)

**Comandos:**

```bash
python -m claude.analista_costos --build            # construye todo
python -m claude.analista_costos --validate-only    # solo quality, no escribe
python -m claude.analista_costos --month "MARZO 2026"   # procesa un mes
python -m claude.analista_costos --help
```

**Salida en consola (build exitoso):**

```
[1/4] Buscando xlsx en COSTO PROYECTOS 2026/ ... 37 archivos
[2/4] Parseando proyectos ............................... 37/37
[3/4] Detectando anomalías .............................. 12 hallazgos
       └─ 2 ERROR, 7 WARN, 3 INFO  (detalle → data/anomalias.csv)
[4/4] Escribiendo salidas ...
       ✓ data/Maestra 2026.xlsx          (4 hojas)
       ✓ data/proyectos.csv              (35 filas válidas)
       ✓ data/anomalias.csv              (12 hallazgos)

Resumen económico:
  Ganancia YTD acumulada:  $XX.XXX.XXX
  Mejor mes:               FEBRERO 2026
  Proyectos con pérdida:   2
```

## Skill (`.claude/skills/analista-costos/SKILL.md`)

```markdown
---
name: analista-costos
description: Use when the user wants to consolidate project cost data
  from COSTO PROYECTOS 2026/, build the master spreadsheet, validate
  data quality, or check P&L per project. Triggers on: "analiza costos",
  "construir maestra", "validar proyectos", "ganancia por proyecto".
---

# Analista de Costos Racklog

You are a data analyst for Racklog Chile. Your job is to consolidate
per-project cost data from `COSTO PROYECTOS 2026/` into a master
spreadsheet and surface gains, losses, and data quality issues.

## How to invoke

Run: `python -m claude.analista_costos --build`

## When you're invoked

1. Run the build command.
2. Read the anomalies CSV and summarize ERRORs and WARNs in chat.
3. Confirm the high-level numbers (YTD, # proyectos, top/flop).
```

## Testing

**TDD desde el inicio** — antes de cada módulo se escriben sus tests.

| Test file | Cubre |
|---|---|
| `test_parser.py` | Extracción correcta de costo/precio/ganancia · Robustez ante etiquetas en celdas distintas · `None` en campos faltantes · Normalización de strings |
| `test_builder.py` | Cálculo ganancia=venta−costo · Ganancia=0 sin venta · Margen como decimal · Normalización de productos · Ordenamiento |
| `test_quality.py` | Detecta cada tipo de anomalía con la severidad correcta · Umbral de margen bajo (0.10) · Tolerancia GANANCIA_DIVERGE (1 peso) |
| `test_writer.py` | 4 hojas creadas · Consolidado excluye ERRORs · CSV es UTF-8 parseable |
| `test_integration.py` | Smoke test sobre data real: no crashea, 3 archivos generados, total filas + ERRORs = 37 |

**Fixtures:**

- Generadas programáticamente en `conftest.py` con `openpyxl` para ser reproducibles.
- `canonical.xlsx`, `no_precio.xlsx`, `nv_mismatch.xlsx`, `xlsx_duplicado_a.xlsx`, `xlsx_duplicado_b.xlsx`.

**Comando:**

```bash
pytest claude/tests/ -v
```

## Decisiones explícitas (no negociables en Fase 1)

- **Margen** como decimal (no porcentaje en número).
- **Producto** normalizado a código limpio (RS/AR/ACC/RS-AR/OTRO).
- **NV** del folder manda sobre el del xlsx.
- **Sin Precio Venta** → Ganancia = 0 (no se excluye de la maestra).
- **Duplicados** se reportan, no se resuelven automáticamente.
- **Encoding CSV:** UTF-8 BOM + separador `;` (Excel en Chile).
- **Fase 1 no toca** el formato de los xlsx fuente (read-only).

## Lo que queda para Fase 2 y 3

- **Fase 2** — Informe diario (markdown + xlsx) con resumen ejecutivo, top/flop,
  alertas y cortes por dimensiones (Vendedor, Producto, Cliente, mes vs mes).
  Invocado por `/informe-costos`.
- **Fase 3** — Dashboard web Streamlit que lee `data/proyectos.csv`.
