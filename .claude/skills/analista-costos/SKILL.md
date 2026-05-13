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

**Known data variation:** Some folders contain `NP ...xlsx` (Nota de Pedido)
files instead of or in addition to `NV ...xlsx` (Nota de Venta). NP files
use different labels (`COSTO + CIF + GASTOS`, `PRECIO VENTA REAL`,
`GANANCIA MATERIALES`). The current parser does NOT extract from these
labels — those files surface as `COSTO_FALTANTE` anomalies. Future work:
add NP label aliases or skip NP files when an NV exists in the same folder.

## Spec & design

Full design: `docs/superpowers/specs/2026-05-13-analista-costos-fase1-design.md`
Implementation plan: `docs/superpowers/plans/2026-05-13-analista-costos-fase1.md`
