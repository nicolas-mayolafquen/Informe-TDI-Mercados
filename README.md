# EL7018 — Mercados eléctricos en India y Asia Meridional (Grupo 2)

Trabajo de investigación del curso **EL7018 – Mercados Internacionales de la Energía** (Primavera 2026, DIE-FCFM, Universidad de Chile).
Alcance: Afganistán (AF), Bangladés (BD), Bután (BT), India (IN), Maldivas (MV), Nepal (NP), Pakistán (PK) y Sri Lanka (LK). Fecha de corte: noviembre de 2026.

Entregables:

- `report/main.tex`: informe final (5 secciones).
- `presentation/main_beamer.tex`: presentación Beamer 16:9.

El contexto completo para el asistente está en [CLAUDE.md](CLAUDE.md) y en [docs/context/](docs/context/).

## Requisitos

- Python ≥ 3.10 con `pip install -r requirements.txt`.
- Distribución LaTeX con `latexmk` y `biber` (MiKTeX o TeX Live).
- GNU make opcional (en Windows, `mingw32-make` funciona con el mismo `Makefile`).

## Flujo reproducible

| Paso | Comando | Salida |
|---|---|---|
| 1. Extraer y auditar el Excel maestro | `make data` o `python scripts/extract_excel.py` | `data/processed/*.json`, `*.md`, `validacion_integridad.md` |
| 2. Tablas LaTeX | `make tables` | `report/generated/*.tex` |
| 3. Figuras | `make figures` | `assets/figures/*.pdf` |
| 4. Informe | `make report` | `report/main.pdf` |
| 5. Presentación | `make slides` | `presentation/main_beamer.pdf` |

Revisa `data/processed/validacion_integridad.md` cada vez que cambie el Excel, antes de tocar el LaTeX.

## Reglas de datos

- **Fuente única de verdad:** `data/raw/Fichas_TI_EL7018_consolidado.xlsx`. No se editan a mano los archivos en `data/processed/` ni en `report/generated/`.
- `data/raw/` es inmutable: si el curso publica una versión nueva del Excel, reemplaza el archivo con el mismo nombre y vuelve a ejecutar `make data`.
