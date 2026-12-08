# Comandos reproducibles del proyecto EL7018 — Grupo 2 (India y Asia Meridional).
# En Windows sin GNU make, usar `mingw32-make` (Strawberry Perl) con los mismos objetivos.

PYTHON ?= python
XLSX   := data/raw/Fichas_TI_EL7018_consolidado.xlsx

.PHONY: all data tables figures report slides clean

all: data tables figures report slides

## 1. Excel maestro -> data/processed/ (JSON, MD y validacion_integridad.md)
data:
	$(PYTHON) scripts/extract_excel.py --xlsx $(XLSX)

## 2. Tablas LaTeX autogeneradas -> report/generated/
tables: data
	$(PYTHON) scripts/generate_latex_fichas.py

## 3. Figuras -> assets/figures/
figures: data
	$(PYTHON) scripts/generate_figures.py

## 4. Informe y presentación
report:
	cd report && latexmk -pdf -interaction=nonstopmode main.tex

slides:
	cd presentation && latexmk -pdf -interaction=nonstopmode main_beamer.tex

clean:
	cd report && latexmk -c main.tex
	cd presentation && latexmk -c main_beamer.tex
