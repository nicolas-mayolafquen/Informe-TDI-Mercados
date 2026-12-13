# Comandos reproducibles del proyecto EL7018 — Grupo 2 (India y Asia Meridional).
# En Windows sin GNU make, usar `mingw32-make` (Strawberry Perl) con los mismos objetivos.
#
# Las reglas de datos dependen de archivos: `make tables` solo vuelve a extraer el Excel
# si cambió el Excel o el script de extracción.

PYTHON  ?= python
XLSX    := data/raw/Fichas_TI_EL7018_consolidado.xlsx
JSON    := data/processed/grupo2_fichas.json
GLOBAL  := data/processed/global_grupos_resumen.json
TABLAS  := report/generated/fichas_grupo2.tex
FIGURAS := assets/figures/fig_matriz_calor_grupo2.pdf

.PHONY: all data tables figures report report20 report20-sin-negritas slides fuentes-revision fuentes clean

all: tables figures report slides

## 1. Excel maestro -> data/processed/ (JSON, MD y validacion_integridad.md)
data: $(JSON)

$(JSON): $(XLSX) scripts/extract_excel.py
	$(PYTHON) scripts/extract_excel.py --xlsx $(XLSX)

## 2. Tablas LaTeX autogeneradas -> report/generated/
tables: $(TABLAS)

$(TABLAS): $(JSON) scripts/generate_latex_fichas.py
	$(PYTHON) scripts/generate_latex_fichas.py

## 3. Figuras -> assets/figures/ (PDF y PNG)
figures: $(FIGURAS)

$(FIGURAS): $(JSON) $(GLOBAL) scripts/generate_figures.py scripts/generate_latex_fichas.py
	$(PYTHON) scripts/generate_figures.py

## 4. Informe y presentación (-g fuerza la pasada completa cuando aparecen tablas nuevas)
report: tables figures
	cd report && latexmk -g -pdf -interaction=nonstopmode main.tex

# Versión de 10 a 20 páginas sin anexos (indicación docente de diciembre de 2026).
report20: tables figures
	cd report && latexmk -g -pdf -interaction=nonstopmode main_20paginas.tex

# Variante sin títulos de párrafo en negrita (mismo texto y cifras).
report20-sin-negritas: tables figures
	cd report && latexmk -g -pdf -interaction=nonstopmode main_20paginas_sin_negritas.tex

slides: tables figures
	cd presentation && latexmk -g -pdf -interaction=nonstopmode main_beamer.tex

## 5. Revisión de fuentes (data/fuentes/; docs/context/04 §2.D)
# Sincroniza la planilla de revisión con el Excel y consulta las URL nuevas (usa la red).
fuentes-revision: $(JSON)
	$(PYTHON) scripts/fuentes_revision.py actualizar

# Celdas «Fuente o enlace» para pegar en el Excel del curso y fuentes en formato amplio (sin red).
fuentes: $(JSON)
	$(PYTHON) scripts/fuentes_revision.py celdas
	$(PYTHON) scripts/fuentes_revision.py detalle

clean:
	cd report && latexmk -c main.tex
	cd presentation && latexmk -c main_beamer.tex
