#!/usr/bin/env python3
"""Genera las figuras del informe y de la presentación en assets/figures/ (PDF y PNG).

Contrato: docs/context/04_pipeline_datos_excel.md, sección 2.C.

Figuras:
  fig_matriz_calor_grupo2              configuración de cada unidad de análisis del Grupo 2
                                       en los 10 ítems de lista cerrada (Sección 4)
  fig_distribucion_categorias_regional categorías mayoristas y apertura minorista en la región
  fig_comparacion_global_categorias    categorías mayoristas: Grupo 2 frente al resto del curso
                                       (variante _slide: C4 a C7 agrupadas, para la lámina)

Uso:
  python scripts/generate_figures.py [--json-g2 RUTA] [--json-global RUTA] [--out DIR]

Reglas de diseño (skill de visualización):
- Sin título dentro de la figura: la leyenda del \\caption en LaTeX lo cumple.
- Paleta documentada y validada con validate_palette.py (rampa ordinal azul de 3 pasos y
  categóricas azul/naranja; todas PASS sobre fondo blanco). Texto siempre en tinta de texto,
  nunca en el color de la serie; dentro de las celdas, blanco o casi negro según APCA.
- Marcas finas, extremo de dato redondeado y base recta, 2 pt de separación entre celdas.
- Las fichas vacías se muestran como pendientes; nunca se rellenan ni se cuentan.
"""
from __future__ import annotations

import argparse
import json
import sys
import textwrap
from collections import defaultdict
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch, Rectangle  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
from generate_latex_fichas import ABREVIATURAS, CERRADOS, etiqueta_corta, nombre_corto  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_G2 = ROOT / "data" / "processed" / "grupo2_fichas.json"
DEFAULT_GLOBAL = ROOT / "data" / "processed" / "global_grupos_resumen.json"
DEFAULT_OUT = ROOT / "assets" / "figures"

# ---------------------------------------------------------------------------------------
# Paleta (skill dataviz, references/palette.md; validada con validate_palette.py)
# ---------------------------------------------------------------------------------------
SUPERFICIE = "#ffffff"           # página del PDF
TINTA = "#0b0b0b"                # texto principal
TINTA_2 = "#52514e"              # texto secundario
TINTA_TENUE = "#898781"          # ejes, notas
EJE = "#c3c2b7"                  # línea base
NEUTRO = "#f0efec"               # «no aplica» / «sin información» / pendiente
SERIE_1 = "#2a78d6"              # azul (casilla categórica 1)
SERIE_2 = "#eb6834"              # naranja (casilla categórica 2)
RAMPA = ["#86b6ef", "#2a78d6", "#104281"]  # ordinal 0-1-2 (pasos 250, 450, 650)
TEXTO_EN_RAMPA = [TINTA, "#ffffff", "#ffffff"]  # elegido por APCA (62,4 / -75,6 / -96,7)

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Arial", "Liberation Sans", "DejaVu Sans"],
    "font.size": 8,
    "pdf.fonttype": 42,  # incrusta TrueType (texto seleccionable en el PDF)
    "savefig.facecolor": SUPERFICIE,
    "figure.facecolor": SUPERFICIE,
})

# ---------------------------------------------------------------------------------------
# Escala ordinal de la matriz de calor (codificación descriptiva definida por el Grupo 2)
# 0 = integrado, público o sin mercado; 1 = intermedio; 2 = separado, privado o con mercado.
# Describe el grado de separación de actividades, participación privada y competencia;
# no expresa un juicio sobre qué diseño es mejor (CLAUDE.md §3.5). «No aplica» y
# «Sin información» quedan fuera de la escala (gris).
# ---------------------------------------------------------------------------------------
NIVEL = {
    "integracion_actividades": {"Integración vertical": 0, "Separación parcial": 1, "Separación de actividades": 2},
    "estructura_propiedad": {"Pública": 0, "Mixta": 1, "Privada": 2},
    "existencia_mercado": {"No": 0, "Sí": 2},
    # Categoría: 0 = sin compras a IPP ni competencia (C1); 1 = compra a IPP sin mercado (C2, C3);
    # 2 = mercado mayorista (C4 a C8).
    "categoria_mayorista": {
        "Monopolio verticalmente integrado": 0,
        "Empresa integrada con IPP": 1,
        "Separación de actividades con IPP o licitaciones": 1,
        "Pool obligatorio basado en costos auditados": 2,
        "Pool obligatorio basado en ofertas": 2,
        "Pool voluntario por ofertas con contratos bilaterales físicos": 2,
        "Contratos bilaterales físicos con bolsa de energía": 2,
        "Múltiples mecanismos mayoristas": 2,
    },
    "tipo_despacho": {"Despacho centralizado": 0, "Coexistencia de ambos": 1, "Autodespacho": 2},
    "configuracion_nodal": {"Uninodal": 1, "Multinodal": 2},
    "apertura_minorista": {"Suministro cautivo": 0, "Apertura parcial": 1, "Apertura plena": 2},
    "comercializadores": {"No": 0, "Sí": 2},
    "agregadores": {"No": 0, "Sí": 2},
    "integracion_regional": {"No": 0, "Sí": 2},
}
ENCABEZADO = {
    "integracion_actividades": "Integración\nde activ.",
    "estructura_propiedad": "Propiedad",
    "existencia_mercado": "Mercado\nmayorista",
    "categoria_mayorista": "Categoría\nmayorista",
    "tipo_despacho": "Despacho",
    "configuracion_nodal": "Config.\nnodal",
    "apertura_minorista": "Apertura\nminorista",
    "comercializadores": "Comercia-\nlizadores",
    "agregadores": "Agrega-\ndores",
    "integracion_regional": "Integración\nregional",
}

# ---------------------------------------------------------------------------------------
# Utilidades de dibujo
# ---------------------------------------------------------------------------------------


def _pt_a_datos(fig, ax) -> tuple[float, float]:
    """Unidades de datos por punto tipográfico en x e y (ejes con límites ya fijados)."""
    caja = ax.get_position()
    ancho_pt = caja.width * fig.get_figwidth() * 72
    alto_pt = caja.height * fig.get_figheight() * 72
    x0, x1 = ax.get_xlim()
    y0, y1 = ax.get_ylim()
    return abs(x1 - x0) / ancho_pt, abs(y1 - y0) / alto_pt


def baldosa(ax, fig, x, y, ancho, alto, color, radio_pt=2.0):
    """Rectángulo con esquinas redondeadas iguales en x e y (en puntos)."""
    xpp, ypp = _pt_a_datos(fig, ax)
    rx = radio_pt * xpp
    ax.add_patch(FancyBboxPatch((x, y), ancho, alto, boxstyle=f"round,pad=0,rounding_size={rx}",
                                mutation_aspect=(radio_pt * ypp) / rx, fc=color, ec="none", lw=0))


def barra_h(ax, fig, y, largo, alto, color, radio_pt=2.5):
    """Barra horizontal desde 0: extremo de dato redondeado, base recta."""
    if largo <= 0:
        return
    xpp, ypp = _pt_a_datos(fig, ax)
    rx = radio_pt * xpp
    y0 = y - alto / 2
    if largo <= 2 * rx:
        ax.add_patch(Rectangle((0, y0), largo, alto, fc=color, ec="none", lw=0))
        return
    ax.add_patch(FancyBboxPatch((0, y0), largo, alto, boxstyle=f"round,pad=0,rounding_size={rx}",
                                mutation_aspect=(radio_pt * ypp) / rx, fc=color, ec="none", lw=0))
    ax.add_patch(Rectangle((0, y0), rx, alto, fc=color, ec="none", lw=0))  # base recta


def leyenda(fig, x_in: float, y_in: float, ancho_in: float, entradas, fs: float = 7) -> None:
    """Leyenda horizontal con muestras de color; mide cada texto y salta de línea si no cabe."""
    W, H = fig.get_figwidth(), fig.get_figheight()
    rend = fig.canvas.get_renderer()
    x, y = x_in, y_in
    muestra, hueco, entre = 0.11, 0.05, 0.22
    for color, texto in entradas:
        t = fig.text(0, 0, texto, fontsize=fs, color=TINTA_2, va="center")
        w = t.get_window_extent(rend).width / fig.dpi
        if x > x_in and x + muestra + hueco + w > x_in + ancho_in:
            x, y = x_in, y - 0.18
        fig.add_artist(Rectangle(((x) / W, (y - 0.045) / H), muestra / W, 0.09 / H,
                                 transform=fig.transFigure, fc=color, ec="none"))
        t.set_position(((x + muestra + hueco) / W, y / H))
        x += muestra + hueco + w + entre


def partir(texto: str, ancho: int = 30) -> str:
    return textwrap.fill(texto, width=ancho, break_long_words=False)


def guardar(fig, out: Path, nombre: str) -> None:
    # Sin fecha de creación en los metadatos: el PDF solo cambia si cambian los datos.
    fig.savefig(out / f"{nombre}.pdf", metadata={"CreationDate": None})
    fig.savefig(out / f"{nombre}.png", dpi=300)
    plt.close(fig)


def limpiar_ejes(ax):
    for lado in ("top", "right", "bottom", "left"):
        ax.spines[lado].set_visible(False)
    ax.set_xticks([])
    ax.set_yticks([])


# ---------------------------------------------------------------------------------------
# Datos
# ---------------------------------------------------------------------------------------


def cargar_g2(ruta: Path):
    datos = json.loads(ruta.read_text(encoding="utf-8"))
    fichas = datos["fichas"]
    definicion = {d["clave"]: d for d in datos["items_definicion"]}
    por_pais = defaultdict(list)
    for f in fichas:
        por_pais[f["iso"]].append(f)
    avisos: list[str] = []
    etiquetas = {f["ficha_id"]: etiqueta_corta(f, len(por_pais[f["iso"]]), avisos) for f in fichas}
    categorias = [c for c in definicion["categoria_mayorista"]["opciones"] if c != "Sin información"]
    abrev = dict(ABREVIATURAS)
    abrev.update({c: f"C{i}" for i, c in enumerate(categorias, 1)})
    return datos, fichas, etiquetas, definicion, abrev


def respuestas(f: dict) -> dict:
    return {it["clave"]: it for it in f["items"]}


# ---------------------------------------------------------------------------------------
# 1. Matriz de calor
# ---------------------------------------------------------------------------------------


FORMATO_INFORME = dict(ancho=6.3, izq=1.55, alto_fila=0.27, cab=0.42, pie=0.55,
                       fs_cab=6.5, fs_fila=7.5, fs_celda=7, sufijo="")
# Variante para la lámina 16:9: se dibuja al tamaño final (sin reescalar) y sin leyenda
# (la lámina la escribe en LaTeX). `alto_total` fija la altura de la figura, de modo que
# la fila se ajusta al número de unidades y la matriz siempre cabe en la lámina.
FORMATO_LAMINA = dict(ancho=5.5, izq=1.35, alto_total=2.3, cab=0.27, pie=0.02,
                      fs_cab=5.5, fs_fila=6, fs_celda=5.5, sufijo="_slide", leyenda=False)


def fig_matriz_calor(fichas, etiquetas, abrev, out: Path, formato: dict = FORMATO_INFORME) -> None:
    n_filas, n_cols = len(fichas), len(CERRADOS)
    cab, pie = formato["cab"], formato["pie"]
    alto_fila = formato.get("alto_fila") or (formato["alto_total"] - cab - pie) / n_filas
    alto = cab + n_filas * alto_fila + pie
    ancho = formato["ancho"]
    izq = formato["izq"]  # columna de rótulos (pulgadas)
    fs_cab, fs_fila, fs_celda = formato["fs_cab"], formato["fs_fila"], formato["fs_celda"]
    fig = plt.figure(figsize=(ancho, alto))
    ax = fig.add_axes([izq / ancho, pie / alto, (ancho - izq - 0.05) / ancho, (n_filas * alto_fila) / alto])
    ax.set_xlim(0, n_cols)
    ax.set_ylim(n_filas, 0)
    limpiar_ejes(ax)
    xpp, ypp = _pt_a_datos(fig, ax)
    gx, gy = 2.0 * xpp, 2.0 * ypp  # 2 pt de separación entre celdas

    for j, k in enumerate(CERRADOS):
        ax.text(j + 0.5, -0.18, ENCABEZADO[k], ha="center", va="bottom", fontsize=fs_cab, color=TINTA_2,
                linespacing=1.05)
    for i, f in enumerate(fichas):
        ax.text(-0.12, i + 0.5, nombre_corto(f, etiquetas[f["ficha_id"]]), ha="right", va="center",
                fontsize=fs_fila, color=TINTA)
        if f["estado"] == "vacía":
            baldosa(ax, fig, gx / 2, i + gy / 2, n_cols - gx, 1 - gy, NEUTRO)
            ax.text(n_cols / 2, i + 0.5, "Ficha pendiente: vacía en la base común a la fecha de extracción",
                    ha="center", va="center", fontsize=fs_celda, color=TINTA_2, style="italic")
            continue
        r = respuestas(f)
        for j, k in enumerate(CERRADOS):
            valor = (r.get(k) or {}).get("respuesta")
            nivel = NIVEL[k].get(valor) if valor else None
            color = RAMPA[nivel] if nivel is not None else NEUTRO
            tinta = TEXTO_EN_RAMPA[nivel] if nivel is not None else TINTA_2
            baldosa(ax, fig, j + gx / 2, i + gy / 2, 1 - gx, 1 - gy, color)
            texto = abrev.get(valor, "—") if valor else "vacía"
            ax.text(j + 0.5, i + 0.5, texto, ha="center", va="center", fontsize=fs_celda, color=tinta)

    # Leyenda (la clave de los niveles va también en el \caption; en la lámina, en LaTeX).
    if formato.get("leyenda", True):
        leyenda(fig, izq, pie - 0.13, ancho - izq - 0.05,
                [(RAMPA[0], "Nivel 0: integrado, público o sin mercado"), (RAMPA[1], "Nivel 1: intermedio"),
                 (RAMPA[2], "Nivel 2: separado, privado o con mercado"), (NEUTRO, "No aplica o sin información")],
                fs=fs_cab)
    guardar(fig, out, "fig_matriz_calor_grupo2" + formato["sufijo"])


# ---------------------------------------------------------------------------------------
# 2. Distribución regional (categoría mayorista y apertura minorista)
# ---------------------------------------------------------------------------------------


def _panel_barras(fig, rect, titulo, etiquetas_cat, valores, escala):
    """Panel de barras horizontales; `escala` = máximo común (total de unidades con ficha)."""
    ax = fig.add_axes(rect)
    n = len(etiquetas_cat)
    ax.set_xlim(0, escala * 1.15)
    ax.set_ylim(n - 0.5, -0.5)
    limpiar_ejes(ax)
    ax.axvline(0, color=EJE, lw=0.8)
    for i, (cat, v) in enumerate(zip(etiquetas_cat, valores)):
        ax.text(-0.03 * escala, i, partir(cat, 30), ha="right", va="center", fontsize=7.5, color=TINTA,
                linespacing=1.0)
        barra_h(ax, fig, i, v, 0.5, SERIE_1)
        ax.text(v + 0.03 * escala, i, str(v), ha="left", va="center", fontsize=7.5,
                color=TINTA if v else TINTA_TENUE)
    ax.text(-0.03 * escala, -0.85, titulo, ha="right", va="bottom", fontsize=8, color=TINTA, weight="bold")
    return ax


def fig_distribucion_regional(fichas, definicion, out: Path) -> None:
    con_datos = [f for f in fichas if f["estado"] != "vacía"]
    cats = definicion["categoria_mayorista"]["opciones"]
    aper = definicion["apertura_minorista"]["opciones"]
    cuenta_cat = [sum(1 for f in con_datos if respuestas(f)["categoria_mayorista"]["respuesta"] == c) for c in cats]
    cuenta_ap = [sum(1 for f in con_datos if respuestas(f)["apertura_minorista"]["respuesta"] == a) for a in aper]
    escala = len(con_datos)  # misma escala en ambos paneles: unidades con ficha

    ancho, alto = 6.3, 3.0
    fig = plt.figure(figsize=(ancho, alto))
    base, h = 0.04, 0.84
    fila = h / len(cats)
    # Panel izquierdo: rótulos largos partidos en dos líneas (1,95 in); derecho: rótulos cortos.
    _panel_barras(fig, [1.95 / ancho, base, 1.6 / ancho, h], "Categoría mayorista", cats, cuenta_cat, escala)
    _panel_barras(fig, [4.6 / ancho, base + fila * (len(cats) - len(aper)), 1.6 / ancho, fila * len(aper)],
                  "Apertura minorista", aper, cuenta_ap, escala)
    guardar(fig, out, "fig_distribucion_categorias_regional")


# ---------------------------------------------------------------------------------------
# 3. Comparación global de categorías mayoristas
# ---------------------------------------------------------------------------------------


def fig_comparacion_global(glob: dict, definicion, out: Path) -> None:
    cats = definicion["categoria_mayorista"]["opciones"]
    g2 = glob["conteos_grupo2"]["categoria_mayorista"]
    resto = glob["conteos_resto_grupos"]["categoria_mayorista"]
    sin_dato = "(vacío o fuera de lista)"
    filas = list(cats) + ([sin_dato] if g2.get(sin_dato) or resto.get(sin_dato) else [])
    n_g2, n_resto = sum(g2.values()), sum(resto.values())
    pct_g2 = [100 * g2.get(c, 0) / n_g2 for c in filas]
    pct_resto = [100 * resto.get(c, 0) / n_resto for c in filas]
    rotulos = [("Sin dato (vacía o fuera de lista)" if c == sin_dato else c) for c in filas]
    grupos_con_datos = sum(1 for g in glob["grupos"] if g["grupo"] != 2 and g["fichas_con_contenido"] > 0)

    ancho, alto = 6.3, 3.9
    fig = plt.figure(figsize=(ancho, alto))
    izq = 2.0
    ax = fig.add_axes([izq / ancho, 0.03, (ancho - izq - 0.35) / ancho, 0.84])
    n = len(filas)
    vmax = max(pct_g2 + pct_resto)
    ax.set_xlim(0, vmax * 1.15)
    ax.set_ylim(n - 0.5, -0.5)
    limpiar_ejes(ax)
    ax.axvline(0, color=EJE, lw=0.8)
    alto_barra, sep = 0.34, 0.02
    for i, rot in enumerate(rotulos):
        ax.text(-0.02 * vmax, i, partir(rot, 32), ha="right", va="center", fontsize=7.5, color=TINTA,
                linespacing=1.0)
        for desplaz, v, color in ((-(alto_barra / 2 + sep), pct_g2[i], SERIE_1),
                                  (alto_barra / 2 + sep, pct_resto[i], SERIE_2)):
            barra_h(ax, fig, i + desplaz, v, alto_barra, color, radio_pt=2.0)
            ax.text(v + 0.012 * vmax, i + desplaz, f"{v:.0f} %", ha="left", va="center", fontsize=6.5,
                    color=TINTA_2 if v else TINTA_TENUE)
    # Leyenda (dos series): muestra y tamaño de cada una.
    leyenda(fig, izq, alto - 0.2, ancho - izq - 0.1,
            [(SERIE_1, f"Grupo 2, Asia meridional (n = {n_g2} unidades)"),
             (SERIE_2, f"Resto del curso, {grupos_con_datos} grupos (n = {n_resto} unidades)")], fs=7.5)
    guardar(fig, out, "fig_comparacion_global_categorias")


def fig_comparacion_global_lamina(glob: dict, definicion, out: Path) -> None:
    """Variante para lámina: las cuatro categorías con mercado (C4 a C7) se agrupan en una fila
    y se dibuja al tamaño final (sin reescalar) para que el texto quede en 7 pt."""
    cats = [c for c in definicion["categoria_mayorista"]["opciones"] if c != "Sin información"]
    g2 = glob["conteos_grupo2"]["categoria_mayorista"]
    resto = glob["conteos_resto_grupos"]["categoria_mayorista"]
    n_g2, n_resto = sum(g2.values()), sum(resto.values())
    filas = [
        ("Monopolio integrado (C1)", [cats[0]]),
        ("Integrada con IPP (C2)", [cats[1]]),
        ("Separación con IPP (C3)", [cats[2]]),
        ("Pool o bolsa (C4 a C7)", cats[3:7]),
        ("Múltiples mecanismos (C8)", [cats[7]]),
        ("Sin información o sin dato", ["Sin información", "(vacío o fuera de lista)"]),
    ]
    pct_g2 = [100 * sum(g2.get(c, 0) for c in cs) / n_g2 for _, cs in filas]
    pct_resto = [100 * sum(resto.get(c, 0) for c in cs) / n_resto for _, cs in filas]
    grupos_con_datos = sum(1 for g in glob["grupos"] if g["grupo"] != 2 and g["fichas_con_contenido"] > 0)

    ancho, alto = 3.45, 2.3
    fig = plt.figure(figsize=(ancho, alto))
    izq = 1.42
    ax = fig.add_axes([izq / ancho, 0.02, (ancho - izq - 0.3) / ancho, 0.83])
    n = len(filas)
    vmax = max(pct_g2 + pct_resto)
    ax.set_xlim(0, vmax * 1.12)
    ax.set_ylim(n - 0.5, -0.5)
    limpiar_ejes(ax)
    ax.axvline(0, color=EJE, lw=0.8)
    alto_barra, sep = 0.36, 0.02
    for i, (rot, _) in enumerate(filas):
        ax.text(-0.03 * vmax, i, rot, ha="right", va="center", fontsize=7, color=TINTA)
        for desplaz, v, color in ((-(alto_barra / 2 + sep), pct_g2[i], SERIE_1),
                                  (alto_barra / 2 + sep, pct_resto[i], SERIE_2)):
            barra_h(ax, fig, i + desplaz, v, alto_barra, color, radio_pt=1.5)
            ax.text(v + 0.015 * vmax, i + desplaz, f"{v:.0f} %", ha="left", va="center", fontsize=6,
                    color=TINTA_2 if v else TINTA_TENUE)
    leyenda(fig, 0.05, alto - 0.12, ancho - 0.1,
            [(SERIE_1, f"Grupo 2, Asia meridional (n = {n_g2})"),
             (SERIE_2, f"Resto del curso, {grupos_con_datos} grupos (n = {n_resto})")], fs=6.5)
    guardar(fig, out, "fig_comparacion_global_categorias_slide")


# ---------------------------------------------------------------------------------------
# Programa principal
# ---------------------------------------------------------------------------------------


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json-g2", type=Path, default=DEFAULT_G2)
    ap.add_argument("--json-global", type=Path, default=DEFAULT_GLOBAL)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    args = ap.parse_args(argv)
    for ruta in (args.json_g2, args.json_global):
        if not ruta.exists():
            print(f"No existe {ruta}. Ejecuta antes: python scripts/extract_excel.py", file=sys.stderr)
            return 2
    args.out.mkdir(parents=True, exist_ok=True)

    _, fichas, etiquetas, definicion, abrev = cargar_g2(args.json_g2)
    glob = json.loads(args.json_global.read_text(encoding="utf-8"))

    fig_matriz_calor(fichas, etiquetas, abrev, args.out)
    fig_matriz_calor(fichas, etiquetas, abrev, args.out, FORMATO_LAMINA)
    fig_distribucion_regional(fichas, definicion, args.out)
    fig_comparacion_global(glob, definicion, args.out)
    fig_comparacion_global_lamina(glob, definicion, args.out)

    con = sum(1 for f in fichas if f["estado"] != "vacía")
    print(f"Figuras en {args.out}: 4 (PDF y PNG; la matriz y la comparación global también en versión para lámina). Unidades del Grupo 2 con ficha: {con} de {len(fichas)}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
