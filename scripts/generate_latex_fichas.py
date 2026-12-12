#!/usr/bin/env python3
"""Genera las tablas LaTeX del Grupo 2 desde data/processed/grupo2_fichas.json.

Contrato: docs/context/04_pipeline_datos_excel.md, sección 2.B.

Salidas del informe (en --out, por defecto report/generated/; no editar a mano):
  tabla_unidades_analisis.tex     resumen de unidades de análisis (Sección 1)
  tabla_comparativa_regional.tex  matriz de los 10 ítems cerrados (Sección 4)
  fichas_grupo2.tex               fichas completas en longtable (Anexo A)

Salidas de la presentación (en --out-slides, por defecto presentation/generated/):
  alcance_slide.tex               países, unidades de análisis y estado de cada ficha
  ficha_slide_<ISO>.tex           respuestas cerradas del país (una columna por subsistema)
  fuentes_slide_<ISO>.tex         URL distintas y dominios más citados en las fichas del país
  fuentes_respaldo_slide.tex      fuentes por ficha (lámina de respaldo)

Uso:
  python scripts/generate_latex_fichas.py [--json RUTA] [--out DIR] [--out-slides DIR]

Reglas:
- Los textos se copian íntegros desde el JSON (que a su vez viene del Excel). Solo se
  escapan para LaTeX; nunca se resumen ni se completan.
- Las fichas vacías se listan como pendientes y las celdas vacías llevan \\pendiente,
  para que el log de LaTeX cuente lo que falta.
- Cada archivo es autocontenido: trae su entorno, \\caption y \\label.
- Un carácter que pdflatex no pueda componer detiene el script e indica dónde está.
"""
from __future__ import annotations

import argparse
import json
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))
from extract_excel import _URL, norm, recortar_url  # noqa: E402  (misma detección de URLs que la extracción)

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_JSON = ROOT / "data" / "processed" / "grupo2_fichas.json"
DEFAULT_OUT = ROOT / "report" / "generated"
DEFAULT_OUT_SLIDES = ROOT / "presentation" / "generated"
CITA_BASE = r"\cite{el7018_base_fichas}"

CERRADOS = [
    "integracion_actividades", "estructura_propiedad", "existencia_mercado", "categoria_mayorista", "tipo_despacho",
    "configuracion_nodal", "apertura_minorista", "comercializadores", "agregadores", "integracion_regional",
]
# Encabezados cortos de la matriz comparativa (el nombre completo va en la leyenda).
ENCABEZADO_CORTO = {
    "integracion_actividades": "Integr. de activi\\-dades",
    "estructura_propiedad": "Propie\\-dad",
    "existencia_mercado": "Merca\\-do mayo\\-rista",
    "categoria_mayorista": "Catego\\-ría mayo\\-rista",
    "tipo_despacho": "Despa\\-cho",
    "configuracion_nodal": "Config. nodal",
    "apertura_minorista": "Aper\\-tura mino\\-rista",
    "comercializadores": "Comer\\-cia\\-liza\\-dores",
    "agregadores": "Agre\\-ga\\-dores",
    "integracion_regional": "Integr. regio\\-nal",
}
# Abreviaturas de las respuestas cerradas. La categoría mayorista se numera C1..C8 según
# el orden de la hoja «Categorías mayoristas» (se arma en tiempo de ejecución).
ABREVIATURAS = {
    "Integración vertical": "IV",
    "Separación parcial": "SP",
    "Separación de actividades": "SA",
    "Pública": "Púb.",
    "Privada": "Priv.",
    "Mixta": "Mixta",
    "Sí": "Sí",
    "No": "No",
    "Despacho centralizado": "Cent.",
    "Autodespacho": "Auto.",
    "Coexistencia de ambos": "Coex.",
    "Uninodal": "Uni.",
    "Multinodal": "Multi.",
    "Suministro cautivo": "Caut.",
    "Apertura parcial": "Parc.",
    "Apertura plena": "Plena",
    "Sin información": "S/I",
    "No aplica": "N/A",
}
# Etiquetas cortas para países con varias fichas: (ISO, texto que debe aparecer en el
# nombre del sistema, etiqueta). Si ninguna calza, se usa el ficha_id y se avisa.
ETIQUETAS_SUBSISTEMA = [
    ("PK", "NGC", "Red Nacional"),
    ("PK", "K-Electric", "K-Electric"),
    ("PK", "Azad Jammu", "AJK"),
    ("PK", "Gilgit", "Gilgit-Baltistán"),
    ("LK", "LKA-1", "red nacional"),
    ("LK", "LKA-2", "islas de Jaffna"),
    ("MV", "Gran Malé", "Gran Malé"),
    ("MV", "Redes insulares aisladas", "islas STELCO"),
    ("MV", "Eydhafushi", "Eydhafushi"),
    ("IN", "nacional de India", "nacional"),
    ("IN", "empresas estatales separadas", "estados separados"),
    ("IN", "distribución privada", "distribución privada"),
    ("IN", "una empresa estatal concentra", "estados semiintegrados"),
    ("IN", "departamento de energía", "departamentos"),
    ("IN", "Lakshadweep", "Lakshadweep"),
    ("MV", "Dhuvaafaru", "Dhuvaafaru"),
    ("MV", "Maamigili", "Maamigili"),
    ("MV", "Resorts", "resorts"),
]

# ---------------------------------------------------------------------------------------
# Escapado LaTeX
# ---------------------------------------------------------------------------------------

_ESPECIALES = {
    "\\": r"\textbackslash{}", "&": r"\&", "%": r"\%", "$": r"\$", "#": r"\#", "_": r"\_",
    "{": r"\{", "}": r"\}", "~": r"\textasciitilde{}", "^": r"\textasciicircum{}",
}
# Caracteres fuera de Latin-1 que pdflatex no compone con inputenc: se traducen.
_UNICODE = {
    "≥": r"$\geq$", "≤": r"$\leq$", "→": r"$\rightarrow$", "←": r"$\leftarrow$", "≈": r"$\approx$",
    "−": "-", "‑": "-", " ": "~", "​": "", "﻿": "",
}
# Caracteres fuera de Latin-1 que inputenc (utf8) sí compone.
_ADMITIDOS = set("–—‘’‚“”„†‡•…‰‹›€")


class CaracterNoAdmitido(ValueError):
    pass


def _escapar(texto: str, donde: str) -> str:
    """Escapa una línea de texto plano (sin saltos de línea)."""
    salida = []
    for ch in texto:
        if ch in _ESPECIALES:
            salida.append(_ESPECIALES[ch])
        elif ch in _UNICODE:
            salida.append(_UNICODE[ch])
        elif ord(ch) < 0x7F or 0xA0 <= ord(ch) <= 0xFF or ch in _ADMITIDOS:
            salida.append(ch)
        else:
            raise CaracterNoAdmitido(f"Carácter U+{ord(ch):04X} ({unicodedata.name(ch, '?')}) en {donde}: "
                                     f"agrégalo a _UNICODE en scripts/generate_latex_fichas.py.")
    return "".join(salida)


def _unir_lineas(lineas: list[str]) -> str:
    return r"\newline ".join(ln.strip() for ln in lineas if ln.strip())


def tex(texto: str | None, donde: str = "") -> str:
    """Escapa texto plano para LaTeX; los saltos de línea pasan a \\newline."""
    if not texto:
        return ""
    return _unir_lineas([_escapar(ln, donde) for ln in texto.split("\n")])


def tex_url(url: str, donde: str) -> str:
    if any(c in url for c in "{}\\"):
        raise CaracterNoAdmitido(f"URL con llaves o barra invertida en {donde}: {url}")
    # Los caracteres no ASCII (p. ej., devanagari en una URL de Nepal) no tienen glifo en
    # la fuente del informe: se escriben percent-encoded en UTF-8, que es la misma URL.
    url = "".join(c if ord(c) < 128 else quote(c) for c in url)
    return r"\url{" + url + "}"


def tex_fuente(texto: str | None, donde: str) -> str:
    """Texto de la fuente íntegro, con cada URL envuelta en \\url{} (misma regex que la extracción).

    Las URLs no cruzan saltos de línea, así que se procesa línea por línea."""
    if not texto:
        return ""
    lineas = []
    for linea in texto.split("\n"):
        partes, pos = [], 0
        for m in _URL.finditer(linea):
            url = recortar_url(m.group(0))
            partes.append(_escapar(linea[pos:m.start()], donde))
            partes.append(tex_url(url, donde))
            pos = m.start() + len(url)
        partes.append(_escapar(linea[pos:], donde))
        lineas.append("".join(partes))
    return _unir_lineas(lineas)


# ---------------------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------------------


def etiqueta_corta(ficha: dict, n_fichas_pais: int, avisos: list[str]) -> str | None:
    """None si el país tiene una sola ficha (basta el nombre del país)."""
    if n_fichas_pais <= 1:
        return None
    for iso, clave, etiqueta in ETIQUETAS_SUBSISTEMA:
        if ficha["iso"] == iso and ficha.get("sistema") and clave in ficha["sistema"]:
            return etiqueta
    avisos.append(f"{ficha['ficha_id']}: sin etiqueta corta; agregar a ETIQUETAS_SUBSISTEMA.")
    return ficha["ficha_id"]


def nombre_corto(ficha: dict, etiqueta: str | None) -> str:
    return f"{ficha['pais']}: {etiqueta}" if etiqueta else ficha["pais"]


def pendiente(texto: str) -> str:
    return r"\pendiente{" + texto + "}"


def encabezado(meta: dict, descripcion: str) -> list[str]:
    return [
        f"% {descripcion}",
        "% Generado por scripts/generate_latex_fichas.py desde data/processed/grupo2_fichas.json.",
        f"% Excel: {meta['fuente']} (SHA-256 {meta['sha256'][:12]}), extraído el {meta['generado']}.",
        "% NO EDITAR A MANO: corregir el Excel y ejecutar `make tables`.",
        "",
    ]


def fecha_extraccion(meta: dict) -> str:
    a, m, d = meta["generado"][:10].split("-")
    return f"{d}-{m}-{a}"


# ---------------------------------------------------------------------------------------
# 1. Tabla de unidades de análisis
# ---------------------------------------------------------------------------------------


def delimitacion(ficha: dict, k: int, n: int) -> str:
    if ficha["estado"] == "vacía":
        return "---"
    if n > 1:
        return f"Subsistema {k} de {n}"
    alcance = norm(ficha.get("alcance_geografico"))
    if not alcance:
        return "Ficha única " + pendiente("alcance vacío en la base")
    if "fragmentacion homogenea" in alcance or "agrupacion" in alcance:
        return "Ficha única; agrupa redes aisladas con un mismo marco"
    return "Ficha única nacional"


def tabla_unidades(meta: dict, fichas: list[dict], por_pais: dict) -> str:
    L = encabezado(meta, "Tabla de unidades de análisis del Grupo 2 (Sección 1).")
    L += [
        r"\begin{table}[H]",
        r"\centering",
        r"\caption{Unidades de análisis del Grupo 2. «Subsistema $k$ de $n$»: el país se divide en fichas "
        r"independientes porque sus subsistemas tienen reglas, propiedad o mecanismos mayoristas distintos. "
        r"La columna «Ficha» remite a la ficha completa, que incluye el alcance geográfico. "
        r"Fuente: base común del curso~" + CITA_BASE
        + f", extraída el {fecha_extraccion(meta)}; fecha de corte: " + r"\fechacorte.}",
        r"\label{tab:unidades-analisis}",
        r"\footnotesize",
        r"\setlength{\tabcolsep}{4pt}",
        r"\begin{tabularx}{\linewidth}{@{}l c >{\raggedright\arraybackslash}X >{\raggedright\arraybackslash}p{3.3cm} l r@{}}",
        r"\toprule",
        r"País & ISO & Sistema o subsistema & Delimitación & Estado & Ficha \\",
        r"\midrule",
    ]
    estado_txt = {"completa": "completa", "parcial": "parcial", "vacía": "pendiente"}
    pais_previo = None
    for f in fichas:
        hermanas = por_pais[f["iso"]]
        k, n = hermanas.index(f) + 1, len(hermanas)
        if f["estado"] == "vacía":
            sistema = pendiente("ficha sin completar")
        elif f.get("sistema"):
            sistema = tex(f["sistema"], f"{f['ficha_id']} sistema")
        else:
            sistema = pendiente("nombre del sistema vacío en la base")
        nuevo_pais = f["iso"] != pais_previo
        if pais_previo is not None and nuevo_pais:
            L.append(r"\addlinespace[2pt]")
        pais = tex(f["pais"]) if nuevo_pais else ""
        iso = f["iso"] if nuevo_pais else ""
        L.append(f"{pais} & {iso} & {sistema} & {delimitacion(f, k, n)} & {estado_txt[f['estado']]} & "
                 rf"\ref{{ficha:{f['ficha_id']}}} \\")
        pais_previo = f["iso"]
    L += [r"\bottomrule", r"\end{tabularx}", r"\end{table}", ""]
    return "\n".join(L)


# ---------------------------------------------------------------------------------------
# 2. Matriz comparativa regional
# ---------------------------------------------------------------------------------------


def tabla_comparativa(meta: dict, definicion: dict, fichas: list[dict], etiquetas: dict) -> str:
    categorias = [c for c in definicion["categoria_mayorista"]["opciones"] if c != "Sin información"]
    abrev = dict(ABREVIATURAS)
    abrev.update({c: f"C{i}" for i, c in enumerate(categorias, 1)})

    L = encabezado(meta, "Matriz comparativa regional del Grupo 2 (Sección 4).")
    L += [
        r"\begin{table}[H]",
        r"\centering",
        r"\caption{Matriz comparativa regional: respuesta de cada unidad de análisis en los diez ítems de lista "
        r"cerrada. Abreviaturas bajo la tabla. Fuente: base común del curso~" + CITA_BASE
        + f", extraída el {fecha_extraccion(meta)}; fecha de corte: " + r"\fechacorte.}",
        r"\label{tab:comparativa-regional}",
        r"\scriptsize",
        r"\setlength{\tabcolsep}{2.5pt}",
        r"\renewcommand{\arraystretch}{1.25}",
        r"\begin{tabular}{@{}>{\raggedright\arraybackslash}p{2.6cm}*{10}{>{\centering\arraybackslash}p{1.12cm}}@{}}",
        r"\toprule",
        "Unidad de análisis & " + " & ".join(ENCABEZADO_CORTO[k] for k in CERRADOS) + r" \\",
        r"\midrule",
    ]
    for f in fichas:
        fila = tex(nombre_corto(f, etiquetas[f["ficha_id"]]))
        if f["estado"] == "vacía":
            L.append(fila + r" & \multicolumn{10}{c}{" + pendiente("ficha sin completar") + r"} \\")
            continue
        resp = {it["clave"]: it for it in f["items"]}
        celdas = []
        for k in CERRADOS:
            it = resp.get(k)
            valor = (it or {}).get("respuesta")
            if not valor:
                celdas.append(pendiente("vacía"))
            elif not it.get("respuesta_valida") or valor not in abrev:
                celdas.append(pendiente("fuera de lista"))
            else:
                celdas.append(tex(abrev[valor]))
        L.append(fila + " & " + " & ".join(celdas) + r" \\")
    L += [r"\bottomrule", r"\end{tabular}", r"\par\smallskip", r"\begin{minipage}{\linewidth}", r"\scriptsize\raggedright"]

    # Leyenda generada desde las listas del Excel.
    grupos_leyenda = [
        ("Integración de actividades", ["Integración vertical", "Separación parcial", "Separación de actividades"]),
        ("Propiedad", ["Pública", "Privada"]),
        ("Despacho", ["Despacho centralizado", "Autodespacho", "Coexistencia de ambos"]),
        ("Configuración nodal", ["Uninodal", "Multinodal"]),
        ("Apertura minorista", ["Suministro cautivo", "Apertura parcial"]),
    ]
    partes = []
    for titulo, valores in grupos_leyenda:
        partes.append(r"\textbf{" + titulo + ":} " + "; ".join(f"{abrev[v]} = {tex(v.lower())}" for v in valores))
    partes.append(r"\textbf{Categoría mayorista:} " + "; ".join(f"C{i} = {tex(c.lower())}" for i, c in enumerate(categorias, 1)))
    partes.append(r"\textbf{Comunes:} S/I = sin información; N/A = no aplica")
    L.append(". ".join(partes) + ".")
    L += [r"\end{minipage}", r"\end{table}", ""]
    return "\n".join(L)


# ---------------------------------------------------------------------------------------
# 3. Fichas completas
# ---------------------------------------------------------------------------------------


# longtable corta página entre filas, nunca dentro de una. Un ítem con detalle o fuentes
# muy largos se reparte en varias filas consecutivas (sin perder texto), agrupando párrafos
# del detalle y líneas de la fuente hasta ~media página por fila. Anchos aproximados en
# caracteres por línea de cada columna (0,47 y 0,29 \linewidth en carta, 11 pt).
CAR_LINEA_DETALLE, MAX_LINEAS_DETALLE = 50, 26
CAR_LINEA_FUENTE, MAX_LINEAS_FUENTE = 30, 32


def repartir(segmentos: list[str], car_linea: int, max_lineas: int) -> list[list[str]]:
    grupos, actual, alto = [], [], 0
    for s in segmentos:
        h = max(1, -(-len(s) // car_linea))
        if actual and alto + h > max_lineas:
            grupos.append(actual)
            actual, alto = [], 0
        actual.append(s)
        alto += h
    if actual:
        grupos.append(actual)
    return grupos


def filas_item(it: dict, fid: str) -> list[str]:
    donde = f"{fid} {it['celdas']['respuesta']}"
    if not it["respuesta"]:
        respuesta = pendiente("respuesta vacía")
    elif it["respuesta_valida"] is False:
        respuesta = tex(it["respuesta"], donde) + " " + pendiente("fuera de lista")
    else:
        respuesta = tex(it["respuesta"], donde)
    rotulo = rf"\textbf{{{it['n']}. {tex(it['item'])}}}\newline {respuesta}"

    lineas_det = [ln for ln in (it["detalle"] or "").split("\n") if ln.strip()]
    lineas_fue = [ln for ln in (it["fuente_texto"] or "").split("\n") if ln.strip()]
    grupos_det = repartir(lineas_det, CAR_LINEA_DETALLE, MAX_LINEAS_DETALLE) or [[]]
    grupos_fue = repartir(lineas_fue, CAR_LINEA_FUENTE, MAX_LINEAS_FUENTE) or [[]]

    filas = []
    for i in range(max(len(grupos_det), len(grupos_fue))):
        det = tex("\n".join(grupos_det[i]), f"{fid} {it['celdas']['detalle']}") if i < len(grupos_det) else ""
        fue = tex_fuente("\n".join(grupos_fue[i]), f"{fid} {it['celdas']['fuente']}") if i < len(grupos_fue) else ""
        if i == 0:
            det = det or pendiente("detalle vacío")
            fue = fue or pendiente("fuente vacía")
        filas.append([rotulo if i == 0 else "", det, fue])
    if it["fuente_texto"] and not it["fuentes"]:
        filas[-1][2] += " " + pendiente("sin URL")
    return [f"{a} & {b} & {c} \\\\" for a, b, c in filas]


def ficha_tex(meta: dict, f: dict, etiqueta: str | None) -> list[str]:
    fid = f["ficha_id"]
    # Título corto (país o país: subsistema); el nombre completo va en los metadatos.
    corto = tex(nombre_corto(f, etiqueta))
    L = [f"% {'=' * 70}", f"% {fid}", f"% {'=' * 70}",
         r"\Needspace{22\baselineskip}% título, metadatos y primeras filas en la misma página",
         r"\nivelficha{" + corto + "}" + rf"\label{{ficha:{fid}}}", ""]
    if f["estado"] == "vacía":
        L += [pendiente(f"ficha sin completar en la base común a la fecha de extracción ({fecha_extraccion(meta)})"), ""]
        return L

    def meta_o_pendiente(valor, campo):
        return tex(valor, f"{fid} {campo}") if valor else pendiente(f"{campo} vacío en la base")

    L += [
        r"\begingroup\footnotesize",
        r"\noindent\begin{tabularx}{\linewidth}{@{}>{\bfseries}p{3.1cm}>{\raggedright\arraybackslash}X@{}}",
        rf"Ficha & {fid} (hoja «{tex(f['hoja'])}», celda {f['celda_ancla']}) \\",
        rf"País (código) & {tex(f['pais'])} ({f['iso']}) \\",
        rf"Sistema o subsistema & {meta_o_pendiente(f.get('sistema'), 'nombre del sistema')} \\",
        rf"Alcance geográfico & {meta_o_pendiente(f.get('alcance_geografico'), 'alcance geográfico')} \\",
        rf"Estado & {f['estado']}; {f['n_fuentes_unicas']} URL distintas citadas \\",
        r"\end{tabularx}\par\smallskip",
        r"\Needspace{10\baselineskip}% evita que la tabla empiece al pie de página solo con el encabezado",
        r"\setlength{\tabcolsep}{3pt}",
        r"\renewcommand{\arraystretch}{1.15}",
        r"\begin{longtable}{@{}>{\raggedright\arraybackslash}p{0.19\linewidth}"
        r">{\raggedright\arraybackslash}p{0.47\linewidth}"
        r">{\raggedright\arraybackslash\scriptsize}p{0.29\linewidth}@{}}",
        r"\caption{Ficha " + fid + ": " + corto + ". Fuente: base común del curso~" + CITA_BASE
        + r"; fecha de corte: \fechacorte.}" + rf"\label{{tab:ficha-{fid}}}\\",
        r"\toprule",
        r"Ítem y respuesta & Detalle o fundamento & Fuente o enlace \\",
        r"\midrule",
        r"\endfirsthead",
        r"\multicolumn{3}{@{}l}{\textit{Ficha " + fid + r" (continuación)}} \\",
        r"\toprule",
        r"Ítem y respuesta & Detalle o fundamento & Fuente o enlace \\",
        r"\midrule",
        r"\endhead",
        r"\midrule",
        r"\multicolumn{3}{r@{}}{\textit{Continúa en la página siguiente}} \\",
        r"\endfoot",
        r"\bottomrule",
        r"\endlastfoot",
    ]
    dimension_previa = None
    for it in f["items"]:
        if it["dimension"] != dimension_previa:
            # \\* impide el salto de página justo después del rótulo de la dimensión.
            L.append(r"\rowcolor{azulmarino!8}\multicolumn{3}{@{}l}{\textbf{" + tex(it["dimension"]) + r"}} \\*")
            dimension_previa = it["dimension"]
        else:
            L.append(r"\addlinespace[3pt]")
        L += filas_item(it, fid)
    L += [r"\end{longtable}", r"\endgroup", ""]
    return L


def fichas_tex(meta: dict, fichas: list[dict], etiquetas: dict) -> str:
    L = encabezado(meta, "Fichas completas del Grupo 2 (anexo del informe).")
    L.append("% Cada ficha se titula con \\nivelficha (definido en report/preamble.tex), lleva")
    L.append("% \\label{ficha:<ficha_id>} y su longtable \\label{tab:ficha-<ficha_id>}.")
    L.append("")
    for f in fichas:
        L += ficha_tex(meta, f, etiquetas[f["ficha_id"]])
    return "\n".join(L)


# ---------------------------------------------------------------------------------------
# 4. Piezas para la presentación (presentation/generated/)
# ---------------------------------------------------------------------------------------

# Rótulos y valores abreviados para láminas. Son abreviaturas de las opciones de la lista
# cerrada, no reinterpretaciones: el valor completo está en la ficha (Anexo A).
ITEM_SLIDE = {
    "integracion_actividades": "Integración de actividades",
    "estructura_propiedad": "Propiedad",
    "existencia_mercado": "Mercado mayorista",
    "categoria_mayorista": "Categoría mayorista",
    "tipo_despacho": "Despacho",
    "configuracion_nodal": "Configuración nodal",
    "apertura_minorista": "Apertura minorista",
    "comercializadores": "Comercializadores",
    "agregadores": "Agregadores",
    "integracion_regional": "Integración regional",
}
# Rótulos más cortos para las tablas con varios subsistemas (columnas angostas).
ITEM_SLIDE_CORTO = {
    "integracion_actividades": "Integración",
    "estructura_propiedad": "Propiedad",
    "existencia_mercado": "Mercado mayorista",
    "categoria_mayorista": "Categoría",
    "tipo_despacho": "Despacho",
    "configuracion_nodal": "Nodal",
    "apertura_minorista": "Minorista",
    "comercializadores": "Comercializ.",
    "agregadores": "Agregadores",
    "integracion_regional": "Integr. regional",
}
VALOR_SLIDE = {
    "Monopolio verticalmente integrado": "Monopolio vertical\\-mente integrado",
    "Empresa integrada con IPP": "Empresa integrada con IPP",
    "Separación de actividades con IPP o licitaciones": "Separación con IPP o licitaciones",
    "Pool obligatorio basado en costos auditados": "Pool obligatorio por costos",
    "Pool obligatorio basado en ofertas": "Pool obligatorio por ofertas",
    "Pool voluntario por ofertas con contratos bilaterales físicos": "Pool voluntario y bilaterales",
    "Contratos bilaterales físicos con bolsa de energía": "Bilaterales con bolsa",
    "Múltiples mecanismos mayoristas": "Múltiples mecanismos",
    "Despacho centralizado": "Centralizado",
    "Coexistencia de ambos": "Coexistencia",
    "Suministro cautivo": "Cautivo",
    "Apertura parcial": "Parcial",
    "Apertura plena": "Plena",
    "Separación de actividades": "Separación de activi\\-dades",
}
_SLD = {"gov", "org", "com", "edu", "ac", "co", "net", "nic", "gob", "govt"}


def dominio(url: str) -> str:
    """Dominio registrable (p. ej., documents1.worldbank.org -> worldbank.org; pucsl.gov.lk).
    Los visores que envuelven otro documento (docs.google.com/gview?url=...) se atribuyen al
    sitio del documento, no al visor."""
    u = urlparse(url if "://" in url else "http://" + url)
    host = (u.hostname or "").lower()
    if host == "docs.google.com" and u.path.startswith("/gview"):
        interna = parse_qs(u.query).get("url", [""])[0]
        if interna:
            return dominio(interna)
    partes = host.split(".")
    if len(partes) >= 3 and len(partes[-1]) == 2 and partes[-2] in _SLD:
        return ".".join(partes[-3:])
    return ".".join(partes[-2:])


def mas_citados(c: Counter, n: int) -> list[tuple[str, int]]:
    """Los n dominios más citados; los empates se ordenan alfabéticamente (salida reproducible)."""
    return sorted(c.items(), key=lambda x: (-x[1], x[0]))[:n]


def valor_slide(it: dict | None) -> str:
    valor = (it or {}).get("respuesta")
    if not valor:
        return pendiente("vacía")
    if it.get("respuesta_valida") is False:
        return pendiente("fuera de lista")
    return VALOR_SLIDE.get(valor, tex(valor))


def ficha_slide(meta: dict, fichas_pais: list[dict], etiquetas: dict) -> str:
    iso = fichas_pais[0]["iso"]
    L = encabezado(meta, f"Respuestas cerradas de {fichas_pais[0]['pais']} ({iso}) para la presentación.")
    con_datos = [f for f in fichas_pais if f["estado"] != "vacía"]
    if not con_datos:
        L.append(pendiente("ficha sin completar en el Excel a la fecha de extracción"))
        return "\n".join(L) + "\n"
    n = len(fichas_pais)
    rotulo_item = ITEM_SLIDE
    if n == 1:
        spec = r"@{}>{\raggedright\arraybackslash}p{2.9cm}>{\raggedright\arraybackslash}p{3.7cm}@{}"
        cabecera = r"\textbf{Ítem} & \textbf{Respuesta} \\"
    else:
        rotulo_item = ITEM_SLIDE_CORTO
        ancho = {2: 2.3, 3: 1.75, 4: 1.5}.get(n, 1.6 if n <= 6 else 1.3)
        spec = (r"@{}>{\raggedright\arraybackslash}p{1.95cm}*{" + str(n) + r"}{>{\centering\arraybackslash}p{"
                + f"{ancho}cm" + r"}}@{}")
        rotulos = []
        for f in fichas_pais:
            e = etiquetas[f["ficha_id"]] or f["ficha_id"]
            rotulos.append(r"\textbf{\hspace{0pt}" + tex(e[0].upper() + e[1:]) + "}")
        cabecera = r"\textbf{Ítem} & " + " & ".join(rotulos) + r" \\"
    L += [r"{\scriptsize\setlength{\tabcolsep}{2pt}\renewcommand{\arraystretch}{1.05}",
          r"\begin{tabular}{" + spec + "}", r"\toprule", cabecera, r"\midrule"]
    for k in CERRADOS:
        celdas = []
        for f in fichas_pais:
            if f["estado"] == "vacía":
                celdas.append(pendiente("vacía"))
                continue
            it = next((i for i in f["items"] if i["clave"] == k), None)
            celdas.append(valor_slide(it))
        L.append(rotulo_item[k] + " & " + " & ".join(celdas) + r" \\")
    L += [r"\bottomrule", r"\end{tabular}}", ""]
    return "\n".join(L)


def fuentes_slide(meta: dict, fichas_pais: list[dict], n_top: int = 6, anexo: bool = True) -> str:
    # Sin línea en blanco tras el encabezado: el texto continúa el párrafo de \fuentesficha.
    # n_top y anexo acortan la línea en las láminas con varios países, donde debe caber en una.
    L = encabezado(meta, f"Fuentes de las fichas de {fichas_pais[0]['pais']} para la presentación.")[:-1]
    urls = {u for f in fichas_pais for it in f["items"] for u in it["fuentes"]}
    if not urls:
        return "\n".join(L) + "\n"
    c = Counter(dominio(u) for u in urls)
    top = mas_citados(c, n_top)
    texto = (rf"\textbf{{Fuentes:}} {len(urls)} URL distintas en {len(c)} dominios. Más citados: "
             + ", ".join(f"{tex(d)} ({k})" for d, k in top))
    if len(c) > len(top):
        texto += f"; y {len(c) - len(top)} dominios más"
    texto += ". Detalle por ítem en el Anexo~A del informe." if anexo else "."
    L.append(texto)
    return "\n".join(L) + "\n"


# Bloques de la caracterización en la presentación: un bloque por responsable de fichas
# (Nicolás: AF, BD, PK; José: IN, NP, BT; Patricio: LK, MV). Orden de las filas.
BLOQUES_SLIDE = {"AF_BD_PK": ["AF", "BD", "PK"], "IN_NP_BT": ["IN", "NP", "BT"], "LK_MV": ["LK", "MV"]}
ITEMS_BLOQUE = ["integracion_actividades", "estructura_propiedad", "categoria_mayorista"]
# Formas cortas de las categorías (abreviaturas del nombre de la opción); van precedidas del
# código C1..C8 de la matriz regional. En celdas p{} se usa 	extcolor y no \color: \color al
# inicio de la celda la baja una línea.
VALOR_BLOQUE = {
    "Monopolio verticalmente integrado": "Monopolio integrado",
    "Empresa integrada con IPP": "Integrada con IPP",
    "Separación de actividades con IPP o licitaciones": "Separación con IPP",
    "Múltiples mecanismos mayoristas": "Múltiples mecanismos",
}


def valor_bloque(it: dict | None, codigos: dict) -> str:
    valor = (it or {}).get("respuesta")
    if not valor:
        return r"\textcolor{pizarra}{\itshape vacía}"
    if it.get("respuesta_valida") is False:
        return pendiente("fuera de lista")
    if valor == "Sin información":
        return r"\textcolor{pizarra}{Sin información}"
    texto = VALOR_BLOQUE.get(valor) or tex(valor)
    return (r"\textcolor{pizarra}{" + codigos[valor] + r"}~" + texto) if valor in codigos else texto


def bloque_slide(meta: dict, isos: list[str], por_pais: dict, etiquetas: dict, definicion: dict) -> str:
    """Tabla de un bloque de la caracterización: una fila por unidad de análisis (agrupadas por
    país) con integración, propiedad y categoría mayorista, más las URL distintas de la ficha."""
    cats = [c for c in definicion["categoria_mayorista"]["opciones"] if c != "Sin información"]
    codigos = {c: f"C{i}" for i, c in enumerate(cats, 1)}
    L = encabezado(meta, f"Respuestas principales de {', '.join(isos)} para la caracterización (presentación).")
    L += [r"{\scriptsize\setlength{\tabcolsep}{4pt}\renewcommand{\arraystretch}{1.12}",
          r"\begin{tabular}{@{}>{\raggedright\arraybackslash}p{1.6cm}>{\raggedright\arraybackslash}p{2.95cm}"
          r">{\raggedright\arraybackslash}p{3.05cm}>{\raggedright\arraybackslash}p{1.15cm}"
          r">{\raggedright\arraybackslash}p{3.0cm}>{\raggedleft\arraybackslash}p{0.75cm}@{}}",
          r"\toprule",
          r"\textbf{País} & \textbf{Unidad} & \textbf{Integración de actividades} & \textbf{Propiedad} & "
          r"\textbf{Categoría mayorista} & \textbf{URL} \\",
          r"\midrule"]
    primero = True
    for iso in isos:
        fs = por_pais.get(iso, [])
        if not fs:
            continue
        if not primero:
            L.append(r"\addlinespace[2pt]")
        primero = False
        k = len(fs)
        for j, f in enumerate(fs):
            pais = (r"\multirow[t]{" + str(k) + r"}{=}{\textbf{" + tex(f["pais"]) + "}}") if j == 0 else ""
            e = etiquetas[f["ficha_id"]] if k > 1 else None
            unidad = tex(e[0].upper() + e[1:]) if e else r"\textcolor{pizarra}{Ficha nacional}"
            celdas = [valor_bloque(next((i for i in f["items"] if i["clave"] == c), None), codigos)
                      for c in ITEMS_BLOQUE]
            urls = len({u for it in f["items"] for u in it["fuentes"]})
            L.append(" & ".join([pais, unidad, *celdas, r"\textcolor{pizarra}{" + (str(urls) if urls else "---") + "}"])
                     + r" \\")
    L += [r"\bottomrule", r"\end{tabular}}", ""]
    return "\n".join(L)


def _valida(valor, opciones: set[str]) -> bool:
    return bool(valor) and valor in opciones and valor != "Sin información"


def global_kpi_slide(meta: dict, definicion: dict, glob: dict) -> str:
    """Indicadores de mercado: Grupo 2 frente al resto del curso (respuestas válidas, sin «Sin información»)."""
    filas = [
        ("existencia_mercado", {"Sí"}, "Mercado mayorista"),
        ("apertura_minorista", {"Apertura parcial", "Apertura plena"}, "Apertura minorista (parcial o plena)"),
        ("comercializadores", {"Sí"}, "Comercializadores"),
        ("integracion_regional", {"Sí"}, "Integración regional"),
    ]
    g2 = [f for f in glob["fichas"] if f["grupo"] == 2]
    resto = [f for f in glob["fichas"] if f["grupo"] != 2]
    n_grupos = sum(1 for g in glob["grupos"] if g["grupo"] != 2 and g["fichas_con_contenido"] > 0)

    def celda(fs, clave, si):
        ops = set(definicion[clave]["opciones"])
        vals = [f["respuestas"].get(clave) for f in fs if _valida(f["respuestas"].get(clave), ops)]
        k = sum(1 for v in vals if v in si)
        pct = round(100 * k / len(vals)) if vals else 0
        return rf"\textbf{{{pct}\,\%}}\,\textcolor{{pizarra}}{{\tiny {k}/{len(vals)}}}"

    L = encabezado(meta, "Indicadores de mercado del Grupo 2 frente al resto del curso (presentación).")
    L += [r"{\footnotesize\setlength{\tabcolsep}{4pt}\renewcommand{\arraystretch}{1.3}",
          r"\begin{tabular}{@{}>{\raggedright\arraybackslash}p{2.6cm}rr@{}}",
          r"\toprule",
          r"\textbf{Unidades con\ldots} & \textbf{Grupo 2} & \textbf{Resto} \\",
          r"\midrule"]
    for clave, si, rotulo in filas:
        L.append(f"{rotulo} & {celda(g2, clave, si)} & {celda(resto, clave, si)} \\\\")
    L += [r"\bottomrule", r"\end{tabular}}", ""]
    return "\n".join(L)


def clase_item(fichas: list[dict], clave: str, opciones: set[str]) -> tuple[str, str]:
    """Cuánto distingue un ítem cerrado entre las unidades del Grupo 2 (respuestas válidas, sin
    «Sin información»): 'distingue' (se apartan de la respuesta más común unidades de dos o más
    países), 'unacaso' (todas las que se apartan son de un mismo país; se devuelve su nombre) o
    'uniforme'."""
    vals = {}
    for f in fichas:
        it = next((i for i in f["items"] if i["clave"] == clave), None)
        v = (it or {}).get("respuesta")
        if _valida(v, opciones):
            vals[f["ficha_id"]] = v
    c = Counter(vals.values())
    if len(c) <= 1:
        return "uniforme", ""
    moda = c.most_common(1)[0][0]
    paises = {f["pais"] for f in fichas if vals.get(f["ficha_id"], moda) != moda}
    if len(paises) == 1:
        return "unacaso", tex(paises.pop())
    return "distingue", ""


def cobertura_curso(glob: dict) -> tuple[str, str]:
    """Cobertura de la base común: (frase completa, solo lo que falta). Cuenta los países
    asignados a cada grupo en el enunciado que aún no tienen ficha."""
    grupos = [g for g in glob["grupos"] if g["paises_asignados"]]
    faltan = [g for g in grupos if g["paises_sin_ficha"]]
    if not faltan:
        return f"los {len(grupos)} grupos cubren todos sus países", "todos los grupos cubren sus países"
    falta = "falta " + lista_es([f"{tex(g['etiqueta'])} ({len(g['paises_sin_ficha'])} de "
                                 f"{g['paises_asignados']} países)" for g in faltan])
    return f"{len(grupos) - len(faltan)} de {len(grupos)} grupos cubren todos sus países; {falta}", falta


def cifras_slide(meta: dict, fichas: list[dict], definicion: dict, glob: dict) -> str:
    """Macros con cifras del Grupo 2 y de la base común para el texto de las láminas (no se
    escriben a mano)."""
    estados = Counter(f["estado"] for f in fichas)
    urls = {u for f in fichas for it in f["items"] for u in it["fuentes"]}
    sin_info = sum(1 for f in fichas for it in f["items"]
                   if it["clave"] in CERRADOS and it.get("respuesta") == "Sin información")
    cifras = {
        "nPaisesGdos": len({f["iso"] for f in fichas}),
        "nFichasCompletasGdos": estados["completa"],
        "nFichasParcialesGdos": estados["parcial"],
        "nURLGdos": len(urls),
        "nDominiosGdos": len({dominio(u) for u in urls}),
        "nSinInfoGdos": sin_info,
        "coberturaCurso": cobertura_curso(glob)[0],
        "faltaCobertura": cobertura_curso(glob)[1],
    }
    L = encabezado(meta, "Cifras del Grupo 2 y variación de los ítems cerrados para las láminas.")
    for nombre, valor in cifras.items():
        L.append(rf"\newcommand{{\{nombre}}}{{{valor}}}")
    L.append("% Clase de cada ítem cerrado (lámina de la taxonomía): distingue, unacaso o uniforme.")
    for clave in CERRADOS:
        d = definicion[clave]
        clase, caso = clase_item(fichas, clave, set(d["opciones"]))
        L.append(rf"\expandafter\def\csname claseitem{d['n']}\endcsname{{{clase}}}")
        L.append(rf"\expandafter\def\csname casoitem{d['n']}\endcsname{{{caso}}}")
    return "\n".join(L) + "\n"


def alcance_slide(meta: dict, por_pais: dict, etiquetas: dict) -> str:
    L = encabezado(meta, "Países, unidades de análisis y estado de las fichas para la presentación.")
    L += [r"{\scriptsize\setlength{\tabcolsep}{3pt}\renewcommand{\arraystretch}{1.1}",
          r"\begin{tabular}{@{}l c >{\raggedright\arraybackslash}p{3.5cm} l@{}}",
          r"\toprule",
          r"\textbf{País} & \textbf{ISO} & \textbf{Unidades de análisis} & \textbf{Ficha} \\",
          r"\midrule"]
    plural = {"completa": "completas", "parcial": "parciales", "vacía": "vacías"}
    for iso, fs in por_pais.items():
        if len(fs) == 1:
            unidades = "1"
        else:
            unidades = f"{len(fs)}: " + ", ".join(tex(etiquetas[f['ficha_id']] or f['ficha_id']) for f in fs)
        estados = Counter(f["estado"] for f in fs)
        if estados["vacía"] == len(fs):
            estado = pendiente("vacía")
        else:
            estado = ", ".join(e if len(fs) == 1 else f"{n} {plural[e] if n > 1 else e}" for e, n in estados.items())
        L.append(f"{tex(fs[0]['pais'])} & {iso} & {unidades} & {estado} \\\\")
    total = sum(len(fs) for fs in por_pais.values())
    L += [r"\midrule", rf"\textbf{{Total}} & & \textbf{{{total} unidades}} & \\", r"\bottomrule", r"\end{tabular}}", ""]
    return "\n".join(L)


def fuentes_respaldo_slide(meta: dict, fichas: list[dict], etiquetas: dict) -> str:
    L = encabezado(meta, "Fuentes por ficha (lámina de respaldo).")
    letra = r"\tiny" if len(fichas) > 14 else r"\scriptsize"  # que quepa en una sola lámina
    L += [r"{" + letra + r"\setlength{\tabcolsep}{3pt}\renewcommand{\arraystretch}{1.1}",
          r"\begin{tabular}{@{}l r >{\raggedright\arraybackslash}p{8.2cm}@{}}",
          r"\toprule",
          r"\textbf{Ficha} & \textbf{URL} & \textbf{Dominios más citados} \\",
          r"\midrule"]
    for f in fichas:
        urls = {u for it in f["items"] for u in it["fuentes"]}
        if not urls:
            L.append(f"{tex(nombre_corto(f, etiquetas[f['ficha_id']]))} & --- & {pendiente('ficha sin completar')} \\\\")
            continue
        c = Counter(dominio(u) for u in urls)
        top = ", ".join(f"{tex(d)} ({k})" for d, k in mas_citados(c, 4))
        L.append(f"{tex(nombre_corto(f, etiquetas[f['ficha_id']]))} & {len(urls)} & {top} \\\\")
    L += [r"\bottomrule", r"\end{tabular}}", ""]
    return "\n".join(L)


# ---------------------------------------------------------------------------------------
# 5. Cifras de la base para la prosa (report/generated/cifras_base.tex)
# ---------------------------------------------------------------------------------------


def lista_es(elementos: list[str]) -> str:
    elementos = [str(e) for e in elementos]
    if len(elementos) <= 1:
        return "".join(elementos)
    return ", ".join(elementos[:-1]) + " y " + elementos[-1]


def cifras_base(meta: dict, fichas_g2: list[dict], glob: dict) -> str:
    """Macros con las cifras que la prosa cita (Secciones 2 y 5), para que no se escriban a mano."""
    fichas = glob["fichas"]
    resto = [f for f in fichas if f["grupo"] != 2]
    r = lambda f, k: f["respuestas"].get(k)  # noqa: E731
    sin_mercado = [f for f in fichas if r(f, "existencia_mercado") == "No"]
    integradas = {"Monopolio verticalmente integrado", "Empresa integrada con IPP"}
    asimetria = [f for f in fichas if r(f, "integracion_actividades") in {"Separación parcial", "Separación de actividades"}
                 and r(f, "categoria_mayorista") in integradas]
    regional_sin = Counter(f["grupo"] for f in sin_mercado if r(f, "integracion_regional") == "Sí")
    top_grupo, top_n = (sorted(regional_sin.items(), key=lambda x: (-x[1], x[0]))[0] if regional_sin else ("---", 0))
    alfa3 = {g["grupo"]: g["formato_codigo_pais"].get("alfa-3", 0) for g in glob["grupos"]}
    grupos_alfa3 = sorted(g for g, n in alfa3.items() if n)
    cifras = {
        "nUnidadesGdos": sum(1 for f in fichas_g2 if f["estado"] != "vacía"),
        "nUnidadesGdosTotal": len(fichas_g2),
        "nFichasCurso": len(fichas),
        "nFichasResto": len(resto),
        "nGruposResto": sum(1 for g in glob["grupos"] if g["grupo"] != 2 and g["fichas_con_contenido"] > 0),
        "nSinMercado": len(sin_mercado),
        "nSinMercadoNoAplica": sum(1 for f in sin_mercado if r(f, "configuracion_nodal") == "No aplica"),
        "nSinMercadoUninodal": sum(1 for f in sin_mercado if r(f, "configuracion_nodal") == "Uninodal"),
        "nConMercadoNoAplica": sum(1 for f in fichas if r(f, "existencia_mercado") == "Sí"
                                   and r(f, "configuracion_nodal") == "No aplica"),
        "nAsimetriaIntegCat": len(asimetria),
        "nRegionalSinMercado": sum(regional_sin.values()),
        "grupoRegionalSinMercado": top_grupo,
        "nRegionalSinMercadoTop": top_n,
        "nFichasAlfaTres": sum(alfa3.values()),
        "gruposAlfaTres": lista_es(grupos_alfa3),
        "fechaExtraccion": fecha_extraccion(meta),
    }
    L = encabezado(meta, "Cifras de la base común citadas en la prosa del informe (Secciones 2 y 5).")
    for nombre, valor in cifras.items():
        L.append(rf"\newcommand{{\{nombre}}}{{{valor}}}")
    return "\n".join(L) + "\n"


# ---------------------------------------------------------------------------------------
# Programa principal
# ---------------------------------------------------------------------------------------


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--json", type=Path, default=DEFAULT_JSON)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--out-slides", type=Path, default=DEFAULT_OUT_SLIDES)
    ap.add_argument("--json-global", type=Path, default=ROOT / "data" / "processed" / "global_grupos_resumen.json")
    args = ap.parse_args(argv)

    for ruta in (args.json, args.json_global):
        if not ruta.exists():
            print(f"No existe {ruta}. Ejecuta antes: python scripts/extract_excel.py", file=sys.stderr)
            return 2
    datos = json.loads(args.json.read_text(encoding="utf-8"))
    glob = json.loads(args.json_global.read_text(encoding="utf-8"))
    meta, fichas = datos["metadata"], datos["fichas"]
    definicion = {d["clave"]: d for d in datos["items_definicion"]}

    por_pais = defaultdict(list)
    for f in fichas:
        por_pais[f["iso"]].append(f)
    avisos: list[str] = []
    etiquetas = {f["ficha_id"]: etiqueta_corta(f, len(por_pais[f["iso"]]), avisos) for f in fichas}

    args.out.mkdir(parents=True, exist_ok=True)
    args.out_slides.mkdir(parents=True, exist_ok=True)
    try:
        salidas = {
            "tabla_unidades_analisis.tex": tabla_unidades(meta, fichas, por_pais),
            "tabla_comparativa_regional.tex": tabla_comparativa(meta, definicion, fichas, etiquetas),
            "fichas_grupo2.tex": fichas_tex(meta, fichas, etiquetas),
            "cifras_base.tex": cifras_base(meta, fichas, glob),
        }
        laminas = {
            "alcance_slide.tex": alcance_slide(meta, por_pais, etiquetas),
            "fuentes_respaldo_slide.tex": fuentes_respaldo_slide(meta, fichas, etiquetas),
            "global_kpi_slide.tex": global_kpi_slide(meta, definicion, glob),
            "cifras_slide.tex": cifras_slide(meta, fichas, definicion, glob),
        }
        for nombre, isos in BLOQUES_SLIDE.items():
            laminas[f"bloque_slide_{nombre}.tex"] = bloque_slide(meta, isos, por_pais, etiquetas, definicion)
            fs_bloque = [f for iso in isos for f in por_pais.get(iso, [])]
            if fs_bloque:
                laminas[f"fuentes_bloque_{nombre}.tex"] = fuentes_slide(meta, fs_bloque, n_top=3, anexo=False)
        for iso, fs in por_pais.items():
            laminas[f"ficha_slide_{iso}.tex"] = ficha_slide(meta, fs, etiquetas)
            laminas[f"fuentes_slide_{iso}.tex"] = fuentes_slide(meta, fs)
    except CaracterNoAdmitido as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1
    for nombre, contenido in salidas.items():
        (args.out / nombre).write_text(contenido, encoding="utf-8", newline="\n")
    for nombre, contenido in laminas.items():
        (args.out_slides / nombre).write_text(contenido, encoding="utf-8", newline="\n")

    estados = Counter(f["estado"] for f in fichas)
    n_pend = sum(c.count(r"\pendiente{") for c in salidas.values())
    n_pend_l = sum(c.count(r"\pendiente{") for c in laminas.values())
    print(f"Fichas: {len(fichas)} ({estados['completa']} completas, {estados['parcial']} parciales, {estados['vacía']} vacías)")
    print(f"Marcas \\pendiente generadas: {n_pend} en el informe, {n_pend_l} en la presentación")
    for a in avisos:
        print(f"AVISO: {a}")
    print(f"Salidas en {args.out} y {args.out_slides}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
