#!/usr/bin/env python3
"""Extrae y audita el Excel maestro EL7018 hacia data/processed/.

Contrato: docs/context/04_pipeline_datos_excel.md, sección 2.A.

Salidas (en --out, por defecto data/processed/):
  grupo2_fichas.json           fichas del Grupo 2 estructuradas (incluye las vacías, marcadas)
  grupo2_fichas.md             las mismas fichas en texto legible
  global_grupos_resumen.json   consolidado de las hojas Grupo 1..14 para la Sección 5
  validacion_integridad.md     auditoría de listas cerradas, vacíos, ISO y coherencia

Uso:
  python scripts/extract_excel.py [--xlsx RUTA] [--out DIR] [--strict]

Con --strict el script termina con código 1 si hay hallazgos de severidad ERROR en el Grupo 2.

Detección de bloques: cada ficha se ancla en su fila de cabecera «Dimensión | Ítem».
Los metadatos (País, Código país, Nombre del sistema, Alcance geográfico) se buscan por
rótulo en las filas inmediatamente superiores. Así se leen tanto los bloques apilados en
vertical como los dispuestos lado a lado (p. ej., las cuatro fichas de Pakistán).
"""
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import hashlib
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_XLSX = ROOT / "data" / "raw" / "Fichas_TI_EL7018_consolidado.xlsx"
DEFAULT_OUT = ROOT / "data" / "processed"

HOJA_BASE = "Ficha por sistema (base)"
HOJA_CATEGORIAS = "Categorías mayoristas"
RANGO_CATEGORIAS = "CategoriasMayoristas"
GRUPO_FOCO = 2
FECHA_CORTE = "2026-11"  # CLAUDE.md §3.3: criterio de facto a noviembre de 2026

# Los 13 ítems de la ficha común (docs/context/01 §3). El orden define el número de ítem.
ITEMS = [
    ("integracion_actividades", "Integración de actividades", "cerrado"),
    ("estructura_propiedad", "Estructura de propiedad", "cerrado"),
    ("existencia_mercado", "Existencia del mercado", "cerrado"),
    ("categoria_mayorista", "Categoría mayorista", "cerrado"),
    ("tipo_despacho", "Tipo de despacho", "cerrado"),
    ("instrumentos_cobertura", "Instrumentos de cobertura", "abierto"),
    ("configuracion_nodal", "Configuración nodal", "cerrado"),
    ("apertura_minorista", "Existencia y apertura", "cerrado"),
    ("comercializadores", "Comercializadores", "cerrado"),
    ("agregadores", "Agregadores", "cerrado"),
    ("integracion_regional", "Participación en mercados", "cerrado"),
    ("evolucion_sistema", "Evolución del sistema", "abierto"),
    ("tendencias_barreras_oportunidades", "Tendencias, barreras y oportunidades", "abierto"),
]
CLAVES = [k for k, _, _ in ITEMS]
TIPO = {k: t for k, _, t in ITEMS}
CERRADOS = [k for k, _, t in ITEMS if t == "cerrado"]

# Listas documentadas en docs/context/01 §3. Solo se usan para contrastarlas con las del Excel;
# la validación de respuestas usa siempre las listas leídas del propio Excel.
_SNI = ["Sí", "No", "Sin información"]
LISTAS_DOCUMENTADAS = {
    "integracion_actividades": ["Integración vertical", "Separación parcial", "Separación de actividades", "Sin información"],
    "estructura_propiedad": ["Pública", "Privada", "Mixta", "Sin información"],
    "existencia_mercado": _SNI,
    "categoria_mayorista": [
        "Monopolio verticalmente integrado",
        "Empresa integrada con IPP",
        "Separación de actividades con IPP o licitaciones",
        "Pool obligatorio basado en costos auditados",
        "Pool obligatorio basado en ofertas",
        "Pool voluntario por ofertas con contratos bilaterales físicos",
        "Contratos bilaterales físicos con bolsa de energía",
        "Múltiples mecanismos mayoristas",
        "Sin información",
    ],
    "tipo_despacho": ["Despacho centralizado", "Autodespacho", "Coexistencia de ambos", "Sin información", "No aplica"],
    "configuracion_nodal": ["Uninodal", "Multinodal", "Sin información", "No aplica"],
    "apertura_minorista": ["Suministro cautivo", "Apertura parcial", "Apertura plena", "Sin información"],
    "comercializadores": _SNI,
    "agregadores": _SNI,
    "integracion_regional": _SNI,
}

# Países del Grupo 2 (CLAUDE.md §1), estandarizados en ISO 3166-1 alfa-2 (docs/context/01 §4.9).
PAISES_G2 = {
    "afganistan": ("Afganistán", "AF"),
    "banglades": ("Bangladés", "BD"),
    "bangladesh": ("Bangladés", "BD"),
    "butan": ("Bután", "BT"),
    "bhutan": ("Bután", "BT"),
    "india": ("India", "IN"),
    "maldivas": ("Maldivas", "MV"),
    "nepal": ("Nepal", "NP"),
    "pakistan": ("Pakistán", "PK"),
    "sri lanka": ("Sri Lanka", "LK"),
}
ORDEN_G2 = ["AF", "BD", "BT", "IN", "MV", "NP", "PK", "LK"]

# Zonas asignadas por grupo: docs/reference/enunciado_TI_EL7018.pdf, p. 4 («Distribución geográfica»).
# 'etiqueta' es un rótulo corto editorial del Grupo 2 para tablas y figuras; 'zona' y 'paises' son textuales.
ZONAS = {
    1: ("China y Asia oriental", "Asia oriental", ["China", "Corea del Norte", "Corea del Sur"]),
    2: ("India y Asia meridional", "Asia meridional", ["Afganistán", "Bangladés", "Bután", "India", "Maldivas", "Nepal", "Pakistán", "Sri Lanka"]),
    3: ("Sudeste Asiático y países vinculados al eje China–ASEAN", "Sudeste asiático",
        ["Brunéi", "Camboya", "Filipinas", "Indonesia", "Laos", "Malasia", "Myanmar", "Singapur", "Tailandia", "Timor-Leste", "Vietnam"]),
    4: ("Asia central, Cáucaso y Medio Oriente", "Asia central y Medio Oriente",
        ["Arabia Saudita", "Armenia", "Azerbaiyán", "Baréin", "Chipre", "Emiratos Árabes Unidos", "Georgia", "Irak", "Irán", "Israel",
         "Jordania", "Kazajistán", "Kirguistán", "Kuwait", "Líbano", "Omán", "Palestina", "Catar", "Siria", "Tayikistán", "Turquía",
         "Turkmenistán", "Uzbekistán", "Yemen"]),
    5: ("Australia y Nueva Zelanda, Japón y Mongolia", "Oceanía, Japón y Mongolia", ["Australia", "Nueva Zelanda", "Japón", "Mongolia"]),
    6: ("Fiyi, Islas Marshall, Islas Salomón, Kiribati, Micronesia, Nauru, Palaos, Papúa Nueva Guinea, Samoa, Tonga, Tuvalu y Vanuatu",
        "Pacífico insular",
        ["Fiyi", "Islas Marshall", "Islas Salomón", "Kiribati", "Micronesia", "Nauru", "Palaos", "Papúa Nueva Guinea", "Samoa", "Tonga",
         "Tuvalu", "Vanuatu"]),
    7: ("Europa occidental, nórdica y atlántica", "Europa occidental y nórdica",
        ["Alemania", "Austria", "Bélgica", "Dinamarca", "Finlandia", "Francia", "Irlanda", "Islandia", "Liechtenstein", "Luxemburgo",
         "Mónaco", "Noruega", "Países Bajos", "Reino Unido", "Suecia", "Suiza"]),
    8: ("Europa meridional y mediterránea", "Europa meridional",
        ["Andorra", "Ciudad del Vaticano", "España", "Grecia", "Italia", "Malta", "Portugal", "San Marino"]),
    9: ("Europa central, oriental y balcánica", "Europa central y oriental",
        ["Albania", "Belarús", "Bosnia y Herzegovina", "Bulgaria", "Chequia", "Croacia", "Eslovaquia", "Eslovenia", "Estonia", "Hungría",
         "Letonia", "Lituania", "Macedonia del Norte", "Moldavia", "Montenegro", "Polonia", "Rumania", "Rusia", "Serbia", "Ucrania"]),
    10: ("África del Norte, Sahel y Cuerno de África", "África del Norte y Sahel",
         ["Argelia", "Burkina Faso", "Chad", "Egipto", "Eritrea", "Etiopía", "Libia", "Malí", "Marruecos", "Mauritania", "Níger",
          "Somalia", "Sudán", "Sudán del Sur", "Túnez", "Yibuti"]),
    11: ("África occidental y central", "África occidental y central",
         ["Angola", "Benín", "Cabo Verde", "Camerún", "Costa de Marfil", "Gabón", "Gambia", "Ghana", "Guinea", "Guinea-Bisáu",
          "Guinea Ecuatorial", "Liberia", "Nigeria", "República Centroafricana", "República del Congo", "República Democrática del Congo",
          "Santo Tomé y Príncipe", "Senegal", "Sierra Leona", "Togo"]),
    12: ("África oriental, austral e insular", "África oriental y austral",
         ["Botsuana", "Burundi", "Comoras", "Esuatini", "Kenia", "Lesoto", "Madagascar", "Malaui", "Mauricio", "Mozambique", "Namibia",
          "Ruanda", "Seychelles", "Sudáfrica", "Tanzania", "Uganda", "Zambia", "Zimbabue"]),
    13: ("América del Norte, Centroamérica y el Caribe", "Norteamérica y Caribe",
         ["Antigua y Barbuda", "Bahamas", "Barbados", "Belice", "Canadá", "Costa Rica", "Cuba", "Dominica", "El Salvador", "Estados Unidos",
          "Granada", "Guatemala", "Haití", "Honduras", "Jamaica", "México", "Nicaragua", "Panamá", "República Dominicana",
          "San Cristóbal y Nieves", "San Vicente y las Granadinas", "Santa Lucía", "Trinidad y Tobago"]),
    14: ("América del Sur", "América del Sur",
         ["Argentina", "Bolivia", "Brasil", "Chile", "Colombia", "Ecuador", "Guyana", "Paraguay", "Perú", "Surinam", "Uruguay", "Venezuela"]),
}
# Variantes de nombre que no se resuelven quitando tildes o paréntesis.
ALIAS_PAIS = {"cote d'ivoire": "costa de marfil", "cote divoire": "costa de marfil"}

SEV_ORDEN = {"ERROR": 0, "ADVERTENCIA": 1, "INFO": 2}

# --------------------------------------------------------------------------------------
# Utilidades de texto
# --------------------------------------------------------------------------------------


def norm(valor) -> str:
    """Normaliza para comparar: sin tildes, minúsculas, espacios simples."""
    if valor is None:
        return ""
    s = unicodedata.normalize("NFKD", str(valor))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.replace("\xa0", " ").casefold()
    return re.sub(r"\s+", " ", s).strip()


def limpiar(valor) -> str:
    """Texto de celda limpio, conservando saltos de línea internos."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    if isinstance(valor, (dt.datetime, dt.date)):
        valor = valor.isoformat()
    s = str(valor).replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ")
    s = "\n".join(linea.rstrip() for linea in s.split("\n"))
    return s.strip()


# El apóstrofo se admite dentro de la URL (p. ej., «India's%20Power…»); solo se recorta al final.
_URL = re.compile(r"(?:https?://|www\.)[^\s<>\"\[\]{}|]+", re.IGNORECASE)


def recortar_url(u: str) -> str:
    """Quita la puntuación final que no es parte de la URL (incluye ')' sin pareja)."""
    u = u.rstrip(".,;:»”’'")
    while u.endswith(")") and u.count(")") > u.count("("):
        u = u[:-1].rstrip(".,;:")
    return u


def extraer_urls(texto: str) -> list[str]:
    """URLs en orden de aparición, sin duplicados ni puntuación final colgante."""
    urls: list[str] = []
    for m in _URL.finditer(texto or ""):
        u = recortar_url(m.group(0))
        if u and u not in urls:
            urls.append(u)
    return urls


def celda(fila: int, col: int) -> str:
    return f"{get_column_letter(col)}{fila}"


def recorte(texto: str, n: int = 90) -> str:
    t = " ".join((texto or "").split())
    return t if len(t) <= n else t[: n - 1] + "…"


def md_escape(texto: str) -> str:
    return (texto or "").replace("|", "\\|").replace("\n", " ")


def clave_pais(nombre: str) -> str:
    n = norm(re.sub(r"\(.*?\)", "", nombre or ""))
    return ALIAS_PAIS.get(n, n)


# --------------------------------------------------------------------------------------
# Lectura de bloques
# --------------------------------------------------------------------------------------


@dataclass
class Item:
    n: int
    clave: str
    etiqueta_excel: str
    fila: int
    respuesta: str = ""
    detalle: str = ""
    fuente_texto: str = ""
    fuentes: list[str] = field(default_factory=list)
    celda_respuesta: str = ""
    celda_detalle: str = ""
    celda_fuente: str = ""


@dataclass
class Bloque:
    hoja: str
    fila_cab: int
    col_cab: int
    columnas: dict
    titulo: str = ""
    pais_excel: str = ""
    iso_excel: str = ""
    sistema: str = ""
    alcance: str = ""
    celdas_meta: dict = field(default_factory=dict)
    items: dict = field(default_factory=dict)  # clave -> Item
    etiquetas_no_reconocidas: list = field(default_factory=list)
    fila_ini: int = 0
    fila_fin: int = 0

    @property
    def ancla(self) -> str:
        return celda(self.fila_cab, self.col_cab)

    @property
    def col_fin(self) -> int:
        return max(self.columnas.values())

    def con_contenido(self) -> bool:
        return any(it.respuesta or it.detalle or it.fuente_texto for it in self.items.values())

    def estado(self) -> str:
        if not self.con_contenido():
            return "vacía"
        completas = sum(1 for k in CLAVES if k in self.items and self.items[k].respuesta)
        meta_ok = all([self.pais_excel, self.iso_excel, self.sistema, self.alcance])
        return "completa" if completas == len(CLAVES) and meta_ok else "parcial"


class ReferenciaItems:
    """Empareja rótulos de ítem del Excel con las claves canónicas."""

    def __init__(self, etiquetas: dict[str, str]):
        self.por_norm = {norm(et): clave for clave, et in etiquetas.items()}

    def emparejar(self, etiqueta: str) -> str | None:
        n = norm(etiqueta)
        if not n:
            return None
        if n in self.por_norm:
            return self.por_norm[n]
        cerca = difflib.get_close_matches(n, list(self.por_norm), n=1, cutoff=0.8)
        return self.por_norm[cerca[0]] if cerca else None


_ROTULOS_META = (
    ("pais", lambda n: n == "pais"),
    ("codigo", lambda n: n.startswith("codigo pais")),
    ("sistema", lambda n: n.startswith("nombre del sistema")),
    ("alcance", lambda n: n.startswith("alcance geografico")),
)


def _es_rotulo(n: str) -> bool:
    return any(f(n) for _, f in _ROTULOS_META) or n in {"dimension", "item"}


def encontrar_cabeceras(ws) -> list[tuple[int, int]]:
    cabeceras = []
    for fila in ws.iter_rows():
        for c in fila:
            if c.value is not None and norm(c.value) == "dimension" and norm(ws.cell(c.row, c.column + 1).value) == "item":
                cabeceras.append((c.row, c.column))
    return sorted(cabeceras)


def leer_bloque(ws, fc: int, cc: int, ref: ReferenciaItems) -> Bloque:
    columnas = {"dimension": cc, "item": cc + 1, "pregunta": cc + 2, "respuesta": cc + 3, "detalle": cc + 4, "fuente": cc + 5}
    for j in range(cc + 2, cc + 9):
        n = norm(ws.cell(fc, j).value)
        if n.startswith("pregunta"):
            columnas["pregunta"] = j
        elif n == "respuesta":
            columnas["respuesta"] = j
        elif n.startswith("detalle"):
            columnas["detalle"] = j
        elif n.startswith("fuente"):
            columnas["fuente"] = j
    b = Bloque(hoja=ws.title, fila_cab=fc, col_cab=cc, columnas=columnas)

    # Metadatos: el rótulo más cercano por encima de la cabecera (máx. 8 filas).
    rotulos: dict[str, tuple[int, int]] = {}
    for r in range(fc - 1, max(0, fc - 9), -1):
        for j in range(cc, cc + 6):
            n = norm(ws.cell(r, j).value)
            for clave, es in _ROTULOS_META:
                if clave not in rotulos and es(n):
                    rotulos[clave] = (r, j)
    valor = lambda rc: limpiar(ws.cell(rc[0], rc[1] + 1).value)  # noqa: E731
    if "pais" in rotulos:
        b.pais_excel = valor(rotulos["pais"])
        b.celdas_meta["pais"] = celda(rotulos["pais"][0], rotulos["pais"][1] + 1)
    elif "sistema" in rotulos and rotulos["sistema"][1] - 1 >= cc:
        # Hoja sin rótulo «País»: el valor ocupa la celda a la izquierda del rótulo del sistema.
        r, j = rotulos["sistema"]
        b.pais_excel = limpiar(ws.cell(r, j - 1).value)
        b.celdas_meta["pais"] = celda(r, j - 1)
    for clave, attr in (("codigo", "iso_excel"), ("sistema", "sistema"), ("alcance", "alcance")):
        if clave in rotulos:
            setattr(b, attr, valor(rotulos[clave]))
            b.celdas_meta[clave] = celda(rotulos[clave][0], rotulos[clave][1] + 1)

    fila_meta = min([r for r, _ in rotulos.values()], default=fc)
    b.fila_ini = fila_meta
    # Título del bloque: primera celda con texto (no rótulo) hasta 3 filas sobre los metadatos.
    for r in range(fila_meta - 1, max(0, fila_meta - 4), -1):
        t = limpiar(ws.cell(r, cc).value)
        if t and not _es_rotulo(norm(t)):
            b.titulo = t
            b.fila_ini = r
            break

    # Ítems: filas bajo la cabecera hasta reunir los 13 o topar con otro bloque.
    b.fila_fin = fc
    for r in range(fc + 1, fc + 21):
        n_dim = norm(ws.cell(r, cc).value)
        etiqueta = limpiar(ws.cell(r, cc + 1).value)
        if n_dim in {"dimension", "pais"} or n_dim.startswith("codigo pais") or norm(etiqueta) == "item":
            break
        if not etiqueta:
            if len(b.items) == len(CLAVES):
                break
            continue
        clave = ref.emparejar(etiqueta)
        if clave is None:
            if _es_rotulo(norm(etiqueta)) or norm(etiqueta).startswith("nombre del sistema"):
                break
            b.etiquetas_no_reconocidas.append((celda(r, cc + 1), etiqueta))
            continue
        if clave in b.items:
            continue
        cr, cd, cf = (ws.cell(r, columnas[k]) for k in ("respuesta", "detalle", "fuente"))
        fuente_texto = limpiar(cf.value)
        urls = extraer_urls(fuente_texto)
        if cf.hyperlink is not None and cf.hyperlink.target and cf.hyperlink.target not in urls:
            urls.append(cf.hyperlink.target)
        b.items[clave] = Item(
            n=CLAVES.index(clave) + 1, clave=clave, etiqueta_excel=etiqueta, fila=r,
            respuesta=limpiar(cr.value), detalle=limpiar(cd.value), fuente_texto=fuente_texto, fuentes=urls,
            celda_respuesta=cr.coordinate, celda_detalle=cd.coordinate, celda_fuente=cf.coordinate,
        )
        b.fila_fin = r
        if len(b.items) == len(CLAVES):
            break
    return b


def leer_hoja(ws, ref: ReferenciaItems) -> list[Bloque]:
    return [leer_bloque(ws, r, c, ref) for r, c in encontrar_cabeceras(ws)]


# --------------------------------------------------------------------------------------
# Listas cerradas y definición de ítems
# --------------------------------------------------------------------------------------


def buscar_hoja(wb, nombre: str):
    for ws in wb.worksheets:
        if norm(ws.title) == norm(nombre):
            return ws
    raise SystemExit(f"No se encontró la hoja «{nombre}» en el Excel.")


def leer_categorias(wb) -> tuple[list[str], dict[str, str], str]:
    """Categorías mayoristas desde el rango con nombre (o, si falta, desde la hoja)."""
    ws = buscar_hoja(wb, HOJA_CATEGORIAS)
    destino = ""
    filas: list[int] = []
    if RANGO_CATEGORIAS in wb.defined_names:
        for hoja, rango in wb.defined_names[RANGO_CATEGORIAS].destinations:
            destino = f"'{hoja}'!{rango}"
            c1, r1, c2, r2 = range_boundaries(rango.replace("$", ""))
            filas = list(range(r1, r2 + 1))
            col = c1
    if not filas:  # respaldo: filas bajo el rótulo «Categoría»
        col = 1
        for fila in ws.iter_rows():
            for c in fila:
                if norm(c.value) == "categoria":
                    filas = list(range(c.row + 1, ws.max_row + 1))
                    col = c.column
        destino = f"'{ws.title}' (bajo el rótulo «Categoría»)"
    categorias, criterios = [], {}
    for r in filas:
        nombre = limpiar(ws.cell(r, col).value)
        if nombre:
            categorias.append(nombre)
            criterios[nombre] = limpiar(ws.cell(r, col + 1).value)
    return categorias, criterios, destino


def leer_definicion(wb) -> tuple[list[dict], dict[str, list[str]], ReferenciaItems, dict]:
    """Definición canónica de los 13 ítems y listas cerradas, leídas de la hoja base."""
    ws = buscar_hoja(wb, HOJA_BASE)
    ref_esperada = ReferenciaItems({k: et for k, et, _ in ITEMS})
    cabeceras = encontrar_cabeceras(ws)
    if not cabeceras:
        raise SystemExit(f"La hoja «{ws.title}» no tiene cabecera «Dimensión | Ítem».")
    base = leer_bloque(ws, *cabeceras[0], ref_esperada)
    faltan = [k for k in CLAVES if k not in base.items]
    if faltan:
        raise SystemExit(f"La hoja base no contiene los ítems: {faltan}")

    # Dimensión: celdas combinadas -> propagar el último rótulo hacia abajo.
    dimension_actual, definicion = "", []
    fila_a_clave = {}
    for clave in sorted(CLAVES, key=lambda k: base.items[k].fila):
        it = base.items[clave]
        d = limpiar(ws.cell(it.fila, base.col_cab).value)
        dimension_actual = d or dimension_actual
        fila_a_clave[it.fila] = clave
        definicion.append({
            "n": it.n, "clave": clave, "dimension": dimension_actual, "item": it.etiqueta_excel, "tipo": TIPO[clave],
            "pregunta": limpiar(ws.cell(it.fila, base.columnas["pregunta"]).value),
        })
    definicion.sort(key=lambda d: d["n"])

    categorias, criterios, destino_cat = leer_categorias(wb)
    listas: dict[str, list[str]] = {}
    origen: dict[str, str] = {}
    for dv in ws.data_validations.dataValidation:
        if dv.type != "list" or not dv.formula1:
            continue
        f = dv.formula1.strip()
        if f.startswith('"'):
            opciones = [o.strip() for o in f.strip('"').split(",") if o.strip()]
            fuente = "validación de datos (lista literal)"
        elif f.lstrip("=") == RANGO_CATEGORIAS:
            opciones = categorias
            fuente = f"rango con nombre {RANGO_CATEGORIAS} → {destino_cat}"
        else:
            continue
        for rango in str(dv.sqref).split():
            c1, r1, c2, r2 = range_boundaries(rango)
            for r in range(r1, r2 + 1):
                if r in fila_a_clave:
                    listas[fila_a_clave[r]] = opciones
                    origen[fila_a_clave[r]] = f"{ws.title}!{rango} — {fuente}"
    for d in definicion:
        d["opciones"] = listas.get(d["clave"], [])
    ref = ReferenciaItems({d["clave"]: d["item"] for d in definicion})
    extra = {"origen_listas": origen, "criterios_categorias": criterios, "destino_categorias": destino_cat,
             "hoja_categorias_estado": buscar_hoja(wb, HOJA_CATEGORIAS).sheet_state}
    return definicion, listas, ref, extra


def validar_respuesta(valor: str, opciones: list[str]) -> tuple[str, str | None]:
    """('vacía'|'válida'|'casi'|'fuera', valor canónico o None)."""
    if not valor:
        return "vacía", None
    if valor in opciones:
        return "válida", valor
    por_norm = {norm(o): o for o in opciones}
    if norm(valor) in por_norm:
        return "casi", por_norm[norm(valor)]
    return "fuera", None


# --------------------------------------------------------------------------------------
# Hallazgos
# --------------------------------------------------------------------------------------


@dataclass
class Hallazgo:
    sev: str
    seccion: str
    ficha: str
    celda: str
    mensaje: str


class Registro:
    def __init__(self):
        self.items: list[Hallazgo] = []

    def add(self, sev, seccion, ficha, celda_, mensaje):
        self.items.append(Hallazgo(sev, seccion, ficha, celda_, mensaje))

    def de(self, seccion: str) -> list[Hallazgo]:
        return sorted((h for h in self.items if h.seccion == seccion), key=lambda h: SEV_ORDEN[h.sev])

    def conteo(self) -> Counter:
        return Counter(h.sev for h in self.items)


# --------------------------------------------------------------------------------------
# Grupo 2
# --------------------------------------------------------------------------------------


def resolver_pais_g2(b: Bloque) -> tuple[str, str] | None:
    for texto in (b.pais_excel, b.titulo):
        n = norm(texto)
        for clave, (nombre, iso) in PAISES_G2.items():
            if n == clave or n.startswith(clave + " ") or n.startswith(clave + "—") or n.startswith(clave + " —"):
                return nombre, iso
    return None


def procesar_grupo2(bloques: list[Bloque], listas: dict, definicion: list[dict], ws, reg: Registro) -> list[dict]:
    fichas: list[dict] = []
    contador: Counter = Counter()
    def_por_clave = {d["clave"]: d for d in definicion}

    for b in sorted(bloques, key=lambda x: (x.fila_cab, x.col_cab)):
        res = resolver_pais_g2(b)
        nombre_pais, iso = res if res else (b.pais_excel or "Sin identificar", "XX")
        contador[iso] += 1
        fid = f"G2-{iso}-{contador[iso]}"
        estado = b.estado()
        rotulo = f"{fid} ({nombre_pais})"

        # --- Identificación y metadatos
        if res is None:
            reg.add("ERROR", "inventario", rotulo, b.ancla, "No se pudo asociar el bloque a un país del Grupo 2.")
        if estado == "vacía":
            reg.add("ERROR", "inventario", rotulo, b.ancla,
                    f"Ficha sin completar: el bloque «{b.titulo or nombre_pais}» tiene las 13 filas de Respuesta, Detalle y Fuente vacías.")
        else:
            for clave, attr, nombre in (("pais", "pais_excel", "País"), ("codigo", "iso_excel", "Código país"),
                                        ("sistema", "sistema", "Nombre del sistema o subsistema"),
                                        ("alcance", "alcance", "Alcance geográfico")):
                if not getattr(b, attr):
                    reg.add("ERROR", "inventario", rotulo, b.celdas_meta.get(clave, b.ancla), f"Metadato vacío: «{nombre}».")
            if b.pais_excel and res and b.pais_excel != nombre_pais:
                reg.add("ADVERTENCIA", "anomalias", rotulo, b.celdas_meta.get("pais", ""),
                        f"País escrito «{b.pais_excel}»; se normaliza a «{nombre_pais}» en el JSON.")
        for c_, et in b.etiquetas_no_reconocidas:
            reg.add("ADVERTENCIA", "anomalias", rotulo, c_, f"Rótulo de ítem no reconocido: «{recorte(et, 60)}».")
        faltan = [k for k in CLAVES if k not in b.items]
        if faltan:
            reg.add("ERROR", "inventario", rotulo, b.ancla, f"Faltan filas de ítem: {', '.join(faltan)}.")

        # --- ISO alfa-2
        if estado != "vacía" or b.iso_excel:
            ce = b.celdas_meta.get("codigo", b.ancla)
            if not b.iso_excel:
                pass  # ya informado como metadato vacío
            elif not re.fullmatch(r"[A-Z]{2}", b.iso_excel):
                tipo = "alfa-3" if re.fullmatch(r"[A-Za-z]{3}", b.iso_excel) else "formato no válido"
                reg.add("ERROR", "iso", rotulo, ce,
                        f"Código «{b.iso_excel}» ({tipo}); el Grupo 2 estandariza ISO 3166-1 alfa-2 → «{iso}».")
            elif b.iso_excel != iso:
                reg.add("ERROR", "iso", rotulo, ce, f"Código «{b.iso_excel}» no corresponde a {nombre_pais} (esperado «{iso}»).")

        # --- Ítems
        items_json = []
        for clave in CLAVES:
            d = def_por_clave[clave]
            it: Item | None = b.items.get(clave)
            if it is None:
                continue
            estado_resp, canon = ("abierto", None)
            if TIPO[clave] == "cerrado":
                estado_resp, canon = validar_respuesta(it.respuesta, listas.get(clave, []))
            if estado != "vacía":
                if estado_resp == "vacía" or (TIPO[clave] == "abierto" and not it.respuesta):
                    reg.add("ERROR", "vacios", rotulo, it.celda_respuesta, f"Respuesta vacía en «{d['item']}».")
                if estado_resp == "fuera":
                    reg.add("ERROR", "listas", rotulo, it.celda_respuesta,
                            f"«{d['item']}»: «{it.respuesta}» no pertenece a la lista cerrada.")
                elif estado_resp == "casi":
                    reg.add("ERROR", "listas", rotulo, it.celda_respuesta,
                            f"«{d['item']}»: «{it.respuesta}» difiere de la opción exacta «{canon}» (mayúsculas/tildes/espacios).")
                if not it.detalle:
                    reg.add("ADVERTENCIA", "vacios", rotulo, it.celda_detalle, f"Detalle o fundamento vacío en «{d['item']}».")
                if not it.fuente_texto:
                    reg.add("ADVERTENCIA", "vacios", rotulo, it.celda_fuente, f"Fuente o enlace vacío en «{d['item']}».")
                elif not it.fuentes:
                    reg.add("ADVERTENCIA", "anomalias", rotulo, it.celda_fuente,
                            f"«{d['item']}»: la fuente no contiene URL verificable («{recorte(it.fuente_texto, 70)}»).")
            items_json.append({
                "n": it.n, "clave": clave, "dimension": d["dimension"], "item": d["item"], "tipo": TIPO[clave],
                "respuesta": it.respuesta or None,
                "respuesta_valida": (estado_resp == "válida") if TIPO[clave] == "cerrado" else None,
                "detalle": it.detalle or None,
                "fuente_texto": it.fuente_texto or None,
                "fuentes": it.fuentes,
                "celdas": {"respuesta": it.celda_respuesta, "detalle": it.celda_detalle, "fuente": it.celda_fuente},
            })

        # --- Detalles duplicados dentro de la ficha (copia de una fila en otra)
        vistos: dict[str, Item] = {}
        for clave in CLAVES:
            it = b.items.get(clave)
            if it and len(it.detalle) > 40:
                if it.detalle in vistos:
                    otro = vistos[it.detalle]
                    reg.add("ADVERTENCIA", "anomalias", rotulo, it.celda_detalle,
                            f"El detalle de «{def_por_clave[clave]['item']}» es idéntico al de «{def_por_clave[otro.clave]['item']}» "
                            f"({otro.celda_detalle}); posible copia.")
                else:
                    vistos[it.detalle] = it

        # --- Coherencia
        r = {k: (b.items[k].respuesta if k in b.items else "") for k in CLAVES}
        cel = {k: (b.items[k].celda_respuesta if k in b.items else "") for k in CLAVES}
        if estado != "vacía":
            auditar_coherencia(r, cel, rotulo, reg)

        urls_ficha = sorted({u for it in b.items.values() for u in it.fuentes})
        fichas.append({
            "ficha_id": fid, "grupo": GRUPO_FOCO, "hoja": b.hoja, "celda_ancla": b.ancla, "titulo_bloque": b.titulo or None,
            "pais": nombre_pais, "pais_excel": b.pais_excel or None, "iso": iso, "iso_excel": b.iso_excel or None,
            "sistema": b.sistema or None, "alcance_geografico": b.alcance or None, "estado": estado,
            "fecha_corte": FECHA_CORTE, "n_fuentes_unicas": len(urls_ficha), "items": items_json,
        })

    # --- Cobertura de países (los bloques vacíos ya se informaron arriba; aquí solo países sin bloque)
    con_bloque = {f["iso"] for f in fichas}
    for iso in ORDEN_G2:
        if iso not in con_bloque:
            nombre = next(n for n, i in PAISES_G2.values() if i == iso)
            reg.add("ERROR", "inventario", f"{iso} ({nombre})", "—", f"{nombre} no tiene ningún bloque de ficha en la hoja «{ws.title}».")

    # --- Celdas con contenido fuera de todo bloque
    cubiertas = set()
    for b in bloques:
        for rr in range(b.fila_ini, b.fila_fin + 1):
            for cc in range(b.col_cab, b.col_fin + 1):
                cubiertas.add((rr, cc))
    for fila in ws.iter_rows():
        for c in fila:
            if c.value not in (None, "") and (c.row, c.column) not in cubiertas:
                reg.add("ADVERTENCIA", "anomalias", "—", c.coordinate,
                        f"Celda con contenido fuera de todo bloque de ficha: «{recorte(limpiar(c.value), 60)}».")
    return fichas


def auditar_coherencia(r: dict, cel: dict, rotulo: str, reg: Registro) -> None:
    ex, cat, nod = r["existencia_mercado"], r["categoria_mayorista"], r["configuracion_nodal"]
    integ, desp = r["integracion_actividades"], r["tipo_despacho"]
    # Regla del contrato (04 §2.A.5) y criterio del Grupo 2 (01 §4.2).
    if ex == "No" and nod and nod != "No aplica":
        reg.add("ERROR", "coherencia", rotulo, cel["configuracion_nodal"],
                f"Existencia del mercado = «No» y Configuración nodal = «{nod}» (criterio del Grupo 2: «No aplica» sin mercado operativo).")
    # Reglas adicionales, solo informativas (insumo para la Sección 2).
    competitivas = {"Pool obligatorio basado en costos auditados", "Pool obligatorio basado en ofertas",
                    "Pool voluntario por ofertas con contratos bilaterales físicos",
                    "Contratos bilaterales físicos con bolsa de energía", "Múltiples mecanismos mayoristas"}
    no_competitivas = {"Monopolio verticalmente integrado", "Empresa integrada con IPP", "Separación de actividades con IPP o licitaciones"}
    if ex == "No" and cat in competitivas:
        reg.add("INFO", "coherencia_info", rotulo, cel["categoria_mayorista"], f"Existencia = «No» con categoría de mercado «{cat}».")
    if ex == "Sí" and cat in no_competitivas:
        reg.add("INFO", "coherencia_info", rotulo, cel["categoria_mayorista"], f"Existencia = «Sí» con categoría sin competencia «{cat}».")
    if integ == "Integración vertical" and cat == "Separación de actividades con IPP o licitaciones":
        reg.add("INFO", "coherencia_info", rotulo, cel["categoria_mayorista"], "Integración vertical con categoría de separación de actividades.")
    if integ in {"Separación parcial", "Separación de actividades"} and cat in {"Monopolio verticalmente integrado", "Empresa integrada con IPP"}:
        reg.add("INFO", "coherencia_info", rotulo, cel["categoria_mayorista"],
                f"Integración = «{integ}» con categoría integrada «{cat}» (asimetría integración/categoría, 01 §4.3).")
    if r["apertura_minorista"] == "Suministro cautivo" and r["comercializadores"] == "Sí":
        reg.add("INFO", "coherencia_info", rotulo, cel["comercializadores"], "Suministro cautivo con comercializadores = «Sí».")
    if ex == "No" and desp in {"Autodespacho", "Coexistencia de ambos"}:
        reg.add("INFO", "coherencia_info", rotulo, cel["tipo_despacho"], f"Existencia = «No» con tipo de despacho «{desp}».")
    if nod == "Multinodal":
        reg.add("INFO", "coherencia_info", rotulo, cel["configuracion_nodal"],
                "Configuración «Multinodal»: revisar en el detalle si es nodal o zonal (la lista no tiene «Zonal», 01 §4.2).")


# --------------------------------------------------------------------------------------
# Base global (Grupos 1..14)
# --------------------------------------------------------------------------------------


def numero_grupo(nombre_hoja: str) -> int | None:
    m = re.fullmatch(r"grupo\s*(\d+)", norm(nombre_hoja))
    return int(m.group(1)) if m else None


def formato_iso(codigo: str) -> str:
    if not codigo:
        return "vacío"
    if re.fullmatch(r"[A-Za-z]{2}", codigo):
        return "alfa-2"
    if re.fullmatch(r"[A-Za-z]{3}", codigo):
        return "alfa-3"
    return "otro"


def procesar_global(wb, ref: ReferenciaItems, listas: dict) -> dict:
    zonas_norm = {g: {clave_pais(p): p for p in z[2]} for g, z in ZONAS.items()}
    grupos, fichas = [], []
    hojas_sin_grupo = []
    for ws in wb.worksheets:
        g = numero_grupo(ws.title)
        if g is None:
            if norm(ws.title) not in {norm(HOJA_BASE), norm(HOJA_CATEGORIAS)}:
                hojas_sin_grupo.append({"hoja": ws.title, "celdas_con_contenido": sum(
                    1 for f in ws.iter_rows() for c in f if c.value not in (None, ""))})
            continue
        bloques = leer_hoja(ws, ref)
        conteos = {k: Counter() for k in CERRADOS}
        fuera_lista, iso_fmt = [], Counter()
        paises_ficha: dict[str, int] = Counter()
        no_reconocidos = set()
        n_estado = Counter()
        for b in sorted(bloques, key=lambda x: (x.fila_cab, x.col_cab)):
            est = b.estado()
            n_estado[est] += 1
            if est == "vacía":
                continue
            iso_fmt[formato_iso(b.iso_excel)] += 1
            kp = clave_pais(b.pais_excel)
            pais_zona = zonas_norm.get(g, {}).get(kp)
            if pais_zona is None:  # coincidencia por prefijo (p. ej., «China (RAE de Hong Kong)»)
                pais_zona = next((p for k, p in zonas_norm.get(g, {}).items() if kp and (kp.startswith(k) or k.startswith(kp))), None)
            if pais_zona:
                paises_ficha[pais_zona] += 1
            elif b.pais_excel:
                no_reconocidos.add(b.pais_excel)
            resp = {}
            for k in CERRADOS:
                it = b.items.get(k)
                valor = it.respuesta if it else ""
                est_r, canon = validar_respuesta(valor, listas.get(k, []))
                if est_r in {"válida", "casi"}:
                    conteos[k][canon] += 1
                    resp[k] = canon
                elif est_r == "vacía":
                    conteos[k]["(vacío)"] += 1
                    resp[k] = None
                else:
                    conteos[k]["(fuera de lista)"] += 1
                    resp[k] = None
                    fuera_lista.append({"celda": it.celda_respuesta if it else b.ancla, "item": k, "valor": valor})
            fichas.append({
                "grupo": g, "hoja": ws.title, "celda_ancla": b.ancla, "pais": pais_zona or b.pais_excel or None,
                "pais_excel": b.pais_excel or None, "codigo_excel": b.iso_excel or None, "sistema": b.sistema or None,
                "estado": est, "respuestas": resp,
            })
        asignados = ZONAS.get(g, ("", "", []))[2]
        grupos.append({
            "grupo": g, "hoja": ws.title,
            "zona": ZONAS[g][0] if g in ZONAS else None, "etiqueta": ZONAS[g][1] if g in ZONAS else None,
            "bloques_detectados": len(bloques), "fichas_completas": n_estado["completa"], "fichas_parciales": n_estado["parcial"],
            "bloques_vacios": n_estado["vacía"], "fichas_con_contenido": n_estado["completa"] + n_estado["parcial"],
            "paises_asignados": len(asignados), "paises_con_ficha": sorted(paises_ficha),
            "paises_sin_ficha": [p for p in asignados if p not in paises_ficha],
            "cobertura_paises": round(len(paises_ficha) / len(asignados), 3) if asignados else None,
            "paises_no_reconocidos_en_zona": sorted(no_reconocidos),
            "formato_codigo_pais": dict(iso_fmt),
            "conteos": {k: dict(v.most_common()) for k, v in conteos.items()},
            "respuestas_fuera_de_lista": fuera_lista,
        })
    grupos.sort(key=lambda x: x["grupo"])

    def agregar(filtro) -> dict:
        tot = {k: Counter() for k in CERRADOS}
        for f in fichas:
            if filtro(f):
                for k in CERRADOS:
                    tot[k][f["respuestas"][k] or "(vacío o fuera de lista)"] += 1
        return {k: dict(v.most_common()) for k, v in tot.items()}

    cruce = defaultdict(Counter)
    for f in fichas:
        cruce[f["grupo"]][f"{f['respuestas']['existencia_mercado']} × {f['respuestas']['configuracion_nodal']}"] += 1

    # Mismo nombre de sistema en países distintos (posible copia entre bloques).
    por_sistema = defaultdict(set)
    for f in fichas:
        if f["sistema"]:
            por_sistema[(f["grupo"], norm(f["sistema"]))].add(f["pais_excel"] or "")
    duplicados = [{"grupo": g, "sistema": s, "paises": sorted(p)} for (g, s), p in por_sistema.items() if len(p) > 1]

    return {
        "grupos": grupos,
        "fichas": fichas,
        "conteos_globales": agregar(lambda f: True),
        "conteos_resto_grupos": agregar(lambda f: f["grupo"] != GRUPO_FOCO),
        "conteos_grupo2": agregar(lambda f: f["grupo"] == GRUPO_FOCO),
        "cruce_existencia_x_nodal_por_grupo": {str(g): dict(c.most_common()) for g, c in sorted(cruce.items())},
        "sistemas_repetidos_entre_paises": duplicados,
        "hojas_no_grupo": hojas_sin_grupo,
    }


# --------------------------------------------------------------------------------------
# Escritura
# --------------------------------------------------------------------------------------


def escribir_json(ruta: Path, datos) -> None:
    ruta.write_text(json.dumps(datos, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def md_fichas(meta: dict, fichas: list[dict]) -> str:
    L = [
        "# Fichas del Grupo 2 — India y Asia Meridional",
        "",
        f"> Generado por `scripts/extract_excel.py` desde `{meta['fuente']}` (SHA-256 `{meta['sha256'][:12]}`) el {meta['generado']}.",
        "> No editar a mano: los cambios se hacen en el Excel y se vuelve a ejecutar el script.",
        f"> Fecha de corte de la clasificación: {meta['fecha_corte']}.",
        "",
        "| Ficha | País | ISO | Sistema o subsistema | Estado | Fuentes únicas |",
        "|---|---|---|---|---|---|",
    ]
    for f in fichas:
        L.append(f"| {f['ficha_id']} | {f['pais']} | {f['iso']} | {md_escape(f['sistema'] or '—')} | {f['estado']} | {f['n_fuentes_unicas']} |")
    for f in fichas:
        L += ["", "---", "", f"## {f['ficha_id']} · {f['pais']} — {f['sistema'] or '(sin nombre de sistema)'}", ""]
        L.append(f"- **Hoja / celda ancla:** {f['hoja']} / {f['celda_ancla']}" + (f" (bloque «{f['titulo_bloque']}»)" if f["titulo_bloque"] else ""))
        L.append(f"- **País (Excel):** {f['pais_excel'] or '—'} · **Código (Excel):** {f['iso_excel'] or '—'} · **ISO alfa-2:** {f['iso']}")
        L.append(f"- **Alcance geográfico:** {f['alcance_geografico'] or '—'}")
        L.append(f"- **Estado:** {f['estado']}")
        if f["estado"] == "vacía":
            L += ["", "**Ficha sin completar en el Excel:** las 13 filas de Respuesta, Detalle y Fuente están vacías."]
            continue
        for it in f["items"]:
            marca = "" if it["respuesta_valida"] in (True, None) else " ⚠ fuera de lista"
            L += ["", f"### {it['n']}. {it['item']} — _{it['dimension']}_", ""]
            L.append(f"**Respuesta:** {it['respuesta'] or '(vacía)'}{marca}")
            L += ["", f"**Detalle o fundamento:** {it['detalle'] or '(vacío)'}"]
            if it["fuentes"]:
                L += ["", "**Fuentes:**"] + [f"- <{u}>" for u in it["fuentes"]]
            elif it["fuente_texto"]:
                L += ["", f"**Fuente (sin URL):** {it['fuente_texto']}"]
            else:
                L += ["", "**Fuentes:** (vacío)"]
    return "\n".join(L) + "\n"


def tabla_hallazgos(hs: list[Hallazgo], con_ficha: bool = True) -> list[str]:
    if not hs:
        return ["Sin hallazgos."]
    L = ["| Severidad | Ficha | Celda | Descripción |", "|---|---|---|---|"] if con_ficha else \
        ["| Severidad | Celda | Descripción |", "|---|---|---|"]
    for h in hs:
        L.append(f"| {h.sev} | {h.ficha} | {h.celda} | {md_escape(h.mensaje)} |" if con_ficha else
                 f"| {h.sev} | {h.celda} | {md_escape(h.mensaje)} |")
    return L


def md_validacion(meta, definicion, listas, extra, fichas, glob, reg: Registro, hojas, notas_contrato) -> str:
    c = reg.conteo()
    est = Counter(f["estado"] for f in fichas)
    contrato = reg.de("coherencia")
    L = [
        "# Validación de integridad — Excel maestro EL7018",
        "",
        f"- **Archivo:** `{meta['fuente']}`",
        f"- **SHA-256:** `{meta['sha256']}`",
        f"- **Generado:** {meta['generado']} con `scripts/extract_excel.py` (openpyxl {openpyxl.__version__})",
        f"- **Fecha de corte de la clasificación:** {meta['fecha_corte']}",
        "",
        "## 0. Resumen",
        "",
        "| Severidad | Hallazgos (Grupo 2) |",
        "|---|---|",
        f"| ERROR | {c['ERROR']} |",
        f"| ADVERTENCIA | {c['ADVERTENCIA']} |",
        f"| INFO | {c['INFO']} |",
        "",
        "Criterio de severidad: **ERROR** = rompe una regla del contrato o del criterio del Grupo 2 (respuesta vacía o fuera de lista, "
        "metadato o ficha faltante, ISO no alfa-2, incoherencia Existencia/Nodal); **ADVERTENCIA** = afecta la trazabilidad "
        "(detalle o fuente vacíos, fuente sin URL, copias, celdas sueltas); **INFO** = observación analítica para la Sección 2.",
        "",
        "**Hallazgos principales**",
        "",
        f"- Grupo 2: {len(fichas)} bloques de ficha detectados → {est['completa']} completas, {est['parcial']} parciales y {est['vacía']} vacías.",
    ]
    vacias = [f"{f['pais']} ({f['celda_ancla']})" for f in fichas if f["estado"] == "vacía"]
    if vacias:
        L.append(f"- Países con el bloque de ficha vacío en el Excel: {', '.join(vacias)}.")
    parciales = [f"{f['ficha_id']}" for f in fichas if f["estado"] == "parcial"]
    if parciales:
        L.append(f"- Fichas parciales: {', '.join(parciales)} (ver §3).")
    L.append(f"- Respuestas cerradas fuera de lista: {len(reg.de('listas'))}.")
    L.append(f"- Incoherencias Existencia = «No» ∧ Configuración nodal ≠ «No aplica»: {len(contrato)}"
             + (f" ({', '.join(sorted({h.ficha.split(' ')[0] for h in contrato}))})." if contrato else "."))
    L.append(f"- Códigos de país no alfa-2 o inconsistentes: {len(reg.de('iso'))}.")
    tot_url = sum(f["n_fuentes_unicas"] for f in fichas)
    L.append(f"- URLs únicas citadas en las fichas del Grupo 2: {tot_url}.")

    # 1. Estructura
    L += ["", "## 1. Estructura del libro", "", "| Hoja | Estado | Bloques de ficha | Con contenido | Vacíos |", "|---|---|---|---|---|"]
    for h in hojas:
        L.append(f"| {h['hoja']} | {h['estado']} | {h['bloques']} | {h['con_contenido']} | {h['vacios']} |")
    if notas_contrato:
        L += ["", "**Estructura observada** (debe coincidir con `docs/context/04_pipeline_datos_excel.md` §1; si no, actualizar ese documento):", ""]
        L += [f"- {n}" for n in notas_contrato]

    # 2. Listas
    L += ["", "## 2. Listas cerradas leídas del Excel", "",
          "| # | Ítem | Opciones válidas | Origen | ¿Coincide con docs/context/01? |", "|---|---|---|---|---|"]
    for d in definicion:
        if d["tipo"] != "cerrado":
            continue
        ops = listas.get(d["clave"], [])
        coincide = "sí" if ops == LISTAS_DOCUMENTADAS[d["clave"]] else "**no**"
        L.append(f"| {d['n']} | {d['item']} | {md_escape('; '.join(ops)) or '**(sin lista)**'} | "
                 f"{md_escape(extra['origen_listas'].get(d['clave'], '—'))} | {coincide} |")
    L.append("")
    L.append("Ítems de respuesta abierta (no se validan contra lista): "
             + ", ".join(f"{d['n']}. {d['item']}" for d in definicion if d["tipo"] == "abierto") + ".")

    # 3. Inventario
    L += ["", "## 3. Grupo 2 — inventario de fichas", "",
          "| Ficha | País | Código (Excel) | Sistema o subsistema | Celda ancla | Estado | Resp. vacías | Detalles vacíos | Fuentes vacías | Fuentes sin URL | URLs únicas |",
          "|---|---|---|---|---|---|---|---|---|---|---|"]
    for f in fichas:
        its = f["items"]
        rv = sum(1 for i in its if not i["respuesta"])
        dv = sum(1 for i in its if not i["detalle"])
        fv = sum(1 for i in its if not i["fuente_texto"])
        su = sum(1 for i in its if i["fuente_texto"] and not i["fuentes"])
        L.append(f"| {f['ficha_id']} | {f['pais']} | {f['iso_excel'] or '—'} | {md_escape(recorte(f['sistema'] or '—', 70))} | "
                 f"{f['celda_ancla']} | {f['estado']} | {rv} | {dv} | {fv} | {su} | {f['n_fuentes_unicas']} |")
    L += [""] + tabla_hallazgos(reg.de("inventario"))

    secciones = [
        ("4. Grupo 2 — respuestas cerradas fuera de lista", "listas",
         "Comparación exacta (sensible a mayúsculas, tildes y espacios internos) contra las listas de la §2."),
        ("5. Grupo 2 — celdas vacías en Respuesta, Detalle o Fuente", "vacios",
         "Solo fichas con contenido; las fichas vacías se informan una vez en la §3."),
        ("6. Grupo 2 — códigos ISO 3166-1 alfa-2", "iso", "Se compara el código escrito con el alfa-2 del país (AF, BD, BT, IN, LK, MV, NP, PK)."),
        ("7. Grupo 2 — coherencia Existencia del mercado / Configuración nodal", "coherencia",
         "Regla del contrato: si Existencia del mercado = «No», Configuración nodal debe ser «No aplica» (criterio del Grupo 2, 01 §4.2)."),
        ("8. Grupo 2 — observaciones de coherencia (informativas)", "coherencia_info",
         "Reglas adicionales que no forman parte del contrato; sirven como insumo para las fricciones de la Sección 2."),
        ("9. Grupo 2 — otras anomalías", "anomalias", ""),
    ]
    for titulo, sec, nota in secciones:
        L += ["", f"## {titulo}", ""]
        if nota:
            L += [nota, ""]
        L += tabla_hallazgos(reg.de(sec))

    # 10. Global
    L += ["", "## 10. Base global (hojas Grupo 1 a Grupo 14)", "",
          "Cobertura medida contra la lista de países asignada a cada grupo en el enunciado (p. 4). "
          "«Con contenido» = fichas completas + parciales; los bloques vacíos (plantillas sin llenar) se omiten del resumen.",
          "",
          "| Grupo | Zona (etiqueta) | Bloques | Completas | Parciales | Vacíos | Países con ficha / asignados | Códigos alfa-2 / alfa-3 / otro | Fuera de lista |",
          "|---|---|---|---|---|---|---|---|---|"]
    for g in glob["grupos"]:
        fm = g["formato_codigo_pais"]
        L.append(f"| {g['grupo']} | {g['etiqueta']} | {g['bloques_detectados']} | {g['fichas_completas']} | {g['fichas_parciales']} | "
                 f"{g['bloques_vacios']} | {len(g['paises_con_ficha'])} / {g['paises_asignados']} | "
                 f"{fm.get('alfa-2', 0)} / {fm.get('alfa-3', 0)} / {fm.get('otro', 0) + fm.get('vacío', 0)} | {len(g['respuestas_fuera_de_lista'])} |")
    tot = sum(g["fichas_con_contenido"] for g in glob["grupos"])
    sin = [str(g["grupo"]) for g in glob["grupos"] if g["fichas_con_contenido"] == 0]
    L += ["", f"Total de fichas con contenido en la base: **{tot}**." + (f" Grupos sin fichas con contenido: {', '.join(sin)}." if sin else "")]
    nr = [(g["grupo"], p) for g in glob["grupos"] for p in g["paises_no_reconocidos_en_zona"]]
    if nr:
        L += ["", "Países escritos en fichas que no se pudieron asociar a la zona asignada (revisar nombre o asignación): "
              + "; ".join(f"G{g}: «{p}»" for g, p in nr) + "."]
    if glob["sistemas_repetidos_entre_paises"]:
        L += ["", "Mismo nombre de sistema en países distintos (posible copia entre bloques; insumo para la revisión cruzada):", ""]
        L += [f"- Grupo {d['grupo']}: «{d['sistema']}» en {', '.join(d['paises'])}" for d in glob["sistemas_repetidos_entre_paises"]]
    fl = [(g["grupo"], x) for g in glob["grupos"] if g["grupo"] != GRUPO_FOCO for x in g["respuestas_fuera_de_lista"]]
    if fl:
        L += ["", "<details><summary>Respuestas fuera de lista en otros grupos (" + str(len(fl)) + ")</summary>", "",
              "| Grupo | Celda | Ítem | Valor |", "|---|---|---|---|"]
        L += [f"| {g} | {x['celda']} | {x['item']} | {md_escape(recorte(x['valor'], 80)) or '—'} |" for g, x in fl]
        L += ["", "</details>"]
    if glob["hojas_no_grupo"]:
        L += ["", "Hojas que no son de grupo ni de referencia: "
              + ", ".join(f"«{h['hoja']}» ({h['celdas_con_contenido']} celdas con contenido)" for h in glob["hojas_no_grupo"]) + "."]
    return "\n".join(L) + "\n"


# --------------------------------------------------------------------------------------
# Programa principal
# --------------------------------------------------------------------------------------


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--xlsx", type=Path, default=DEFAULT_XLSX)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--strict", action="store_true", help="código de salida 1 si hay ERROR en el Grupo 2")
    args = ap.parse_args(argv)

    xlsx: Path = args.xlsx.resolve()
    if not xlsx.exists():
        print(f"No existe el archivo: {xlsx}", file=sys.stderr)
        return 2
    args.out.mkdir(parents=True, exist_ok=True)
    try:
        fuente_rel = xlsx.relative_to(ROOT).as_posix()
    except ValueError:
        fuente_rel = str(xlsx)
    meta = {
        "fuente": fuente_rel,
        "sha256": hashlib.sha256(xlsx.read_bytes()).hexdigest(),
        "generado": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "fecha_corte": FECHA_CORTE,
        "script": "scripts/extract_excel.py",
    }

    wb = openpyxl.load_workbook(xlsx, data_only=True)
    definicion, listas, ref, extra = leer_definicion(wb)

    reg = Registro()
    ws_g2 = next((ws for ws in wb.worksheets if numero_grupo(ws.title) == GRUPO_FOCO), None)
    if ws_g2 is None:
        print("No se encontró la hoja «Grupo 2».", file=sys.stderr)
        return 2
    bloques_g2 = leer_hoja(ws_g2, ref)
    fichas = procesar_grupo2(bloques_g2, listas, definicion, ws_g2, reg)
    glob = procesar_global(wb, ref, listas)

    # Inventario de hojas y diferencias con el contrato.
    hojas, horizontales = [], []
    for ws in wb.worksheets:
        es_grupo = numero_grupo(ws.title) is not None
        bl = leer_hoja(ws, ref) if es_grupo else []
        con = sum(1 for b in bl if b.con_contenido())
        hojas.append({"hoja": ws.title, "estado": "oculta" if ws.sheet_state != "visible" else "visible",
                      "bloques": len(bl) if es_grupo else "—", "con_contenido": con if es_grupo else "—",
                      "vacios": len(bl) - con if es_grupo else "—"})
        if len({b.fila_cab for b in bl}) < len(bl):
            horizontales.append(ws.title)
    notas = [f"Hoja «{HOJA_CATEGORIAS}»: {extra['hoja_categorias_estado']}; categorías leídas de {extra['destino_categorias'] or '(sin rango)'}."]
    if horizontales:
        notas.append("Hojas con fichas dispuestas lado a lado: " + ", ".join(f"«{h}»" for h in horizontales) + ".")
    por_fila = defaultdict(list)
    for b in bloques_g2:
        por_fila[b.fila_cab].append(b)
    detalle_g2 = []
    for fila, bs in sorted(por_fila.items()):
        if len(bs) > 1:
            pais = next((r[0] for r in map(resolver_pais_g2, bs) if r), "país no identificado")
            columnas = ", ".join(get_column_letter(b.col_cab) for b in sorted(bs, key=lambda x: x.col_cab))
            detalle_g2.append(f"{pais}: {len(bs)} fichas (columnas {columnas})")
    if detalle_g2:
        notas.append(f"En «{ws_g2.title}», subsistemas lado a lado: {'; '.join(detalle_g2)}.")
    pasos = sorted(por_fila)
    saltos = sorted({b - a for a, b in zip(pasos, pasos[1:])})
    notas.append(f"En «{ws_g2.title}», distancia entre filas de cabecera: {saltos} (esperado: [22]).")

    salida_g2 = {"metadata": {**meta, "grupo": GRUPO_FOCO, "hoja": ws_g2.title, "paises": ORDEN_G2,
                              "criterios_categorias_mayoristas": extra["criterios_categorias"]},
                 "items_definicion": definicion, "fichas": fichas}
    salida_global = {"metadata": {**meta, "zonas_fuente": "docs/reference/enunciado_TI_EL7018.pdf, p. 4",
                                  "nota": "Se omiten los bloques vacíos. 'etiqueta' es un rótulo corto editorial; "
                                          "'zona' reproduce el enunciado.",
                                  "items_cerrados": CERRADOS, "opciones": {k: listas.get(k, []) for k in CERRADOS}},
                     **glob}

    escribir_json(args.out / "grupo2_fichas.json", salida_g2)
    (args.out / "grupo2_fichas.md").write_text(md_fichas(meta, fichas), encoding="utf-8")
    escribir_json(args.out / "global_grupos_resumen.json", salida_global)
    (args.out / "validacion_integridad.md").write_text(
        md_validacion(meta, definicion, listas, extra, fichas, glob, reg, hojas, notas), encoding="utf-8")

    c = reg.conteo()
    est = Counter(f["estado"] for f in fichas)
    print(f"Grupo 2: {len(fichas)} bloques ({est['completa']} completas, {est['parcial']} parciales, {est['vacía']} vacías)")
    print(f"Base global: {sum(g['fichas_con_contenido'] for g in glob['grupos'])} fichas con contenido en {len(glob['grupos'])} hojas de grupo")
    print(f"Hallazgos Grupo 2: {c['ERROR']} ERROR, {c['ADVERTENCIA']} ADVERTENCIA, {c['INFO']} INFO")
    print(f"Salidas en {args.out}")
    return 1 if (args.strict and c["ERROR"]) else 0


if __name__ == "__main__":
    sys.exit(main())
