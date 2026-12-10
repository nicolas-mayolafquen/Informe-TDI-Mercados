"""Revisión, clasificación y formato de las fuentes de las fichas del Grupo 2.

El Excel del curso se descarga cada cierto tiempo a data/raw/ y se sobrescribe, así que
el trabajo sobre las fuentes vive aparte, en data/fuentes/:

  fuentes_revision.xlsx      Planilla de revisión, una fila por fuente distinta. Las
                             columnas amarillas se llenan a mano; el script nunca las pisa.
  fuentes_para_maestro.xlsx  Generado. Celdas «Fuente o enlace» ya formateadas y ordenadas,
                             en las mismas coordenadas de la hoja «Grupo 2» del maestro,
                             para copiarlas y pegarlas como valores. No se edita a mano.

Uso:
  python scripts/fuentes_revision.py actualizar [--iso AF BD PK] [--sin-red] [--refrescar]
      Sincroniza la planilla con data/processed/grupo2_fichas.json: agrega las fuentes
      nuevas con autor, fecha y nivel propuestos, y actualiza dónde se usa cada una.
      Con red, verifica que cada URL abra y lee título y fecha de la página o del PDF.
  python scripts/fuentes_revision.py celdas [--iso AF BD PK]
      Escribe fuentes_para_maestro.xlsx desde la planilla revisada.

Formato de cada fuente (el de las fichas de Sri Lanka, más el nivel):
  URL — [Autor/organización: … | Año/fecha: … | Nivel: n – etiqueta]
Orden dentro de la celda: nivel (1 primero), luego la fecha más reciente.

La escala de niveles es una propuesta del grupo (docs/context/01_metodologia_y_taxonomia.md §5).
"""
from __future__ import annotations

import argparse
import html
import io
import json
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from pathlib import Path
from urllib.parse import unquote, urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

RAIZ = Path(__file__).resolve().parent.parent
JSON_POR_DEFECTO = RAIZ / "data" / "processed" / "grupo2_fichas.json"
DIR_FUENTES = RAIZ / "data" / "fuentes"
PLANILLA = DIR_FUENTES / "fuentes_revision.xlsx"
RESPALDO = DIR_FUENTES / "fuentes_revision.respaldo.xlsx"
SALIDA = DIR_FUENTES / "fuentes_para_maestro.xlsx"

# Fichas que ya usan este flujo. Agregar los demás países cuando el grupo adopte la escala.
ISO_POR_DEFECTO = ["AF", "BD", "PK"]

NIVELES = {
    1: "Normativa o regulador",
    2: "Gobierno o empresa del sector",
    3: "Multilateral",
    4: "Estudio",
    5: "Prensa u otra",
}
DESCRIPCION_NIVELES = {
    1: "Leyes, gacetas, decisiones tarifarias, códigos de red y de mercado, licencias y fallos judiciales.",
    2: "Ministerios, operadores, empresas eléctricas y auditorías del Estado; reportes de empresas sobre sí mismas, incluidos los bursátiles.",
    3: "Banco Asiático de Desarrollo, Banco Mundial, FMI, IRENA, PNUD, SAARC Energy Centre y otros organismos internacionales.",
    4: "Artículos académicos, centros de estudio y clasificadoras de riesgo.",
    5: "Diarios y agencias de noticias, estudios de abogados y comunicados de empresas sobre terceros.",
}

# (dominio, patrón en la ruta o None, autor/organización, nivel). Gana la primera regla que
# calce. Son propuestas: la planilla tiene columnas para corregirlas a mano.
REGLAS: list[tuple[str, str | None, str, int]] = [
    # 1. Normativa o regulador
    ("nepra.org.pk", r"/Admission Notices/", "Documento presentado ante NEPRA (completar autor)", 2),
    ("nepra.org.pk", None, "National Electric Power Regulatory Authority (NEPRA)", 1),
    ("berc.org.bd", None, "Bangladesh Energy Regulatory Commission (BERC)", 1),
    ("bdlaws.minlaw.gov.bd", None, "Gobierno de Bangladés (Laws of Bangladesh, Ministry of Law)", 1),
    ("dpp.gov.bd", None, "Gobierno de Bangladés (Bangladesh Gazette)", 1),
    ("cercind.gov.in", None, "Central Electricity Regulatory Commission (CERC, India)", 1),
    ("jcpc.uk", None, "Judicial Committee of the Privy Council (Reino Unido)", 1),
    ("rise.esmap.org", r"Grid Code", "Bangladesh Energy Regulatory Commission (BERC), vía ESMAP RISE", 1),
    # 2. Gobierno o empresa del sector
    ("saarcenergy.org", r"DABS", "Da Afghanistan Breshna Sherkat (DABS), vía SAARC Energy Centre", 2),
    ("saarcenergy.org", r"ISMO", "Independent System and Market Operator (ISMO), vía SAARC Energy Centre", 2),
    ("saarcenergy.org", r"ADB-PwC", "Asian Development Bank (BAsD) y PwC, vía SAARC Energy Centre", 3),
    ("saarcenergy.org", r"ADB", "Asian Development Bank (BAsD), vía SAARC Energy Centre", 3),
    ("saarcenergy.org", None, "SAARC Energy Centre", 3),
    ("dabs.af", None, "Da Afghanistan Breshna Sherkat (DABS)", 2),
    ("dpmea.gov.af", None, "Office of the Deputy Prime Minister for Economic Affairs (Afganistán)", 2),
    ("power.gov.pk", None, "Ministry of Energy (Power Division), Pakistán", 2),
    ("ppib.gov.pk", None, "Private Power and Infrastructure Board (PPIB), Pakistán", 2),
    ("agp.gov.pk", None, "Auditor-General of Pakistan (AGP)", 2),
    ("pc.gov.pk", None, "Planning Commission, Pakistán", 2),
    ("eidmc.gov.pk", None, "Energy Infrastructure Development and Management Company (EIDMC)", 2),
    ("ke.com.pk", None, "K-Electric Limited", 2),
    ("ajked.gok.pk", None, "AJK Electricity Department (AJKED)", 2),
    ("pndajk.gov.pk", None, "Planning and Development Department, Gobierno de AJK", 2),
    ("gilgitbaltistan.gov.pk", None, "Gobierno de Gilgit-Baltistán", 2),
    ("wpdgb.gov.pk", None, "Water and Power Department, Gilgit-Baltistán (WPD GB)", 2),
    ("npakenergy.com", None, "NPAK Energy", 2),
    ("psx.com.pk", None, "Pakistan Stock Exchange (PSX), documento del emisor", 2),
    ("powerdivision.gov.bd", None, "Power Division, Ministry of Power, Energy and Mineral Resources (Bangladés)", 2),
    ("bpdb.gov.bd", None, "Bangladesh Power Development Board (BPDB)", 2),
    ("powergrid.gov.bd", None, "Power Grid Company of Bangladesh (PGCB)", 2),
    ("sreda.gov.bd", None, "Sustainable and Renewable Energy Development Authority (SREDA)", 2),
    ("oraclecloud15.com", None, "Ministry of Finance, Bangladés", 2),
    ("dse.com.bd", None, "Dhaka Stock Exchange (DSE), ficha del emisor", 2),
    ("nepalembassy.gov.np", None, "Embajada de Nepal en Daca", 2),
    ("nvvn.co.in", None, "NTPC Vidyut Vyapar Nigam (NVVN)", 2),
    ("atommedia.online", None, "Atom Media (Rosatom)", 2),
    ("unfccc.int", r"Bangladesh", "Gobierno de Bangladés (CMNUCC)", 2),
    ("unfccc.int", r"Pakistan", "Gobierno de Pakistán (CMNUCC)", 2),
    # 3. Multilateral
    ("adb.org", None, "Asian Development Bank (BAsD)", 3),
    ("worldbank.org", None, "Banco Mundial", 3),
    ("esmap.org", None, "ESMAP (Banco Mundial)", 3),
    ("irena.org", None, "International Renewable Energy Agency (IRENA)", 3),
    ("undp.org", None, "Programa de las Naciones Unidas para el Desarrollo (PNUD)", 3),
    ("osce.org", None, "Organización para la Seguridad y la Cooperación en Europa (OSCE)", 3),
    ("carecprogram.org", None, "Programa CAREC (BAsD)", 3),
    ("asiapacificenergy.org", None, "Asia Pacific Energy Portal (CESPAP)", 3),
    ("safirasia.org", None, "South Asia Forum for Infrastructure Regulation (SAFIR)", 3),
    # 4. Estudio
    ("sdpi.org", r"mckinsey", "McKinsey & Company, vía SDPI (verificar)", 4),
    ("sdpi.org", None, "Sustainable Development Policy Institute (SDPI)", 4),
    ("cpd.org.bd", None, "Centre for Policy Dialogue (CPD)", 4),
    ("renewablesfirst.org", None, "Renewables First", 4),
    ("pacra.com", None, "Pakistan Credit Rating Agency (PACRA)", 4),
    ("jns.edu.af", None, "Revista académica en jns.edu.af (completar autores)", 4),
    ("solarwirtschaft.de", None, "Bundesverband Solarwirtschaft (BSW-Solar)", 4),
    # 5. Prensa u otra
    ("tolonews.com", None, "TOLOnews", 5),
    ("pajhwok.com", None, "Pajhwok Afghan News", 5),
    ("ariananews.af", None, "Ariana News", 5),
    ("interfax.com", None, "Interfax", 5),
    ("pamirinside.org", None, "Pamir Inside", 5),
    ("tbsnews.net", None, "The Business Standard (Bangladés)", 5),
    ("prothomalo.com", None, "Prothom Alo", 5),
    ("daily-sun.com", None, "Daily Sun (Bangladés)", 5),
    ("brecorder.com", None, "Business Recorder", 5),
    ("pakistantoday.com.pk", None, "Profit (Pakistan Today)", 5),
    ("thefridaytimes.com", None, "The Friday Times", 5),
    ("mettisglobal.news", None, "Mettis Global", 5),
    ("trw.co", None, "TRW Law Firm", 5),
    ("chambers.com", None, "Chambers and Partners (guía práctica)", 5),
]

# Columnas de la planilla: (clave, encabezado, ancho, tipo). «auto» las escribe el script;
# «manual» las llena quien revisa y el script nunca las modifica.
COLUMNAS = [
    ("id", "ID", 7, "auto"),
    ("url", "URL", 55, "auto"),
    ("usos", "Usos (ficha.ítem)", 24, "auto"),
    ("celdas", "Celdas en el maestro", 18, "auto"),
    ("verificacion", "Verificación automática", 26, "auto"),
    ("titulo", "Título (página o PDF)", 40, "auto"),
    ("autor_prop", "Autor/organización propuesto", 32, "auto"),
    ("fecha_prop", "Año/fecha propuesta", 13, "auto"),
    ("fecha_origen", "Origen de la fecha", 20, "auto"),
    ("nivel_prop", "Nivel propuesto", 9, "auto"),
    ("revisado", "Revisado", 10, "manual"),
    ("url_corregida", "URL corregida", 40, "manual"),
    ("autor", "Autor/organización", 32, "manual"),
    ("fecha", "Año/fecha", 13, "manual"),
    ("nivel", "Nivel", 8, "manual"),
    ("respalda", "¿Respalda la ficha?", 12, "manual"),
    ("quitar_de", "Quitar de", 14, "manual"),
    ("agregar_a", "Agregar a", 14, "manual"),
    ("notas", "Notas", 40, "manual"),
]
CLAVES = [c[0] for c in COLUMNAS]
MANUALES = [c[0] for c in COLUMNAS if c[3] == "manual"]
FILAS_VALIDACION = 1000  # filas con listas desplegables en las columnas manuales

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
CABECERAS = {"User-Agent": UA, "Accept": "*/*", "Accept-Language": "en,es;q=0.8"}
MAX_HTML = 400_000
MAX_PDF = 1_500_000

_TOKEN = re.compile(r"\b([A-Z]{2}-\d+)\.(\d{1,2})\b")


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def normalizar_url(u: str) -> str:
    return u if u.lower().startswith(("http://", "https://")) else "http://" + u


def dominio(u: str) -> str:
    return urlparse(normalizar_url(u)).netloc.lower().removeprefix("www.")


def token(ficha_id: str, n: int) -> str:
    """G2-AF-1, ítem 3 -> «AF-1.3»."""
    return f"{ficha_id.removeprefix('G2-')}.{n}"


def tokens_de(texto: str | None) -> set[str]:
    return {f"{a}.{int(b)}" for a, b in _TOKEN.findall(texto or "")}


def texto(v) -> str:
    return "" if v is None else str(v).strip()


def rel(p: Path) -> Path:
    """Ruta relativa al repositorio cuando se puede (para los mensajes)."""
    try:
        return p.resolve().relative_to(RAIZ)
    except ValueError:
        return p


def nivel_de(v) -> int | None:
    try:
        n = int(str(v).strip())
    except (TypeError, ValueError):
        return None
    return n if n in NIVELES else None


def orden_fecha(s: str) -> tuple[int, int, int]:
    """«02-06-2026» -> (2026, 6, 2); «05-2026» -> (2026, 5, 0); sin año -> (0, 0, 0)."""
    m = re.search(r"\b(?:(\d{1,2})-)?(?:(\d{1,2})-)?((?:19|20)\d{2})\b", s or "")
    if not m:
        return (0, 0, 0)
    a, b, anio = m.groups()
    if a and b:
        return (int(anio), int(b), int(a))
    if a:
        return (int(anio), int(a), 0)
    return (int(anio), 0, 0)


def regla(url: str) -> tuple[str, int | None]:
    dom = dominio(url)
    ruta = unquote(urlparse(normalizar_url(url)).path)
    for d, patron, autor, nivel in REGLAS:
        if (dom == d or dom.endswith("." + d)) and (patron is None or re.search(patron, ruta, re.I)):
            return autor, nivel
    return f"{dom} (completar)", None


def fecha_de_url(url: str) -> tuple[str, str]:
    ruta = unquote(urlparse(normalizar_url(url)).path)
    if m := re.search(r"/(20\d{2})/(\d{2})/(\d{2})(?:/|$)", ruta):
        return f"{m[3]}-{m[2]}-{m[1]}", "URL"
    # Mes 01–12 obligatorio: «/2025-26/» es un año fiscal, no una fecha.
    if m := re.search(r"/(20\d{2})/(0[1-9]|1[0-2])(?:/| \w{3}/)", ruta):
        return f"{m[2]}-{m[1]}", "URL (fecha de carga)"
    if m := re.search(r"/(20\d{2})-(0[1-9]|1[0-2])/", ruta):
        return f"{m[2]}-{m[1]}", "URL (fecha de carga)"
    return "", ""


# ---------------------------------------------------------------------------
# Consulta en red: verificación, título y fecha
# ---------------------------------------------------------------------------
def _fecha_iso(s: str) -> str:
    m = re.search(r"((?:19|20)\d{2})-(\d{2})-(\d{2})", s)
    return f"{m[3]}-{m[2]}-{m[1]}" if m else ""


def _meta_html(cuerpo: str) -> tuple[str, str]:
    titulo = ""
    if m := re.search(r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\']([^"\']+)', cuerpo, re.I):
        titulo = m[1]
    elif m := re.search(r"<title[^>]*>(.*?)</title>", cuerpo, re.I | re.S):
        titulo = m[1]
    titulo = re.sub(r"\s+", " ", html.unescape(titulo)).strip()
    fecha = ""
    for patron in (
        r'<meta[^>]+(?:property|name|itemprop)=["\'](?:article:published_time|og:published_time|'
        r'datePublished|publish[-_]?date|pubdate|date|DC\.date\.issued|citation_publication_date|'
        r'citation_date)["\'][^>]+content=["\']([^"\']+)',
        r'"datePublished"\s*:\s*"([^"]+)"',
        r'<time[^>]+datetime=["\']([^"\']+)',
    ):
        if m := re.search(patron, cuerpo, re.I):
            if fecha := _fecha_iso(m[1]):
                break
    return titulo, fecha


# Títulos de metadatos de PDF que no dicen nada; en ese caso se usa el nombre del archivo.
_TITULO_BASURA = re.compile(
    r"^(\W*|Microsoft Word.*|untitled.*|page \d+|title page.*|logo.*|graph\d*|download|\d+"
    r"|layer \d+|executive summary|government of pakistan)$", re.I)


def _meta_pdf(datos: bytes) -> tuple[str, str]:
    fecha = ""
    if m := re.search(rb"<xmp:CreateDate>((?:19|20)\d{2})-(\d{2})", datos):
        fecha = f"{m[2].decode()}-{m[1].decode()}"
    elif m := re.search(rb"/CreationDate\s*\(D:((?:19|20)\d{2})(\d{2})", datos):
        fecha = f"{m[2].decode()}-{m[1].decode()}"
    titulo = ""
    if m := re.search(rb"<dc:title>\s*<rdf:Alt>\s*<rdf:li[^>]*>([^<]*)</rdf:li>", datos):
        titulo = html.unescape(m[1].decode("utf-8", "replace"))
    elif m := re.search(rb"/Title\s*\(((?:\\.|[^\\)]){3,300})\)", datos):
        crudo = re.sub(rb"\\([()\\])", rb"\1", m[1])
        titulo = (crudo[2:].decode("utf-16-be", "replace") if crudo.startswith(b"\xfe\xff")
                  else crudo.decode("latin-1"))
    titulo = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", titulo)).strip()
    if _TITULO_BASURA.match(titulo):
        titulo = ""
    return titulo, fecha


def consultar(url: str) -> dict:
    """Abre la URL y devuelve verificación, título y fecha. Nunca lanza excepciones."""
    import requests
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    hoy = date.today().strftime("%d-%m-%Y")
    u = normalizar_url(url)
    nota_cert = ""
    r = None
    for intento, (plazo, verificar) in enumerate([(25, True), (45, True), (45, False)]):
        try:
            r = requests.get(u, headers=CABECERAS, timeout=plazo, stream=True,
                             allow_redirects=True, verify=verificar)
            break
        except requests.exceptions.SSLError:
            nota_cert = " (certificado incompleto)"
            continue
        except requests.exceptions.RequestException:
            if intento == 1:
                break
            continue
    if r is None:
        return {"verificacion": f"sin respuesta · {hoy}", "titulo": "", "fecha": ""}

    s = r.status_code
    if s >= 400:
        r.close()
        if r.headers.get("cf-mitigated") == "challenge" or s in (401, 403, 429, 999):
            ver = "bloqueo automático: abrir en navegador"
        elif s in (404, 410):
            raiz = f"{urlparse(u).scheme}://{urlparse(u).netloc}/"
            try:
                sr = requests.get(raiz, headers=CABECERAS, timeout=25, verify=False).status_code
            except requests.exceptions.RequestException:
                sr = None
            ver = ("bloqueo automático: abrir en navegador" if sr is None or sr >= 400
                   else f"no encontrado ({s})")
        elif s >= 500:
            ver = f"error del servidor ({s})"
        else:
            ver = f"error {s}"
        return {"verificacion": f"{ver} · {hoy}", "titulo": "", "fecha": ""}

    tipo = r.headers.get("Content-Type", "").lower()
    titulo = fecha = ""
    try:
        if "pdf" in tipo or r.url.lower().split("?")[0].endswith(".pdf"):
            datos = r.raw.read(MAX_PDF, decode_content=True) or b""
            titulo, fecha = _meta_pdf(datos)
            if not (titulo and fecha) and r.headers.get("Accept-Ranges") == "bytes":
                try:
                    cola = requests.get(r.url, headers={**CABECERAS, "Range": "bytes=-300000"},
                                        timeout=30, verify=False).content
                    t2, f2 = _meta_pdf(cola)
                    titulo, fecha = titulo or t2, fecha or f2
                except requests.exceptions.RequestException:
                    pass
            fecha = (fecha, "metadatos del PDF") if fecha else ("", "")
            if not titulo:
                titulo = unquote(Path(urlparse(r.url).path).name)
        elif "html" in tipo:
            cuerpo = (r.raw.read(MAX_HTML, decode_content=True) or b"").decode(
                r.encoding or "utf-8", "replace")
            titulo, f = _meta_html(cuerpo)
            fecha = (f, "página (metadatos)") if f else ("", "")
        else:
            fecha = ("", "")
    except Exception:  # lectura parcial: la URL abre aunque no se lean metadatos
        fecha = ("", "")
    finally:
        r.close()
    return {"verificacion": f"abre{nota_cert} · {hoy}", "titulo": titulo[:250], "fecha": fecha}


def proponer(url: str, con_red: bool) -> dict:
    autor, nivel = regla(url)
    fecha, origen = fecha_de_url(url)
    prop = {"autor_prop": autor, "nivel_prop": nivel, "fecha_prop": fecha,
            "fecha_origen": origen, "verificacion": "", "titulo": ""}
    if con_red:
        c = consultar(url)
        prop["verificacion"], prop["titulo"] = c["verificacion"], c["titulo"]
        f_red, o_red = c["fecha"] if isinstance(c["fecha"], tuple) else ("", "")
        # Prioridad: fecha exacta en la URL (prensa) > metadatos de la página > fecha de
        # carga en la URL > metadatos del PDF (fecha de creación del archivo).
        if f_red and (not fecha or (origen != "URL" and o_red.startswith("página"))):
            prop["fecha_prop"], prop["fecha_origen"] = f_red, o_red
    return prop


# ---------------------------------------------------------------------------
# Planilla: lectura y escritura sin perder lo manual
# ---------------------------------------------------------------------------
def leer_planilla(ruta: Path) -> list[dict]:
    if not ruta.exists():
        return []
    ws = load_workbook(ruta)["Fuentes"]
    enc = {texto(c.value): i for i, c in enumerate(ws[1])}
    por_encabezado = {c[1]: c[0] for c in COLUMNAS}
    idx = {por_encabezado[h]: i for h, i in enc.items() if h in por_encabezado}
    faltan = [c[1] for c in COLUMNAS if c[0] not in idx]
    if faltan:
        sys.exit(f"La planilla {ruta} no tiene las columnas {faltan}. No cambies los encabezados.")
    filas = []
    for fila in ws.iter_rows(min_row=2, values_only=True):
        d = {k: (fila[i] if i < len(fila) else None) for k, i in idx.items()}
        if texto(d["url"]):
            d["url"] = texto(d["url"])
            filas.append(d)
    return filas


def guardar_determinista(wb: Workbook, ruta: Path) -> None:
    """Guarda el libro con fechas internas fijas: misma entrada, mismo archivo."""
    fija = datetime(2026, 1, 1)
    wb.properties.creator = "scripts/fuentes_revision.py"
    wb.properties.created = wb.properties.modified = fija
    buf = io.BytesIO()
    wb.save(buf)
    tmp = ruta.with_suffix(".tmp")
    with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            datos = zin.read(info.filename)
            if info.filename == "docProps/core.xml":
                datos = re.sub(rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*",
                               rb"\g<1>2026-01-01T00:00:00Z", datos)
            zi = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, datos)
    try:
        os.replace(tmp, ruta)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        sys.exit(f"No se pudo escribir {rel(ruta)}: ciérralo en Excel y vuelve a ejecutar.")


ENCABEZADO_AUTO = PatternFill("solid", fgColor="E5E7EB")
ENCABEZADO_MANUAL = PatternFill("solid", fgColor="FCD34D")
CELDA_MANUAL = PatternFill("solid", fgColor="FFFBEB")


def escribir_planilla(filas: list[dict], ruta: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Fuentes"
    for j, (clave, enc, ancho, tipo) in enumerate(COLUMNAS, start=1):
        c = ws.cell(row=1, column=j, value=enc)
        c.font = Font(bold=True)
        c.fill = ENCABEZADO_MANUAL if tipo == "manual" else ENCABEZADO_AUTO
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(j)].width = ancho
    for i, f in enumerate(filas, start=2):
        for j, (clave, _, _, tipo) in enumerate(COLUMNAS, start=1):
            c = ws.cell(row=i, column=j, value=f.get(clave))
            c.alignment = Alignment(wrap_text=clave in ("usos", "celdas", "titulo", "notas"),
                                    vertical="top")
            if tipo == "manual":
                c.fill = CELDA_MANUAL
    for j in range(len(COLUMNAS)):
        if COLUMNAS[j][3] == "manual":
            for i in range(len(filas) + 2, FILAS_VALIDACION + 2):
                ws.cell(row=i, column=j + 1).fill = CELDA_MANUAL
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNAS))}{max(len(filas) + 1, 2)}"
    col = {k: get_column_letter(CLAVES.index(k) + 1) for k in CLAVES}
    for clave, opciones in (("revisado", '"Sí,No"'), ("nivel", '"1,2,3,4,5"'),
                            ("respalda", '"Sí,Parcial,No"')):
        dv = DataValidation(type="list", formula1=opciones, allow_blank=True)
        dv.add(f"{col[clave]}2:{col[clave]}{FILAS_VALIDACION + 1}")
        ws.add_data_validation(dv)
    escribir_instrucciones(wb.create_sheet("Instrucciones"))
    guardar_determinista(wb, ruta)


def escribir_instrucciones(ws) -> None:
    lineas = [
        ("Revisión de fuentes de las fichas (Grupo 2)", True),
        ("", False),
        ("Cómo usar esta planilla", True),
        ("1. Abre cada URL una vez. Las columnas grises las escribe el script; las amarillas son tuyas y el script nunca las modifica.", False),
        ("2. Confirma o corrige autor/organización, año/fecha y nivel. Si dejas una celda amarilla vacía, se usa el valor propuesto.", False),
        ("3. «¿Respalda la ficha?»: si la fuente sostiene lo que dicen los ítems donde se usa (Sí, Parcial o No).", False),
        ("4. «URL corregida»: la URL que debe quedar en la ficha cuando la original está rota o hay una versión estable.", False),
        ("5. «Quitar de» y «Agregar a»: ítems en formato ficha.ítem separados por comas (ej.: BD-1.6, PK-2.13). En «Quitar de» también vale «todas».", False),
        ("   Para agregar una fuente nueva, escribe su URL en una fila vacía al final y completa «Agregar a».", False),
        ("6. Marca «Revisado» = Sí cuando termines la fila.", False),
        ("7. Ejecuta: python scripts/fuentes_revision.py celdas. Genera data/fuentes/fuentes_para_maestro.xlsx.", False),
        ("8. En ese archivo, la hoja «Estado» dice qué rangos copiar. Pégalos en el Excel del curso con Pegado especial → Valores.", False),
        ("9. Al descargar el Excel nuevo a data/raw/, ejecuta mingw32-make data y luego python scripts/fuentes_revision.py actualizar.", False),
        ("", False),
        ("Formato de cada fuente en la celda", True),
        ("URL — [Autor/organización: … | Año/fecha: … | Nivel: n – etiqueta]. Orden: nivel 1 primero; dentro del nivel, la más reciente primero.", False),
        ("", False),
        ("Escala de niveles (propuesta del grupo; mide el tipo de fuente, no si respalda la afirmación)", True),
    ]
    for n, nombre in NIVELES.items():
        lineas.append((f"{n} – {nombre}: {DESCRIPCION_NIVELES[n]}", False))
    for i, (t, negrita) in enumerate(lineas, start=1):
        c = ws.cell(row=i, column=1, value=t)
        c.font = Font(bold=negrita)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 130


# ---------------------------------------------------------------------------
# Fichas
# ---------------------------------------------------------------------------
def fichas_de(json_path: Path, isos: list[str]) -> list[dict]:
    d = json.loads(json_path.read_text(encoding="utf-8"))
    return [f for f in d["fichas"] if f["iso"] in isos and f["estado"] != "vacía"]


def usos_por_url(fichas: list[dict]) -> "OrderedDict[str, list[tuple[str, str]]]":
    usos: OrderedDict[str, list[tuple[str, str]]] = OrderedDict()
    for f in fichas:
        for it in f["items"]:
            for u in dict.fromkeys(it["fuentes"] or []):
                usos.setdefault(u, []).append((token(f["ficha_id"], it["n"]), it["celdas"]["fuente"]))
    return usos


# ---------------------------------------------------------------------------
# Subcomando: actualizar
# ---------------------------------------------------------------------------
def cmd_actualizar(args) -> None:
    fichas = fichas_de(args.json, args.iso)
    usos = usos_por_url(fichas)
    filas = leer_planilla(PLANILLA)
    manuales_antes = sum(1 for f in filas for k in MANUALES if texto(f.get(k)))

    por_url = {f["url"]: f for f in filas}
    alias = {texto(f.get("url_corregida")): f["url"] for f in filas if texto(f.get("url_corregida"))}
    for f in filas:
        f["_usos"] = []
    ultimo = max((int(m[1]) for f in filas if (m := re.match(r"F(\d+)$", texto(f.get("id"))))), default=0)
    for u, us in usos.items():
        clave = u if u in por_url else alias.get(u, u)
        if clave not in por_url:
            ultimo += 1
            nueva = {k: None for k in CLAVES} | {"id": f"F{ultimo:03d}", "url": u, "_usos": []}
            filas.append(nueva)
            por_url[u] = nueva
        por_url[clave]["_usos"].extend(us)
    for f in filas:
        if not texto(f.get("id")):
            ultimo += 1
            f["id"] = f"F{ultimo:03d}"
        tok = list(dict.fromkeys(t for t, _ in f["_usos"]))
        cel = list(dict.fromkeys(c for _, c in f["_usos"]))
        agregar = ", ".join(sorted(tokens_de(texto(f.get("agregar_a")))))
        f["usos"] = (", ".join(tok) if tok else
                     f"— (por agregar a {agregar})" if agregar else "— (no aparece en el maestro)")
        f["celdas"] = ", ".join(cel) if cel else ""

    # La consulta en red (verificación, título, fecha) se hace solo para las fuentes que
    # nunca se consultaron, o para todas con --refrescar.
    con_red = not args.sin_red
    pendientes = [f for f in filas if args.refrescar or
                  (con_red and not texto(f.get("verificacion"))) or not texto(f.get("autor_prop"))]
    if pendientes:
        print(f"Proponiendo fecha y verificando {len(pendientes)} fuentes"
              + (" (con consulta en red)…" if con_red else " (sin red)…"))
        urls = [texto(f.get("url_corregida")) or f["url"] for f in pendientes]
        with ThreadPoolExecutor(max_workers=10) as ex:
            for f, p in zip(pendientes, ex.map(lambda u: proponer(u, con_red), urls)):
                f.update(p)
    # Autor y nivel propuestos salen de REGLAS: se recalculan siempre, sin red.
    for f in filas:
        f["autor_prop"], f["nivel_prop"] = regla(texto(f.get("url_corregida")) or f["url"])

    if PLANILLA.exists():
        shutil.copy2(PLANILLA, RESPALDO)
    DIR_FUENTES.mkdir(parents=True, exist_ok=True)
    escribir_planilla(filas, PLANILLA)

    # Control: lo manual debe sobrevivir intacto a la reescritura.
    despues = leer_planilla(PLANILLA)
    manuales_despues = sum(1 for f in despues for k in MANUALES if texto(f.get(k)))
    if manuales_despues != manuales_antes:
        shutil.copy2(RESPALDO, PLANILLA)
        sys.exit(f"ERROR: se perderían datos manuales ({manuales_antes} -> {manuales_despues}). "
                 "Se restauró el respaldo.")

    from collections import Counter
    sin_uso = sum(1 for f in filas if not f["_usos"])
    print(f"{rel(PLANILLA)}: {len(filas)} fuentes "
          f"({len(filas) - sin_uso} en uso, {sin_uso} sin uso en el maestro); "
          f"{sum(1 for f in filas if texto(f.get('revisado')) == 'Sí')} revisadas.")
    niveles = Counter(nivel_de(f.get("nivel")) or nivel_de(f.get("nivel_prop")) for f in filas)
    print("Por nivel:", ", ".join(f"{n or 'sin nivel'}: {c}" for n, c in sorted(
        niveles.items(), key=lambda x: (x[0] is None, x[0] or 0))))
    verif = Counter(texto(f.get("verificacion")).split(" · ")[0] or "sin verificar" for f in filas)
    print("Verificación:", ", ".join(f"{k}: {v}" for k, v in verif.most_common()))
    sin_regla = [f["url"] for f in filas if nivel_de(f.get("nivel_prop")) is None and not nivel_de(f.get("nivel"))]
    if sin_regla:
        print(f"AVISO: {len(sin_regla)} fuentes sin nivel propuesto (agrega una regla en REGLAS "
              "o llena la columna Nivel):", *sin_regla[:10], sep="\n  ")


# ---------------------------------------------------------------------------
# Subcomando: celdas
# ---------------------------------------------------------------------------
def linea(f: dict) -> str:
    url = texto(f.get("url_corregida")) or f["url"]
    autor = texto(f.get("autor")) or texto(f.get("autor_prop")) or "por completar"
    fecha = texto(f.get("fecha")) or texto(f.get("fecha_prop")) or "s. f."
    n = nivel_de(f.get("nivel")) or nivel_de(f.get("nivel_prop"))
    nivel = f"{n} – {NIVELES[n]}" if n else "por clasificar"
    return f"{url} — [Autor/organización: {autor} | Año/fecha: {fecha} | Nivel: {nivel}]"


def normalizar_celda(s: str | None) -> str:
    return "\n".join(l.strip() for l in (s or "").splitlines() if l.strip())


def cmd_celdas(args) -> None:
    sys.path.insert(0, str(RAIZ / "scripts"))
    from extract_excel import _URL  # misma detección de URLs que la extracción

    filas = leer_planilla(PLANILLA)
    if not filas:
        sys.exit(f"No existe {rel(PLANILLA)}. Ejecuta primero: "
                 "python scripts/fuentes_revision.py actualizar")
    por_url = {f["url"]: f for f in filas}
    for f in filas:
        if texto(f.get("url_corregida")):
            por_url.setdefault(texto(f["url_corregida"]), f)
    fichas = fichas_de(args.json, args.iso)

    wb = Workbook()
    hoja = wb.active
    hoja.title = "Grupo 2"
    estado = wb.create_sheet("Estado", 0)
    resumen, detalle, faltantes = [], [], []

    for fi in fichas:
        col = re.match(r"([A-Z]+)", fi["items"][0]["celdas"]["fuente"])[1]
        filas_ficha = [int(re.search(r"\d+", it["celdas"]["fuente"])[0]) for it in fi["items"]]
        rango = f"{col}{min(filas_ficha)}:{col}{max(filas_ficha)}"
        hoja[f"{col}{min(filas_ficha) - 1}"] = "Fuente o enlace"
        hoja[f"{col}{min(filas_ficha) - 2}"] = f"{fi['ficha_id']} · copiar {rango}"
        hoja[f"{col}{min(filas_ficha) - 2}"].font = Font(bold=True)
        hoja.column_dimensions[col].width = 100
        fuentes_ficha, distintas = set(), 0
        for it in fi["items"]:
            tk = token(fi["ficha_id"], it["n"])
            elegidas: list[tuple[int, dict]] = []
            for pos, u in enumerate(dict.fromkeys(it["fuentes"] or [])):
                f = por_url.get(u)
                if f is None:
                    faltantes.append(f"{it['celdas']['fuente']}: {u}")
                    continue
                elegidas.append((pos, f))
            elegidas += [(999, f) for f in filas if tk in tokens_de(texto(f.get("agregar_a")))]
            elegidas = [(p, f) for p, f in elegidas
                        if tk not in tokens_de(texto(f.get("quitar_de")))
                        and texto(f.get("quitar_de")).lower() != "todas"]
            vistas, unicas = set(), []
            for p, f in elegidas:
                clave = texto(f.get("url_corregida")) or f["url"]
                if clave not in vistas:
                    vistas.add(clave)
                    unicas.append((p, f))
            unicas.sort(key=lambda pf: (
                nivel_de(pf[1].get("nivel")) or nivel_de(pf[1].get("nivel_prop")) or 9,
                tuple(-x for x in orden_fecha(texto(pf[1].get("fecha")) or texto(pf[1].get("fecha_prop")))),
                pf[0]))
            # Líneas sin URL que ya estaban en la celda: se conservan al final.
            sueltas = [l.strip() for l in (it["fuente_texto"] or "").splitlines()
                       if l.strip() and not _URL.search(l)]
            nuevo = "\n".join([linea(f) for _, f in unicas] + sueltas)
            celda = it["celdas"]["fuente"]
            hoja[celda] = nuevo
            hoja[celda].alignment = Alignment(wrap_text=True, vertical="top")
            revisadas = sum(1 for _, f in unicas if texto(f.get("revisado")) == "Sí")
            igual = normalizar_celda(nuevo) == normalizar_celda(it["fuente_texto"])
            distintas += not igual
            fuentes_ficha |= {f["url"] for _, f in unicas}
            detalle.append([celda, fi["ficha_id"], it["n"], it["item"], len(unicas), revisadas,
                            "Sí" if igual else "No"])
        rev = sum(1 for u in fuentes_ficha if texto(por_url[u].get("revisado")) == "Sí")
        resumen.append([fi["ficha_id"], fi["sistema"] or "", rango, len(fuentes_ficha), rev,
                        distintas, "Sí" if rev == len(fuentes_ficha) and distintas else
                        ("Ya está en el maestro" if not distintas else "No")])

    fila = 1
    for t in ("Celdas «Fuente o enlace» para pegar en el Excel del curso (hoja «Grupo 2»)",
              "Copia cada rango desde la hoja «Grupo 2» de este archivo y pégalo en el mismo rango del maestro "
              "con Pegado especial → Valores, para no alterar el formato del maestro.",
              "Pega una ficha cuando todas sus fuentes estén revisadas. Las no revisadas usan los valores propuestos.",
              f"Generado desde {rel(PLANILLA).as_posix()} y {Path(args.json).name}. No editar a mano."):
        estado.cell(row=fila, column=1, value=t).font = Font(bold=fila == 1)
        fila += 1
    fila += 1
    for tabla, enc in ((resumen, ["Ficha", "Sistema", "Rango a copiar", "Fuentes distintas", "Revisadas",
                                  "Celdas distintas del maestro", "¿Lista para pegar?"]),
                       (detalle, ["Celda", "Ficha", "Ítem", "Nombre del ítem", "N.º de fuentes",
                                  "Revisadas", "¿Igual al maestro actual?"])):
        for j, h in enumerate(enc, start=1):
            c = estado.cell(row=fila, column=j, value=h)
            c.font = Font(bold=True)
            c.fill = ENCABEZADO_AUTO
        for r in tabla:
            fila += 1
            for j, v in enumerate(r, start=1):
                estado.cell(row=fila, column=j, value=v)
        fila += 2
    for j, ancho in enumerate([12, 45, 16, 14, 11, 16, 20], start=1):
        estado.column_dimensions[get_column_letter(j)].width = ancho

    DIR_FUENTES.mkdir(parents=True, exist_ok=True)
    guardar_determinista(wb, SALIDA)
    print(f"{rel(SALIDA)}:")
    for r in resumen:
        print(f"  {r[0]}  {r[2]:<10} {r[4]:>3}/{r[3]:<3} revisadas · "
              f"{r[5]:>2} celdas distintas del maestro · ¿lista?: {r[6]}")
    if faltantes:
        print(f"AVISO: {len(faltantes)} URL del maestro no están en la planilla (ejecuta «actualizar»):",
              *faltantes[:10], sep="\n  ")


def main() -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    for nombre in ("actualizar", "celdas"):
        p = sub.add_parser(nombre)
        p.add_argument("--json", type=Path, default=JSON_POR_DEFECTO)
        p.add_argument("--iso", nargs="+", default=ISO_POR_DEFECTO)
        if nombre == "actualizar":
            p.add_argument("--sin-red", action="store_true", help="no consultar las URL")
            p.add_argument("--refrescar", action="store_true",
                           help="volver a proponer (y verificar) todas las fuentes, no solo las nuevas")
    args = ap.parse_args()
    {"actualizar": cmd_actualizar, "celdas": cmd_celdas}[args.cmd](args)


if __name__ == "__main__":
    main()
