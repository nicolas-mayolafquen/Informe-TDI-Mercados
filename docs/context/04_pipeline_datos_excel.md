# Pipeline de Datos: Extracción del Excel Maestro y Generación Automática

## 1. Estructura verificada del Excel maestro (`data/raw/Fichas_TI_EL7018_consolidado.xlsx`)
Verificada con `scripts/extract_excel.py` el 08-12-2026. Si el curso cambia la plantilla, vuelve a revisar esta sección contra la §1 de `data/processed/validacion_integridad.md`.

- **Hojas presentes:** `Ficha por sistema (base)`, `Categorías mayoristas`, `Grupo 1` a `Grupo 14` y una hoja vacía `Hoja 15` (entre `Grupo 6` y `Grupo 7`), que se ignora. Todas las hojas están **visibles**.
- `Ficha por sistema (base)`: plantilla oficial.
  - Rótulos de metadatos en A4 (`País`), C4 (`Nombre del sistema o subsistema`), A5 (`Código país (Ej: Chile = CH)`) y C5 (`Alcance geográfico`); los valores van en la celda a la derecha de cada rótulo (B4, D4, B5, D5).
  - Cabecera de la tabla en la fila 7: `Dimensión | Ítem | Preguntas orientadoras | Respuesta | Detalle o fundamento | Fuente o enlace` (columnas A–F).
  - Los 13 ítems ocupan las filas 8 a 20. La columna A (Dimensión) usa celdas combinadas.
  - Las listas cerradas son validaciones de datos en D8–D18: listas literales para 9 ítems y, para `Categoría mayorista` (D11), el rango con nombre `CategoriasMayoristas`.
- `Categorías mayoristas`: hoja **visible** (no oculta). Encabezado en la fila 4 (`Categoría | Criterio orientador`); las 9 categorías están en **A5:A13**, con su criterio en B5:B13. El rango con nombre `CategoriasMayoristas` apunta a `$A$5:$A$13`.
- `Grupo 2`: un bloque por país cada **22 filas**, con el título del bloque en la fila base (2, 24, 46, 68, 90, 112, 134, 156 → Afganistán, Bangladés, Bután, India, Maldivas, Nepal, Pakistán, Sri Lanka). Dentro de cada bloque:
  - Fila base + 0: título del bloque (col A).
  - Fila base + 2: `País` (rótulo A, valor B) | `Nombre del sistema o subsistema` (rótulo C, valor D).
  - Fila base + 3: `Código país` (rótulo A, valor B) | `Alcance geográfico` (rótulo C, valor D).
  - Fila base + 5: cabecera `Dimensión | Ítem | …`.
  - Filas base + 6 a base + 18: los 13 ítems (A = Dimensión, B = Ítem, C = Pregunta, D = Respuesta, E = Detalle, F = Fuente).
  - **Subsistemas del mismo país lado a lado:** Pakistán tiene 4 fichas en las columnas A–F, H–M, O–T y V–AA (Red Nacional, K-Electric, AJK, Gilgit-Baltistán); Sri Lanka tiene 2 fichas en A–F y H–M (LKA-1 red nacional, LKA-2 islas de Jaffna). Cada ficha adicional se desplaza 7 columnas.
- `Grupo 1` a `Grupo 14` (otros grupos): disposición heterogénea. Casos observados:
  - Fichas lado a lado en `Grupo 6`, `Grupo 7` y `Grupo 10` (en `Grupo 10`, hasta 6 fichas en una fila y cabeceras desalineadas entre columnas, p. ej. A6 y H7).
  - Primer bloque de `Grupo 1` sin rótulo `País` (el valor está en B1, a la izquierda del rótulo del sistema).
  - `Grupo 14` empieza en la columna B.
  - `Grupo 4` tiene muchos bloques de plantilla vacíos.
  - Espaciado vertical distinto de 22 filas en varias hojas.

**Regla de lectura:** el parser no asume saltos fijos. Ancla cada ficha en su celda `Dimensión` con `Ítem` a la derecha, mapea las columnas por el rótulo de la cabecera y busca los metadatos por rótulo en las 8 filas superiores. Los ítems se emparejan por el texto del rótulo con los 13 de la hoja base.

## 2. Contrato de los scripts en `scripts/`

### A. `scripts/extract_excel.py` (implementado)
Uso: `python scripts/extract_excel.py [--xlsx RUTA] [--out DIR] [--strict]`. Con `--strict` termina con código 1 si hay hallazgos ERROR en el Grupo 2. En Windows usar `python` (el `python3` del sistema es el acceso directo de Microsoft Store).

1. Lee el Excel con `openpyxl` (`data_only=True`) y registra su SHA-256 en todas las salidas.
2. Extrae la definición de los 13 ítems (dimensión, ítem, pregunta, tipo cerrado/abierto) y las listas válidas desde las validaciones de datos de `Ficha por sistema (base)` y el rango `CategoriasMayoristas`. Contrasta esas listas con las de `01_metodologia_y_taxonomia.md` §3.
3. Parsea todas las fichas de `Grupo 2` y guarda:
   - `data/processed/grupo2_fichas.json`:
     - `metadata`: fuente, SHA-256, fecha de generación, fecha de corte y criterios de las categorías mayoristas.
     - `items_definicion`: definición de los 13 ítems.
     - `fichas[]`: una entrada por ficha, con estos campos:
       - `ficha_id` (`G2-<ISO>-<n>`, p. ej., `G2-PK-3`), `pais`, `pais_excel`, `iso` (alfa-2 canónico), `iso_excel` (tal como está escrito), `sistema`, `alcance_geografico`, `celda_ancla`, `titulo_bloque`.
       - `estado` (`completa` | `parcial` | `vacía`), `n_fuentes_unicas`.
       - `items[]`, cada uno con `n`, `clave`, `dimension`, `item`, `tipo`, `respuesta`, `respuesta_valida`, `detalle`, `fuente_texto`, `fuentes[]` (URLs extraídas) y `celdas{respuesta, detalle, fuente}`.
     - **Las fichas vacías se incluyen**, marcadas con `estado = "vacía"`, para que la brecha sea explícita.
   - `data/processed/grupo2_fichas.md`: las mismas fichas en texto legible, con índice.
4. Parsea las fichas de `Grupo 1` a `Grupo 14` (omite los bloques vacíos) y guarda `data/processed/global_grupos_resumen.json`. Contenido:
   - `grupos[]`, uno por grupo:
     - zona según `docs/reference/enunciado_TI_EL7018.pdf` (p. 4) y una etiqueta corta editorial.
     - número de bloques, fichas completas, parciales y vacías.
     - países con ficha y países sin ficha frente a los asignados, y cobertura.
     - formato de los códigos de país (alfa-2 o alfa-3).
     - conteos por ítem cerrado y respuestas fuera de lista.
   - `fichas[]`: respuestas cerradas normalizadas de cada ficha.
   - `conteos_globales`, `conteos_resto_grupos` y `conteos_grupo2`.
   - `cruce_existencia_x_nodal_por_grupo`.
   - `sistemas_repetidos_entre_paises`.
5. Genera `data/processed/validacion_integridad.md` con severidades ERROR, ADVERTENCIA e INFO:
   - Estructura del libro y diferencias con este documento.
   - Listas cerradas leídas del Excel.
   - Inventario de fichas del Grupo 2 (fichas o metadatos vacíos, países sin ficha).
   - Respuestas cerradas fuera de lista (comparación exacta).
   - Celdas vacías en `Respuesta`, `Detalle o fundamento` o `Fuente o enlace`.
   - Códigos ISO alfa-2 (formato y correspondencia con el país).
   - Coherencia contractual: `Existencia del mercado == "No"` y `Configuración nodal != "No aplica"`.
   - Observaciones de coherencia informativas (asimetrías integración/categoría, «Multinodal» zonal, etc.).
   - Otras anomalías: fuentes sin URL, detalles duplicados dentro de una ficha, celdas sueltas fuera de bloque, nombres de país no canónicos.
   - Resumen de la base global.

### B. `scripts/generate_latex_fichas.py`
Debe leer `data/processed/grupo2_fichas.json` y autogenerar:
1. `report/generated/tabla_unidades_analisis.tex`: tabla resumen para la Sección 1.
2. `report/generated/tabla_comparativa_regional.tex`: matriz compacta (filas = subsistemas, columnas = los 10 ítems cerrados) para la Sección 4.
3. `report/generated/fichas_grupo2.tex`: fichas completas bien formateadas en `longtable` con escapado correcto de caracteres especiales LaTeX (`%`, `&`, `_`, `$`, `#`, `~`, URLs envueltas en `\url{...}`).

Cada archivo generado es autocontenido: incluye su entorno (`table` o `longtable`), un `\caption` con fuente y fecha de corte, y un `\label` (`tab:unidades-analisis`, `tab:comparativa-regional`, `tab:ficha-<ficha_id>`). Las secciones los incluyen con `\inputgenerado{...}` (ver `03_guia_beamer_y_estilo.md` §3).

Las fichas con `estado = "vacía"` no se tabulan como si tuvieran datos: se listan explícitamente como pendientes. Las fichas `parcial` se tabulan y los campos vacíos se muestran como tales, sin rellenarlos.

**Implementado (08-12-2026).** Uso: `python scripts/generate_latex_fichas.py [--json RUTA] [--out DIR] [--out-slides DIR]` o `make tables`.

**Piezas para la presentación** (en `presentation/generated/`):

| Archivo | Contenido |
|---|---|
| `alcance_slide.tex` | Países, unidades de análisis y estado de cada ficha. |
| `ficha_slide_<ISO>.tex` | Respuestas cerradas del país, con una columna por subsistema. |
| `fuentes_slide_<ISO>.tex` | Número de URL distintas y dominios más citados. |
| `fuentes_respaldo_slide.tex` | Fuentes por ficha, para la lámina de respaldo. |

En las láminas, las opciones de lista se abrevian (`ITEM_SLIDE`, `ITEM_SLIDE_CORTO`, `VALOR_SLIDE`), sin reinterpretarlas; el valor completo está en el Anexo A. Los dominios se informan tal cual, sin clasificarlos por tipo de fuente.

- **Escapado.** Escapa los caracteres especiales de LaTeX y traduce a modo matemático los caracteres que pdflatex no compone (`≥`, `≤`, `→`…). Si aparece un carácter no previsto, el script se detiene y dice en qué celda está; se agrega a `_UNICODE`.
- **Fuentes.** Se copian íntegras, con cada URL envuelta en `\url{}`. Las URLs se detectan con la misma regex de la extracción (`extract_excel._URL` y `recortar_url`).
- **Marcas `\pendiente`.** Las celdas vacías, las respuestas fuera de lista, las fuentes sin URL y las fichas vacías se marcan con `\pendiente`, así que el log de LaTeX cuenta lo que falta en el Excel.
- **Fichas.** Van en el Anexo A del informe (decisión del grupo, registro C7).
  - Cada ficha se titula con `\nivelficha` (en `report/preamble.tex`: `\subsection` en el anexo; `\subsubsection` si volvieran a §3.2) y lleva `\label{ficha:<ficha_id>}`.
  - El título es corto («Pakistán: K-Electric»); el nombre completo del sistema va en los metadatos.
  - Cada ficha tiene un bloque de metadatos y un `longtable` de 3 columnas (ítem y respuesta | detalle | fuente), con una fila sombreada por dimensión.
  - `longtable` no puede partir una fila, así que los ítems muy largos se reparten en filas consecutivas, sin perder texto. Las constantes `CAR_LINEA_*` y `MAX_LINEAS_*` regulan el reparto.
  - `\Needspace` mantiene juntos el título, los metadatos y el inicio de la tabla.
- **Etiquetas cortas.** Cuando un país tiene varias fichas, la etiqueta corta (p. ej., «Pakistán: K-Electric») sale de `ETIQUETAS_SUBSISTEMA`, que busca un texto dentro del nombre del sistema. Si una ficha nueva no calza, el script avisa y usa el `ficha_id`.
- **Matriz.** Usa abreviaturas con leyenda, generada desde las listas del Excel. Las categorías mayoristas se numeran C1–C8 en el orden de la hoja «Categorías mayoristas».
- **Delimitación** (tabla de unidades). Es «Subsistema $k$ de $n$» si el país tiene varias fichas. Si tiene una sola, se distingue entre «Ficha única nacional» y «agrupa redes aisladas con un mismo marco» según si el alcance menciona agrupación o fragmentación homogénea.

### C. `scripts/generate_figures.py`
Debe leer `data/processed/grupo2_fichas.json` y `data/processed/global_grupos_resumen.json` y generar figuras limpias en PDF/PNG dentro de `assets/figures/` (sin títulos redundantes si van con `\caption` en LaTeX, tipografía sans-serif legible, paleta sobria):
1. `fig_matriz_calor_grupo2.pdf`: matriz visual de las configuraciones institucionales de todos los subsistemas del Grupo 2.
2. `fig_distribucion_categorias_regional.pdf`: distribución de categorías mayoristas y apertura minorista en Asia Meridional.
3. `fig_comparacion_global_categorias.pdf`: distribución comparada de categorías mayoristas (Grupo 2 vs. resto de grupos disponibles en el Excel consolidado) para la Sección 5.

Igual que en B, las fichas vacías no entran en los conteos. Toda figura indica en su `\caption` cuántas fichas y grupos tienen datos a la fecha de extracción.

**Implementado (08-12-2026).** Uso: `python scripts/generate_figures.py [--json-g2 RUTA] [--json-global RUTA] [--out DIR]` o `make figures`. Sigue la skill de visualización.

- **Paleta:** documentada y validada con `validate_palette.py` sobre fondo blanco: rampa ordinal azul de 3 pasos (`#86b6ef`, `#2a78d6`, `#104281`) y serie categórica azul/naranja. El texto dentro de las celdas es blanco o casi negro, según APCA.
- **Gráfico:** sin título interno (lo da el `\caption`); fuente sans (Arial, con alternativas Liberation Sans y DejaVu Sans) incrustada en el PDF; barras con extremo redondeado y base recta; 2 pt de separación entre celdas; leyenda con medición del texto, que salta de línea si no cabe.

| Figura | Qué muestra |
|---|---|
| `fig_matriz_calor_grupo2` | Unidades × 10 ítems cerrados. El texto es la respuesta abreviada (las mismas abreviaturas de la matriz comparativa). El color es un **nivel ordinal descriptivo definido por el grupo** (`NIVEL` en el script): 0 integrado, público o sin mercado; 1 intermedio; 2 separado, privado o con mercado. En la categoría mayorista, C1 = 0, C2–C3 = 1 y C4–C8 = 2. «No aplica» y «Sin información» van en gris. No es una escala normativa (CLAUDE.md §3.5). |
| `fig_matriz_calor_grupo2_slide` | La misma matriz dibujada a tamaño de lámina (13,8 × 5,7 cm), para que el texto de las celdas se lea al proyectar. |
| `fig_distribucion_categorias_regional` | Dos paneles con escala común (unidades con ficha): categoría mayorista y apertura minorista. |
| `fig_comparacion_global_categorias` | Participación porcentual por categoría mayorista: Grupo 2 frente al resto de los grupos con fichas, con el tamaño de muestra en la leyenda. |

### D. `scripts/fuentes_revision.py` (implementado 09-12-2026)
Revisa, clasifica y formatea las fuentes de las fichas según el criterio de `01_metodologia_y_taxonomia.md` §5. El Excel del curso se descarga cada cierto tiempo y sobrescribe `data/raw/`, así que el trabajo vive aparte, en `data/fuentes/`:

| Archivo | Quién lo escribe | Contenido |
|---|---|---|
| `fuentes_revision.xlsx` | El script (columnas grises) y quien revisa (columnas amarillas) | Una fila por fuente distinta: URL, dónde se usa (`ficha.ítem` y celda), verificación automática, título, y autor, fecha y nivel propuestos. Las columnas manuales corrigen esas propuestas, agregan título y tema en una frase, y permiten marcar `Revisado`, corregir la URL, quitar la fuente de ítems o agregarla a otros. |
| `fuentes_para_maestro.xlsx` | Solo el script; no se edita | Hoja `Grupo 2` con las celdas «Fuente o enlace» ya formateadas y ordenadas, **en las mismas coordenadas del maestro**; hoja `Estado` con el rango que hay que copiar por ficha, las fuentes revisadas y las celdas que difieren del maestro actual. |
| `fuentes_detalle.xlsx` | Solo el script; no se edita | Formato amplio. Hoja `Fuentes`: una fila por fuente y país, con nivel, autor, fecha, título, tema, ítems que respalda, URL, estado del enlace y si está revisada. Hoja `Descartadas`: fuentes quitadas de algún ítem, con el motivo (columna «Notas»). Hoja `Resumen`: fuentes por país y nivel. |

Subcomandos:
- `python scripts/fuentes_revision.py actualizar [--iso AF BD PK] [--sin-red] [--refrescar]` (o `make fuentes-revision`).
  - Sincroniza la planilla con `data/processed/grupo2_fichas.json`: agrega las fuentes nuevas y recalcula los usos.
  - Consulta solo las URL que nunca se consultaron, salvo con `--refrescar`.
  - El autor y el nivel propuestos salen de la tabla `REGLAS` del script y se recalculan siempre.
  - Una URL del maestro que coincide con la `URL corregida` de una fila se trata como la misma fuente.
  - Nunca modifica las columnas manuales. Antes de escribir deja un respaldo (`fuentes_revision.respaldo.xlsx`, no versionado) y verifica que lo manual sobreviva; si no, restaura el respaldo.
- `python scripts/fuentes_revision.py celdas [--iso AF BD PK]` (o `make fuentes`).
  - Arma cada celda con las fuentes del ítem en el maestro, más las de «Agregar a» y menos las de «Quitar de».
  - Elimina duplicados, usa la URL corregida cuando existe y ordena por nivel y fecha.
  - Las líneas sin URL que ya estaban en la celda se conservan al final.
- `python scripts/fuentes_revision.py detalle [--iso AF BD PK]` (`make fuentes` corre `celdas` y `detalle`).
  - Usa la misma selección por ítem que `celdas`, así que ambos archivos coinciden.

Las fuentes sin revisar usan los valores propuestos; la hoja `Estado` indica cuándo una ficha está lista para pegar. Se pega en el Excel del curso con *Pegado especial → Valores*. Al volver a descargar el Excel: `make data fuentes-revision fuentes`.

La planilla debe estar cerrada en Excel al ejecutar los subcomandos: Windows bloquea el archivo abierto y el script avisa sin escribir. Las columnas «Título» y «Tema en una frase» se agregaron el 10-12-2026; una planilla anterior sin ellas se lee igual y las gana al reescribirse.

Los archivos generados se guardan con fechas internas fijas: la misma entrada produce el mismo archivo. El formato nuevo pasa por `extract_excel.py` sin cambios, porque la regex de URL se detiene en el espacio antes de `—`. Además, se comprobó que el anexo compila con el formato nuevo (0 cuadros sobrellenos).
