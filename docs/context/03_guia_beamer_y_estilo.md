# Guía de Estilo LaTeX (Informe) y Diseño Beamer (Presentación)

## 1. Convenciones editoriales y de LaTeX para el informe (`report/`)
- **Idioma y tipografía:** Español académico (`\usepackage[spanish,es-tabla]{babel}`, UTF-8, `T1` fontenc). Usar comillas latinas («...») o estándar consistentes, coma decimal y punto para miles en prosa/tablas en español (p. ej., `29.143 MW`, `42,2 %`), o mantener convención uniforme en todo el documento.
- **Estilo de redacción:** Preciso, analítico y sobrio. Evitar adjetivos inflados; privilegiar datos, fechas de vigencia y relaciones causales. Cada párrafo analítico debe conectar *evidencia → mecanismo institucional → implicancia*.
- **Siglas y códigos:** Definir toda sigla la primera vez que aparezca (p. ej., *Productor Independiente de Energía (IPP)*, *Comprador Único*, *CERC*, *NEPRA*, *BERC*). Usar **ISO 3166-1 alfa-2** (`AF`, `BD`, `BT`, `IN`, `LK`, `MV`, `NP`, `PK`).
- **Tablas:** Usar `booktabs` (`\toprule`, `\midrule`, `\bottomrule`), `tabularx` o `longtable` (para fichas multipágina) y `array`. Nunca usar líneas verticales dobles ni tablas que desborden el margen. Para URLs largas en las fichas, usar `\usepackage[hyphens]{url}` y `\usepackage{xurl}` con fuente `\scriptsize` o `\footnotesize`.
- **Figuras:** Exportar desde Python en formato vectorial `.pdf` (preferente) o `.png` a 300 dpi. Incluir siempre `\caption` descriptivo con fuente y fecha de corte, y `\label` referenciado en el texto.
- **Bibliografía:** Gestionar literatura académica (IEA, Hogan, Kirschen, artículos revisados por pares) y documentos institucionales clave en `report/references.bib` mediante `biblatex` (estilo `ieee` o `apa`, consistente en todo el texto). Mantener URLs verificables de las fichas directamente trazadas desde el Excel.
- **Modularidad:** `main.tex` solo contiene portada, índice, `\input{sections/...}` y bibliografía. Nunca meter todo el texto en un único `.tex`.

---

## 2. Arquitectura y reglas de diseño para la presentación Beamer (`presentation/`)
- **Formato:** Aspecto panorámico **16:9** (`\documentclass[aspectratio=169,10pt]{beamer}`), tema limpio y moderno (`metropolis` o `Madrid` sobrio personalizado con paleta institucional sobria: azul marino oscuro `#0B2545`, gris pizarra `#4A5568`, acento rojo/burdeo FCFM `#A61C3C` o ámbar `#D97706` para alertas/fricciones).
- **Presupuesto objetivo de diapositivas:** **14 a 18 slides de contenido** (más portada y anexos de respaldo para preguntas).
- **Regla de densidad visual (anti-muro de texto):**
  - Máximo **3 a 5 viñetas cortas** por slide (≤12–15 palabras por viñeta).
  - Prohibido pegar fichas textuales completas del Excel en una slide. Las fichas van sintetizadas en **matrices visuales, mapas de calor, diagramas de bloques o tablas comparativas**.
  - Al menos el **50% de las slides de resultados y análisis** deben llevar un elemento visual (gráfico de `assets/figures/`, tabla comparativa compacta o esquema TikZ).
- **Arco narrativo obligatorio (alineado 1:1 con el informe):**
  1. **Portada:** Título, curso EL7018, integrantes Grupo 2, docentes, fecha.
  2. **Objetivo, alcance y metodología (2–3 slides):** Pregunta de investigación, mapa/tabla de los 8 países y unidades de análisis (regla de subsistemas + excepción homogénea), protocolo de fuentes y corte nov. 2026.
  3. **Análisis crítico de la taxonomía (2–3 slides):** Estructura de 7 dimensiones/13 ítems + principales fricciones observadas con ejemplos concretos (p. ej., `No aplica` nodal, `Zonal`, *de jure* vs. *de facto*, híbridos Single Buyer) y propuestas de ajuste.
  4. **Caracterización de los sistemas del Grupo 2 (3–4 slides):** Matriz comparativa codificada por colores de todas las unidades de análisis + foco en casos ilustrativos contrastantes (India como polo multi-mecanismo, Pakistán con 4 subsistemas, Bangladés como Single Buyer en giro regulatorio, sistemas insulares/himalayos) + síntesis de vacíos/correcciones de revisión cruzada.
  5. **Análisis regional (3–4 slides):** Patrones institucionales, asimetrías hidro-térmicas y de escala, barreras estructurales (financieras, técnicas, regulatorias) y oportunidades (solar distribuida, almacenamiento, integración CBET/BBIN).
  6. **Síntesis global y conclusiones (2–3 slides):** Contraste del Grupo 2 frente a los demás grupos del curso (gráfico global), desafíos transversales de la taxonomía y conclusiones finales.
  7. **Anexo / Backup slides (opcional, 2–3 slides):** Detalle de criterios de codificación, fuentes primarias clave o casos límite (AJK, Gilgit-Baltistán, Afganistán) para responder preguntas del equipo docente.
---

## 3. Implementación en el repositorio (plantillas del curso)
- **Informe:** Template-Informe v5.5.3 de Pablo Pizarro, en la versión adaptada a EL7018 (original en `docs/reference/plantillas/template_informe.zip`).
  - La librería está en `report/lib/`; la configuración visual se cambia solo en `report/lib/config.tex`.
  - Portada `style6` y encabezado `style13`, con el logo de la FCFM (`report/img/departamentos/`).
  - `report/preamble.tex` contiene, en este orden, los datos de portada, la librería de la plantilla y los ajustes del proyecto: `biblatex` (biber, estilo `ieee`), `xurl`, `pdflscape`, la paleta y las macros.
  - La plantilla fija `\hfuzz=200pt`; el preámbulo lo restablece a `1pt` para que los *overfull hbox* aparezcan en el log. Solo la portada tolera 20 pt, porque su logo entra en el margen por diseño.
- **Presentación:** `presentation/CNU.sty` (tema `smoothbars` + `circles` de la plantilla, original en `docs/reference/plantillas/template_presentacion.zip`).
  - `presentation/theme_config.tex` lo recolorea con la paleta de la §2, agrega el logo de la FCFM (`assets/logos/fcfm_escudo.pdf`) a la portada y define los componentes.
  - Clase `beamer` con `aspectratio=169,10pt,t`; el contenido va alineado arriba, bajo el `\mensaje`.
- **Macros comunes:**

| Macro | Dónde | Uso |
|---|---|---|
| `\pendiente{texto}` | informe y presentación | Marca visible (ámbar) de contenido por completar. Al compilar, el log informa cuántas quedan; la versión entregada debe tener cero. |
| `\inputgenerado{nombre}` | informe | Incluye `report/generated/<nombre>.tex`. Si aún no existe, deja un `\pendiente`. |
| `\figuragenerada[ancho]{archivo}{leyenda}{etiqueta}` | informe | Figura desde `assets/figures/<archivo>.pdf` con `\caption` y `\label`. Si no existe, deja un `\pendiente`. |
| `\figuraslide[alto]{archivo}` | presentación | Figura de `assets/figures/`; si no existe, muestra un recuadro del mismo tamaño. |
| `\mensaje{frase}` | presentación | La idea que la lámina debe dejar, bajo el título. |
| `\kpi{valor}{etiqueta}{color}{ancho}` | presentación | Indicador destacado (de la plantilla). |
| `\fechacorte` | informe | «noviembre de 2026». |

- **Paleta compartida:** `azulmarino` `#0B2545`, `pizarra` `#4A5568`, `burdeo` `#A61C3C`, `ambar` `#D97706` (fricciones y pendientes) y `suave` `#E8ECF2` (fondos, solo en la presentación).
