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
> **Instrucción del equipo docente (08-12-2026):** «Son 10–12 minutos para presentar + 5 de preguntas; literal presentar la ficha en una presentación de Canva o PPT. La ficha tiene que ser sin relleno y hay que ser riguroso con las fuentes de información». El grupo confirmó que Beamer (PDF) es un formato válido.

- **Presupuesto de diapositivas:** **10 a 12 láminas de contenido** (≈ 1 por minuto), más portada, cierre y respaldo para preguntas.
- **Sin relleno:** cada lámina presenta datos de la ficha. Nada de introducciones genéricas, frases de transición ni adjetivos sin respaldo.
- **Rigor con las fuentes:** cada lámina de país muestra las fuentes que respaldan su clasificación. Se generan desde las URLs de la ficha, nunca se escriben a mano.
- **Regla de densidad visual (anti-muro de texto):**
  - Máximo **3 a 5 viñetas cortas** por slide (≤12–15 palabras por viñeta).
  - Prohibido pegar fichas textuales completas del Excel en una slide. La ficha se presenta como **tabla compacta de las respuestas cerradas (generada por script)** más el rasgo que sustenta la clasificación.
  - Al menos el **50% de las slides de resultados y análisis** deben llevar un elemento visual (gráfico de `assets/figures/`, tabla comparativa compacta o esquema TikZ).
- **Arco narrativo (centrado en las fichas):**
  1. **Portada:** título, curso EL7018, integrantes del Grupo 2, docentes, fecha.
  2. **Contexto (2 láminas):** alcance y método (8 países, 12 unidades de análisis, criterio *de facto* a nov. 2026, protocolo de fuentes) y cómo leer la ficha común (7 dimensiones, 13 ítems).
  3. **Una lámina por país (8 láminas):** AF, BD, BT, IN, MV, NP, PK (sus 4 subsistemas en una tabla compacta) y LK (sus 2 subsistemas). Cada una con las respuestas cerradas, 2–3 rasgos que sustentan la clasificación y las fuentes. Presenta quien redactó la ficha.
  4. **Síntesis (2 láminas):** matriz de calor regional a todo el ancho (`fig_matriz_calor_grupo2_slide`) y una lámina con las fricciones taxonómicas principales.
  5. **Cierre y respaldo:** lámina de preguntas; respaldo con criterios de codificación, casos límite (AJK, Gilgit-Baltistán, Afganistán) y fuentes completas.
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
  - Láminas: `slides/01_contexto.tex` (2), `slides/02_fichas_paises.tex` (8, una por país), `slides/03_sintesis_y_cierre.tex` (2 + cierre) y `slides/04_respaldo.tex` (después de `\appendix`).
  - En cada lámina de país, la tabla de respuestas cerradas y la línea de fuentes son piezas generadas (`presentation/generated/ficha_slide_<ISO>.tex` y `fuentes_slide_<ISO>.tex`). Lo único que se escribe a mano es el título, el `\mensaje` y los rasgos, cada uno con su `\refit`.
- **Macros comunes:**

| Macro | Dónde | Uso |
|---|---|---|
| `\pendiente{texto}` | informe y presentación | Marca visible (ámbar) de contenido por completar. Al compilar, el log informa cuántas quedan; la versión entregada debe tener cero. |
| `\inputgenerado{nombre}` | informe | Incluye `report/generated/<nombre>.tex`. Si aún no existe, deja un `\pendiente`. |
| `\figuragenerada[ancho]{archivo}{leyenda}{etiqueta}` | informe | Figura desde `assets/figures/<archivo>.pdf` con `\caption` y `\label`. Si no existe, deja un `\pendiente`. |
| `\fic{ficha_id}{ítems}` | informe | Cita «(ficha A.n, ít. k)», que remite al ítem de la ficha del Anexo A con sus fuentes primarias. |
| `\figuraslide[alto]{archivo}` | presentación | Figura de `assets/figures/`; si no existe, muestra un recuadro del mismo tamaño. |
| `\inputslide{nombre}` | presentación | Incluye `presentation/generated/<nombre>.tex`. Si no existe, deja un `\pendiente`. |
| `\refit{ítems}` | presentación | «(ít. k)» en gris tras cada viñeta: el ítem de la ficha que la respalda. |
| `\responsable{nombre}` + `\fuentesficha{fuentes_slide_<ISO>}` | presentación | Pie de la lámina de país: quién levantó la ficha, cuántas URL cita y los dominios más citados. |
| `\mensaje{frase}` | presentación | La idea que la lámina debe dejar, bajo el título. |
| `\kpi{valor}{etiqueta}{color}{ancho}` | presentación | Indicador destacado (de la plantilla). |
| `\fechacorte` | informe | «noviembre de 2026». |

- **Paleta compartida:** `azulmarino` `#0B2545`, `pizarra` `#4A5568`, `burdeo` `#A61C3C`, `ambar` `#D97706` (fricciones y pendientes) y `suave` `#E8ECF2` (fondos, solo en la presentación).
