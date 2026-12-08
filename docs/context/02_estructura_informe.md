# Blueprint del Informe Final (`report/main.tex`)

El informe debe cubrir rigurosamente las **5 secciones obligatorias** definidas para la entrega. Cada sección tiene su propio archivo en `report/sections/`.

---

## Sección 1: Introducción (`report/sections/01_introduccion.tex`)
**Objetivo:** Encuadrar el estudio, delimitar las unidades de análisis y transparentar el método.
**Contenidos obligatorios:**
- Objetivo del trabajo de investigación y pregunta general del curso EL7018.
- Alcance geográfico: **Grupo 2 — India y Asia Meridional** (8 países: Afganistán, Bangladés, Bután, India, Maldivas, Nepal, Pakistán y Sri Lanka).
- Resumen de sistemas y subsistemas estudiados: incluir tabla autogenerada (`report/generated/tabla_unidades_analisis.tex`) listando país, código ISO, subsistema, criterio de separación o agrupación homogénea y fecha de corte (nov. 2026).
- Procedimiento de levantamiento de información: enfoque en dos fases (barrido exhaustivo sobre fuentes primarias y auditoría/codificación según protocolo de calidad y control *de facto* vs. *de jure*).
- Tipos de fuentes priorizadas (leyes vigentes, reguladores nacionales/estatales, TSO/ISO, operadores de mercado, ministerios, complementados con ADB/Banco Mundial/IEA/IRENA).
- Principales limitaciones encontradas: asimetría de transparencia y acceso a datos primarios (p. ej., Afganistán post-2021, sistemas insulares menores), reformas en transición con fechas móviles y divergencias entre fuentes oficiales y secundarias.

---

## Sección 2: Análisis de la taxonomía inicialmente propuesta (`report/sections/02_analisis_taxonomia.tex`)
**Objetivo:** Evaluar críticamente la taxonomía común a partir de su aplicación empírica en Asia Meridional.
**Contenidos obligatorios:**
- Breve descripción de la estructura taxonómica aplicada (7 dimensiones, 13 ítems, 9 categorías mayoristas) y su relación con la matriz mínima inicial y literatura de referencia (IEA, Hogan, Kirschen).
- Evaluación de pertinencia, exhaustividad, claridad y reproducibilidad de dimensiones y categorías.
- Análisis estructurado de ambigüedades y fricciones taxonómicas **respaldado con ejemplos concretos** del Grupo 2 (ver lista en `01_metodologia_y_taxonomia.md` §4: falta de categoría `Zonal`, `No aplica` nodal sin mercado, híbridos Single Buyer / BPDB / AJK, despacho por racionamiento, umbral de `Mixta`, integración regional bilateral vs. mercado CBET, *de jure* vs. *de facto*, omisión de suficiencia y SSCC).
- Tabla de **Propuestas concretas de ajuste taxonómico**: `Dimensión/Ítem | Problema observado | Caso(s) de evidencia | Ajuste o regla de codificación propuesta`.

---

## Sección 3: Caracterización de los sistemas eléctricos (`report/sections/03_caracterizacion_sistemas.tex`)
**Objetivo:** Presentar de manera completa, trazable y auditada cada unidad de análisis.

> **Instrucción del equipo docente (08-12-2026):** «No hay límite máximo de páginas en el informe, pero en caracterización de los sistemas se debe hablar de todos los países en forma de párrafo; ahí se supone que uno se puede extender más que en la ficha. Las fichas como tal se pueden anexar al informe al final».

**Contenidos obligatorios:**
- Explicitar brevemente los **criterios de clasificación** transversales adoptados por el Grupo 2 (criterio *de facto* a nov. 2026, regla `Configuración nodal = No aplica` cuando `Existencia del mercado = No`, criterio transfronterizo de mercado en `Integración regional`, regla de exclusión de microrredes rurales y generación cautiva detrás del medidor).
- **Caracterización por país en prosa (núcleo de la sección):**
  - Un apartado por cada uno de los 8 países, con los subsistemas como subapartados (Pakistán: 4; Sri Lanka: 2).
  - La redacción es más extensa y explicativa que la ficha: conecta *evidencia → mecanismo institucional → implicancia* y distingue hecho documentado de interpretación.
  - Los valores de clasificación salen de `data/processed/grupo2_fichas.json`. Cada afirmación remite al ítem de la ficha con `\fic{<ficha_id>}{<ítems>}`, que se imprime «(ficha A.n, ítem k)»; ahí están sus fuentes primarias.
  - Cada integrante redacta sus países: Nicolás (AF, BD, PK), José (IN, BT, NP), Patricio (LK, MV).
- **Fichas íntegras en el Anexo A** (`report/generated/fichas_grupo2.tex`, 100 % fiel al Excel). En el cuerpo quedan la tabla de unidades de análisis y la remisión al anexo.
- Síntesis explícita de **vacíos de información, incertidumbres y aspectos pendientes de verificar** (ej. islas menores con `Sin información`, estado final de procesos licitatorios/reformas con cierre posterior a nov. 2026, validaciones externas en India).
- Subsección dedicada a **Correcciones surgidas de la revisión entre grupos** (alimentada desde `docs/peer_review/registro_correcciones.md`): tabla con `Sistema/Ítem | Observación recibida | Decisión y ajuste aplicado`.

---

## Sección 4: Análisis regional (`report/sections/04_analisis_regional.tex`)
**Objetivo:** Explicar por qué Asia Meridional presenta las configuraciones observadas y hacia dónde evoluciona.
**Contenidos obligatorios:**
- **Matriz comparativa regional** (autogenerada desde `data/processed/grupo2_fichas.json`) y visualizaciones (`assets/figures/`) que contrasten las unidades de análisis de los 8 países a través de las dimensiones cerradas.
- **Patrones, agrupamientos, diferencias y particularidades:**
  - Gradiente institucional regional: desde el ecosistema multi-mecanismo con bolsas (IEX/PXIL/HPX) y capa federal-estatal de India, pasando por modelos de Comprador Único / separación parcial en transición (Bangladés, Pakistán Red Nacional, Sri Lanka), hasta sistemas integrados con IPPs (K-Electric, Afganistán) o monopolios/enclaves insulares y de montaña (Maldivas, AJK, Gilgit-Baltistán).
  - Asimetría hidro-térmica y de escala: exportadores hidroeléctricos himalayos (Bután, Nepal) vinculados al mercado indio (CBET) frente a importadores crónicos o sistemas dependientes de combustibles fósiles importados (Pakistán, Bangladés, Sri Lanka, Maldivas, Afganistán).
- **Tendencias, barreras y oportunidades** conectadas explícitamente con factores:
  - *Históricos e institucionales:* legado de utilities estatales integradas, reformas escalonadas post-1990/2000, inestabilidad regulatoria o cambios de régimen, economía política de subsidios cruzados.
  - *Económicos y financieros:* deuda circular, sobrecapacidad contratada con pagos fijos de capacidad (PPAs heredados en Pakistán/Bangladés), riesgo cambiario, bancabilidad sin garantía soberana.
  - *Técnicos y territoriales:* insularidad y fragmentación física (Maldivas, islas de India/Sri Lanka, redes asincrónicas afganas, barreras orográficas himalayas), explosión solar distribuida detrás del medidor, rigidez de carga base/nuclear, congestión de redes y escasez de gas.
  - *Integración regional:* contraste entre el avance pragmático bilateral/trilateral y CBET liderado por India (BBIN, IEX DAM/RTM) frente al estancamiento multilateral (SAARC, retrasos en CASA-1000).

---

## Sección 5: Síntesis global (`report/sections/05_sintesis_global.tex`)
**Objetivo:** Conectar los resultados del Grupo 2 con la base consolidada de los demás grupos (`Grupo 1` a `Grupo 14`).
**Contenidos obligatorios:**
- **Integración con resultados de otros grupos:** Leer `data/processed/global_grupos_resumen.json` (indicando explícitamente qué grupos/regiones tienen datos disponibles a la fecha de corte y cuáles están vacíos o parciales, sin inventar cobertura).
- **Patrones transversales y diferencias interregionales:** Contrastar distribuciones de categorías mayoristas, apertura minorista, representación nodal e integración regional entre Asia Meridional y las demás regiones levantadas (p. ej., mercados maduros con bolsas/desintegración plena como Europa/Japón/Oceanía frente a predominio de Comprador Único e IPPs en economías en desarrollo).
- **Casos desafiantes para la taxonomía a nivel global:** Consolidar tensiones compartidas entre grupos (p. ej., precios zonales en Japón/Europa vs. dicotomía nodal, sistemas federales grandes, mercados en transición *de jure* vs. *de facto*, criterios dispares en integración regional).
- **Conclusiones generales:** Reflexión sobre la diversidad estructural de los diseños de mercados eléctricos en el mundo, los alcances y límites del marco taxonómico empleado y recomendaciones para consolidar el artículo científico colectivo del curso.