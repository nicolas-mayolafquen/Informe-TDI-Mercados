# Registro de correcciones — revisión entre grupos (Grupo 2)

Insumo de la Sección 3 del informe («Correcciones surgidas de la revisión entre grupos») y de las fricciones de las Secciones 2 y 5.

- **Instancia:** Taller del TI, mesas de trabajo del 20-11-2026 (dinámica en `Taller_TI/Dinamica_mesas_de_trabajo_TI.pdf`).
- **Fuentes:** notas de las mesas 1, 2, 3 y 5 en `Taller_TI/` y minuta de la reunión docente (`docs/reference/minuta_reunion_docente.md`).
- **Verificación:** cada decisión se contrastó con el Excel maestro vigente (`data/raw/Fichas_TI_EL7018_consolidado.xlsx`, SHA-256 `dcf1adc7…`, 08-12-2026) a través de `data/processed/grupo2_fichas.json`. Las celdas citadas son de la hoja «Grupo 2».
- **Estados:** **Aplicado** (el Excel ya refleja el ajuste) · **Confirmado** (la observación coincide con la ficha; no requiere cambio) · **Pendiente** (el ajuste no está en el Excel; se indica a cargo de quién) · **Por decidir** (requiere acuerdo del grupo).

**Responsables por país:** Nicolás Mayolafquén (AF, BD, PK), José Manuel Castro (IN, BT, NP) y Patricio Jara Araya (LK, MV).

Las notas de las mesas registran la discusión de cada mesa, no decisiones del equipo docente. Por eso esta tabla distingue la **observación recibida** de la **decisión del Grupo 2**.

## 1. Fuentes revisadas

| Archivo | Contenido relevante para el Grupo 2 |
|---|---|
| `Dinamica_mesas_de_trabajo_TI.pdf` | Metodología del taller (presentación de hallazgos, discusión de afirmaciones, reflexión global). No contiene observaciones sobre fichas. |
| `Mesa de trabajo 1.pdf` | Afirmaciones sobre Afganistán y Sri Lanka; criterios metodológicos (justificación, brechas de datos, redacción para terceros). |
| `Mesa de trabajo 2.docx` | Observación sobre la configuración nodal de Sri Lanka; presentación de Afganistán por el Grupo 2. |
| `Mesa de trabajo 3.docx` | Observación sobre los agregadores de India; reflexiones transversales. |
| `Mesa de Trabajo 5.docx` | Sin observaciones a fichas del Grupo 2; reflexiones sobre trazabilidad y redacción. |

## 2. Observaciones sobre fichas y criterios del Grupo 2

| # | Sistema / Ítem | Observación recibida (fuente) | Decisión y ajuste aplicado | Estado |
|---|---|---|---|---|
| C1 | AF — Tipo de despacho | DABS aplica despacho administrativo sin optimización económica ni *unit commitment* competitivo y gestiona déficits de 322–600 MW mediante racionamiento (*load shedding*) (Mesa 1). | Se mantiene «Despacho centralizado» (D12). El fundamento (E12) ya documenta la fricción: despacho administrativo sin *unit commitment*, déficit de 322,6 MW (nov. 2025) y hasta ~600 MW en picos, balanceado por racionamiento. Se lleva a la Sección 2 como fricción (despacho administrativo sin orden de mérito económico). | Confirmado |
| C2 | LK-1 — Integración, Existencia y Categoría | Sri Lanka opera con comprador único; «la legislación de marzo de 2024» establece separación de actividades y el objetivo de un mercado mayorista hacia 2029; algunas islas menores operan con microrredes aisladas (Mesa 1). | Sin cambio de clasificación. La ficha LK-1 registra Separación de actividades (D162), Existencia «No» (D164) y categoría «Separación de actividades con IPP o licitaciones», con el NSO como comprador único. Las islas de Jaffna tienen ficha propia (LK-2). **Discrepancia de fecha:** la ficha cita la Ley 36/2024 del 27-06-2024 (Parlamento de Sri Lanka), con fecha designada 09-03-2026 y plazo a marzo de 2029 (E164, E173); la nota de la mesa no cita fuente para «marzo de 2024». Se conserva la fecha de la fuente primaria. | Confirmado |
| C3 | LK-1 y LK-2 — Configuración nodal | La afirmación habla de distribuidoras y precios a clientes: «se mezclan precios de cliente y de mercado, por lo que se pueden estar mezclando conceptos» (Mesa 2). | **No aplicado.** La respuesta sigue siendo «Uninodal» (D168, K168) con Existencia «No», contra el criterio del Grupo 2 (sin mercado operativo → «No aplica»). El fundamento (E168) sigue mezclando la tarifa en bloque por distribuidora con la tarifa al cliente final. Propuesta: cambiar a «No aplica» y separar en el fundamento la tarifa mayorista regulada (en bloque) de la tarifa minorista uniforme. | Pendiente (Patricio) |
| C4 | IN — Agregadores | «Si no está claro, hay que decir S/I, ya que no encontraron algo que diga que no» (Mesa 3). | **No aplicado.** D83 sigue en «No» y la fuente (F83) es «Sin fuente específica: inferido de la revisión del marco de la CERC». Propuesta: registrar «Sin información» con nota aclaratoria, o mantener «No» citando una fuente que acredite la ausencia de la figura. | Pendiente (José) |
| C5 | Transversal — Configuración nodal sin mercado | «No basta indicar "sin precio spot oficial" para clasificar un sistema como nodal o multinodal» (Mesa 1; discutido sobre China en Mesa 3). | Criterio del Grupo 2: con Existencia = «No», Configuración nodal = «No aplica», y la tarifa administrativa (estampa postal) se describe en el fundamento. Aplicado en AF (D14), BD (D36) y en las cuatro fichas de PK (D146, K146, R146, Y146). Falta LK-1 y LK-2 (ver C3). | Aplicado en 6 de 8 fichas |
| C6 | Transversal — Brechas de datos | «Cuando no existe información oficial suficiente, corresponde declarar la brecha de datos y evitar asignar categorías no fundamentadas» (Mesa 1; coincide con la minuta docente, §2.4). | Criterio adoptado: «Sin información» con nota aclaratoria, sin completar vacíos por inferencia (CLAUDE.md §3.2). Hoy ninguna respuesta cerrada del Grupo 2 usa «Sin información»; el único caso señalado es C4. Se revisará al completar Bután, Maldivas y Nepal. | Por verificar al completar BT/MV/NP |
| C7 | Transversal — Redacción para terceros | La redacción debe ser autocontenida y comprensible para revisores que no conocen el país (Mesa 1); «no poner tantos porcentajes en las fichas y ponerse en el lugar de un tercero» (Mesa 5). | Las fichas del Excel no se reescriben para el informe (el Excel es la fuente única). Propuesta: en el cuerpo del informe, síntesis comparativa por dimensión; fichas íntegras en `longtable` (generadas por script), en el cuerpo o en anexo. | Por decidir |
| C8 | Transversal — Trazabilidad afirmación ↔ celda | «Se nos dificultó encontrar la casilla del Excel a la que correspondía la afirmación en dos de los tres casos» (Mesa 5). | En el repositorio, cada ítem de `grupo2_fichas.json` guarda su ficha (`ficha_id`) y las celdas de Respuesta, Detalle y Fuente. `validacion_integridad.md` informa los hallazgos por celda. | Aplicado (repositorio) |

## 3. Directrices de la reunión docente (minuta)

No provienen de la revisión entre grupos, pero condicionan las mismas fichas y se verifican aquí con el mismo criterio.

| # | Directriz (minuta) | Verificación en el Excel | Estado |
|---|---|---|---|
| D1 | Clasificar según la operación *de facto* a 2026; el marco *de jure* va como contexto. | AF: la Ley N.º 19/2016 aparece como *de jure* no ejecutada (E8, E15). PK-1: el CTBCM se trata como norma vigente sin operación efectiva (E142). BD: la apertura minorista *de jure* aún no es efectiva (E37). | Aplicado en AF, BD y PK |
| D2 | En países federales grandes (India), fichas separadas cuando haya diferencias sustantivas entre estados. | India tiene una sola ficha (G2-IN-1), sin nombre de sistema (D70) ni alcance geográfico (D71). | Pendiente (José) |
| D3 | Síntesis de India en inglés para la validación externa (Atul Sagade), con al menos una semana de margen. | No hay registro en el repositorio. | Por confirmar |
| D4 | Islas pequeñas: integración vertical (estatal o privada, eventualmente con IPP); si falta evidencia, «Sin información» con nota. | Sri Lanka: islas de Jaffna en ficha propia (LK-2), con clasificación respaldada en la PUCSL (2026). Maldivas: bloque vacío. | LK aplicado; MV pendiente |
| D5 | Afganistán: frase breve, con referencia, sobre los esquemas de desintegración discutidos antes de 2021. | E8: «De jure: Ley N.º 19/2016 preveía separación funcional, pero nunca se ejecutó». E19 menciona la Ley N.º 19/2016 y los reguladores AERA/ESRA «sin consolidarse». | Aplicado |
| D6 | Interconexiones en obra o en renegociación (CASA-1000) no cambian Integración regional (= «No») y se destacan en Tendencias, barreras y oportunidades. | AF: D18 = «No» y CASA-1000 figura en las oportunidades (E20). LK-1: D172 = «No» y la interconexión con India figura en las oportunidades (D174). PK-1: D150 = «No» y CASA-1000 se describe en Integración regional (E150), pero **no** en Tendencias (E152). | AF y LK aplicados; PK-1 pendiente (Nicolás) |

## 4. Aportes de otras zonas útiles para las Secciones 2 y 5

No son correcciones a fichas del Grupo 2. Se registran porque respaldan fricciones taxonómicas con casos de otras regiones.

| Tema | Aporte de las mesas | Relación con el Grupo 2 |
|---|---|---|
| Categoría zonal | Japón: «la categoría zonal / áreas de influencia común describe mejor su configuración que una taxonomía binaria nodal/multinodal» (Mesa 1). | India registra «Multinodal» en sentido zonal (*market splitting* entre áreas de oferta, D80). Fricción 01 §4.2. |
| Precio uniforme con separación por congestión | Portugal (MIBEL): zona de oferta única, con separación de precios si se congestiona la interconexión; la mesa lo consideró «uninodal desde la perspectiva de Portugal» (Mesas 1 y 5). | Criterio divergente respecto de India, que ante el mismo mecanismo registra «Multinodal». Insumo para la Sección 5. |
| Umbral de propiedad «Mixta» | Brunéi: generación, transmisión y distribución estatales con un PPA solar privado (2025); la mesa lo discutió como mixta (Mesas 3 y 5). | Mismo dilema que en Gilgit-Baltistán (concesión PPP en Hunza). Fricción 01 §4.5. |
| Patrones regionales | Aparición de IPP en países de distintas regiones (Mesa 2); fragmentación territorial y sistemas aislados (Mesa 2); interconexiones frenadas por motivos políticos o bélicos (Mesa 2); pocos países con figura de agregador (Mesa 3); brecha entre teoría y práctica en precios zonales (Mesa 1). | Contraste para el análisis regional (IPP en AF, BD, PK; redes aisladas en AF, PK-4 y LK-2; CASA-1000) y para la síntesis global. |

## 5. Pendientes por responsable

| Responsable | Pendiente | Referencia |
|---|---|---|
| Nicolás (AF, BD, PK) | Incorporar CASA-1000 en Tendencias, barreras y oportunidades de PK-1 (E152). | D6 |
| Patricio (LK, MV) | Configuración nodal «Uninodal» → «No aplica» y separar tarifa en bloque de tarifa minorista (D168, K168). | C3, C5 |
| José (IN, BT, NP) | Agregadores: «Sin información» o fuente que acredite «No» (D83/F83); nombre y alcance del sistema (D70, D71); evaluar desglose por estado. | C4, D2 |
| José (BT, NP) y Patricio (MV) | Completar las fichas vacías y aplicar el criterio de brechas de datos (C6) y, en Maldivas, el de islas pequeñas (D4). | C6, D4 |
| Grupo | Decidir el formato de presentación de las fichas en el informe; confirmar el estado de la validación externa de India. | C7, D3 |
