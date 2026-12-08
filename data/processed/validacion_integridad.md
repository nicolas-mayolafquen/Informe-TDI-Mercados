# Validación de integridad — Excel maestro EL7018

- **Archivo:** `data/raw/Fichas_TI_EL7018_consolidado.xlsx`
- **SHA-256:** `dcf1adc79bfe620722990748c2006a37f280188407e9c13e4d9865ce620dae1c`
- **Generado:** 2026-12-08 13:43 con `scripts/extract_excel.py` (openpyxl 3.1.5)
- **Fecha de corte de la clasificación:** 2026-11

## 0. Resumen

| Severidad | Hallazgos (Grupo 2) |
|---|---|
| ERROR | 7 |
| ADVERTENCIA | 3 |
| INFO | 2 |

Criterio de severidad: **ERROR** = rompe una regla del contrato o del criterio del Grupo 2 (respuesta vacía o fuera de lista, metadato o ficha faltante, ISO no alfa-2, incoherencia Existencia/Nodal); **ADVERTENCIA** = afecta la trazabilidad (detalle o fuente vacíos, fuente sin URL, copias, celdas sueltas); **INFO** = observación analítica para la Sección 2.

**Hallazgos principales**

- Grupo 2: 12 bloques de ficha detectados → 8 completas, 1 parciales y 3 vacías.
- Países con el bloque de ficha vacío en el Excel: Bután (A51), Maldivas (A95), Nepal (A117).
- Fichas parciales: G2-IN-1 (ver §3).
- Respuestas cerradas fuera de lista: 0.
- Incoherencias Existencia = «No» ∧ Configuración nodal ≠ «No aplica»: 2 (G2-LK-1, G2-LK-2).
- Códigos de país no alfa-2 o inconsistentes: 0.
- URLs únicas citadas en las fichas del Grupo 2: 208.

## 1. Estructura del libro

| Hoja | Estado | Bloques de ficha | Con contenido | Vacíos |
|---|---|---|---|---|
| Ficha por sistema (base) | visible | — | — | — |
| Categorías mayoristas | visible | — | — | — |
| Grupo 1 | visible | 10 | 10 | 0 |
| Grupo 2 | visible | 12 | 9 | 3 |
| Grupo 3 | visible | 2 | 2 | 0 |
| Grupo 4 | visible | 24 | 3 | 21 |
| Grupo 5 | visible | 6 | 6 | 0 |
| Grupo 6 | visible | 9 | 9 | 0 |
| Hoja 15 | visible | — | — | — |
| Grupo 7 | visible | 6 | 6 | 0 |
| Grupo 8 | visible | 8 | 6 | 2 |
| Grupo 9 | visible | 16 | 16 | 0 |
| Grupo 10 | visible | 9 | 9 | 0 |
| Grupo 11 | visible | 5 | 4 | 1 |
| Grupo 12 | visible | 1 | 1 | 0 |
| Grupo 13 | visible | 1 | 1 | 0 |
| Grupo 14 | visible | 1 | 1 | 0 |

**Estructura observada** (debe coincidir con `docs/context/04_pipeline_datos_excel.md` §1; si no, actualizar ese documento):

- Hoja «Categorías mayoristas»: visible; categorías leídas de 'Categorías mayoristas'!$A$5:$A$13.
- Hojas con fichas dispuestas lado a lado: «Grupo 2», «Grupo 6», «Grupo 7», «Grupo 10».
- En «Grupo 2», subsistemas lado a lado: Pakistán: 4 fichas (columnas A, H, O, V); Sri Lanka: 2 fichas (columnas A, H).
- En «Grupo 2», distancia entre filas de cabecera: [22] (esperado: [22]).

## 2. Listas cerradas leídas del Excel

| # | Ítem | Opciones válidas | Origen | ¿Coincide con docs/context/01? |
|---|---|---|---|---|
| 1 | Integración de actividades | Integración vertical; Separación parcial; Separación de actividades; Sin información | Ficha por sistema (base)!D8 — validación de datos (lista literal) | sí |
| 2 | Estructura de propiedad | Pública; Privada; Mixta; Sin información | Ficha por sistema (base)!D9 — validación de datos (lista literal) | sí |
| 3 | Existencia del mercado | Sí; No; Sin información | Ficha por sistema (base)!D10 — validación de datos (lista literal) | sí |
| 4 | Categoría mayorista | Monopolio verticalmente integrado; Empresa integrada con IPP; Separación de actividades con IPP o licitaciones; Pool obligatorio basado en costos auditados; Pool obligatorio basado en ofertas; Pool voluntario por ofertas con contratos bilaterales físicos; Contratos bilaterales físicos con bolsa de energía; Múltiples mecanismos mayoristas; Sin información | Ficha por sistema (base)!D11 — rango con nombre CategoriasMayoristas → 'Categorías mayoristas'!$A$5:$A$13 | sí |
| 5 | Tipo de despacho | Despacho centralizado; Autodespacho; Coexistencia de ambos; Sin información; No aplica | Ficha por sistema (base)!D12 — validación de datos (lista literal) | sí |
| 7 | Configuración nodal | Uninodal; Multinodal; Sin información; No aplica | Ficha por sistema (base)!D14 — validación de datos (lista literal) | sí |
| 8 | Existencia y apertura | Suministro cautivo; Apertura parcial; Apertura plena; Sin información | Ficha por sistema (base)!D15 — validación de datos (lista literal) | sí |
| 9 | Comercializadores | Sí; No; Sin información | Ficha por sistema (base)!D16:D18 — validación de datos (lista literal) | sí |
| 10 | Agregadores | Sí; No; Sin información | Ficha por sistema (base)!D16:D18 — validación de datos (lista literal) | sí |
| 11 | Participación en mercados | Sí; No; Sin información | Ficha por sistema (base)!D16:D18 — validación de datos (lista literal) | sí |

Ítems de respuesta abierta (no se validan contra lista): 6. Instrumentos de cobertura, 12. Evolución del sistema, 13. Tendencias, barreras y oportunidades.

## 3. Grupo 2 — inventario de fichas

| Ficha | País | Código (Excel) | Sistema o subsistema | Celda ancla | Estado | Resp. vacías | Detalles vacíos | Fuentes vacías | Fuentes sin URL | URLs únicas |
|---|---|---|---|---|---|---|---|---|---|---|
| G2-AF-1 | Afganistán | AF | Sistema Eléctrico Nacional de Afganistán (operado por Da Afghanistan … | A7 | completa | 0 | 0 | 0 | 0 | 34 |
| G2-BD-1 | Bangladés | BD | Sistema Eléctrico Nacional Interconectado de Bangladés (National Grid) | A29 | completa | 0 | 0 | 0 | 0 | 32 |
| G2-BT-1 | Bután | — | — | A51 | vacía | 13 | 13 | 13 | 0 | 0 |
| G2-IN-1 | India | IN | — | A73 | parcial | 0 | 0 | 0 | 1 | 23 |
| G2-MV-1 | Maldivas | — | — | A95 | vacía | 13 | 13 | 13 | 0 | 0 |
| G2-NP-1 | Nepal | — | — | A117 | vacía | 13 | 13 | 13 | 0 | 0 |
| G2-PK-1 | Pakistán | PK | Sistema Nacional Interconectado (Red Nacional NGC / ISMO / CPPA-G — 1… | A139 | completa | 0 | 0 | 0 | 0 | 33 |
| G2-PK-2 | Pakistán | PK | Sistema Eléctrico de K-Electric Limited (Concesión de Karachi y áreas… | H139 | completa | 0 | 0 | 0 | 0 | 18 |
| G2-PK-3 | Pakistán | PK | Sistema Eléctrico de Azad Jammu y Cachemira (AJK Electricity Departme… | O139 | completa | 0 | 0 | 0 | 0 | 16 |
| G2-PK-4 | Pakistán | PK | Sistemas Eléctricos Aislados de Gilgit-Baltistán (WPD GB y concesión … | V139 | completa | 0 | 0 | 0 | 0 | 10 |
| G2-LK-1 | Sri Lanka | LK | LKA-1 · Sistema interconectado nacional (red principal operada por el… | A161 | completa | 0 | 0 | 0 | 0 | 26 |
| G2-LK-2 | Sri Lanka | LK | LKA-2 · Sistemas aislados de las islas de Jaffna: Delft (Neduntheevu)… | H161 | completa | 0 | 0 | 0 | 0 | 16 |

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ERROR | G2-BT-1 (Bután) | A51 | Ficha sin completar: el bloque «Bután» tiene las 13 filas de Respuesta, Detalle y Fuente vacías. |
| ERROR | G2-IN-1 (India) | D70 | Metadato vacío: «Nombre del sistema o subsistema». |
| ERROR | G2-IN-1 (India) | D71 | Metadato vacío: «Alcance geográfico». |
| ERROR | G2-MV-1 (Maldivas) | A95 | Ficha sin completar: el bloque «Maldivas» tiene las 13 filas de Respuesta, Detalle y Fuente vacías. |
| ERROR | G2-NP-1 (Nepal) | A117 | Ficha sin completar: el bloque «Nepal» tiene las 13 filas de Respuesta, Detalle y Fuente vacías. |

## 4. Grupo 2 — respuestas cerradas fuera de lista

Comparación exacta (sensible a mayúsculas, tildes y espacios internos) contra las listas de la §2.

Sin hallazgos.

## 5. Grupo 2 — celdas vacías en Respuesta, Detalle o Fuente

Solo fichas con contenido; las fichas vacías se informan una vez en la §3.

Sin hallazgos.

## 6. Grupo 2 — códigos ISO 3166-1 alfa-2

Se compara el código escrito con el alfa-2 del país (AF, BD, BT, IN, LK, MV, NP, PK).

Sin hallazgos.

## 7. Grupo 2 — coherencia Existencia del mercado / Configuración nodal

Regla del contrato: si Existencia del mercado = «No», Configuración nodal debe ser «No aplica» (criterio del Grupo 2, 01 §4.2).

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ERROR | G2-LK-1 (Sri Lanka) | D168 | Existencia del mercado = «No» y Configuración nodal = «Uninodal» (criterio del Grupo 2: «No aplica» sin mercado operativo). |
| ERROR | G2-LK-2 (Sri Lanka) | K168 | Existencia del mercado = «No» y Configuración nodal = «Uninodal» (criterio del Grupo 2: «No aplica» sin mercado operativo). |

## 8. Grupo 2 — observaciones de coherencia (informativas)

Reglas adicionales que no forman parte del contrato; sirven como insumo para las fricciones de la Sección 2.

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| INFO | G2-IN-1 (India) | D80 | Configuración «Multinodal»: revisar en el detalle si es nodal o zonal (la lista no tiene «Zonal», 01 §4.2). |
| INFO | G2-PK-3 (Pakistán) | R143 | Integración = «Separación parcial» con categoría integrada «Monopolio verticalmente integrado» (asimetría integración/categoría, 01 §4.3). |

## 9. Grupo 2 — otras anomalías

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ADVERTENCIA | G2-IN-1 (India) | F83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido de la revisión del marco de la CERC»). |
| ADVERTENCIA | G2-LK-1 (Sri Lanka) | B158 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |
| ADVERTENCIA | G2-LK-2 (Sri Lanka) | I158 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |

## 10. Base global (hojas Grupo 1 a Grupo 14)

Cobertura medida contra la lista de países asignada a cada grupo en el enunciado (p. 4). «Con contenido» = fichas completas + parciales; los bloques vacíos (plantillas sin llenar) se omiten del resumen.

| Grupo | Zona (etiqueta) | Bloques | Completas | Parciales | Vacíos | Países con ficha / asignados | Códigos alfa-2 / alfa-3 / otro | Fuera de lista |
|---|---|---|---|---|---|---|---|---|
| 1 | Asia oriental | 10 | 10 | 0 | 0 | 3 / 3 | 10 / 0 / 0 | 0 |
| 2 | Asia meridional | 12 | 8 | 1 | 3 | 5 / 8 | 9 / 0 / 0 | 0 |
| 3 | Sudeste asiático | 2 | 1 | 1 | 0 | 2 / 11 | 2 / 0 / 0 | 0 |
| 4 | Asia central y Medio Oriente | 24 | 1 | 2 | 21 | 2 / 24 | 1 / 0 / 2 | 0 |
| 5 | Oceanía, Japón y Mongolia | 6 | 6 | 0 | 0 | 4 / 4 | 4 / 2 / 0 | 2 |
| 6 | Pacífico insular | 9 | 9 | 0 | 0 | 7 / 12 | 6 / 3 / 0 | 0 |
| 7 | Europa occidental y nórdica | 6 | 4 | 2 | 0 | 6 / 16 | 6 / 0 / 0 | 0 |
| 8 | Europa meridional | 8 | 5 | 1 | 2 | 6 / 8 | 6 / 0 / 0 | 0 |
| 9 | Europa central y oriental | 16 | 15 | 1 | 0 | 16 / 20 | 15 / 1 / 0 | 0 |
| 10 | África del Norte y Sahel | 9 | 4 | 5 | 0 | 9 / 16 | 5 / 2 / 2 | 0 |
| 11 | África occidental y central | 5 | 4 | 0 | 1 | 4 / 20 | 4 / 0 / 0 | 0 |
| 12 | África oriental y austral | 1 | 0 | 1 | 0 | 1 / 18 | 1 / 0 / 0 | 0 |
| 13 | Norteamérica y Caribe | 1 | 1 | 0 | 0 | 1 / 23 | 1 / 0 / 0 | 0 |
| 14 | América del Sur | 1 | 1 | 0 | 0 | 1 / 12 | 1 / 0 / 0 | 0 |

Total de fichas con contenido en la base: **83**.

<details><summary>Respuestas fuera de lista en otros grupos (2)</summary>

| Grupo | Celda | Ítem | Valor |
|---|---|---|---|
| 5 | D89 | existencia_mercado | Sí, como arreglo mayorista regulado |
| 5 | D110 | categoria_mayorista | Mercado de energía de corto plazo con contratos financieros complementarios |

</details>

Hojas que no son de grupo ni de referencia: «Hoja 15» (0 celdas con contenido).
