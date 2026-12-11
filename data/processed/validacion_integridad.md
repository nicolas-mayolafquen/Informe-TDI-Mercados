# Validación de integridad — Excel maestro EL7018

- **Archivo:** `data/raw/Fichas_TI_EL7018_consolidado.xlsx`
- **SHA-256:** `ddef54af09fac7ec8506b3280d74670946986f9fe4d265e5d7987d0b15cbc558`
- **Generado:** 2026-12-10 22:41 con `scripts/extract_excel.py` (openpyxl 3.1.5)
- **Fecha de corte de la clasificación:** 2026-11

## 0. Resumen

| Severidad | Hallazgos (Grupo 2) |
|---|---|
| ERROR | 23 |
| ADVERTENCIA | 30 |
| INFO | 2 |

Criterio de severidad: **ERROR** = rompe una regla del contrato o del criterio del Grupo 2 (respuesta vacía o fuera de lista, metadato o ficha faltante, ISO no alfa-2, incoherencia Existencia/Nodal); **ADVERTENCIA** = afecta la trazabilidad (detalle o fuente vacíos, fuente sin URL, copias, celdas sueltas); **INFO** = observación analítica para la Sección 2.

**Hallazgos principales**

- Grupo 2: 17 bloques de ficha detectados → 14 completas, 3 parciales y 0 vacías.
- Fichas parciales: G2-BT-1, G2-IN-1, G2-NP-1 (ver §3).
- Respuestas cerradas fuera de lista: 0.
- Incoherencias Existencia = «No» ∧ Configuración nodal ≠ «No aplica»: 0.
- Códigos de país no alfa-2 o inconsistentes: 0.
- URLs únicas citadas en las fichas del Grupo 2: 433.

## 1. Estructura del libro

| Hoja | Estado | Bloques de ficha | Con contenido | Vacíos |
|---|---|---|---|---|
| Ficha por sistema (base) | visible | — | — | — |
| Categorías mayoristas | visible | — | — | — |
| Grupo 1 | visible | 9 | 9 | 0 |
| Grupo 2 | visible | 17 | 17 | 0 |
| Grupo 3 | visible | 2 | 2 | 0 |
| Grupo 4 | visible | 28 | 28 | 0 |
| Grupo 5 | visible | 6 | 6 | 0 |
| Hoja 15 | visible | — | — | — |
| Grupo 7 | visible | 17 | 17 | 0 |
| Grupo 6 | visible | 14 | 14 | 0 |
| Grupo 8 | visible | 8 | 8 | 0 |
| Grupo 9 | visible | 20 | 20 | 0 |
| Grupo 10 | visible | 32 | 32 | 0 |
| Grupo 11 | visible | 21 | 21 | 0 |
| Grupo 12 | visible | 7 | 7 | 0 |
| Grupo 13 | visible | 28 | 28 | 0 |
| Grupo 14 | visible | 19 | 19 | 0 |

**Estructura observada** (debe coincidir con `docs/context/04_pipeline_datos_excel.md` §1; si no, actualizar ese documento):

- Hoja «Categorías mayoristas»: visible; categorías leídas de 'Categorías mayoristas'!$A$5:$A$13.
- Hojas con fichas dispuestas lado a lado: «Grupo 2», «Grupo 4», «Grupo 7», «Grupo 6», «Grupo 10».
- En «Grupo 2», subsistemas lado a lado: Pakistán: 4 fichas (columnas A, H, O, V); Sri Lanka: 2 fichas (columnas A, H); Maldivas: 6 fichas (columnas A, H, O, V, AC, AK).
- En «Grupo 2», distancia entre filas de cabecera: [20, 22, 23] (esperado: [22]).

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
| G2-BT-1 | Bután | — | — | A51 | parcial | 12 | 13 | 13 | 0 | 0 |
| G2-IN-1 | India | IN | — | A73 | parcial | 0 | 0 | 0 | 1 | 23 |
| G2-NP-1 | Nepal | NP | Sistema eléctrico integrado de Nepal (INPS), operado por NEA | A96 | parcial | 5 | 0 | 0 | 1 | 9 |
| G2-PK-1 | Pakistán | PK | Sistema Nacional Interconectado (Red Nacional NGC / ISMO / CPPA-G — 1… | A118 | completa | 0 | 0 | 0 | 0 | 33 |
| G2-PK-2 | Pakistán | PK | Sistema Eléctrico de K-Electric Limited (Concesión de Karachi y áreas… | H118 | completa | 0 | 0 | 0 | 0 | 18 |
| G2-PK-3 | Pakistán | PK | Sistema Eléctrico de Azad Jammu y Cachemira (AJK Electricity Departme… | O118 | completa | 0 | 0 | 0 | 0 | 16 |
| G2-PK-4 | Pakistán | PK | Sistemas Eléctricos Aislados de Gilgit-Baltistán (WPD GB y concesión … | V118 | completa | 0 | 0 | 0 | 0 | 10 |
| G2-LK-1 | Sri Lanka | LK | LKA-1 · Sistema interconectado nacional (red principal operada por el… | A140 | completa | 0 | 0 | 0 | 0 | 41 |
| G2-LK-2 | Sri Lanka | LK | LKA-2 · Sistemas aislados de las islas de Jaffna: Delft (Neduntheevu)… | H140 | completa | 0 | 0 | 0 | 0 | 32 |
| G2-MV-1 | Maldivas | MV | Red interconectada del Gran Malé (Malé – Hulhumalé – Hulhulé / aeropu… | A160 | completa | 0 | 0 | 0 | 0 | 43 |
| G2-MV-2 | Maldivas | MV | Redes insulares aisladas atendidas por STELCO sin IPP en operación co… | H160 | completa | 0 | 0 | 0 | 0 | 44 |
| G2-MV-3 | Maldivas | MV | Red insular de B. Eydhafushi (STELCO con IPP solar Mega First en oper… | O160 | completa | 0 | 0 | 0 | 0 | 30 |
| G2-MV-4 | Maldivas | MV | Red insular de R. Dhuvaafaru (MWSC — modelo de servicios integrados) | V160 | completa | 0 | 0 | 0 | 0 | 25 |
| G2-MV-5 | Maldivas | MV | Red insular de ADh. Maamigili (Villa Hakatha Pvt Ltd — servicio públi… | AC160 | completa | 0 | 0 | 0 | 0 | 20 |
| G2-MV-6 | Maldivas | MV | Resorts turísticos privados con autogeneración propia | AK160 | completa | 0 | 0 | 0 | 0 | 23 |

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ERROR | G2-BT-1 (Bután) | B48 | Metadato vacío: «País». |
| ERROR | G2-BT-1 (Bután) | B49 | Metadato vacío: «Código país». |
| ERROR | G2-BT-1 (Bután) | D48 | Metadato vacío: «Nombre del sistema o subsistema». |
| ERROR | G2-BT-1 (Bután) | D49 | Metadato vacío: «Alcance geográfico». |
| ERROR | G2-IN-1 (India) | D70 | Metadato vacío: «Nombre del sistema o subsistema». |
| ERROR | G2-IN-1 (India) | D71 | Metadato vacío: «Alcance geográfico». |

## 4. Grupo 2 — respuestas cerradas fuera de lista

Comparación exacta (sensible a mayúsculas, tildes y espacios internos) contra las listas de la §2.

Sin hallazgos.

## 5. Grupo 2 — celdas vacías en Respuesta, Detalle o Fuente

Solo fichas con contenido; las fichas vacías se informan una vez en la §3.

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ERROR | G2-BT-1 (Bután) | D53 | Respuesta vacía en «Estructura de propiedad». |
| ERROR | G2-BT-1 (Bután) | D54 | Respuesta vacía en «Existencia del mercado». |
| ERROR | G2-BT-1 (Bután) | D55 | Respuesta vacía en «Categoría mayorista». |
| ERROR | G2-BT-1 (Bután) | D56 | Respuesta vacía en «Tipo de despacho». |
| ERROR | G2-BT-1 (Bután) | D57 | Respuesta vacía en «Instrumentos de cobertura». |
| ERROR | G2-BT-1 (Bután) | D58 | Respuesta vacía en «Configuración nodal». |
| ERROR | G2-BT-1 (Bután) | D59 | Respuesta vacía en «Existencia y apertura». |
| ERROR | G2-BT-1 (Bután) | D60 | Respuesta vacía en «Comercializadores». |
| ERROR | G2-BT-1 (Bután) | D61 | Respuesta vacía en «Agregadores». |
| ERROR | G2-BT-1 (Bután) | D62 | Respuesta vacía en «Participación en mercados». |
| ERROR | G2-BT-1 (Bután) | D63 | Respuesta vacía en «Evolución del sistema». |
| ERROR | G2-BT-1 (Bután) | D64 | Respuesta vacía en «Tendencias, barreras y oportunidades». |
| ERROR | G2-NP-1 (Nepal) | D103 | Respuesta vacía en «Configuración nodal». |
| ERROR | G2-NP-1 (Nepal) | D104 | Respuesta vacía en «Existencia y apertura». |
| ERROR | G2-NP-1 (Nepal) | D105 | Respuesta vacía en «Comercializadores». |
| ERROR | G2-NP-1 (Nepal) | D106 | Respuesta vacía en «Agregadores». |
| ERROR | G2-NP-1 (Nepal) | D107 | Respuesta vacía en «Participación en mercados». |
| ADVERTENCIA | G2-BT-1 (Bután) | E52 | Detalle o fundamento vacío en «Integración de actividades». |
| ADVERTENCIA | G2-BT-1 (Bután) | F52 | Fuente o enlace vacío en «Integración de actividades». |
| ADVERTENCIA | G2-BT-1 (Bután) | E53 | Detalle o fundamento vacío en «Estructura de propiedad». |
| ADVERTENCIA | G2-BT-1 (Bután) | F53 | Fuente o enlace vacío en «Estructura de propiedad». |
| ADVERTENCIA | G2-BT-1 (Bután) | E54 | Detalle o fundamento vacío en «Existencia del mercado». |
| ADVERTENCIA | G2-BT-1 (Bután) | F54 | Fuente o enlace vacío en «Existencia del mercado». |
| ADVERTENCIA | G2-BT-1 (Bután) | E55 | Detalle o fundamento vacío en «Categoría mayorista». |
| ADVERTENCIA | G2-BT-1 (Bután) | F55 | Fuente o enlace vacío en «Categoría mayorista». |
| ADVERTENCIA | G2-BT-1 (Bután) | E56 | Detalle o fundamento vacío en «Tipo de despacho». |
| ADVERTENCIA | G2-BT-1 (Bután) | F56 | Fuente o enlace vacío en «Tipo de despacho». |
| ADVERTENCIA | G2-BT-1 (Bután) | E57 | Detalle o fundamento vacío en «Instrumentos de cobertura». |
| ADVERTENCIA | G2-BT-1 (Bután) | F57 | Fuente o enlace vacío en «Instrumentos de cobertura». |
| ADVERTENCIA | G2-BT-1 (Bután) | E58 | Detalle o fundamento vacío en «Configuración nodal». |
| ADVERTENCIA | G2-BT-1 (Bután) | F58 | Fuente o enlace vacío en «Configuración nodal». |
| ADVERTENCIA | G2-BT-1 (Bután) | E59 | Detalle o fundamento vacío en «Existencia y apertura». |
| ADVERTENCIA | G2-BT-1 (Bután) | F59 | Fuente o enlace vacío en «Existencia y apertura». |
| ADVERTENCIA | G2-BT-1 (Bután) | E60 | Detalle o fundamento vacío en «Comercializadores». |
| ADVERTENCIA | G2-BT-1 (Bután) | F60 | Fuente o enlace vacío en «Comercializadores». |
| ADVERTENCIA | G2-BT-1 (Bután) | E61 | Detalle o fundamento vacío en «Agregadores». |
| ADVERTENCIA | G2-BT-1 (Bután) | F61 | Fuente o enlace vacío en «Agregadores». |
| ADVERTENCIA | G2-BT-1 (Bután) | E62 | Detalle o fundamento vacío en «Participación en mercados». |
| ADVERTENCIA | G2-BT-1 (Bután) | F62 | Fuente o enlace vacío en «Participación en mercados». |
| ADVERTENCIA | G2-BT-1 (Bután) | E63 | Detalle o fundamento vacío en «Evolución del sistema». |
| ADVERTENCIA | G2-BT-1 (Bután) | F63 | Fuente o enlace vacío en «Evolución del sistema». |
| ADVERTENCIA | G2-BT-1 (Bután) | E64 | Detalle o fundamento vacío en «Tendencias, barreras y oportunidades». |
| ADVERTENCIA | G2-BT-1 (Bután) | F64 | Fuente o enlace vacío en «Tendencias, barreras y oportunidades». |

## 6. Grupo 2 — códigos ISO 3166-1 alfa-2

Se compara el código escrito con el alfa-2 del país (AF, BD, BT, IN, LK, MV, NP, PK).

Sin hallazgos.

## 7. Grupo 2 — coherencia Existencia del mercado / Configuración nodal

Regla del contrato: si Existencia del mercado = «No», Configuración nodal debe ser «No aplica» (criterio del Grupo 2, 01 §4.2).

Sin hallazgos.

## 8. Grupo 2 — observaciones de coherencia (informativas)

Reglas adicionales que no forman parte del contrato; sirven como insumo para las fricciones de la Sección 2.

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| INFO | G2-IN-1 (India) | D80 | Configuración «Multinodal»: revisar en el detalle si es nodal o zonal (la lista no tiene «Zonal», 01 §4.2). |
| INFO | G2-PK-3 (Pakistán) | R122 | Integración = «Separación parcial» con categoría integrada «Monopolio verticalmente integrado» (asimetría integración/categoría, 01 §4.3). |

## 9. Grupo 2 — otras anomalías

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ADVERTENCIA | G2-IN-1 (India) | F83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido de la revisión del marco de la CERC»). |
| ADVERTENCIA | G2-NP-1 (Nepal) | F106 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la ERC»). |
| ADVERTENCIA | G2-LK-1 (Sri Lanka) | B137 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |
| ADVERTENCIA | G2-LK-2 (Sri Lanka) | I137 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |

## 10. Base global (hojas Grupo 1 a Grupo 14)

Cobertura medida contra la lista de países asignada a cada grupo en el enunciado (p. 4). «Con contenido» = fichas completas + parciales; los bloques vacíos (plantillas sin llenar) se omiten del resumen.

| Grupo | Zona (etiqueta) | Bloques | Completas | Parciales | Vacíos | Países con ficha / asignados | Códigos alfa-2 / alfa-3 / otro | Fuera de lista |
|---|---|---|---|---|---|---|---|---|
| 1 | Asia oriental | 9 | 9 | 0 | 0 | 3 / 3 | 9 / 0 / 0 | 0 |
| 2 | Asia meridional | 17 | 14 | 3 | 0 | 7 / 8 | 16 / 0 / 1 | 0 |
| 3 | Sudeste asiático | 2 | 1 | 1 | 0 | 2 / 11 | 2 / 0 / 0 | 0 |
| 4 | Asia central y Medio Oriente | 28 | 27 | 1 | 0 | 24 / 24 | 28 / 0 / 0 | 0 |
| 5 | Oceanía, Japón y Mongolia | 6 | 6 | 0 | 0 | 4 / 4 | 4 / 2 / 0 | 2 |
| 6 | Pacífico insular | 14 | 12 | 2 | 0 | 12 / 12 | 9 / 5 / 0 | 0 |
| 7 | Europa occidental y nórdica | 17 | 17 | 0 | 0 | 16 / 16 | 16 / 0 / 1 | 0 |
| 8 | Europa meridional | 8 | 6 | 2 | 0 | 8 / 8 | 8 / 0 / 0 | 0 |
| 9 | Europa central y oriental | 20 | 20 | 0 | 0 | 20 / 20 | 20 / 0 / 0 | 0 |
| 10 | África del Norte y Sahel | 32 | 28 | 4 | 0 | 16 / 16 | 32 / 0 / 0 | 1 |
| 11 | África occidental y central | 21 | 21 | 0 | 0 | 20 / 20 | 21 / 0 / 0 | 0 |
| 12 | África oriental y austral | 7 | 0 | 7 | 0 | 6 / 18 | 7 / 0 / 0 | 0 |
| 13 | Norteamérica y Caribe | 28 | 26 | 2 | 0 | 14 / 23 | 27 / 0 / 1 | 56 |
| 14 | América del Sur | 19 | 18 | 1 | 0 | 12 / 12 | 16 / 3 / 0 | 0 |

Total de fichas con contenido en la base: **228**.

Países escritos en fichas que no se pudieron asociar a la zona asignada (revisar nombre o asignación): G12: «Botwana».

Mismo nombre de sistema en países distintos (posible copia entre bloques; insumo para la revisión cruzada):

- Grupo 13: «ercot – electric reliability council of texas» en , Estados Unidos

<details><summary>Respuestas fuera de lista en otros grupos (59)</summary>

| Grupo | Celda | Ítem | Valor |
|---|---|---|---|
| 5 | D89 | existencia_mercado | Sí, como arreglo mayorista regulado |
| 5 | D110 | categoria_mayorista | Mercado de energía de corto plazo con contratos financieros complementarios |
| 10 | K127 | categoria_mayorista | Contratos bilaterales físicos sin bolsa de energía |
| 13 | D52 | integracion_actividades | Integración vertical alta |
| 13 | D53 | estructura_propiedad | Mixta con fuerte predominio público |
| 13 | D59 | apertura_minorista | Sin apertura, suministro cautivo |
| 13 | D62 | integracion_regional | No, intercambio bilateral con México |
| 13 | D79 | configuracion_nodal | Un nodo de referencia con factores de pérdidas nodales |
| 13 | D80 | apertura_minorista | Apertura para grandes usuarios |
| 13 | D83 | integracion_regional | Sí – MER |
| 13 | D99 | configuracion_nodal | Un nodo, precio único |
| 13 | D100 | apertura_minorista | Apertura formal para grandes usuarios |
| 13 | D103 | integracion_regional | Sí – MER |
| 13 | D113 | integracion_actividades | Integración vertical, con separación legal pendiente |
| 13 | D115 | existencia_mercado | Sí (limitado) |
| 13 | D116 | categoria_mayorista | Empresa integrada con IPP (caso ambiguo) |
| 13 | D119 | configuracion_nodal | Un nodo (precio único) |
| 13 | D120 | apertura_minorista | Suministro cautivo (apertura legal no implementada) |
| 13 | D123 | integracion_regional | Sí – MER |
| 13 | D134 | integracion_actividades | Separación de actividades, con control estatal |
| 13 | D135 | estructura_propiedad | Mixta, con control estatal |
| 13 | D136 | existencia_mercado | Sí (formal) |
| 13 | D140 | configuracion_nodal | Un nodo, precio único |
| 13 | D141 | apertura_minorista | Apertura para grandes consumidores |
| 13 | D144 | integracion_regional | Sí – MER |
| 13 | D161 | configuracion_nodal | Un nodo, precio único |
| 13 | D162 | apertura_minorista | Apertura para grandes clientes |
| 13 | D165 | integracion_regional | Sí, MER |
| 13 | D176 | estructura_propiedad | Mixta, con predominio público |
| 13 | D185 | integracion_regional | Sí, MER |
| 13 | D197 | estructura_propiedad | Mixta con predominio estatal |
| 13 | D260 | tipo_despacho | Despacho centralizado con compromiso descentralizado |
| 13 | D262 | configuracion_nodal | Precio único |
| 13 | D263 | apertura_minorista | Apertura total |
| 13 | D265 | agregadores | Limitado |
| 13 | D276 | estructura_propiedad | Mixta con predominio público |
| 13 | D278 | categoria_mayorista | Pool obligatorio basado en ofertas, con contratación centralizada dominante |
| 13 | D281 | configuracion_nodal | Nodal para la oferta, precio único para la demanda no despachable |
| 13 | D282 | apertura_minorista | Apertura formal, uso marginal |
| 13 | D283 | comercializadores | Sí (marginal) |
| 13 | D297 | estructura_propiedad | Mixta con predominio público |
| 13 | D303 | apertura_minorista | Suministro cautivo, con nichos |
| 13 | D304 | comercializadores | No, salvo un nicho en Nova Scotia |
| 13 | D306 | integracion_regional | Integración con mercados de Estados Unidos |
| 13 | D317 | estructura_propiedad | Mixta, con fuerte peso estatal |
| 13 | D322 | configuracion_nodal | Un nodo con precio único |
| 13 | D323 | apertura_minorista | Apertura para usuarios no regulados |
| 13 | D339 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D359 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D378 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D398 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D418 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D437 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D457 | categoria_mayorista | Pool obligatorio basado en ofertas (caso ambiguo) |
| 13 | D474 | integracion_actividades | Integración vertical (caso ambiguo) |
| 13 | D481 | apertura_minorista | Apertura parcial (caso ambiguo) |
| 13 | D494 | integracion_actividades | Integración vertical (caso ambiguo) |
| 13 | D497 | categoria_mayorista | Múltiples mecanismos mayoristas (caso ambiguo) |
| 13 | D557 | categoria_mayorista | Pool obligatorio basado en costos auditados (caso ambiguo) |

</details>

Hojas que no son de grupo ni de referencia: «Hoja 15» (0 celdas con contenido).
