# Validación de integridad — Excel maestro EL7018

- **Archivo:** `data/raw/Fichas_TI_EL7018_consolidado.xlsx`
- **SHA-256:** `d4abd677d7e1a85d3973dfd14f2aa9a87bf7e888b3a9e3d2e06de2e4f9d5f779`
- **Generado:** 2026-12-11 08:14 con `scripts/extract_excel.py` (openpyxl 3.1.5)
- **Fecha de corte de la clasificación:** 2026-11

## 0. Resumen

| Severidad | Hallazgos (Grupo 2) |
|---|---|
| ERROR | 2 |
| ADVERTENCIA | 10 |
| INFO | 9 |

Criterio de severidad: **ERROR** = rompe una regla del contrato o del criterio del Grupo 2 (respuesta vacía o fuera de lista, metadato o ficha faltante, ISO no alfa-2, incoherencia Existencia/Nodal); **ADVERTENCIA** = afecta la trazabilidad (detalle o fuente vacíos, fuente sin URL, copias, celdas sueltas); **INFO** = observación analítica para la Sección 2.

**Hallazgos principales**

- Grupo 2: 21 bloques de ficha detectados → 21 completas, 0 parciales y 0 vacías.
- Respuestas cerradas fuera de lista: 0.
- Incoherencias Existencia = «No» ∧ Configuración nodal ≠ «No aplica»: 0.
- Códigos de país no alfa-2 o inconsistentes: 2.
- URLs únicas citadas en las fichas del Grupo 2: 338.

## 1. Estructura del libro

| Hoja | Estado | Bloques de ficha | Con contenido | Vacíos |
|---|---|---|---|---|
| Ficha por sistema (base) | visible | — | — | — |
| Categorías mayoristas | visible | — | — | — |
| Grupo 1 | visible | 10 | 10 | 0 |
| Grupo 2 | visible | 21 | 21 | 0 |
| Grupo 3 | visible | 13 | 13 | 0 |
| Grupo 4 | visible | 28 | 28 | 0 |
| Grupo 5 | visible | 6 | 6 | 0 |
| Hoja 15 | visible | — | — | — |
| Grupo 6 | visible | 14 | 14 | 0 |
| Grupo 7 | visible | 17 | 17 | 0 |
| Grupo 8 | visible | 9 | 8 | 1 |
| Grupo 9 | visible | 20 | 20 | 0 |
| Grupo 10 | visible | 32 | 32 | 0 |
| Grupo 11 | visible | 21 | 21 | 0 |
| Grupo 12 | visible | 9 | 9 | 0 |
| Grupo 13 | visible | 39 | 39 | 0 |
| Grupo 14 | visible | 19 | 19 | 0 |

**Estructura observada** (debe coincidir con `docs/context/04_pipeline_datos_excel.md` §1; si no, actualizar ese documento):

- Hoja «Categorías mayoristas»: visible; categorías leídas de 'Categorías mayoristas'!$A$5:$A$13.
- Hojas con fichas dispuestas lado a lado: «Grupo 2», «Grupo 4», «Grupo 6», «Grupo 7», «Grupo 10».
- En «Grupo 2», subsistemas lado a lado: India: 6 fichas (columnas A, I, P, W, AD, AK); Pakistán: 4 fichas (columnas A, H, O, V); Sri Lanka: 2 fichas (columnas A, H); Maldivas: 5 fichas (columnas A, H, V, AC, AK).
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
| G2-AF-1 | Afganistán | AF | Sistema Eléctrico Nacional de Afganistán (operado por Da Afghanistan … | A7 | completa | 0 | 0 | 0 | 0 | 31 |
| G2-BD-1 | Bangladés | BD | Sistema Eléctrico Nacional Interconectado de Bangladés (National Grid) | A29 | completa | 0 | 0 | 0 | 0 | 30 |
| G2-BT-1 | Bután | BT | Sistema eléctrico nacional de Bután (DGPC–BPC) | A51 | completa | 0 | 0 | 0 | 1 | 8 |
| G2-IN-1 | India | IN | Sistema eléctrico nacional de India (red sincronizada única, 5 region… | A73 | completa | 0 | 0 | 0 | 1 | 23 |
| G2-IN-2 | India | IN | Estados con generación, transmisión y distribución en empresas estata… | I73 | completa | 0 | 0 | 0 | 1 | 10 |
| G2-IN-3 | India | IN | Estados y UT con distribución privada o mixta, separada de la generac… | P73 | completa | 0 | 0 | 0 | 1 | 12 |
| G2-IN-4 | India | IN | Estados donde una empresa estatal concentra generación y distribución | W73 | completa | 0 | 0 | 0 | 1 | 13 |
| G2-IN-5 | India | IN | Estados y UT donde un departamento de energía del gobierno opera la r… | AD73 | completa | 0 | 0 | 0 | 1 | 11 |
| G2-IN-6 | India | IN | Sistema eléctrico de Lakshadweep (Lakshadweep Electricity Department) | AK73 | completa | 0 | 0 | 0 | 1 | 2 |
| G2-NP-1 | Nepal | NP | Sistema eléctrico integrado de Nepal (INPS), operado por NEA | A96 | completa | 0 | 0 | 0 | 1 | 9 |
| G2-PK-1 | Pakistán | PK | Sistema Nacional Interconectado (Red Nacional NGC / ISMO / CPPA-G — 1… | A118 | completa | 0 | 0 | 0 | 0 | 27 |
| G2-PK-2 | Pakistán | PK | Sistema Eléctrico de K-Electric Limited (Concesión de Karachi y áreas… | H118 | completa | 0 | 0 | 0 | 0 | 16 |
| G2-PK-3 | Pakistán | PK | Sistema Eléctrico de Azad Jammu y Cachemira (AJK Electricity Departme… | O118 | completa | 0 | 0 | 0 | 0 | 13 |
| G2-PK-4 | Pakistán | PK | Sistemas Eléctricos Aislados de Gilgit-Baltistán (WPD GB y concesión … | V118 | completa | 0 | 0 | 0 | 0 | 9 |
| G2-LK-1 | Sri Lanka | LKA | LKA-1 · Sistema interconectado nacional (red principal operada por el… | A140 | completa | 0 | 0 | 0 | 0 | 23 |
| G2-LK-2 | Sri Lanka | LKA | LKA-2 · Sistemas aislados de las islas de Jaffna: Delft (Neduntheevu)… | H140 | completa | 0 | 0 | 0 | 0 | 17 |
| G2-MV-1 | Maldivas | MV | MV-1. Red interconectada del Gran Malé (Malé – Hulhumalé – Hulhulé / … | A160 | completa | 0 | 0 | 0 | 0 | 23 |
| G2-MV-2 | Maldivas | MV | MV-2.Redes insulares aisladas atendidas por STELCO (incluidas las ex-… | H160 | completa | 0 | 0 | 0 | 0 | 23 |
| G2-MV-3 | Maldivas | MV | MV-3. Red insular de R. Dhuvaafaru (MWSC — modelo de servicios integr… | V160 | completa | 0 | 0 | 0 | 0 | 13 |
| G2-MV-4 | Maldivas | MV | MV-4. Red insular de ADh. Maamigili (Villa Hakatha Pvt Ltd — servicio… | AC160 | completa | 0 | 0 | 0 | 0 | 12 |
| G2-MV-5 | Maldivas | MV | MV-5. Resorts turísticos privados con autogeneración propia | AK160 | completa | 0 | 0 | 0 | 0 | 13 |

Sin hallazgos.

## 4. Grupo 2 — respuestas cerradas fuera de lista

Comparación exacta (sensible a mayúsculas, tildes y espacios internos) contra las listas de la §2.

Sin hallazgos.

## 5. Grupo 2 — celdas vacías en Respuesta, Detalle o Fuente

Solo fichas con contenido; las fichas vacías se informan una vez en la §3.

Sin hallazgos.

## 6. Grupo 2 — códigos ISO 3166-1 alfa-2

Se compara el código escrito con el alfa-2 del país (AF, BD, BT, IN, LK, MV, NP, PK).

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ERROR | G2-LK-1 (Sri Lanka) | B138 | Código «LKA» (alfa-3); el Grupo 2 estandariza ISO 3166-1 alfa-2 → «LK». |
| ERROR | G2-LK-2 (Sri Lanka) | I138 | Código «LKA» (alfa-3); el Grupo 2 estandariza ISO 3166-1 alfa-2 → «LK». |

## 7. Grupo 2 — coherencia Existencia del mercado / Configuración nodal

Regla del contrato: si Existencia del mercado = «No», Configuración nodal debe ser «No aplica» (criterio del Grupo 2, 01 §4.2).

Sin hallazgos.

## 8. Grupo 2 — observaciones de coherencia (informativas)

Reglas adicionales que no forman parte del contrato; sirven como insumo para las fricciones de la Sección 2.

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| INFO | G2-BT-1 (Bután) | D55 | Integración = «Separación parcial» con categoría integrada «Monopolio verticalmente integrado» (asimetría integración/categoría, 01 §4.3). |
| INFO | G2-IN-1 (India) | D80 | Configuración «Multinodal»: revisar en el detalle si es nodal o zonal (la lista no tiene «Zonal», 01 §4.2). |
| INFO | G2-IN-2 (India) | L78 | Existencia = «No» con tipo de despacho «Coexistencia de ambos». |
| INFO | G2-IN-3 (India) | S78 | Existencia = «No» con tipo de despacho «Coexistencia de ambos». |
| INFO | G2-IN-4 (India) | Z77 | Integración = «Separación parcial» con categoría integrada «Empresa integrada con IPP» (asimetría integración/categoría, 01 §4.3). |
| INFO | G2-IN-4 (India) | Z78 | Existencia = «No» con tipo de despacho «Coexistencia de ambos». |
| INFO | G2-IN-5 (India) | AG82 | Suministro cautivo con comercializadores = «Sí». |
| INFO | G2-IN-5 (India) | AG78 | Existencia = «No» con tipo de despacho «Coexistencia de ambos». |
| INFO | G2-PK-3 (Pakistán) | R122 | Integración = «Separación parcial» con categoría integrada «Monopolio verticalmente integrado» (asimetría integración/categoría, 01 §4.3). |

## 9. Grupo 2 — otras anomalías

| Severidad | Ficha | Celda | Descripción |
|---|---|---|---|
| ADVERTENCIA | G2-BT-1 (Bután) | F61 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido de la National Energy Policy 2025»). |
| ADVERTENCIA | G2-IN-1 (India) | F83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido de la revisión del marco de la CERC»). |
| ADVERTENCIA | G2-IN-2 (India) | N83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la CERC»). |
| ADVERTENCIA | G2-IN-3 (India) | U83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la CERC»). |
| ADVERTENCIA | G2-IN-4 (India) | AB83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la CERC»). |
| ADVERTENCIA | G2-IN-5 (India) | AI83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la CERC»). |
| ADVERTENCIA | G2-IN-6 (India) | AP83 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido de la orden MYT de JERC»). |
| ADVERTENCIA | G2-NP-1 (Nepal) | F106 | «Agregadores»: la fuente no contiene URL verificable («Sin fuente específica: inferido del marco de la ERC»). |
| ADVERTENCIA | G2-LK-1 (Sri Lanka) | B137 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |
| ADVERTENCIA | G2-LK-2 (Sri Lanka) | I137 | País escrito «SRI LANKA»; se normaliza a «Sri Lanka» en el JSON. |

## 10. Base global (hojas Grupo 1 a Grupo 14)

Cobertura medida contra la lista de países asignada a cada grupo en el enunciado (p. 4). «Con contenido» = fichas completas + parciales; los bloques vacíos (plantillas sin llenar) se omiten del resumen.

| Grupo | Zona (etiqueta) | Bloques | Completas | Parciales | Vacíos | Países con ficha / asignados | Códigos alfa-2 / alfa-3 / otro | Fuera de lista |
|---|---|---|---|---|---|---|---|---|
| 1 | Asia oriental | 10 | 10 | 0 | 0 | 3 / 3 | 10 / 0 / 0 | 4 |
| 2 | Asia meridional | 21 | 21 | 0 | 0 | 8 / 8 | 19 / 2 / 0 | 0 |
| 3 | Sudeste asiático | 13 | 12 | 1 | 0 | 11 / 11 | 13 / 0 / 0 | 0 |
| 4 | Asia central y Medio Oriente | 28 | 27 | 1 | 0 | 24 / 24 | 28 / 0 / 0 | 0 |
| 5 | Oceanía, Japón y Mongolia | 6 | 6 | 0 | 0 | 4 / 4 | 4 / 2 / 0 | 2 |
| 6 | Pacífico insular | 14 | 12 | 2 | 0 | 12 / 12 | 9 / 5 / 0 | 0 |
| 7 | Europa occidental y nórdica | 17 | 17 | 0 | 0 | 16 / 16 | 16 / 0 / 1 | 0 |
| 8 | Europa meridional | 9 | 6 | 2 | 1 | 8 / 8 | 8 / 0 / 0 | 0 |
| 9 | Europa central y oriental | 20 | 20 | 0 | 0 | 20 / 20 | 20 / 0 / 0 | 0 |
| 10 | África del Norte y Sahel | 32 | 28 | 4 | 0 | 16 / 16 | 32 / 0 / 0 | 1 |
| 11 | África occidental y central | 21 | 21 | 0 | 0 | 20 / 20 | 21 / 0 / 0 | 0 |
| 12 | África oriental y austral | 9 | 0 | 9 | 0 | 7 / 18 | 9 / 0 / 0 | 0 |
| 13 | Norteamérica y Caribe | 39 | 37 | 2 | 0 | 23 / 23 | 38 / 0 / 1 | 56 |
| 14 | América del Sur | 19 | 18 | 1 | 0 | 12 / 12 | 16 / 3 / 0 | 0 |

Total de fichas con contenido en la base: **257**.

Países escritos en fichas que no se pudieron asociar a la zona asignada (revisar nombre o asignación): G12: «Botwana»; G12: «Malahui».

Mismo nombre de sistema en países distintos (posible copia entre bloques; insumo para la revisión cruzada):

- Grupo 13: «ercot – electric reliability council of texas» en , Estados Unidos

<details><summary>Respuestas fuera de lista en otros grupos (63)</summary>

| Grupo | Celda | Ítem | Valor |
|---|---|---|---|
| 1 | D106 | categoria_mayorista | Pool obligatorio basado en ofertas con desintegración parcial y generación pred… |
| 1 | D126 | categoria_mayorista | Pool obligatorio basado en ofertas con desintegración parcial y generación pred… |
| 1 | D146 | categoria_mayorista | Pool obligatorio basado en ofertas con desintegración parcial y generación pred… |
| 1 | D166 | categoria_mayorista | Pool obligatorio basado en ofertas con desintegración parcial y generación pred… |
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
