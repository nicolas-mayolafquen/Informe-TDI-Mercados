# Metodología, Taxonomía Común y Fricciones Detectadas

## 1. Marco del proyecto y origen de la taxonomía
- **Curso:** EL7018 – Mercados Internacionales de la Energía (Primavera 2026), Universidad de Chile (Prof. Rodrigo Palma Behnke; Prof. Auxiliar Dasla Pando Flores).
- **Antecedentes conceptuales:** El mapa base inicial proviene de la IEA (2017) y una primera extensión docente para América. En la literatura clásica (William Hogan —modelos *PoolCo/DisCo*—, Daniel Kirschen, bases del Banco Mundial sobre IPPs) no existe una taxonomía global consolidada y reproducible; cubrir esa brecha es el aporte central del artículo colectivo del curso.
- **Trazabilidad:** Cada afirmación relevante en el informe debe poder rastrearse conceptualmente mediante `caso_id → variable_id → valor → evidencia → fuente` con fecha de vigencia explícita (corte general: noviembre de 2026).

## 2. Regla de unidades de análisis (subsistemas)
1. **Regla general:** Dentro de un mismo país, si existen sistemas, mercados, operadores o jurisdicciones con reglas institucionales, propiedad o mecanismos mayoristas sustantivamente diferentes, se levanta una **ficha independiente** por cada subsistema (p. ej., en Pakistán: Red Nacional, K-Electric, AJK y Gilgit-Baltistán; en países federales grandes como India, distinguir el sistema continental interconectado y regímenes diferenciados o insulares según evidencia).
2. **Excepción por fragmentación homogénea:** Cuando existen múltiples redes físicamente aisladas entre sí que comparten exactamente el mismo marco regulatorio e institucional (p. ej., islas/subsistemas asincrónicos en Afganistán o atolones en Maldivas), se agrupan en **una sola ficha**, declarando explícitamente el supuesto de agrupación y las exclusiones (p. ej., microrredes rurales ≤1 MW, SHS, autogeneración detrás del medidor) en *Alcance geográfico*.
3. **Inclusión total:** No se excluyen monopolios verticalmente integrados ni sistemas sin mercado mayorista.

## 3. Esquema exacto de la Ficha Común (7 dimensiones, 13 ítems)
Toda clasificación debe respetar estrictamente las listas cerradas del Excel (`Ficha por sistema (base)` y hoja oculta `Categorías mayoristas`):

| # | Dimensión | Ítem | Opciones cerradas permitidas |
|---|---|---|---|
| 1 | Estructura institucional | Integración de actividades | `Integración vertical`, `Separación parcial`, `Separación de actividades`, `Sin información` |
| 2 | Estructura institucional | Estructura de propiedad | `Pública`, `Privada`, `Mixta`, `Sin información` |
| 3 | Mercado mayorista | Existencia del mercado | `Sí`, `No`, `Sin información` |
| 4 | Mercado mayorista | Categoría mayorista | *(Ver tabla de 9 categorías abajo)* |
| 5 | Mercado mayorista | Tipo de despacho | `Despacho centralizado`, `Autodespacho`, `Coexistencia de ambos`, `Sin información`, `No aplica` |
| 6 | Mercado mayorista | Instrumentos de cobertura | *Respuesta abierta* (PPAs físicos, derivados financieros, capacidad/SSCC) |
| 7 | Representación nodal | Configuración nodal | `Uninodal`, `Multinodal`, `Sin información`, `No aplica` |
| 8 | Mercado minorista | Existencia y apertura | `Suministro cautivo`, `Apertura parcial`, `Apertura plena`, `Sin información` |
| 9 | Mercado minorista | Comercializadores | `Sí`, `No`, `Sin información` |
| 10 | Mercado minorista | Agregadores | `Sí`, `No`, `Sin información` |
| 11 | Integración regional | Participación en mercados | `Sí`, `No`, `Sin información` |
| 12 | Contexto y trayectoria | Evolución del sistema | *Respuesta abierta* (secuencia cronológica de reformas y contexto) |
| 13 | Análisis | Tendencias, barreras y oportunidades | *Respuesta abierta* (multidimensional: económica, técnica, regulatoria, ambiental, social, política) |

### Categorías mayoristas exactas (hoja `Categorías mayoristas`)
1. `Monopolio verticalmente integrado`: empresa integrada abastece sin competencia mayorista ni compras regulares a IPPs.
2. `Empresa integrada con IPP`: empresa integrada compra energía regularmente a productores independientes (IPP).
3. `Separación de actividades con IPP o licitaciones`: hay separación de actividades y compra a IPPs, con o sin licitación, sin competencia mayorista.
4. `Pool obligatorio basado en costos auditados`: liquidación obligatoria en pool con precios basados en costos auditados.
5. `Pool obligatorio basado en ofertas`: liquidación obligatoria en pool con precios formados a partir de ofertas.
6. `Pool voluntario por ofertas con contratos bilaterales físicos`: coexisten contratos físicos y pool voluntario por ofertas que programa unidades participantes.
7. `Contratos bilaterales físicos con bolsa de energía`: agentes pactan entregas bilaterales y se autoprograman; bolsa voluntaria facilita ajustes comerciales.
8. `Múltiples mecanismos mayoristas`: coexisten mecanismos de acceso o liquidación diferenciados que requieren caracterización conjunta.
9. `Sin información`: evidencia insuficiente a la fecha de corte.

## 4. Fricciones taxonómicas y ambigüedades ya identificadas (insumo clave para Sección 2)
Al redactar la Sección 2 (*Análisis de la taxonomía inicialmente propuesta*), documentar y respaldar con casos concretos del Grupo 2 (y contraste con otros grupos) al menos los siguientes hallazgos:
1. **Pérdida de granularidad frente a la matriz mínima original:** La ficha común omitió ítems propios para *Suficiencia/capacidad* y *Servicios complementarios*, y comprimió los niveles de desintegración (contable, funcional, legal, de propiedad) en solo tres opciones.
2. **Dicotomía `Uninodal` / `Multinodal` y casos sin mercado:**
   - Ausencia de la categoría `Zonal` para sistemas con precios por áreas/regiones (fricción ya levantada por Grupo 1 en Japón y relevante para esquemas zonales).
   - Ambigüedad cuando `Existencia del mercado = No`: distinguir entre tarifa uniforme administrativa (*estampa postal*) y algoritmo mayorista (`No aplica` vs. `Uninodal`, resuelto en Grupo 2 estandarizando `No aplica` sin mercado operativo y detallando la tarifa uniforme en fundamento).
3. **Asimetrías entre `Integración de actividades` y `Categoría mayorista`:** Casos híbridos como Bangladés (BPDB retiene generación, distribución parcial y control mayoritario de transmisión pese a corporatización parcial) y Pakistán-AJK (`Separación parcial` entre AJK PDO y AJKED sin IPPs ni licitaciones, bajo `Monopolio verticalmente integrado`).
4. **Despacho administrativo sin optimización económica:** Sistemas con despacho centralizado por racionamiento (*load shedding*) ante déficit severo sin orden de mérito económico ni *unit commitment* (p. ej., Afganistán, Gilgit-Baltistán).
5. **Umbral de materialidad en `Estructura de propiedad`:** Distinguir `Mixta` vs. `Pública` cuando la participación privada es marginal o de nicho territorial (p. ej., concesión APP local en Hunza dentro de Gilgit-Baltistán).
6. **Alcance de `Integración regional`:** Diferenciar participación efectiva en bolsas/mercados supranacionales (p. ej., CBET en bolsas indias IEX para Nepal/Bután) frente a contratos bilaterales físicos intergubernamentales (Bangladés, Afganistán, Pakistán) o coordinación puramente doméstica entre regiones (criterio divergente observado en Grupo 1-Japón con OCCTO).
7. **Brecha temporal *de jure* vs. *de facto*:** Reformas aprobadas no operativas (CTBCM en Pakistán, política Merchant 2025 en Bangladés) o leyes previas a cambios de régimen (Afganistán post-2021).
8. **Umbral de escala para subsistemas marginales:** Tensión entre separar estrictamente por jurisdicción regulatoria (AJK y Gilgit-Baltistán, <1% de capacidad nacional de Pakistán) versus evitar sobrerrepresentación estadística en análisis globales.
9. **Estandarización de códigos ISO:** Convivencia de códigos alfa-2 y alfa-3 en la base del curso; Grupo 2 estandariza en **ISO 3166-1 alfa-2** (`AF`, `BD`, `BT`, `IN`, `LK`, `MV`, `NP`, `PK`).
## 5. Criterio de fuentes: formato y nivel de confiabilidad (propuesta, 09-12-2026)
El profesor sugirió clasificar las fuentes de cada ficha y ordenarlas de la más confiable a la menos. El grupo adopta como base el formato de las fichas de Sri Lanka y le agrega el nivel. **Pendiente de aprobación del grupo**; hoy se aplica a las fichas de Afganistán, Bangladés y Pakistán.

**Formato de cada fuente** (una por línea en la celda «Fuente o enlace»):

```
URL — [Autor/organización: … | Año/fecha: … | Nivel: n – etiqueta]
```

- **Año/fecha:** `DD-MM-AAAA`, `MM-AAAA` o `AAAA`, según lo que publique la fuente. Si la fuente no tiene fecha se usa `s. f.`. En páginas vivas sin fecha de publicación se usa `s. f. (verif. MM-AAAA)`, con el mes en que se revisó.
- **Orden dentro de la celda:** primero el nivel (1 arriba); dentro del mismo nivel, la fuente más reciente primero y las sin fecha al final.
- **Formato amplio** (fuera del maestro, en `data/fuentes/fuentes_detalle.xlsx`): además de lo anterior, el título del documento, el tema en una frase, los ítems que respalda y el estado del enlace.
- **Antes de quitar una fuente por redundante**, se comprueba que las cifras y fechas del ítem sigan en alguna de las fuentes que quedan. En la revisión de Pakistán (10-12-2026), ocho de las fuentes marcadas como redundantes u opcionales eran el único respaldo de una cifra o una fecha del ítem.

**Escala de niveles.** Mide el *tipo* de fuente, no si respalda bien la afirmación concreta.

| Nivel | Etiqueta | Incluye |
|---|---|---|
| 1 | Normativa o regulador | Leyes, gacetas, decisiones tarifarias, códigos de red y de mercado, licencias y fallos judiciales. |
| 2 | Gobierno o empresa del sector | Ministerios, operadores, empresas eléctricas y auditorías del Estado; reportes de empresas sobre sí mismas, incluidos los bursátiles. |
| 3 | Multilateral | Banco Asiático de Desarrollo, Banco Mundial, FMI, IRENA, PNUD, SAARC Energy Centre y otros organismos internacionales. |
| 4 | Estudio | Artículos académicos, centros de estudio y clasificadoras de riesgo. |
| 5 | Prensa u otra | Diarios y agencias de noticias, estudios de abogados y comunicados de empresas sobre terceros. |

Casos límite:
- Un documento alojado por un tercero conserva el nivel de su autor. El Grid Code de Bangladés publicado en ESMAP RISE es nivel 1 (BERC); la presentación de DABS en el sitio del SAARC Energy Centre es nivel 2.
- Los documentos que los licenciatarios presentan ante NEPRA (*Admission Notices*: peticiones tarifarias, IGCEP, planes del ISMO) son nivel 2, no 1: el regulador solo los publica.

**Limitación que se declara en el informe.** En Afganistán, después de 2021, las fuentes multilaterales (nivel 3) informan más que las escasas publicaciones oficiales (nivel 2). El orden por nivel no corrige eso; se declara como limitación de la ficha.

La revisión se hace en `data/fuentes/fuentes_revision.xlsx` con `scripts/fuentes_revision.py` (ver `04_pipeline_datos_excel.md` §2.D).
