# Segunda Guerra Mundial: análisis de datos con Python, SQL, Excel y Power BI

Proyecto de análisis de datos de punta a punta sobre un catálogo de aviones, barcos, vehículos, armas, instalaciones, eventos y libros de la Segunda Guerra Mundial. Incluye limpieza de datos con problemas reales de scraping, modelado, validación cruzada de cifras en tres herramientas y un dashboard en Power BI.

> **Lo más importante que dejó el proyecto:** al contar barcos, Alemania parecía liderar con 957. Pero el 68% de esos buques eran submarinos y dragaminas listados casco por casco. Al comparar por **clases distintas**, el orden cambia: EE. UU. 75, Japón 72, Alemania 57. Antes de comparar, hay que preguntarse qué mide realmente cada fila.

![Panorama del dashboard](dashboard_pagina1.PNG)
<!-- Reemplaza con la captura de tu dashboard -->

## Objetivo y preguntas

1. ¿Qué potencias tuvieron mayor variedad de equipamiento (aviones, barcos, vehículos y armas)?
2. ¿Cómo se reparte entre Aliados y Eje?
3. ¿Cómo evolucionan en el tiempo los barcos botados y los eventos?
4. ¿Qué tan confiable es el catálogo para comparar países?

## Dataset

- **Fuente:** [World War 2 archive](https://www.kaggle.com/datasets/ramjasmaurya/world-war-2-archive) (Kaggle), por [Ram Jas]. Revisa su licencia antes de redistribuir datos.
- **Contenido:** 7 archivos CSV, obtenidos por scraping.

| Archivo | Filas | Contenido |
|---|---|---|
| `aircraft` | 339 | Nombre, rol, fabricante, país |
| `ships` | 1.786 | Nombre, clase, país, año de lanzamiento |
| `vehicles` | 193 | Nombre, rol, fabricante, país |
| `weapons` | 385 | Nombre, tipo, país |
| `facilities` | 260 | Nombre, tipo, ubicación, país |
| `events` | 336 | Evento y fecha (simple o rango) |
| `books` | 484 | Reseñas de libros (título, autor, reseñador, fecha) |

**Alcance:** no hay especificaciones técnicas (velocidad, peso, alcance). Solo `ships` y `events` tienen año. Por eso el análisis es descriptivo y comparativo, no predictivo.

## Herramientas y flujo

```
CSV originales → Python (limpieza, EDA) → SQLite (modelo y consultas) → Excel (validación) → Power BI (dashboard)
```

| Herramienta | Uso en el proyecto |
|---|---|
| **Python** (pandas, ftfy, matplotlib) | Diagnóstico, limpieza, tabla de países, análisis exploratorio |
| **SQL** (SQLite) | Esquema con llaves foráneas, vista unificada, consultas con CTE y funciones de ventana |
| **Excel** | Tabla dinámica y `BUSCARV` para contrastar cifras |
| **Power BI** | Modelo de relaciones, medidas DAX y dashboard |

## Proceso

### 1. Limpieza: problemas encontrados y cómo se resolvieron

| Problema | Dónde | Solución |
|---|---|---|
| Texto corrupto (`hrubÃ½`, caracteres `Â`) | aircraft, weapons | Reparación con `ftfy` y limpieza de espacios no separables |
| **Columnas desplazadas** (país en `Launch Year`, fabricante en `Country`) | vehicles | Detectado con `value_counts()` y corregido el encabezado |
| Año guardado como texto con caracteres invisibles; valor inválido `0` | ships | Extracción con regex y año inválido a `NULL` |
| Fechas mezcladas con rangos (`21 Jan 1930 - 22 Apr 1930`) | events | Separadas en `start_date` y `end_date` |
| Varios tipos en una celda (`Airfield, Army Base`) | facilities | Se conserva el original y se añade `type_primary` |
| Fila con un país en la columna de tipo | weapons | Marcada como `Unknown`, sin inventar el dato |
| Fechas ISO con día y mes intercambiados al usar `dayfirst=True` | books | Detectado por la validación (171 discrepancias); tras corregirlo, 0 |

### 2. Modelo de datos

Una tabla de países (`dim_pais`) conecta todas las tablas de equipamiento:

```
dim_pais (country, potencia, bando)
   │
   ├──< aircraft
   ├──< ships
   ├──< vehicles
   ├──< weapons
   └──< facilities

events, books: independientes
```

- **`potencia`** agrupa territorios bajo el país que los controlaba (Hawaii → EE. UU., Dutch East Indies → Países Bajos).
- **`bando`** (Aliados, Eje, Neutral / otros) usa el lado en el que estuvo cada país la mayor parte de la guerra. **Es una decisión mía, no un dato**: casos como Italia, Finlandia, Rumanía, Hungría o Austria son discutibles.

### 3. Validación cruzada

Las cifras clave se comprobaron en más de una herramienta:

| Cifra | Python | SQL | Excel / Power BI |
|---|---|---|---|
| Aviones por potencia (EE. UU. 75, Japón 74, Alemania 54, Reino Unido 48) | ✅ | ✅ | ✅ |
| Aviones por bando (Aliados 177, Eje 162, total 339) | ✅ | — | ✅ |
| Barcos con año 1.127 y sin año 659 (63,1%) | ✅ | ✅ | ✅ |
| Buques del Eje en 1940 (79 submarinos y dragaminas + 21 resto = 100) | ✅ | ✅ | — |
| Cobertura de año en Alemania: 57% | ✅ | ✅ | — |

### 4. Excel: validación independiente con `BUSCARV` y tabla dinámica

Excel se usó como **tercera comprobación**: una herramienta distinta a Python y SQL, sin código, para confirmar que las cifras de aviones eran correctas.

**Qué se hizo**

1. **Carga de datos.** `aircraft.csv` se abrió en Excel y `dim_pais.csv` se cargó con *Datos → Obtener datos → Desde texto o CSV* (codificación UTF-8, 45 filas).
2. **Enriquecimiento con `BUSCARV`.** Se añadieron dos columnas a la hoja `aircraft` que traen la potencia y el bando de cada avión desde `dim_pais`, buscando por país. Es el equivalente en Excel del `JOIN` de SQL:
   - `=BUSCARV(E2;dim_pais!$B:$D;2;FALSO)` → columna `potencia`
   - `=BUSCARV(E2;dim_pais!$B:$D;3;FALSO)` → columna `bando`

   (Con Excel en inglés o con otra configuración regional: `VLOOKUP(E2,dim_pais!$B:$D,2,FALSE)`.)
3. **Tabla dinámica.** Los datos se convirtieron en tabla (Ctrl + T) y se creó una tabla dinámica con `potencia` en filas, `bando` en columnas y el recuento de `name` en valores. Se cuenta `name` y no `aircraft_id` porque Excel suma los números por defecto, y sumar identificadores no tiene sentido.

**Resultado:** coincide con Python y, por potencia, con SQL.

| Control | Excel |
|---|---|
| Total de aviones | 339 |
| Aliados / Eje | 177 / 162 |
| Estados Unidos / Japón / Alemania / Reino Unido | 75 / 74 / 54 / 48 |
| Italia / Rusia / Francia / Polonia | 33 / 25 / 15 / 5 |
| Potencias con aviones | 15 (las menores: Australia, China y Países Bajos con 2; Canadá, Checoslovaquia, Rumanía y Yugoslavia con 1) |

![Tabla dinámica de aviones por potencia y bando](excel_tabla_dinamica.png)

**Problemas encontrados en Excel y cómo se resolvieron**

| Problema | Causa | Solución |
|---|---|---|
| Al abrir el CSV con doble clic, todos los datos quedaron en una sola columna | La configuración regional de Excel usa `;` como separador y el archivo usa comas | *Datos → Texto en columnas* con delimitador coma. Para los demás archivos se usó *Obtener datos → Desde texto o CSV* |
| Las fórmulas escritas junto a la tabla `dim_pais` crearon dos columnas nuevas con `#N/D` | Una tabla de Excel se expande sola a las columnas vecinas, y en esa hoja `E2` era otra columna, no el país | Se eliminaron las columnas y las fórmulas se escribieron en la hoja `aircraft` |

**Alcance y límites:** en Excel solo se validaron los aviones. Las demás tablas se validaron en Python y SQL. El libro `ww2_validacion.xlsx` no se incluye en el repositorio porque contiene datos del dataset, por eso se muestra la captura.

## Hallazgos

![Variedad por potencia](g1b_variedad_potencia.png)

1. **Ninguna potencia domina todas las categorías.** EE. UU. y Japón lideran en aviones (75 y 74) y en clases de barcos (75 y 72). Alemania lidera en vehículos (38) y armas (88).
2. **Los 957 barcos alemanes engañan.** Son 57 clases distintas, y el 68% de los buques son submarinos (354) o dragaminas (293).
3. **El "pico naval del Eje" de 1940-1941 viene de submarinos y dragaminas** (79 y 78 buques por año). Entre los demás buques, lo que destaca es el aumento aliado de 1942-1943 (43 y 49).

![Buques por año](g2b_buques_por_anio.png)

4. **Los eventos se concentran en la guerra:** 286 de 336 (85%) comienzan entre 1939 y 1945, con un máximo en 1944 (57).
5. **Aviones e instalaciones:** el rol más común es `Fighter` (76 modelos, 22%) y la instalación más frecuente es el aeródromo (94).


![Eventos por año de inicio](g3_eventos_por_anio.png)
6. **Los eventos se concentran en la guerra:** 286 de 336 (85%) comienzan entre 1939 y 1945, con un máximo en 1944 (57).


![Aviones por rol e instalaciones por tipo principal](g4_roles_y_instalaciones.png)
7. **Aviones e instalaciones:** el rol más común es `Fighter` (76 modelos, 22%) y la instalación más frecuente es el aeródromo (94).


## Límites del análisis

- **Es un catálogo, no producción real.** Cada fila es una entrada documentada, no una cantidad de unidades fabricadas.
- **Barcos ≠ modelos.** Cada fila de `ships` es un casco individual; en las otras tablas cada fila es un modelo. Por eso los barcos se comparan por clases distintas.
- **Solo el 63% de los barcos tiene año.** La cobertura varía por país (Alemania 57%, Francia 86%).
- **El catálogo no usa el mismo criterio para todos los países.** EE. UU. tiene 261 submarinos listados y Japón solo 14. No se puede saber si refleja la realidad o la forma de documentar.
- **Posible sesgo de la fuente:** Rusia (5 clases de barcos), Francia e Italia aparecen con pocas entradas. Es una hipótesis, no un hecho comprobado.
- **El bando es una decisión de modelado** (ver arriba).
- **Roles poco informativos:** `Other` (31 aviones) y `Prototype Aircraft` no son funciones reales.
- **Instalaciones:** solo se cuenta el primer tipo, así que `Army Base` queda subestimado. El país de una instalación es su ubicación, no su dueño.
- **Eventos:** se cuentan por año de inicio.

## Dashboard

<!-- Añade aquí tus capturas, por ejemplo: -->
![Página 1](dashboard_pagina1.PNG)
![Página 2](dashboard_pagina2.PNG)

## Estructura del repositorio

```
├── README.md
├── requirements.txt
├── 01_limpieza_y_modelo_sql.ipynb   # diagnóstico, limpieza, dim_pais, carga a SQL
├── 02_eda.ipynb                     # análisis exploratorio y gráficos
├── sql02_consultas.sqbpro           # consultas SQL (proyecto de DB Browser for SQLite)
├── g1b_..., g2b_..., g3_..., g4_... # gráficos del análisis exploratorio
└── dashboard_pagina1.PNG, dashboard_pagina2.PNG
```

## Cómo reproducirlo

1. Instala las dependencias: `pip install -r requirements.txt`
2. Descarga el dataset de Kaggle y coloca los 7 CSV en `data/raw/`.
3. Ejecuta `notebooks/01_limpieza_y_modelo_sql.ipynb` (genera `data/clean/` y `sql/ww2.db`).
4. Ejecuta `notebooks/02_eda.ipynb`.
5. Abre `powerbi/ww2_dashboard.pbix`. Si Power BI no encuentra los archivos, actualiza la ruta de origen en **Transformar datos → Configuración del origen de datos**.
6.  > **Nota:** en este repositorio los archivos están sin carpetas. Los notebooks esperan la estructura `notebooks/`, `data/raw/`, `data/clean/`, `sql/` e `images/`; si los descargas, recrea esas carpetas antes de ejecutarlos.

## Próximos pasos

- Añadir páginas al dashboard: eventos y línea de tiempo, instalaciones y libros.
- Análisis de texto (NLP) sobre los títulos de `books`.
- Contrastar el catálogo con una fuente de producción real para medir el sesgo.

## Autor

**[Francesco Salazar]** · [LinkedIn](www.linkedin.com/in/francesco-alonso-salazar-franco-263838381) 
