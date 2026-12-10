# Prepaid Commercial Analytics — TechPro 2027 & DB Streaming

![Python](https://img.shields.io/badge/Python-3.12%2B-1B365D?style=flat-square&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data%20Pipeline-1B365D?style=flat-square&logo=pandas&logoColor=white)
![DuckDB](https://img.shields.io/badge/DuckDB-SQL%20Validation-4A6FA5?style=flat-square&logo=duckdb&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Dynamic%20Dashboard-2E6F5E?style=flat-square)
![ReportLab](https://img.shields.io/badge/Reports-Word%20%26%20PDF-1B365D?style=flat-square)
![Looker Studio](https://img.shields.io/badge/Looker%20Studio-Interactive-4A6FA5?style=flat-square&logo=looker&logoColor=white)

> **Solución analítica reproducible *end-to-end*** para el caso práctico **Prepaid Commercial Analytics Intern (Tigo / Millicom)**. Integra auditoría de calidad de datos, analítica comercial para Junta Directiva, validación SQL ANSI sobre **DuckDB**, generación automatizada de entregables con estética editorial sobria (Excel dinámico con valores cacheados, 6 visualizaciones a 300 DPI, Word y PDF *booktabs*) y modelo de datos conectado a **Google Looker Studio**.

**Dashboard Interactivo en Looker Studio:** [Ver reporte en Google Looker Studio](https://datastudio.google.com/reporting/6c35f911-aaf1-41e1-9e09-ef03d1e7e950) · **Guía de armado:** [docs/looker_studio_guide.md](docs/looker_studio_guide.md)

---

## Resumen Ejecutivo de Resultados (`DB TechPro 2027`)

| Indicador Clave (KPI) | Valor Oficial Verificado | Lectura Ejecutiva |
| :--- | :---: | :--- |
| **Facturación Total 2027** | **`$234,045,986.47`** | `42,066` registros diarios íntegros (`01/01/2027` – `31/12/2027`, 365 días). |
| **Ticket Promedio Global** | **`$5,563.78`** | Mediana `$1,180.39`; promedio en ventas `> $0` asciende a `$5,595.45`. |
| **Mix de Producto (SW / HW)** | **`88.37%` / `11.63%`** | **Software:** `$206.82M` (ticket `$8,940.35`) · **Hardware:** `$27.23M` (ticket `$1,438.17`). |
| **Canales Líderes** | **`Dealer 49.72%` · `App 34.07%`** | Concentran `83.79%` del ingreso; **App** lidera Hardware (`54.4%` del total HW). |
| **Balance Territorial & Pareto** | **`Center 34.36%` · `Top 5 = 59.86%`** | **Texas** lidera con `$43.84M` (`18.73%`, ticket `2.1x` media nacional). |
| **Estacionalidad Pico (Dic)** | **`$29.15M` (`+56.48%` vs Ene–Nov)** | Hardware salta **`+358.20%`** y App **`+103.50%`**, mientras Own Stores cae **`-31.76%`**. |

### Tres Hallazgos Estratégicos para la Junta Directiva
1. **Estacionalidad extrema en Q4:** Diciembre aporta `$29.15M` (`+45.18%` MoM vs noviembre), impulsado por una explosión de **`+358.20%`** en **Hardware** (`$1.75M` prom. ene–nov → `$8.01M`) y **`+103.50%`** en **App** (`$6.12M` → `$12.45M`).
2. **Divergencia estructural de canales:** **App** crece **`+126.5%`** entre enero y diciembre y captura el liderazgo en Hardware (`$14.81M`, `54.4%`), mientras **Own Stores** (`1.09%` share, `$2.55M`) sufre una erosión continua de **`-58.8%`** ene–dic (piso en noviembre de `$102.1K`, `-72%` vs enero) y **`-31.8%`** en diciembre.
3. **Brechas geográficas accionables:** Las tres zonas están equilibradas en volumen (`Center $80.42M`, `East $77.07M`, `West $76.56M`), pero **Retail en West** está subdesarrollado (`7.5%`, `$5.71M` vs `19.6%` en Center) y **App en East** queda rezagado (`27.2%`, `$20.93M` vs `38.2%` en West).

---

## Galería Visual (300 DPI · Paleta Sobria Estilo Monografía)

| Tendencia Mensual y Salto de Diciembre | Matriz Geográfica Zona × Canal |
| :---: | :---: |
| ![Tendencia Mensual 2027](assets/charts/01_monthly_trend_dec_spike.png) | ![Matriz Zona x Canal](assets/charts/03_zone_channel_matrix.png) |

| Divergencia Estructural: App vs. Own Stores | Prueba Técnica: Diagramas de Venn (`SQL JOINS`) |
| :---: | :---: |
| ![Divergencia App vs Own Stores](assets/charts/06_own_stores_vs_app_monthly.png) | ![SQL Joins Marcados](assets/sql_joins_marked.png) |

<details>
<summary><strong>Ver las otras 3 gráficas ejecutivas (Canal × Producto, Pareto 14 Estados y Lift de Diciembre)</strong></summary>

| Canal y Mix de Producto | Ranking Pareto 14 Estados | Lift Diciembre por Canal |
| :---: | :---: | :---: |
| ![Canal x Producto](assets/charts/02_channel_product_mix.png) | ![Pareto Estados](assets/charts/04_state_pareto.png) | ![Lift Diciembre](assets/charts/05_dec_lift_channels.png) |

</details>

---

## Arquitectura del Pipeline (`src/`)

```mermaid
flowchart LR
    RAW["data/raw/ (Excel & Word Oficiales)"] --> S1["01_data_quality.py"]
    RAW --> S2["02_commercial_analysis.py"]
    RAW --> S3["03_sql_streaming.py"]

    S1 --> P1["data_quality_report.json & anomalies_detail.csv"]
    S2 --> P2["commercial_metrics.json, techpro_looker.csv & looker_monthly_cube.csv"]
    S3 --> P3["sql_results.json & sql_joins_marked.png"]

    P1 --> S4["04_build_excel_dashboard.py"]
    P2 --> S4
    P3 --> S4

    P2 --> S5["05_generate_charts.py"]
    S5 --> C1["assets/charts/*.png (6 gráficos 300 DPI)"]

    P1 --> S6["06_build_reports.py"]
    P2 --> S6
    P3 --> S6
    C1 --> S6

    S4 --> D1["deliverables/*.xlsx (427 fórmulas + caché)"]
    S6 --> D2["deliverables/*.docx & *.pdf (Estilo Tesis)"]
    P2 --> GS["Google Sheets + Looker Studio"]
```

### Estructura del Repositorio

```text
tigo/
├── assets/
│   ├── charts/                      # 6 gráficos ejecutivos 300 DPI
│   └── sql_joins_marked.png         # Diagrama de Venn anotado (literales a, b, c)
├── data/
│   ├── raw/                         # [Ignorado en Git] Insumos originales del caso
│   └── processed/                   # Métricas JSON, reporte DQ, resultados SQL y metadatos
├── deliverables/
│   ├── correo_respuesta.md          # Borrador listo para respuesta formal
│   └── *.xlsx / *.docx / *.pdf      # [Ignorados en Git] Entregables generados localmente
├── docs/
│   └── looker_studio_guide.md       # Guía paso a paso (5 min) para Looker Studio
├── sql/
│   └── streaming_queries.sql        # Sentencias SQL ANSI para literales a, b y c
├── src/
│   ├── config.py                    # Rutas, calendarios y paleta sobria (#1B365D, #4A6FA5, ...)
│   ├── 01_data_quality.py           # Auditoría de calidad y anomalías
│   ├── 02_commercial_analysis.py    # KPIs comerciales, cruces y cubos para Looker
│   ├── 03_sql_streaming.py          # Validación DuckDB + marcación visual Venn
│   ├── 04_build_excel_dashboard.py  # Libro Excel 5 hojas con SUMIFS, filtros y valores cacheados
│   ├── 05_generate_charts.py        # Gráficos matplotlib 300 DPI
│   ├── 06_build_reports.py          # Informes Word (.docx) y PDF (.pdf) estilo tesis
│   └── run_all.py                   # Orquestador secuencial (pasos 01 a 06)
├── requirements.txt
└── README.md
```

### Detalle de Módulos y Entregables Generados

Todos los scripts consumen `src/config.py` como única fuente de rutas y paleta editorial sobria (**Oxford Navy** `#1B365D`, **Steel Blue** `#4A6FA5`, **Antique Ochre** `#B07D2B`, **Burgundy** `#9B2C2C`, **Forest** `#2E6F5E`, **Warm Stone** `#F5F6F8`, **Ivory** `#FAF8F5`):

| Módulo | Responsabilidad | Salida Principal |
| :--- | :--- | :--- |
| [`src/config.py`](src/config.py) | Rutas centrales, paleta editorial sobria y mapas de calendario | Constantes compartidas |
| [`src/01_data_quality.py`](src/01_data_quality.py) | Perfilado integral de `DB TechPro` y `DB Streaming` | `data_quality_report.json`, `anomalies_detail.csv` |
| [`src/02_commercial_analysis.py`](src/02_commercial_analysis.py) | KPIs oficiales, cruces, Pareto, lift diciembre y cubos Looker | `commercial_metrics.json`, CSVs resumen y Looker |
| [`src/03_sql_streaming.py`](src/03_sql_streaming.py) | Ejecución/aserciones en DuckDB + marcación del diagrama de Venn | `sql_results.json`, `assets/sql_joins_marked.png` |
| [`src/04_build_excel_dashboard.py`](src/04_build_excel_dashboard.py) | Excel de 5 hojas (`Dashboard`, `Tablas_Resumen`, `Data_Quality`, `DB TechPro`, `DB Streaming`), 4 listas desplegables, `427` fórmulas con valores cacheados y 5 gráficos nativos | `Prepaid Intern - Prueba Técnica y Comercial 2.xlsx` |
| [`src/05_generate_charts.py`](src/05_generate_charts.py) | Generación de 6 visualizaciones a 300 DPI con títulos serif | `assets/charts/01_*.png` ... `06_*.png` |
| [`src/06_build_reports.py`](src/06_build_reports.py) | Informes Word y PDF estilo monografía (portada doble regla, tipografía serif + *booktabs*, paginación `Página X de Y`, conclusiones) | `.docx` y `.pdf` con nombres oficiales |
| [`src/run_all.py`](src/run_all.py) | Orquestador secuencial con soporte `--dry-run`, `--from-step`, `--only` | Ejecución reproducible completa (~35s) |

---

## Auditoría de Calidad de Datos (`Data Quality`)

Se preservó **100% intacta** la base oficial (`42,066` filas / `$234,045,986.47`) para garantizar cuadre exacto contra la referencia comercial, aislando las anomalías para trazabilidad de ingeniería de datos (`data/processed/anomalies_detail.csv`, 248 filas):

| Hallazgo | Volumen | Impacto USD / % | Severidad | Diagnóstico Técnico |
| :--- | :---: | :---: | :---: | :--- |
| **Completitud y Esquema** | `0` nulos / `0` descalces | `0.00%` | `OK` | 365 días continuos (`2027`); 100% consistencia `ANIO_MES`–`FECHA` y `ESTADO`–`ZONA`. |
| **Venta Negativa** | `1` registro | `-$699.51` (`-0.0003%`) | `MEDIA` | Fila Excel `36,993` (`2027-11-19`, East/Florida/Dealer/Software); probable devolución. |
| **Registros en `$0.00`** | `237` registros | `$0.00` (`0.56%` filas) | `INFO` | `185` de `237` en `Dealer–Software`; sesgan ticket global (`$5,563.78` vs `$5,595.45` en `> $0`). |
| **Duplicados Exactos** | `5` filas extra (`10` totales) | `+$144.40` (`0.00006%`) | `BAJA` | `4` de `$28.32` (NY, TX, FL, ME) y `1` de `$31.13` (WA) en `Dealer`; impacto neto conjunto `+$555.11` (`0.00024%`). |

**Mejoras de Ingeniería Recomendadas:** (1) incorporar llave primaria `transaction_id` / `order_id`; (2) separar devoluciones con atributo `flag_devolucion`; (3) excluir/etiquetar registros `$0.00` en KPIs de ticket promedio; (4) automatizar pruebas de esquema (`dbt tests` / `Great Expectations`).

---

## Validación SQL ANSI y Diagrama de Venn (`DB Streaming`)

Las consultas completas están documentadas en [`sql/streaming_queries.sql`](sql/streaming_queries.sql) y validadas automáticamente en **DuckDB** ([`data/processed/sql_results.json`](data/processed/sql_results.json)):

| Literal | Requerimiento | Diagrama | Sentencia SQL Clave | Resultado Validado |
| :---: | :--- | :---: | :--- | :--- |
| **a** | Suscriptores con Netflix y también HBO Max | Centro | `INNER JOIN` (`n.Cliente = h.Cliente`) | **`4` filas:** Andrés, Daniel, Gerardo, Juan |
| **b** | Solo Amazon Prime Video y no Netflix *(exclusión bilateral)* | Izquierda medio | `LEFT JOIN ... WHERE n.Cliente IS NULL` | **`5` filas:** Karla, Luis, María, Nadia, Olga |
| **c** | Suscriptores de Netflix y Disney + que también tienen Netflix | Arriba izquierda | `LEFT JOIN` (`n.Cliente = d.Cliente`) | **`10` filas:** todos los de Netflix (`3` en Disney+: Blanca, Carlos, Gerardo; `7` `NULL`) |

---

## Instalación y Ejecución Local

```powershell
# 1. Crear y activar entorno virtual
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# 2. Colocar insumos originales en data/raw/
#    - data/raw/Prepaid Intern - Prueba Técnica y Comercial 2.xlsx
#    - data/raw/Prepaid Intern - Prueba Técnica y Comercial 2.docx

# 3. Validar plan de ejecución (sin modificar archivos)
python src/run_all.py --dry-run

# 4. Ejecutar el pipeline completo (pasos 01 al 06)
python src/run_all.py

# Ejecución parcial opcional:
python src/run_all.py --from-step 4
python src/run_all.py --only 1 2 3
```

---

## Gobernanza de Datos y `.gitignore`

Por confidencialidad y buenas prácticas de ingeniería de datos, [`.gitignore`](.gitignore) excluye del repositorio público los insumos originales y salidas transaccionales/binarias con datos crudos:
- `data/raw/` y copias en raíz (`Prepaid Intern - Prueba Técnica y Comercial 2.*`).
- CSVs transaccionales/granulares (`data/processed/techpro_looker.csv`, `data/processed/looker_monthly_cube.csv`).
- Entregables binarios generados localmente (`deliverables/*.xlsx`, `deliverables/*.docx`, `deliverables/*.pdf`).

El repositorio público conserva el código modular (`src/`, `sql/`), métricas agregadas y reportes de auditoría (`data/processed/*.json`, resúmenes), visualizaciones (`assets/`), guía de Looker Studio ([`docs/looker_studio_guide.md`](docs/looker_studio_guide.md)) y borrador de entrega ([`deliverables/correo_respuesta.md`](deliverables/correo_respuesta.md)).

---

**Autor:** Diego Escobar · *Prepaid Commercial Analytics Intern Candidate* · `diegoalejandroescobarahona1@gmail.com`
