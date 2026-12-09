# Prepaid Commercial Analytics — TechPro 2027 & DB Streaming

Solución analítica reproducible *end-to-end* para el caso práctico **Prepaid Commercial Analytics Intern** (Tigo / Millicom). Combina auditoría de calidad de datos, análisis comercial ejecutivo, validación SQL sobre motor **DuckDB**, generación automatizada de entregables (Excel, gráficos 300 DPI, Word/PDF) y fuente lista en **Google Sheets** para **Looker Studio**.

*End-to-end reproducible analytics pipeline covering data quality profiling, commercial performance diagnostics, DuckDB SQL validation, automated executive deliverables (Excel, 300 DPI charts, Word/PDF), and a Looker Studio Google Sheets data source.*

---

## Arquitectura del Proyecto / Project Architecture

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

    S4 --> D1["deliverables/*.xlsx"]
    S6 --> D2["deliverables/*.docx & *.pdf"]
    P2 --> GS["Google Sheets + Looker Studio"]
```

---

## Estructura de Módulos (`src/`)

Todos los módulos reutilizan `src/config.py` como fuente única de rutas, paleta corporativa (`#00377B` Navy, `#00A3E0` Cyan, `#F59E0B` Gold, `#EF4444` Coral) y catálogos de calendario.

| Módulo | Responsabilidad | Salidas principales |
| :--- | :--- | :--- |
| `src/config.py` | Rutas centrales, paleta corporativa y mapas de meses/días | Constantes importadas por todo el pipeline |
| `src/01_data_quality.py` | Perfilado integral de `DB TechPro` y `DB Streaming` (nulos, espacios, consistencia, anomalías) | `data/processed/data_quality_report.json`, `data/processed/anomalies_detail.csv` |
| `src/02_commercial_analysis.py` | KPIs oficiales, cruces por mes/trimestre/canal/zona/estado/producto y cubos para Looker | `data/processed/commercial_metrics.json`, `techpro_looker.csv`, `looker_monthly_cube.csv` |
| `src/03_sql_streaming.py` | Validación en DuckDB de 3 consultas SQL (`DB Streaming`) y marcación del diagrama de Venn | `data/processed/sql_results.json`, `assets/sql_joins_marked.png` |
| `src/04_build_excel_dashboard.py` | Construcción del libro Excel ejecutivo con fórmulas dinámicas, formato y hojas de análisis | `deliverables/Prepaid Intern - Prueba Técnica y Comercial 2.xlsx` |
| `src/05_generate_charts.py` | Generación de 6 visualizaciones ejecutivas a 300 DPI | `assets/charts/01_*.png` ... `06_*.png` |
| `src/06_build_reports.py` | Construcción del informe ejecutivo Word y exportación a PDF | `deliverables/Prepaid Intern - Prueba Técnica y Comercial 2.docx` y `.pdf` |
| `src/run_all.py` | Orquestador secuencial (`01` a `06`) con logging, control de tiempos y validación de códigos de salida | Ejecución reproducible completa |

---

## Instalación y Ejecución / Setup & Usage

### 1. Crear entorno e instalar dependencias
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Colocar los archivos base en `data/raw/`
Asegúrate de contar con los insumos originales en `data/raw/`:
- `data/raw/Prepaid Intern - Prueba Técnica y Comercial 2.xlsx`
- `data/raw/Prepaid Intern - Prueba Técnica y Comercial 2.docx`

### 3. Ejecutar el pipeline completo
```powershell
# Validar plan de ejecución (sin modificar archivos)
python src/run_all.py --dry-run

# Ejecutar todo el pipeline (pasos 01 a 06)
python src/run_all.py

# Ejecutar desde un paso específico o pasos puntuales
python src/run_all.py --from-step 4
python src/run_all.py --only 1 2 3
```

---

## Hallazgos Comerciales Clave (`DB TechPro 2027`)

- **Escala oficial:** **`$234,045,986.47`** en **`42,066` transacciones** (365 días, 01/01/2027–31/12/2027), con un ticket promedio de **`$5,563.78`** (mediana `$1,180.39`).
- **Mix de Producto:** **Software** concentra el **`88.37%`** (`$206.82M`, ticket `$8,940.35`) y **Hardware** el **`11.63%`** (`$27.23M`, ticket `$1,438.17`).
- **Canales:** **Dealer** (`49.72%`, `$116.36M`) y **App** (`34.07%`, `$79.74M`) representan el **`83.79%`** del negocio; **Retail** aporta `15.12%` (`$35.39M`) y **Own Stores** `1.09%` (`$2.55M`).
- **Geografía:** Balance equilibrado entre 3 zonas (**Center** `34.36%`, **East** `32.93%`, **West** `32.71%`). El Top 5 de 14 estados (**Texas**, **California**, **New York**, **Louisiana**, **Nevada**) concentra **`59.86%`**, liderado por **Texas** (`$43.84M`, `18.73%`).
- **Estacionalidad Diciembre:** Pico anual de **`$29.15M`** (`+45.18%` MoM vs noviembre y `+56.48%` vs promedio ene–nov de `$18.63M`), impulsado por **Hardware (`+358.20%`)** y **App (`+103.50%`, `$12.45M`)**, mientras **Own Stores** cayó **`-31.76%`** vs su promedio ene–nov.

---

## Auditoría de Calidad de Datos (Data Quality)

Se preservó **intacta** la base oficial (`42,066` registros / `$234,045,986.47`) sin alteraciones destructivas:

- **Completitud y Consistencia:** **`0` nulos**, **`0` problemas de espacios**, **`0` inconsistencias** `ANIO_MES` vs `FECHA` y **`0` conflictos** `ESTADO` → `ZONA`.
- **Anomalías trazadas (`data/processed/anomalies_detail.csv`, 248 filas):**
  - **Venta negativa:** `1` registro (`-$699.51` en fila Excel `36993`, `2027-11-19`, East/Florida/Dealer/Software), materialidad `-0.000299%`.
  - **Registros en `$0.00`:** `237` filas (`0.5634%`), concentradas en `Dealer–Software` (`185` casos).
  - **Duplicados exactos:** `5` filas adicionales (`10` filas involucradas; `$144.40`, materialidad `0.000062%`).
- **Recomendaciones de ingeniería:** Incorporar `transaction_id`, separar notas de crédito mediante bandera `tipo_movimiento` y excluir/etiquetar registros `$0.00` al calcular KPIs de ticket promedio.

---

## Validación SQL y Diagrama de Venn (`DB Streaming`)

Las 3 consultas en `sql/streaming_queries.sql` fueron ejecutadas y validadas en **DuckDB** (`data/processed/sql_results.json`) junto con el diagrama anotado `assets/sql_joins_marked.png`:

1. **Literal a — Netflix ∩ HBO Max (`INNER JOIN`, Centro):** `4` suscriptores (`Andrés`, `Daniel`, `Gerardo`, `Juan`).
2. **Literal b — Solo Amazon Prime sin Netflix (`LEFT JOIN ... WHERE n.Cliente IS NULL`, Izquierda medio):** `5` suscriptores (`Karla`, `Luis`, `María`, `Nadia`, `Olga`).
3. **Literal c — Suscriptores de Netflix y coincidencias en Disney + (`LEFT JOIN`, Arriba izquierda):** `10` registros totales de Netflix (`3` con suscripción simultánea en Disney +: `Blanca`, `Carlos`, `Gerardo`).

---

## Integración Looker Studio & Documentación Complementaria

- **Fuente en Google Sheets:** `data/processed/google_sheet_info.json` contiene el ID, URL y pestañas (`Resumen_Mensual_Looker` y `Anomalias_Detalle`).
- **Guía de configuración (5 min):** Ver [docs/looker_studio_guide.md](docs/looker_studio_guide.md).
- **Borrador de correo de entrega:** Ver [deliverables/correo_respuesta.md](deliverables/correo_respuesta.md).

---

## Gobernanza y `.gitignore`

Por seguridad y confidencialidad de los datos propietarios del caso práctico, `.gitignore` excluye explícitamente del control de versiones:
- `data/raw/` (libros originales del caso).
- Copias en raíz (`Prepaid Intern - Prueba Técnica y Comercial 2.*`).
- Entregables binarios generados (`deliverables/*.xlsx`, `deliverables/*.docx`, `deliverables/*.pdf`).

De esta forma, el repositorio público conserva únicamente el código fuente reproducible (`src/`, `sql/`), resúmenes agregados y metadatos en `data/processed/`, visualizaciones (`assets/`) y documentación (`docs/`, `deliverables/correo_respuesta.md`).
