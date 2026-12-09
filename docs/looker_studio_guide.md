# Guía Rápida: Conexión y Dashboard en Looker Studio (5 Minutos)

Esta guía te permite conectar **Google Looker Studio** en menos de 5 minutos a la fuente oficial ya cargada en tu Google Drive (`diegoalejandroescobarahona1@gmail.com`) para generar un dashboard interactivo alineado 100% con los KPIs del entregable Excel y del informe ejecutivo.

---

## 1. Fuente de Datos Lista para Conectar

Tienes dos opciones equivalentes (ambas preservan los **42,066** registros y el total oficial):

1. **Opción recomendada (Google Sheets — ya subida y formateada):**
   - **Nombre:** `TechPro 2027 - Commercial Analytics (Looker Source)`
   - **URL:** `https://docs.google.com/spreadsheets/d/1pM9RRNbKtN1TxmPAXfF7NwAwirRLP2I4YaexwnRWwuw/edit`
   - **Pestaña principal:** `Resumen_Mensual_Looker` (1,273 filas agregadas por mes/zona/estado/canal/producto; suma exacta de `42,066` transacciones y `$234,045,986.37` por redondeo de cubo, vs `$234,045,986.47` exactos).
   - **Pestaña secundaria (opcional para página de Data Quality):** `Anomalias_Detalle` (248 filas auditadas: 1 negativa, 237 ceros, 10 filas involucradas en 5 duplicados exactos).
2. **Opción alternativa (Carga directa CSV granular):**
   - Archivo local: `data/processed/techpro_looker.csv` (42,066 filas transaccionales exactas, suma `$234,045,986.47`).
   - En Looker Studio, usar el conector **Carga de archivos (File Upload)**.

---

## 2. Conexión Paso a Paso (Minuto 1–2)

1. Abre [lookerstudio.google.com](https://lookerstudio.google.com/) con tu cuenta `diegoalejandroescobarahona1@gmail.com`.
2. Haz clic en **Crear** → **Informe** (o **Fuente de datos**).
3. En el panel de conectores, selecciona **Hojas de cálculo de Google (Google Sheets)**.
4. Busca y selecciona **`TechPro 2027 - Commercial Analytics (Looker Source)`**.
5. Selecciona la hoja **`Resumen_Mensual_Looker`**.
6. Mantén marcadas las opciones:
   - `[x]` Usar la primera fila como encabezados.
   - `[x]` Incluir celdas ocultas y filtradas.
7. Haz clic en **Añadir** (abajo a la derecha).

---

## 3. Configuración de Tipos de Campo (Minuto 2–3)

En el panel derecho (**Datos** → **Editar conexión / Editar campos**), verifica y ajusta los tipos de dato de `Resumen_Mensual_Looker`:

| Campo | Tipo en Looker Studio | Agregación por defecto | Notas |
| :--- | :--- | :--- | :--- |
| `VENTA_USD` | **Moneda → USD ($)** | `Suma` | Campo métrico principal |
| `ESTADO` | **Información geográfica → Subdivisión de país (1.er nivel)** | `Ninguna` | Reconoce los 14 estados de EE. UU. (`TEXAS`, `CALIFORNIA`, etc.) |
| `TRANSACCIONES` | **Número** | `Suma` | Suma total = `42,066` |
| `MES_NUM` | **Número** | `Ninguna` / `Promedio` | Úsalo para ordenar `ANIO_MES` y `MES_ABBR` cronológicamente (`1` a `12`) |
| `ANIO_MES` | **Texto** | `Ninguna` | `ENERO` ... `DICIEMBRE` |
| `MES_ABBR` | **Texto** | `Ninguna` | `Ene` ... `Dic` |
| `TRIMESTRE` | **Texto** | `Ninguna` | `Q1` ... `Q4` |
| `ZONA` | **Texto** | `Ninguna` | `CENTER`, `EAST`, `WEST` |
| `CANAL` | **Texto** | `Ninguna` | `DEALER`, `APP`, `RETAIL`, `OWN STORES` |
| `TIPO_PRODUCTO` | **Texto** | `Ninguna` | `SOFTWARE`, `HARDWARE` |
| `REGISTROS_CERO` | **Número** | `Suma` | Total = `237` |
| `REGISTROS_NEGATIVOS` | **Número** | `Suma` | Total = `1` |
| `DUPLICADOS_EXACTOS` | **Número** | `Suma` | Total = `5` |

---

## 4. Campos Calculados (Minuto 3–4)

En el panel **Datos**, haz clic en **+ Añadir un campo** (abajo a la derecha) y crea estos campos calculados:

1. **`Ticket Promedio`** (Tipo: **Moneda → USD**):
   ```sql
   SUM(VENTA_USD) / SUM(TRANSACCIONES)
   ```
   *(Valor global esperado: **$5,563.78**).*

2. **`% Software`** (Tipo: **Número → Porcentaje**):
   ```sql
   SUM(CASE WHEN TIPO_PRODUCTO = "SOFTWARE" THEN VENTA_USD ELSE 0 END) / SUM(VENTA_USD)
   ```
   *(Valor global esperado: **88.37%**).*

3. **`% Hardware`** *(opcional)* (Tipo: **Número → Porcentaje**):
   ```sql
   SUM(CASE WHEN TIPO_PRODUCTO = "HARDWARE" THEN VENTA_USD ELSE 0 END) / SUM(VENTA_USD)
   ```
   *(Valor global esperado: **11.63%**).*

*(Nota: Si conectaste el archivo granular `techpro_looker.csv` en lugar del cubo mensual, sustituye `VENTA_USD` por `VENTA` y `SUM(TRANSACCIONES)` por `COUNT(VENTA)`).*

---

## 5. Controles de Filtro y Gráficos (Minuto 4–5)

### A. Encabezado y 4 Controles de Filtro (`Añadir un control` → `Lista desplegable`)
Coloca en la barra superior del lienzo los 4 filtros:
1. **`ZONA`** (`CENTER`, `EAST`, `WEST`)
2. **`CANAL`** (`DEALER`, `APP`, `RETAIL`, `OWN STORES`)
3. **`TIPO_PRODUCTO`** (`SOFTWARE`, `HARDWARE`)
4. **`ANIO_MES`** (en la pestaña *Configuración* del filtro, ordena por `MES_NUM` ascendente para que aparezca de `ENERO` a `DICIEMBRE`).

### B. Tarjetas de KPIs (Scorecards)
Inserta 4 tarjetas de resultados encima de los gráficos:
- **Venta Total (USD):** `SUM(VENTA_USD)` → `$234.05M`
- **Transacciones:** `SUM(TRANSACCIONES)` → `42,066`
- **Ticket Promedio:** `Ticket Promedio` → `$5,563.78`
- **Mix Software:** `% Software` → `88.37%`

### C. Los 5 Gráficos Alineados al Dashboard de Excel

| # | Gráfico | Tipo en Looker Studio | Dimensión / Desglose | Métrica y Ordenamiento | Insight clave a validar |
| :-: | :--- | :--- | :--- | :--- | :--- |
| **1** | **Evolución Mensual de Ventas (2027)** | Gráfico de líneas (o barras + línea) | Dimensión: `MES_ABBR` | Métrica: `SUM(VENTA_USD)` · Ordenar por `MES_NUM` **Ascendente** | Pico en Diciembre (`$29.15M`, `+45.2% MoM`) |
| **2** | **Ventas por Canal y Producto** | Gráfico de barras apiladas | Dimensión: `CANAL` · Desglose: `TIPO_PRODUCTO` | Métrica: `SUM(VENTA_USD)` · Ordenar por `SUM(VENTA_USD)` **Descendente** | Dealer `49.7%` (`$116.36M`) y App `34.1%` (`$79.74M`) |
| **3** | **Desempeño por Zona Geográfica** | Gráfico de columnas / barras | Dimensión: `ZONA` (desglose opcional: `CANAL`) | Métrica: `SUM(VENTA_USD)` **Descendente** | Balance territorial: Center `34.4%`, East `32.9%`, West `32.7%` |
| **4** | **Mapa Geográfico y Top Estados** | Mapa de burbujas / coroplético (EE. UU.) | Ubicación: `ESTADO` | Color/Tamaño: `SUM(VENTA_USD)` (Tooltip: `Ticket Promedio`) | Texas `#1` (`$43.84M`, `18.7%`); Top 5 = `59.9%` |
| **5** | **Estacionalidad por Canal (Q1–Q4 / Dic)** | Gráfico de barras/áreas apiladas | Dimensión: `MES_ABBR` · Desglose: `CANAL` | Métrica: `SUM(VENTA_USD)` · Ordenar por `MES_NUM` **Ascendente** | App salta `+103.5%` en Dic (`$12.45M`); Own Stores cae `-31.8%` |

---

## 6. Paleta Corporativa Sugerida (Tema del Informe)

Para mantener coherencia visual exacta con el libro de Excel y el documento PDF/Word:
- **Navy Principal (encabezados y Software / Dealer):** `#00377B`
- **Cyan Secundario (acentos y App):** `#00A3E0`
- **Gold (alertas positivas / Hardware / Retail):** `#F59E0B`
- **Coral (alertas negativas / Own Stores):** `#EF4444`
- **Fondo claro de lienzo:** `#F8FAFC`

---

## 7. Compartir el Dashboard (Opcional en el Correo)

1. Haz clic en **Compartir** (arriba a la derecha) → **Gestionar el acceso**.
2. Selecciona **Cualquier usuario con el enlace puede ver** (solo lectura).
3. Copia la URL del informe y reemplaza el placeholder `[LINK_DASHBOARD_LOOKER_STUDIO]` en `deliverables/correo_respuesta.md`.
