# Borrador de Correo de Respuesta — Entrega Caso Práctico

> **RECORDATORIO ANTES DE ENVIAR:**
> 1. Utiliza **Responder a todos (Reply All)** sobre el correo original de **Esmeralda Rivera Cartagena** para mantener en copia (CC) a todas las personas incluidas en la invitación.
> 2. Adjunta los **3 archivos** ubicados en `deliverables/` conservando exactamente sus nombres originales.
> 3. Verifica que ambos enlaces opcionales abajo (GitHub y Looker Studio con acceso *"Cualquier persona con el enlace puede ver"*) abran correctamente antes de enviar.

---

**Para:** Esmeralda Rivera Cartagena *(Responder a todos — mantener CC original)*  
**Asunto:** `Re: Proceso de Selección Prepaid Commercial Analytics Intern — Entrega Caso Práctico | Diego Escobar`

---

Estimada Esmeralda y equipo,

Espero que se encuentren muy bien.

Por este medio hago entrega formal de la resolución del **Caso Práctico — Prepaid Commercial Analytics Intern**, adjuntando el libro de trabajo en Excel con el análisis comercial y técnico completo, así como el informe ejecutivo en formato Word y PDF.

### 1. Resumen Ejecutivo de Hallazgos (TechPro 2027)

- **Escala del Negocio y Mix de Producto:** Se registraron **$234.05M** (`$234,045,986.47`) en **42,066 transacciones** (ticket promedio de **$5,563.78**). **Software** representa el **88.4%** (`$206.82M`) de la facturación total, frente al **11.6%** (`$27.23M`) de **Hardware**.
- **Concentración por Canales y Territorio:** **Dealer** (`49.7%`, `$116.36M`) y **App** (`34.1%`, `$79.74M`) concentran el **83.8%** del ingreso total. Territorialmente las tres zonas mantienen un balance sólido (**Center** `34.4%`, **East** `32.9%`, **West** `32.7%`), mientras que a nivel estatal el **Top 5** aporta el **59.9%** de las ventas, liderado por **Texas** (`$43.84M`, `18.7%`).
- **Estacionalidad Pico y Alerta Operativa:** **Diciembre** alcanzó un máximo histórico de **$29.15M** (`+45.2%` vs noviembre y `+56.5%` vs el promedio ene–nov de `$18.63M`), impulsado por un salto extraordinario en **Hardware (`+358.2%`)** y en el canal **App (`+103.5%`, `$12.45M`)**. En contraste, **Own Stores** sufrió una erosión estructural continua del **`-58.8%`** entre enero (`$362.5K`) y diciembre (`$149.2K`), tocando piso en noviembre (`-72%` vs enero) y cayendo **`-31.8%`** en diciembre frente a su promedio ene–nov, lo que amerita revisión comercial y de tráfico en tienda.

### 2. Auditoría de Calidad de Datos (Data Quality)

- Se preservó íntegra la base oficial (**42,066 filas** y **$234,045,986.47**) sin alteraciones destructivas.
- **Integridad estructural:** **0 valores nulos**, **0 espacios residuales**, **0 inconsistencias** entre `ANIO_MES`/`FECHA` y mapeo `ESTADO`–`ZONA`.
- **Anomalías trazadas y cuantificadas:** **1 venta negativa** (`-$699.51`, fila 36,993 en Florida/Dealer/Software, posible devolución), **237 registros en `$0.00`** (`0.56%` de las filas, concentrados en Dealer–Software con 185 casos) y **5 filas duplicadas exactas** (`$144.40`, apenas `0.000062%` de materialidad). Se documentaron recomendaciones de ingeniería (llave primaria `transaction_id`, bandera explícita para notas de crédito y exclusión de `$0.00` en KPIs de ticket).

### 3. Validación Técnica SQL y Diagrama de Venn (`DB Streaming`)

- Se desarrollaron y validaron en motor **DuckDB** las **3 consultas SQL** sobre las tablas de suscriptores (`Netflix`, `Amazon Prime`, `Disney +`, `HBO Max`) junto con la identificación exacta sobre el diagrama de Venn:
  - **a) Netflix ∩ HBO Max (`INNER JOIN` — Centro):** 4 suscriptores (`Andrés`, `Daniel`, `Gerardo`, `Juan`).
  - **b) Solo Amazon Prime sin Netflix (`LEFT JOIN ... WHERE n.Cliente IS NULL` — Izquierda medio):** 5 suscriptores (`Karla`, `Luis`, `María`, `Nadia`, `Olga`).
  - **c) Netflix + coincidencias en Disney + (`LEFT JOIN` — Arriba izquierda):** 10 registros totales de Netflix (3 con suscripción simultánea en Disney +: `Blanca`, `Carlos`, `Gerardo`).

---

### Archivos Adjuntos

1. `Prepaid Intern - Prueba Técnica y Comercial 2.xlsx` — Libro con bases originales intactas (`DB TechPro` y `DB Streaming`), dashboard ejecutivo interactivo con filtros desplegables, tablas resumen (`SUMIFS`) y auditoría de calidad de datos (`Data_Quality`).
2. `Prepaid Intern - Prueba Técnica y Comercial 2.docx` — Informe ejecutivo completo (editable) con análisis comercial, gráficas HD, Data Quality y resolución SQL + diagrama de Venn.
3. `Prepaid Intern - Prueba Técnica y Comercial 2.pdf` — Versión PDF del informe ejecutivo para lectura directa.

### Recursos Complementarios (Opcionales)

- **Repositorio de código reproducible (Python + SQL/DuckDB + Pipeline):** https://github.com/bapatata688/prueba_tecnica_tigo
- **Dashboard interactivo en Google Looker Studio:** https://datastudio.google.com/reporting/6c35f911-aaf1-41e1-9e09-ef03d1e7e950

Quedo atento a cualquier consulta o comentario adicional, así como a los siguientes pasos del proceso.

Cordialmente,

**Diego Escobar**  
`diegoalejandroescobarahona1@gmail.com`
