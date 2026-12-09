"""Data quality profiling and anomaly detection for DB TechPro and DB Streaming."""

import json
import openpyxl
import pandas as pd
from config import DATA_PROCESSED_DIR, MONTH_NUM_TO_NAME, RAW_XLSX_PATH


def profile_techpro(xlsx_path) -> tuple[dict, pd.DataFrame]:
    """Profile DB TechPro and return a structured quality report plus anomaly rows."""
    df = pd.read_excel(xlsx_path, sheet_name="DB TechPro")
    df["FECHA_DT"] = pd.to_datetime(df["FECHA"])
    df["EXCEL_ROW"] = df.index + 2  # 1-based Excel row with header at row 1

    total_rows = int(len(df))
    total_sales = float(df["VENTA"].sum())

    # 1. Nulls and whitespace/case checks
    null_counts = {col: int(df[col].isnull().sum()) for col in df.columns if col not in {"FECHA_DT", "EXCEL_ROW"}}
    whitespace_issues = {}
    for col in ["ANIO_MES", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO"]:
        s = df[col].astype(str)
        whitespace_issues[col] = int((s != s.str.strip()).sum())

    # 2. Temporal & hierarchy consistency
    expected_mes = df["FECHA_DT"].dt.month.map(MONTH_NUM_TO_NAME)
    month_mismatches = int((df["ANIO_MES"].astype(str).str.strip().str.upper() != expected_mes).sum())
    state_zone_multi = df.groupby("ESTADO")["ZONA"].nunique()
    state_zone_conflicts = state_zone_multi[state_zone_multi > 1].to_dict()

    # 3. Value anomalies: negative, zero, outliers
    neg_mask = df["VENTA"] < 0
    zero_mask = df["VENTA"] == 0
    dup_exact_mask = df.duplicated(
        subset=["ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"],
        keep="first",
    )
    dup_all_mask = df.duplicated(
        subset=["ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"],
        keep=False,
    )

    grain_cols = ["FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO"]
    grain_counts = df.groupby(grain_cols).size()
    multi_grain_groups = int((grain_counts > 1).sum())
    multi_grain_extra_rows = int(df.duplicated(subset=grain_cols, keep="first").sum())

    # Build anomalies detail DataFrame
    anomalies_parts = []
    if neg_mask.any():
        neg_df = df.loc[neg_mask, ["EXCEL_ROW", "ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].copy()
        neg_df["TIPO_ANOMALIA"] = "VENTA_NEGATIVA"
        neg_df["SEVERIDAD"] = "MEDIA"
        neg_df["OBSERVACION"] = "Posible devolución o nota de crédito sin identificador de transacción"
        anomalies_parts.append(neg_df)

    if dup_all_mask.any():
        dup_df = df.loc[dup_all_mask, ["EXCEL_ROW", "ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].copy()
        dup_df["TIPO_ANOMALIA"] = "DUPLICADO_EXACTO"
        dup_df["SEVERIDAD"] = "BAJA"
        dup_df["OBSERVACION"] = "Fila repetida exacta en grano diario sin transaction_id"
        anomalies_parts.append(dup_df)

    if zero_mask.any():
        z_df = df.loc[zero_mask, ["EXCEL_ROW", "ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].copy()
        z_df["TIPO_ANOMALIA"] = "VENTA_CERO"
        z_df["SEVERIDAD"] = "INFORMATIVA"
        z_df["OBSERVACION"] = "Registro con monto $0.00 (impacta promedio por registro)"
        anomalies_parts.append(z_df)

    anomalies_df = pd.concat(anomalies_parts, ignore_index=True) if anomalies_parts else pd.DataFrame()
    if not anomalies_df.empty:
        anomalies_df["FECHA"] = pd.to_datetime(anomalies_df["FECHA"]).dt.strftime("%Y-%m-%d")

    neg_sum = float(df.loc[neg_mask, "VENTA"].sum())
    dup_extra_sum = float(df.loc[dup_exact_mask, "VENTA"].sum())

    zero_breakdown = (
        df.loc[zero_mask]
        .groupby(["CANAL", "TIPO_PRODUCTO"])
        .size()
        .reset_index(name="REGISTROS_CERO")
        .sort_values("REGISTROS_CERO", ascending=False)
        .to_dict(orient="records")
    )

    neg_records = df.loc[neg_mask, ["EXCEL_ROW", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].copy()
    neg_records["FECHA"] = pd.to_datetime(neg_records["FECHA"]).dt.strftime("%Y-%m-%d")

    dup_records = df.loc[dup_exact_mask, ["EXCEL_ROW", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].copy()
    dup_records["FECHA"] = pd.to_datetime(dup_records["FECHA"]).dt.strftime("%Y-%m-%d")

    q1 = float(df["VENTA"].quantile(0.25))
    q3 = float(df["VENTA"].quantile(0.75))
    iqr = q3 - q1

    report = {
        "dataset": "DB TechPro",
        "rows": total_rows,
        "columns": 7,
        "date_range": {
            "min": df["FECHA_DT"].min().strftime("%Y-%m-%d"),
            "max": df["FECHA_DT"].max().strftime("%Y-%m-%d"),
            "unique_dates": int(df["FECHA_DT"].nunique()),
        },
        "cardinality": {
            "ANIO_MES": int(df["ANIO_MES"].nunique()),
            "ZONA": int(df["ZONA"].nunique()),
            "ESTADO": int(df["ESTADO"].nunique()),
            "CANAL": int(df["CANAL"].nunique()),
            "TIPO_PRODUCTO": int(df["TIPO_PRODUCTO"].nunique()),
        },
        "completeness": {
            "null_counts": null_counts,
            "total_nulls": int(sum(null_counts.values())),
            "whitespace_issues": whitespace_issues,
        },
        "consistency": {
            "anio_mes_vs_fecha_mismatches": month_mismatches,
            "state_to_multiple_zones": state_zone_conflicts,
            "multi_row_grain_groups": multi_grain_groups,
            "multi_row_grain_extra_rows": multi_grain_extra_rows,
            "max_rows_per_grain": int(grain_counts.max()),
        },
        "sales_distribution": {
            "total_sales": round(total_sales, 2),
            "mean": round(float(df["VENTA"].mean()), 2),
            "mean_positive_only": round(float(df.loc[df["VENTA"] > 0, "VENTA"].mean()), 2),
            "median": round(float(df["VENTA"].median()), 2),
            "std": round(float(df["VENTA"].std()), 2),
            "min": round(float(df["VENTA"].min()), 2),
            "q1": round(q1, 2),
            "q3": round(q3, 2),
            "iqr_upper_fence": round(q3 + 1.5 * iqr, 2),
            "max": round(float(df["VENTA"].max()), 2),
        },
        "anomalies": {
            "negative_sales": {
                "count": int(neg_mask.sum()),
                "pct_rows": round(float(neg_mask.sum()) / total_rows * 100, 4),
                "amount_usd": round(neg_sum, 2),
                "materiality_pct_sales": round(neg_sum / total_sales * 100, 6),
                "records": neg_records.to_dict(orient="records"),
            },
            "zero_sales": {
                "count": int(zero_mask.sum()),
                "pct_rows": round(float(zero_mask.sum()) / total_rows * 100, 4),
                "amount_usd": 0.0,
                "breakdown_canal_producto": zero_breakdown,
            },
            "exact_duplicates": {
                "extra_duplicate_rows": int(dup_exact_mask.sum()),
                "total_involved_rows": int(dup_all_mask.sum()),
                "pct_rows": round(float(dup_exact_mask.sum()) / total_rows * 100, 4),
                "amount_usd": round(dup_extra_sum, 2),
                "materiality_pct_sales": round(dup_extra_sum / total_sales * 100, 6),
                "records": dup_records.to_dict(orient="records"),
            },
            "total_official_preserved": round(total_sales, 2),
            "hypothetical_cleaned_total": round(total_sales - neg_sum - dup_extra_sum, 2),
        },
        "engineering_recommendations": [
            "Incorporar clave primaria transaction_id / order_id para distinguir transacciones legítimas repetidas de duplicados reales de ingesta.",
            "Separar explícitamente notas de crédito/devoluciones mediante columna tipo_movimiento o flag_devolucion en lugar de mezclar montos negativos en VENTA.",
            "Filtrar o etiquetar registros en $0.00 al calcular KPIs de ticket promedio para evitar sesgo a la baja en Dealer-Software (185 de 237 ceros).",
            "Automatizar pruebas de esquema y calidad (Great Expectations / dbt tests) para validar nulls, rangos de fecha y mapeo Estado-Zona en cada carga.",
        ],
    }
    return report, anomalies_df


def profile_streaming(xlsx_path) -> dict:
    """Profile DB Streaming tables for completeness and duplicate subscribers."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["DB Streaming"]
    starts = [("Netflix", 2), ("Amazon Prime", 6), ("Disney +", 10), ("HBO Max", 14)]
    tables = {}
    for name, col_start in starts:
        rows = []
        for r in range(4, 14):
            rows.append(
                {
                    "Plataforma": ws.cell(r, col_start).value,
                    "Cliente": ws.cell(r, col_start + 1).value,
                    "Precio": ws.cell(r, col_start + 2).value,
                }
            )
        tdf = pd.DataFrame(rows)
        tables[name] = {
            "rows": int(len(tdf)),
            "nulls": int(tdf.isnull().sum().sum()),
            "unique_clients": int(tdf["Cliente"].nunique()),
            "min_price": float(tdf["Precio"].min()),
            "max_price": float(tdf["Precio"].max()),
        }
    return {"dataset": "DB Streaming", "tables": tables}


def main() -> None:
    DATA_PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    techpro_report, anomalies_df = profile_techpro(RAW_XLSX_PATH)
    streaming_report = profile_streaming(RAW_XLSX_PATH)

    full_report = {
        "techpro": techpro_report,
        "streaming": streaming_report,
    }
    report_path = DATA_PROCESSED_DIR / "data_quality_report.json"
    report_path.write_text(json.dumps(full_report, indent=2, ensure_ascii=False), encoding="utf-8")

    anomalies_path = DATA_PROCESSED_DIR / "anomalies_detail.csv"
    anomalies_df.to_csv(anomalies_path, index=False, encoding="utf-8-sig")

    print(f"[01_data_quality] Saved {report_path}")
    print(f"[01_data_quality] Saved {anomalies_path} ({len(anomalies_df)} rows)")
    print(
        f"[01_data_quality] Total VENTA={techpro_report['sales_distribution']['total_sales']:,.2f} | "
        f"Nulls={techpro_report['completeness']['total_nulls']} | "
        f"Neg={techpro_report['anomalies']['negative_sales']['count']} | "
        f"Zero={techpro_report['anomalies']['zero_sales']['count']} | "
        f"ExactDup={techpro_report['anomalies']['exact_duplicates']['extra_duplicate_rows']}"
    )


if __name__ == "__main__":
    main()
