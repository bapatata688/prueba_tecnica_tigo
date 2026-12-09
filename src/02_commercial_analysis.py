"""Commercial analytics computation and Looker Studio dataset export."""

import json
import pandas as pd
from config import (
    DATA_PROCESSED_DIR,
    DAY_NAME_ES,
    MONTH_ABBR,
    MONTH_ORDER,
    RAW_XLSX_PATH,
)


def compute_commercial_metrics(df: pd.DataFrame) -> tuple[dict, pd.DataFrame, dict[str, pd.DataFrame]]:
    """Compute all official KPIs, cross-tabs, seasonality, and Looker-enriched DataFrame."""
    df = df.copy()
    df["FECHA_DT"] = pd.to_datetime(df["FECHA"])
    df["MES_NUM"] = df["FECHA_DT"].dt.month
    df["MES_ABBR"] = df["MES_NUM"].map(MONTH_ABBR)
    df["TRIMESTRE"] = "Q" + df["FECHA_DT"].dt.quarter.astype(str)
    df["DIA_SEMANA_NUM"] = df["FECHA_DT"].dt.dayofweek
    df["DIA_SEMANA"] = df["DIA_SEMANA_NUM"].map(DAY_NAME_ES)
    df["FECHA_ISO"] = df["FECHA_DT"].dt.strftime("%Y-%m-%d")

    # Data quality flags (without altering official sales total)
    df["ES_VENTA_CERO"] = df["VENTA"] == 0
    df["ES_VENTA_NEGATIVA"] = df["VENTA"] < 0
    df["ES_DUPLICADO_EXACTO"] = df.duplicated(
        subset=["ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"],
        keep="first",
    )

    total_sales = float(df["VENTA"].sum())
    total_rows = int(len(df))
    avg_ticket = total_sales / total_rows

    # 1. Monthly trend + MoM %
    monthly = (
        df.groupby(["MES_NUM", "ANIO_MES", "MES_ABBR"], as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("MES_NUM")
    )
    monthly["SHARE_PCT"] = monthly["VENTA"] / total_sales * 100
    monthly["MOM_PCT"] = monthly["VENTA"].pct_change() * 100
    monthly["TICKET_PROM"] = monthly["VENTA"] / monthly["REGISTROS"]

    # 2. Quarterly summary
    quarterly = (
        df.groupby("TRIMESTRE", as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("TRIMESTRE")
    )
    quarterly["SHARE_PCT"] = quarterly["VENTA"] / total_sales * 100

    # 3. By Product
    by_product = (
        df.groupby("TIPO_PRODUCTO", as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("VENTA", ascending=False)
    )
    by_product["SHARE_PCT"] = by_product["VENTA"] / total_sales * 100
    by_product["TICKET_PROM"] = by_product["VENTA"] / by_product["REGISTROS"]

    # 4. By Channel
    by_channel = (
        df.groupby("CANAL", as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("VENTA", ascending=False)
    )
    by_channel["SHARE_PCT"] = by_channel["VENTA"] / total_sales * 100
    by_channel["TICKET_PROM"] = by_channel["VENTA"] / by_channel["REGISTROS"]

    # 5. By Zone
    by_zone = (
        df.groupby("ZONA", as_index=False)
        .agg(
            VENTA=("VENTA", "sum"),
            REGISTROS=("VENTA", "count"),
            ESTADOS=("ESTADO", "nunique"),
        )
        .sort_values("VENTA", ascending=False)
    )
    by_zone["SHARE_PCT"] = by_zone["VENTA"] / total_sales * 100
    by_zone["VENTA_POR_ESTADO"] = by_zone["VENTA"] / by_zone["ESTADOS"]

    # 6. By State + Pareto
    by_state = (
        df.groupby(["ZONA", "ESTADO"], as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("VENTA", ascending=False)
        .reset_index(drop=True)
    )
    by_state["RANK"] = by_state.index + 1
    by_state["SHARE_PCT"] = by_state["VENTA"] / total_sales * 100
    by_state["CUM_SHARE_PCT"] = by_state["SHARE_PCT"].cumsum()
    by_state["TICKET_PROM"] = by_state["VENTA"] / by_state["REGISTROS"]

    # 7. Cross-tabs
    mes_producto = (
        df.pivot_table(index=["MES_NUM", "ANIO_MES"], columns="TIPO_PRODUCTO", values="VENTA", aggfunc="sum", fill_value=0)
        .reset_index()
        .sort_values("MES_NUM")
    )
    mes_producto["TOTAL"] = mes_producto["SOFTWARE"] + mes_producto["HARDWARE"]

    mes_canal = (
        df.pivot_table(index=["MES_NUM", "ANIO_MES"], columns="CANAL", values="VENTA", aggfunc="sum", fill_value=0)
        .reset_index()
        .sort_values("MES_NUM")
    )
    mes_canal["TOTAL"] = mes_canal[["DEALER", "APP", "RETAIL", "OWN STORES"]].sum(axis=1)

    canal_producto = (
        df.pivot_table(index="CANAL", columns="TIPO_PRODUCTO", values="VENTA", aggfunc="sum", fill_value=0)
        .reset_index()
    )
    canal_producto["TOTAL"] = canal_producto["SOFTWARE"] + canal_producto["HARDWARE"]
    canal_producto["SOFTWARE_PCT"] = canal_producto["SOFTWARE"] / canal_producto["TOTAL"] * 100
    canal_producto["HARDWARE_PCT"] = canal_producto["HARDWARE"] / canal_producto["TOTAL"] * 100
    canal_producto = canal_producto.sort_values("TOTAL", ascending=False)

    zona_canal = (
        df.pivot_table(index="ZONA", columns="CANAL", values="VENTA", aggfunc="sum", fill_value=0)
        .reset_index()
    )
    zona_canal["TOTAL"] = zona_canal[["DEALER", "APP", "RETAIL", "OWN STORES"]].sum(axis=1)

    zona_producto = (
        df.pivot_table(index="ZONA", columns="TIPO_PRODUCTO", values="VENTA", aggfunc="sum", fill_value=0)
        .reset_index()
    )
    zona_producto["TOTAL"] = zona_producto["SOFTWARE"] + zona_producto["HARDWARE"]

    # 8. December Lift vs Jan-Nov Average
    dec_channel = pd.DataFrame(
        {
            "CANAL": ["DEALER", "APP", "RETAIL", "OWN STORES"],
        }
    )
    m_ch = df.groupby(["MES_NUM", "CANAL"])["VENTA"].sum().unstack()
    dec_channel["PROM_ENE_NOV"] = [float(m_ch.loc[1:11, c].mean()) for c in dec_channel["CANAL"]]
    dec_channel["DICIEMBRE"] = [float(m_ch.loc[12, c]) for c in dec_channel["CANAL"]]
    dec_channel["LIFT_PCT"] = (dec_channel["DICIEMBRE"] / dec_channel["PROM_ENE_NOV"] - 1) * 100
    dec_channel = dec_channel.sort_values("LIFT_PCT", ascending=False)

    m_pr = df.groupby(["MES_NUM", "TIPO_PRODUCTO"])["VENTA"].sum().unstack()
    dec_product = pd.DataFrame({"TIPO_PRODUCTO": ["SOFTWARE", "HARDWARE"]})
    dec_product["PROM_ENE_NOV"] = [float(m_pr.loc[1:11, p].mean()) for p in dec_product["TIPO_PRODUCTO"]]
    dec_product["DICIEMBRE"] = [float(m_pr.loc[12, p]) for p in dec_product["TIPO_PRODUCTO"]]
    dec_product["LIFT_PCT"] = (dec_product["DICIEMBRE"] / dec_product["PROM_ENE_NOV"] - 1) * 100

    # 9. Top combinations (Estado x Canal x Producto)
    top_combos = (
        df.groupby(["ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO"], as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("VENTA", ascending=False)
    )
    top_combos["SHARE_PCT"] = top_combos["VENTA"] / total_sales * 100

    # 10. Day of week pattern
    by_dow = (
        df.groupby(["DIA_SEMANA_NUM", "DIA_SEMANA"], as_index=False)
        .agg(VENTA=("VENTA", "sum"), REGISTROS=("VENTA", "count"))
        .sort_values("DIA_SEMANA_NUM")
    )
    by_dow["SHARE_PCT"] = by_dow["VENTA"] / total_sales * 100

    metrics = {
        "kpis": {
            "total_sales": round(total_sales, 2),
            "total_rows": total_rows,
            "avg_ticket": round(avg_ticket, 2),
            "software_sales": round(float(by_product.loc[by_product["TIPO_PRODUCTO"] == "SOFTWARE", "VENTA"].iloc[0]), 2),
            "software_share_pct": round(float(by_product.loc[by_product["TIPO_PRODUCTO"] == "SOFTWARE", "SHARE_PCT"].iloc[0]), 2),
            "hardware_sales": round(float(by_product.loc[by_product["TIPO_PRODUCTO"] == "HARDWARE", "VENTA"].iloc[0]), 2),
            "hardware_share_pct": round(float(by_product.loc[by_product["TIPO_PRODUCTO"] == "HARDWARE", "SHARE_PCT"].iloc[0]), 2),
            "top_channel": by_channel.iloc[0]["CANAL"],
            "top_channel_sales": round(float(by_channel.iloc[0]["VENTA"]), 2),
            "top_channel_share_pct": round(float(by_channel.iloc[0]["SHARE_PCT"]), 2),
            "top_zone": by_zone.iloc[0]["ZONA"],
            "top_zone_sales": round(float(by_zone.iloc[0]["VENTA"]), 2),
            "top_zone_share_pct": round(float(by_zone.iloc[0]["SHARE_PCT"]), 2),
            "top_state": by_state.iloc[0]["ESTADO"],
            "top_state_sales": round(float(by_state.iloc[0]["VENTA"]), 2),
            "top_state_share_pct": round(float(by_state.iloc[0]["SHARE_PCT"]), 2),
            "top_5_states_share_pct": round(float(by_state.iloc[4]["CUM_SHARE_PCT"]), 2),
            "december_sales": round(float(monthly.loc[monthly["MES_NUM"] == 12, "VENTA"].iloc[0]), 2),
            "february_sales": round(float(monthly.loc[monthly["MES_NUM"] == 2, "VENTA"].iloc[0]), 2),
            "avg_jan_nov_sales": round(float(monthly.loc[monthly["MES_NUM"] < 12, "VENTA"].mean()), 2),
        },
        "monthly": monthly.round(2).to_dict(orient="records"),
        "quarterly": quarterly.round(2).to_dict(orient="records"),
        "by_product": by_product.round(2).to_dict(orient="records"),
        "by_channel": by_channel.round(2).to_dict(orient="records"),
        "by_zone": by_zone.round(2).to_dict(orient="records"),
        "by_state": by_state.round(2).to_dict(orient="records"),
        "mes_producto": mes_producto.round(2).to_dict(orient="records"),
        "mes_canal": mes_canal.round(2).to_dict(orient="records"),
        "canal_producto": canal_producto.round(2).to_dict(orient="records"),
        "zona_canal": zona_canal.round(2).to_dict(orient="records"),
        "zona_producto": zona_producto.round(2).to_dict(orient="records"),
        "dec_lift_channel": dec_channel.round(2).to_dict(orient="records"),
        "dec_lift_product": dec_product.round(2).to_dict(orient="records"),
        "top_10_combos": top_combos.head(10).round(2).to_dict(orient="records"),
        "by_dow": by_dow.round(2).to_dict(orient="records"),
    }

    looker_cols = [
        "ANIO_MES",
        "MES_NUM",
        "MES_ABBR",
        "TRIMESTRE",
        "FECHA_ISO",
        "DIA_SEMANA",
        "ZONA",
        "ESTADO",
        "CANAL",
        "TIPO_PRODUCTO",
        "VENTA",
        "ES_VENTA_CERO",
        "ES_VENTA_NEGATIVA",
        "ES_DUPLICADO_EXACTO",
    ]
    looker_df = df[looker_cols].copy()

    # Aggregated monthly cube for Google Sheets / Looker (exact totals, compact rows)
    looker_agg_df = (
        df.groupby(["MES_NUM", "ANIO_MES", "MES_ABBR", "TRIMESTRE", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO"], as_index=False)
        .agg(
            VENTA_USD=("VENTA", "sum"),
            TRANSACCIONES=("VENTA", "count"),
            REGISTROS_CERO=("ES_VENTA_CERO", "sum"),
            REGISTROS_NEGATIVOS=("ES_VENTA_NEGATIVA", "sum"),
            DUPLICADOS_EXACTOS=("ES_DUPLICADO_EXACTO", "sum"),
        )
        .sort_values(["MES_NUM", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO"])
    )
    looker_agg_df["VENTA_USD"] = looker_agg_df["VENTA_USD"].round(5)

    tables = {
        "monthly_summary": monthly,
        "by_state": by_state,
        "canal_producto": canal_producto,
        "zona_canal": zona_canal,
        "looker_monthly_cube": looker_agg_df,
    }
    return metrics, looker_df, tables


def main() -> None:
    DATA_PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    df = pd.read_excel(RAW_XLSX_PATH, sheet_name="DB TechPro")
    metrics, looker_df, tables = compute_commercial_metrics(df)

    metrics_path = DATA_PROCESSED_DIR / "commercial_metrics.json"
    metrics_path.write_text(json.dumps(metrics, indent=2, ensure_ascii=False), encoding="utf-8")

    looker_path = DATA_PROCESSED_DIR / "techpro_looker.csv"
    looker_df.to_csv(looker_path, index=False, encoding="utf-8-sig")

    for name, tdf in tables.items():
        tdf.to_csv(DATA_PROCESSED_DIR / f"{name}.csv", index=False, encoding="utf-8-sig")

    print(f"[02_commercial_analysis] Saved {metrics_path}")
    print(f"[02_commercial_analysis] Saved {looker_path} ({len(looker_df)} rows)")
    print(f"[02_commercial_analysis] Saved looker_monthly_cube.csv ({len(tables['looker_monthly_cube'])} rows)")


if __name__ == "__main__":
    main()
