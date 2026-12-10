"""Generate 6 high-resolution (300 DPI) executive charts for TechPro 2027."""

import json
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import Rectangle
import numpy as np

from config import CHARTS_DIR, DATA_PROCESSED_DIR, MONTH_ABBR, PALETTE


def load_commercial_metrics() -> dict[str, Any]:
    """Load verified commercial metrics JSON as the single source of truth."""
    metrics_path = DATA_PROCESSED_DIR / "commercial_metrics.json"
    with open(metrics_path, encoding="utf-8") as fh:
        return json.load(fh)


def configure_style() -> None:
    """Apply sober thesis-grade typography and clean editorial styling."""
    plt.rcParams.update(
        {
            "figure.facecolor": "#FFFFFF",
            "axes.facecolor": "#FFFFFF",
            "axes.edgecolor": PALETTE["BORDER"],
            "axes.linewidth": 0.85,
            "axes.titlesize": 12.5,
            "axes.titleweight": "bold",
            "axes.titlecolor": PALETTE["DARK"],
            "axes.labelsize": 10.0,
            "axes.labelcolor": PALETTE["SLATE"],
            "xtick.color": PALETTE["SLATE"],
            "ytick.color": PALETTE["SLATE"],
            "xtick.labelsize": 9.3,
            "ytick.labelsize": 9.3,
            "font.family": "sans-serif",
            "font.sans-serif": ["DejaVu Sans", "Arial", "Segoe UI"],
            "grid.color": "#E6E9EE",
            "grid.linestyle": ":",
            "grid.linewidth": 0.65,
            "text.parse_math": False,
        }
    )


def style_axes(ax: plt.Axes, grid_axis: str = "y") -> None:
    """Despine top/right borders and enable subtle dashed gridlines."""
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(PALETTE["BORDER"])
    ax.spines["bottom"].set_color(PALETTE["BORDER"])
    if grid_axis in ("x", "y", "both"):
        ax.grid(axis=grid_axis, alpha=0.8, zorder=0)
    else:
        ax.grid(False)
    ax.set_axisbelow(True)


def add_header_and_footer(
    fig: plt.Figure,
    title: str,
    subtitle: str,
    source: str = "Fuente: DB TechPro 2027 (n = 42,066 registros | Ventas totales: $234.05M USD).",
) -> None:
    """Add uniform thesis-grade serif title, subtitle, and source footer to a figure."""
    fig.text(
        0.04,
        0.955,
        title,
        fontsize=13.8,
        fontweight="bold",
        fontfamily="serif",
        color=PALETTE["NAVY"],
        ha="left",
        va="top",
    )
    fig.text(
        0.04,
        0.908,
        subtitle,
        fontsize=9.8,
        fontfamily="serif",
        style="italic",
        color=PALETTE["SLATE"],
        ha="left",
        va="top",
    )
    fig.text(
        0.04,
        0.015,
        source,
        fontsize=8.1,
        color=PALETTE["SLATE"],
        ha="left",
        va="bottom",
        style="italic",
    )


def save_chart(fig: plt.Figure, filename: str) -> Path:
    """Save figure at 300 DPI and release memory."""
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = CHARTS_DIR / filename
    fig.savefig(out_path, dpi=300, facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


def chart_01_monthly_trend(metrics: dict[str, Any]) -> Path:
    """01: Monthly stacked bar (Software + Hardware) + total trend highlighting Dec peak."""
    rows = sorted(metrics["mes_producto"], key=lambda r: r["MES_NUM"])
    months = [MONTH_ABBR[r["MES_NUM"]] for r in rows]
    sw = np.array([r["SOFTWARE"] / 1e6 for r in rows])
    hw = np.array([r["HARDWARE"] / 1e6 for r in rows])
    totals = np.array([r["TOTAL"] / 1e6 for r in rows])
    avg_jan_nov = metrics["kpis"]["avg_jan_nov_sales"] / 1e6

    fig, ax = plt.subplots(figsize=(11.5, 6.2))
    fig.subplots_adjust(left=0.075, right=0.97, top=0.83, bottom=0.12)
    style_axes(ax, grid_axis="y")

    x = np.arange(len(months))
    width = 0.62

    ax.bar(
        x,
        sw,
        width=width,
        color=PALETTE["NAVY"],
        label="Software ($206.82M | 88.4%)",
        zorder=3,
    )
    hw_colors = [PALETTE["CYAN"]] * 11 + [PALETTE["GOLD"]]
    ax.bar(
        x,
        hw,
        bottom=sw,
        width=width,
        color=hw_colors,
        label="Hardware ($27.23M | 11.6%)",
        zorder=3,
    )

    ax.plot(
        x,
        totals,
        color=PALETTE["DARK"],
        marker="o",
        markersize=5,
        linewidth=1.8,
        linestyle="-",
        label="Venta Total Mensual",
        zorder=5,
    )

    ax.axhline(
        avg_jan_nov,
        color=PALETTE["SLATE"],
        linestyle="--",
        linewidth=1.2,
        zorder=2,
        label=f"Promedio Ene–Nov (${avg_jan_nov:.2f}M)",
    )

    for idx, (tot, hw_val) in enumerate(zip(totals, hw)):
        is_dec = idx == 11
        is_feb = idx == 1
        label_color = PALETTE["NAVY"] if is_dec else (PALETTE["CORAL"] if is_feb else PALETTE["DARK"])
        weight = "bold" if (is_dec or is_feb) else "normal"
        y_offset = 0.75 if idx in (8, 10) else 0.55
        ax.text(
            x[idx],
            tot + y_offset,
            f"${tot:.2f}M",
            ha="center",
            va="bottom",
            fontsize=8.6 if not is_dec else 9.8,
            fontweight=weight,
            color=label_color,
            bbox=dict(boxstyle="round,pad=0.12", facecolor="#FFFFFF", edgecolor="none", alpha=0.82),
            zorder=6,
        )
        if is_dec:
            ax.text(
                x[idx],
                sw[idx] + hw_val / 2,
                f"HW\n${hw_val:.2f}M",
                ha="center",
                va="center",
                fontsize=8.0,
                fontweight="bold",
                color=PALETTE["DARK"],
                zorder=6,
            )

    # Callout boxes with generous headroom and sober thesis palette
    ax.annotate(
        "Pico Diciembre: $29.15M (+45.2% MoM)\nHardware explota +358.2% ($1.75M -> $8.01M)",
        xy=(11, totals[11] + 2.1),
        xytext=(8.35, 31.8),
        ha="center",
        va="center",
        fontsize=8.7,
        fontweight="bold",
        color=PALETTE["DARK"],
        bbox=dict(boxstyle="round,pad=0.45", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["GOLD"], lw=0.95),
        arrowprops=dict(arrowstyle="->", color=PALETTE["GOLD"], lw=1.25, connectionstyle="arc3,rad=-0.12"),
        zorder=7,
    )

    ax.annotate(
        "Piso anual: Feb $16.61M (-11.8% MoM)",
        xy=(1, totals[1] + 1.8),
        xytext=(1.85, 25.4),
        ha="center",
        va="center",
        fontsize=8.4,
        color=PALETTE["CORAL"],
        fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.35", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["CORAL"], lw=0.9),
        arrowprops=dict(arrowstyle="->", color=PALETTE["CORAL"], lw=1.1, connectionstyle="arc3,rad=0.15"),
        zorder=7,
    )

    ax.set_xticks(x)
    ax.set_xticklabels(months, fontweight="bold")
    ax.set_ylim(0, 38.0)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}M"))
    ax.set_ylabel("Ventas Mensuales (USD Millones)")
    ax.legend(loc="upper left", frameon=True, facecolor="#FFFFFF", edgecolor=PALETTE["BORDER"], fontsize=8.7, ncol=2)

    add_header_and_footer(
        fig,
        "Tendencia Mensual de Ventas 2027: Software vs. Hardware",
        "Meseta estable Ene–Nov ($16.61M–$20.50M) seguida de un salto extraordinario en Diciembre impulsado por Hardware (+358.2%)",
    )
    return save_chart(fig, "01_monthly_trend_dec_spike.png")


def chart_02_channel_product_mix(metrics: dict[str, Any]) -> Path:
    """02: Horizontal stacked bar chart by channel split into Software vs Hardware."""
    rows = metrics["canal_producto"]
    total_all = metrics["kpis"]["total_sales"]
    # Sort ascending for horizontal plot so largest is at top
    rows_sorted = sorted(rows, key=lambda r: r["TOTAL"])

    channels = [r["CANAL"] for r in rows_sorted]
    sw = np.array([r["SOFTWARE"] / 1e6 for r in rows_sorted])
    hw = np.array([r["HARDWARE"] / 1e6 for r in rows_sorted])
    totals = np.array([r["TOTAL"] / 1e6 for r in rows_sorted])
    shares = [r["TOTAL"] / total_all * 100 for r in rows_sorted]
    sw_pcts = [r["SOFTWARE_PCT"] for r in rows_sorted]
    hw_pcts = [r["HARDWARE_PCT"] for r in rows_sorted]

    fig, ax = plt.subplots(figsize=(11.2, 5.6))
    fig.subplots_adjust(left=0.13, right=0.95, top=0.81, bottom=0.14)
    style_axes(ax, grid_axis="x")

    y = np.arange(len(channels))
    height = 0.56

    ax.barh(y, sw, height=height, color=PALETTE["NAVY"], label="Software ($206.82M | 88.4%)", zorder=3)
    ax.barh(y, hw, left=sw, height=height, color=PALETTE["CYAN"], label="Hardware ($27.23M | 11.6%)", zorder=3)

    for idx in range(len(channels)):
        # Inside bar labels only if wide enough
        if sw[idx] >= 25:
            ax.text(
                sw[idx] / 2,
                y[idx],
                f"SW: ${sw[idx]:.2f}M ({sw_pcts[idx]:.1f}%)",
                ha="center",
                va="center",
                color="#FFFFFF",
                fontsize=9.0,
                fontweight="bold",
                zorder=4,
            )
        if hw[idx] >= 12:
            ax.text(
                sw[idx] + hw[idx] / 2,
                y[idx],
                f"HW: ${hw[idx]:.2f}M",
                ha="center",
                va="center",
                color="#FFFFFF",
                fontsize=8.3,
                fontweight="bold",
                zorder=4,
            )
        # Right-hand total label
        extra = ""
        if channels[idx] in ("RETAIL", "OWN STORES"):
            extra = f"  [SW {sw_pcts[idx]:.1f}% / HW {hw_pcts[idx]:.1f}%]"
        ax.text(
            totals[idx] + 1.6,
            y[idx],
            f"${totals[idx]:.2f}M ({shares[idx]:.1f}%){extra}",
            ha="left",
            va="center",
            color=PALETTE["DARK"],
            fontsize=9.5,
            fontweight="bold",
            zorder=5,
        )

    # Callout on App leading Hardware (positioned below APP bar so arrow never crosses label)
    app_idx = channels.index("APP")
    ax.annotate(
        "APP lidera Hardware:\n$14.81M (54.4% del HW total)\nvs. Dealer $9.14M (33.6%)",
        xy=(sw[app_idx] + hw[app_idx] / 2, y[app_idx] - 0.28),
        xytext=(88.0, 0.98),
        ha="left",
        va="center",
        fontsize=8.7,
        fontweight="bold",
        color=PALETTE["NAVY"],
        bbox=dict(boxstyle="round,pad=0.45", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["CYAN"], lw=0.95),
        arrowprops=dict(arrowstyle="->", color=PALETTE["CYAN"], lw=1.2, connectionstyle="arc3,rad=-0.18"),
        zorder=6,
    )

    ax.set_yticks(y)
    ax.set_yticklabels(channels, fontweight="bold", fontsize=10)
    ax.set_xlim(0, 148)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}M"))
    ax.set_xlabel("Ventas Totales 2027 (USD Millones)")
    ax.legend(loc="lower right", frameon=True, facecolor="#FFFFFF", edgecolor=PALETTE["BORDER"], fontsize=9.2)

    add_header_and_footer(
        fig,
        "Desempeño por Canal y Mix de Producto (Software vs. Hardware)",
        "Dealer concentra casi la mitad del negocio (49.7%), pero App domina la venta de Hardware (54.4% del total)",
    )
    return save_chart(fig, "02_channel_product_mix.png")


def chart_03_zone_channel_matrix(metrics: dict[str, Any]) -> Path:
    """03: Annotated heatmap (ZONA x CANAL) showing USD millions and % within zone."""
    zones_data = {r["ZONA"]: r for r in metrics["zona_canal"]}
    zone_order = ["CENTER", "EAST", "WEST"]
    channel_order = ["DEALER", "APP", "RETAIL", "OWN STORES"]

    val_m = np.zeros((len(zone_order), len(channel_order)))
    pct_zone = np.zeros((len(zone_order), len(channel_order)))
    zone_totals = {}

    for i, z in enumerate(zone_order):
        z_tot = zones_data[z]["TOTAL"]
        zone_totals[z] = z_tot / 1e6
        for j, c in enumerate(channel_order):
            v = zones_data[z][c]
            val_m[i, j] = v / 1e6
            pct_zone[i, j] = v / z_tot * 100

    fig, ax = plt.subplots(figsize=(10.8, 5.6))
    fig.subplots_adjust(left=0.15, right=0.87, top=0.80, bottom=0.17)

    cmap = LinearSegmentedColormap.from_list(
        "thesis_slate_blues", ["#F5F6F8", "#DCE4EE", "#9FB4CE", PALETTE["CYAN"], PALETTE["NAVY"]]
    )
    im = ax.imshow(pct_zone, cmap=cmap, aspect="auto", vmin=0, vmax=60)

    cbar = fig.colorbar(im, ax=ax, fraction=0.032, pad=0.03)
    cbar.set_label("% Participación dentro de la Zona", fontsize=9.5, color=PALETTE["SLATE"])
    cbar.ax.tick_params(labelsize=8.8)

    for i, z in enumerate(zone_order):
        for j, c in enumerate(channel_order):
            pct = pct_zone[i, j]
            usd = val_m[i, j]
            text_color = "#FFFFFF" if pct >= 34 else PALETTE["DARK"]
            ax.text(
                j,
                i,
                f"${usd:.2f}M\n({pct:.1f}%)",
                ha="center",
                va="center",
                fontsize=10.5,
                fontweight="bold",
                color=text_color,
                zorder=4,
            )

    # Highlight strategic gap cells: West Retail (i=2, j=2) and East App (i=1, j=1)
    gaps = [
        (2, 2, "BRECHA WEST RETAIL\n7.5% ($5.71M)"),
        (1, 1, "BRECHA EAST APP\n27.2% ($20.93M)"),
    ]
    for row_i, col_j, tag in gaps:
        rect = Rectangle(
            (col_j - 0.48, row_i - 0.48),
            0.96,
            0.96,
            fill=False,
            edgecolor=PALETTE["CORAL"],
            linewidth=2.0,
            linestyle="-",
            zorder=5,
        )
        ax.add_patch(rect)
        ax.text(
            col_j,
            row_i + 0.36,
            tag.split("\n")[0],
            ha="center",
            va="center",
            fontsize=7.3,
            fontweight="bold",
            color=PALETTE["CORAL"],
            bbox=dict(boxstyle="round,pad=0.15", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["CORAL"], lw=0.8),
            zorder=6,
        )

    ax.set_xticks(np.arange(len(channel_order)))
    ax.set_xticklabels(channel_order, fontweight="bold", fontsize=10.5)
    ax.set_yticks(np.arange(len(zone_order)))
    ax.set_yticklabels([f"{z}\n(${zone_totals[z]:.2f}M)" for z in zone_order], fontweight="bold", fontsize=10)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(PALETTE["BORDER"])
    ax.spines["bottom"].set_color(PALETTE["BORDER"])

    fig.text(
        0.04,
        0.068,
        "Focos de expansión 2028 (en rojo): Retail en West representa solo 7.5% vs. 19.6% en Center; App en East alcanza 27.2% vs. 38.2% en West.",
        fontsize=8.4,
        fontweight="bold",
        color=PALETTE["CORAL"],
    )

    add_header_and_footer(
        fig,
        "Matriz Geográfica Zona × Canal (Ventas USD y % dentro de cada Zona)",
        "Zonas equilibradas en volumen (~$77M–$80M), pero con fuertes oportunidades de captura por canal",
    )
    return save_chart(fig, "03_zone_channel_matrix.png")


def chart_04_state_pareto(metrics: dict[str, Any]) -> Path:
    """04: Horizontal Pareto ranking of all 14 states sorted descending."""
    states = sorted(metrics["by_state"], key=lambda r: r["RANK"])
    # Reverse so Rank 1 (Texas) sits at the top
    states_rev = list(reversed(states))

    labels = [f"#{r['RANK']} {r['ESTADO']} ({r['ZONA']})" for r in states_rev]
    sales_m = np.array([r["VENTA"] / 1e6 for r in states_rev])
    shares = [r["SHARE_PCT"] for r in states_rev]
    cum_shares = [r["CUM_SHARE_PCT"] for r in states_rev]
    ranks = [r["RANK"] for r in states_rev]

    colors = [
        PALETTE["NAVY"] if rk <= 5 else (PALETTE["CYAN"] if rk <= 10 else PALETTE["SLATE"])
        for rk in ranks
    ]

    fig, ax = plt.subplots(figsize=(11.5, 7.2))
    fig.subplots_adjust(left=0.22, right=0.95, top=0.84, bottom=0.10)
    style_axes(ax, grid_axis="x")

    y = np.arange(len(states_rev))
    ax.barh(y, sales_m, height=0.64, color=colors, zorder=3)

    for idx in range(len(states_rev)):
        is_top1 = ranks[idx] == 1
        ax.text(
            sales_m[idx] + 0.6,
            y[idx],
            f"${sales_m[idx]:.2f}M ({shares[idx]:.1f}%) · Acum. {cum_shares[idx]:.1f}%",
            ha="left",
            va="center",
            fontsize=8.7 if not is_top1 else 9.3,
            fontweight="bold" if ranks[idx] <= 5 else "normal",
            color=PALETTE["NAVY"] if is_top1 else PALETTE["DARK"],
            zorder=4,
        )

    # Separator line below Top 5 (between rank 5 and rank 6)
    ax.axhline(8.5, color=PALETTE["GOLD"], linestyle="--", linewidth=1.4, zorder=4)
    ax.text(
        70.5,
        8.68,
        "Top 5 Estados = 59.9% ($140.10M)",
        ha="right",
        va="bottom",
        fontsize=9.1,
        fontweight="bold",
        color=PALETTE["DARK"],
        bbox=dict(boxstyle="round,pad=0.35", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["GOLD"], lw=0.95),
        zorder=5,
    )

    # Highlight Texas callout well clear of #3 New York label
    ax.annotate(
        "Líder absoluto: TEXAS $43.84M (18.7%)\nTicket prom. $11,810 (2.1x media nacional)",
        xy=(sales_m[-1], y[-1]),
        xytext=(44.8, 10.75),
        ha="left",
        va="center",
        fontsize=8.5,
        fontweight="bold",
        color=PALETTE["NAVY"],
        bbox=dict(boxstyle="round,pad=0.4", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["NAVY"], lw=0.95),
        arrowprops=dict(arrowstyle="->", color=PALETTE["NAVY"], lw=1.2, connectionstyle="arc3,rad=-0.15"),
        zorder=6,
    )

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=9.2, fontweight="bold")
    ax.set_xlim(0, 72.5)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}M"))
    ax.set_xlabel("Ventas Totales 2027 (USD Millones)")

    add_header_and_footer(
        fig,
        "Concentración Geográfica (Pareto): Ranking de los 14 Estados",
        "Los 5 mercados principales concentran 59.9% de la facturación anual; Top 7 alcanza 76.4%",
    )
    return save_chart(fig, "04_state_pareto.png")


def chart_05_dec_lift_channels(metrics: dict[str, Any]) -> Path:
    """05: Bar chart of December lift % vs Jan-Nov monthly average by channel."""
    rows = sorted(metrics["dec_lift_channel"], key=lambda r: r["LIFT_PCT"], reverse=True)
    channels = [r["CANAL"] for r in rows]
    lifts = [r["LIFT_PCT"] for r in rows]
    avgs_m = [r["PROM_ENE_NOV"] / 1e6 for r in rows]
    decs_m = [r["DICIEMBRE"] / 1e6 for r in rows]

    bar_colors = [
        PALETTE["MINT"] if r["CANAL"] == "APP" else (PALETTE["CORAL"] if r["LIFT_PCT"] < 0 else PALETTE["CYAN"])
        for r in rows
    ]

    fig, ax = plt.subplots(figsize=(10.5, 5.8))
    fig.subplots_adjust(left=0.10, right=0.95, top=0.81, bottom=0.14)
    style_axes(ax, grid_axis="y")

    x = np.arange(len(channels))
    bars = ax.bar(x, lifts, width=0.52, color=bar_colors, zorder=3)
    ax.axhline(0, color=PALETTE["DARK"], linewidth=1.1, zorder=4)

    for idx, bar in enumerate(bars):
        val = lifts[idx]
        sign = "+" if val > 0 else ""
        va = "bottom" if val >= 0 else "top"
        offset = 3.2 if val >= 0 else -3.5
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            val + offset,
            f"{sign}{val:.1f}%\n(${avgs_m[idx]:.2f}M -> ${decs_m[idx]:.2f}M)",
            ha="center",
            va=va,
            fontsize=9.2,
            fontweight="bold",
            color=PALETTE["CORAL"] if val < 0 else PALETTE["DARK"],
            zorder=5,
        )

    ax.set_xticks(x)
    ax.set_xticklabels(channels, fontweight="bold", fontsize=10.5)
    ax.set_ylim(-55, 130)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Variación % Diciembre vs. Promedio Ene–Nov")

    ax.annotate(
        "Divergencia crítica Q4:\nAPP duplica su venta (+103.5%)\nmientras OWN STORES cae -31.8%",
        xy=(3, -31.8),
        xytext=(2.05, 82),
        ha="center",
        va="center",
        fontsize=8.9,
        fontweight="bold",
        color=PALETTE["DARK"],
        bbox=dict(boxstyle="round,pad=0.45", facecolor=PALETTE["IVORY"], edgecolor=PALETTE["CORAL"], lw=0.95),
        arrowprops=dict(arrowstyle="->", color=PALETTE["CORAL"], lw=1.2, connectionstyle="arc3,rad=-0.2"),
        zorder=6,
    )

    add_header_and_footer(
        fig,
        "Lift Estacional de Diciembre por Canal (vs. Promedio Mensual Ene–Nov)",
        "Fuerte aceleración digital en App (+103.5%) frente a contracción atípica de Tiendas Propias (-31.8%)",
    )
    return save_chart(fig, "05_dec_lift_channels.png")


def chart_06_own_stores_vs_app(metrics: dict[str, Any]) -> Path:
    """06: Dual-panel monthly comparison (Index Jan=100 & Absolute $M) APP vs OWN STORES."""
    rows = sorted(metrics["mes_canal"], key=lambda r: r["MES_NUM"])
    months = [MONTH_ABBR[r["MES_NUM"]] for r in rows]
    app_m = np.array([r["APP"] / 1e6 for r in rows])
    own_m = np.array([r["OWN STORES"] / 1e6 for r in rows])

    app_idx = app_m / app_m[0] * 100.0
    own_idx = own_m / own_m[0] * 100.0
    x = np.arange(len(months))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 5.8))
    fig.subplots_adjust(left=0.07, right=0.93, top=0.79, bottom=0.14, wspace=0.26)

    # Panel 1: Indexed Jan = 100
    style_axes(ax1, grid_axis="y")
    ax1.axvspan(8.5, 11.5, color=PALETTE["IVORY"], alpha=0.85, zorder=1, label="Ventana Q4 (Oct–Dic)")
    ax1.axhline(100, color=PALETTE["SLATE"], linestyle=":", linewidth=1.1, zorder=2)
    ax1.plot(x, app_idx, color=PALETTE["CYAN"], marker="o", lw=2.3, ms=5.2, label="APP (Índice Ene=100)", zorder=4)
    ax1.plot(x, own_idx, color=PALETTE["CORAL"], marker="s", lw=2.3, ms=5.2, label="OWN STORES (Índice Ene=100)", zorder=4)

    ax1.text(11, app_idx[-1] + 8, f"{app_idx[-1]:.0f}", ha="center", va="bottom", fontsize=9, fontweight="bold", color=PALETTE["NAVY"])
    ax1.text(10, own_idx[10] - 12, f"{own_idx[10]:.0f} (piso)", ha="center", va="top", fontsize=8.5, fontweight="bold", color=PALETTE["CORAL"])
    ax1.text(11, own_idx[-1] + 7, f"{own_idx[-1]:.0f}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=PALETTE["CORAL"])

    ax1.set_title("A. Trayectoria Indexada (Enero = 100)", fontsize=10.8, fontweight="bold", fontfamily="serif", color=PALETTE["DARK"], pad=10)
    ax1.set_xticks(x)
    ax1.set_xticklabels(months, fontsize=8.8, fontweight="bold")
    ax1.set_ylim(0, 260)
    ax1.set_ylabel("Índice Base Enero = 100")
    ax1.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="#FFFFFF", edgecolor=PALETTE["BORDER"])

    # Panel 2: Dual-axis absolute sales ($M) to reveal scale + trajectory
    style_axes(ax2, grid_axis="y")
    ax2.axvspan(8.5, 11.5, color=PALETTE["IVORY"], alpha=0.85, zorder=1)
    l1 = ax2.plot(x, app_m, color=PALETTE["NAVY"], marker="o", lw=2.3, ms=5.2, label="APP ($M, eje izq.)", zorder=4)
    ax2.set_ylabel("Ventas APP (USD Millones)", color=PALETTE["NAVY"], fontweight="bold")
    ax2.tick_params(axis="y", labelcolor=PALETTE["NAVY"])
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}M"))
    ax2.set_ylim(0, 15.5)

    ax2_r = ax2.twinx()
    ax2_r.spines["top"].set_visible(False)
    ax2_r.spines["left"].set_visible(False)
    ax2_r.spines["right"].set_color(PALETTE["CORAL"])
    l2 = ax2_r.plot(x, own_m * 1000, color=PALETTE["CORAL"], marker="s", lw=2.1, ms=5.0, linestyle="--", label="OWN STORES ($K, eje der.)", zorder=5)
    ax2_r.set_ylabel("Ventas OWN STORES (Miles USD)", color=PALETTE["CORAL"], fontweight="bold")
    ax2_r.tick_params(axis="y", labelcolor=PALETTE["CORAL"])
    ax2_r.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}K"))
    ax2_r.set_ylim(0, 495)

    ax2.text(11, app_m[-1] + 0.45, f"${app_m[-1]:.2f}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=PALETTE["NAVY"])
    ax2_r.text(0.25, own_m[0] * 1000 + 8, f"${own_m[0]*1000:.0f}K", ha="left", va="center", fontsize=8.4, fontweight="bold", color=PALETTE["CORAL"])
    ax2_r.text(11, own_m[-1] * 1000 - 24, f"${own_m[-1]*1000:.0f}K", ha="center", va="top", fontsize=8.4, fontweight="bold", color=PALETTE["CORAL"])

    ax2.set_title("B. Ventas Absolutas: APP ($M) vs. OWN STORES ($K)", fontsize=10.8, fontweight="bold", fontfamily="serif", color=PALETTE["DARK"], pad=10)
    ax2.set_xticks(x)
    ax2.set_xticklabels(months, fontsize=8.8, fontweight="bold")
    lines = l1 + l2
    labels = [ln.get_label() for ln in lines]
    ax2.legend(lines, labels, loc="upper left", fontsize=8.3, frameon=True, facecolor="#FFFFFF", edgecolor=PALETTE["BORDER"])

    add_header_and_footer(
        fig,
        "Divergencia Mensual APP vs. OWN STORES (2027)",
        "Mientras APP crece +126.5% entre Enero y Diciembre ($5.49M -> $12.45M), OWN STORES pierde 58.8% ($363K -> $149K)",
    )
    return save_chart(fig, "06_own_stores_vs_app_monthly.png")


def main() -> None:
    """Generate all 6 executive charts in assets/charts/."""
    configure_style()
    metrics = load_commercial_metrics()
    generated = [
        chart_01_monthly_trend(metrics),
        chart_02_channel_product_mix(metrics),
        chart_03_zone_channel_matrix(metrics),
        chart_04_state_pareto(metrics),
        chart_05_dec_lift_channels(metrics),
        chart_06_own_stores_vs_app(metrics),
    ]
    for path in generated:
        print(f"Generated: {path} ({path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
