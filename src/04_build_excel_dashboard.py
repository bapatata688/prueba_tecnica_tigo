"""Build the executive interactive Excel dashboard workbook for TechPro 2027."""

import json
import openpyxl
import pandas as pd
import xlsxwriter

from config import (
    DATA_PROCESSED_DIR,
    MONTH_ORDER,
    OUT_XLSX_PATH,
    PALETTE,
    RAW_XLSX_PATH,
)

TECHPRO_LAST_ROW = 42067  # 1 header + 42,066 data rows

# Shared cell ranges on 'DB TechPro'
RNG_MES = f"'DB TechPro'!$A$2:$A${TECHPRO_LAST_ROW}"
RNG_ZONA = f"'DB TechPro'!$C$2:$C${TECHPRO_LAST_ROW}"
RNG_ESTADO = f"'DB TechPro'!$D$2:$D${TECHPRO_LAST_ROW}"
RNG_CANAL = f"'DB TechPro'!$E$2:$E${TECHPRO_LAST_ROW}"
RNG_PROD = f"'DB TechPro'!$F$2:$F${TECHPRO_LAST_ROW}"
RNG_VENTA = f"'DB TechPro'!$G$2:$G${TECHPRO_LAST_ROW}"


def create_formats(wb: xlsxwriter.Workbook) -> dict:
    """Create reusable corporate workbook formats."""
    navy = PALETTE["NAVY"]
    cyan = PALETTE["CYAN"]
    dark = PALETTE["DARK"]
    slate = PALETTE["SLATE"]
    light_bg = PALETTE["LIGHT_BG"]
    light_blue = PALETTE["LIGHT_BLUE"]
    border = PALETTE["BORDER"]
    ivory = PALETTE["IVORY"]

    base = {"font_name": "Segoe UI", "font_color": dark}

    fmt = {
        "banner_title": wb.add_format(
            {**base, "bold": True, "font_size": 15, "font_color": "#FFFFFF", "bg_color": navy, "valign": "vcenter", "indent": 1}
        ),
        "banner_sub": wb.add_format(
            {**base, "font_size": 10, "font_color": light_blue, "bg_color": navy, "valign": "vcenter", "indent": 1}
        ),
        "section_hdr": wb.add_format(
            {**base, "bold": True, "font_size": 10.5, "font_color": "#FFFFFF", "bg_color": navy, "valign": "vcenter", "indent": 1}
        ),
        "tbl_hdr": wb.add_format(
            {
                **base,
                "bold": True,
                "font_size": 10,
                "font_color": "#FFFFFF",
                "bg_color": navy,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "border_color": navy,
                "text_wrap": True,
            }
        ),
        "tbl_hdr_cyan": wb.add_format(
            {
                **base,
                "bold": True,
                "font_size": 10,
                "font_color": "#FFFFFF",
                "bg_color": cyan,
                "align": "center",
                "valign": "vcenter",
                "border": 1,
                "border_color": cyan,
            }
        ),
        "filter_lbl": wb.add_format(
            {**base, "bold": True, "font_size": 9, "font_color": navy, "bg_color": light_bg, "align": "center", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "filter_val": wb.add_format(
            {**base, "bold": True, "font_size": 10.5, "font_color": navy, "bg_color": light_blue, "align": "center", "valign": "vcenter", "border": 2, "border_color": cyan}
        ),
        "note_box": wb.add_format(
            {**base, "font_size": 9.5, "font_color": slate, "bg_color": ivory, "valign": "vcenter", "text_wrap": True, "border": 1, "border_color": border, "indent": 1}
        ),
        "kpi_lbl": wb.add_format(
            {**base, "bold": True, "font_size": 9, "font_color": slate, "bg_color": light_bg, "align": "center", "valign": "vcenter", "top": 2, "top_color": cyan, "left": 1, "right": 1, "left_color": border, "right_color": border}
        ),
        "kpi_sub": wb.add_format(
            {**base, "font_size": 8.5, "font_color": slate, "bg_color": light_bg, "align": "center", "valign": "vcenter", "bottom": 1, "left": 1, "right": 1, "bottom_color": border, "left_color": border, "right_color": border}
        ),
        "kpi_curr": wb.add_format(
            {**base, "bold": True, "font_size": 16, "font_color": navy, "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "num_format": "$#,##0", "left": 1, "right": 1, "left_color": border, "right_color": border}
        ),
        "kpi_pct": wb.add_format(
            {**base, "bold": True, "font_size": 16, "font_color": navy, "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "num_format": "0.0%", "left": 1, "right": 1, "left_color": border, "right_color": border}
        ),
        "kpi_int": wb.add_format(
            {**base, "bold": True, "font_size": 16, "font_color": navy, "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "num_format": "#,##0", "left": 1, "right": 1, "left_color": border, "right_color": border}
        ),
        "cell_txt": wb.add_format(
            {**base, "font_size": 9.5, "align": "left", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "cell_txt_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "left", "valign": "vcenter", "bg_color": light_bg, "border": 1, "border_color": border}
        ),
        "cell_ctr": wb.add_format(
            {**base, "font_size": 9.5, "align": "center", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "cell_ctr_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "center", "valign": "vcenter", "bg_color": light_bg, "border": 1, "border_color": border}
        ),
        "cell_curr": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "num_format": "$#,##0", "border": 1, "border_color": border}
        ),
        "cell_curr_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "bg_color": light_bg, "num_format": "$#,##0", "border": 1, "border_color": border}
        ),
        "cell_curr_dec": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "num_format": "$#,##0.00", "border": 1, "border_color": border}
        ),
        "cell_curr_dec_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "bg_color": light_bg, "num_format": "$#,##0.00", "border": 1, "border_color": border}
        ),
        "cell_pct": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "num_format": "0.0%", "border": 1, "border_color": border}
        ),
        "cell_pct_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "bg_color": light_bg, "num_format": "0.0%", "border": 1, "border_color": border}
        ),
        "cell_pct2": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "num_format": "0.0000%", "border": 1, "border_color": border}
        ),
        "cell_int": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "num_format": "#,##0", "border": 1, "border_color": border}
        ),
        "cell_int_alt": wb.add_format(
            {**base, "font_size": 9.5, "align": "right", "valign": "vcenter", "bg_color": light_bg, "num_format": "#,##0", "border": 1, "border_color": border}
        ),
        "tot_txt": wb.add_format(
            {**base, "bold": True, "font_size": 9.5, "font_color": navy, "bg_color": light_blue, "align": "left", "valign": "vcenter", "border": 1, "border_color": navy}
        ),
        "tot_curr": wb.add_format(
            {**base, "bold": True, "font_size": 9.5, "font_color": navy, "bg_color": light_blue, "align": "right", "valign": "vcenter", "num_format": "$#,##0", "border": 1, "border_color": navy}
        ),
        "tot_curr_dec": wb.add_format(
            {**base, "bold": True, "font_size": 9.5, "font_color": navy, "bg_color": light_blue, "align": "right", "valign": "vcenter", "num_format": "$#,##0.00", "border": 1, "border_color": navy}
        ),
        "tot_pct": wb.add_format(
            {**base, "bold": True, "font_size": 9.5, "font_color": navy, "bg_color": light_blue, "align": "right", "valign": "vcenter", "num_format": "0.0%", "border": 1, "border_color": navy}
        ),
        "tot_int": wb.add_format(
            {**base, "bold": True, "font_size": 9.5, "font_color": navy, "bg_color": light_blue, "align": "right", "valign": "vcenter", "num_format": "#,##0", "border": 1, "border_color": navy}
        ),
        "badge_ok": wb.add_format(
            {**base, "bold": True, "font_size": 9, "font_color": "#2E6F5E", "bg_color": "#E6F0EC", "align": "center", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "badge_warn": wb.add_format(
            {**base, "bold": True, "font_size": 9, "font_color": "#8A5A12", "bg_color": "#FBF3E4", "align": "center", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "badge_info": wb.add_format(
            {**base, "bold": True, "font_size": 9, "font_color": navy, "bg_color": light_blue, "align": "center", "valign": "vcenter", "border": 1, "border_color": border}
        ),
        "insight_hdr": wb.add_format(
            {**base, "bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": navy, "valign": "vcenter", "indent": 1}
        ),
        "insight_txt": wb.add_format(
            {**base, "font_size": 9.5, "font_color": dark, "bg_color": ivory, "valign": "vcenter", "text_wrap": True, "border": 1, "border_color": border, "indent": 1}
        ),
        "raw_date": wb.add_format({"font_name": "Segoe UI", "font_size": 10, "num_format": "yyyy-mm-dd", "align": "center"}),
        "raw_curr": wb.add_format({"font_name": "Segoe UI", "font_size": 10, "num_format": "$#,##0.00", "align": "right"}),
        "raw_txt": wb.add_format({"font_name": "Segoe UI", "font_size": 10}),
    }
    return fmt


def _sumifs_filtered(
    f_zona: str,
    f_canal: str,
    f_prod: str,
    f_mes: str,
    override_dim: str | None = None,
    override_ref: str | None = None,
    extra_dim: str | None = None,
    extra_ref: str | None = None,
) -> str:
    """Build a standard English SUMIFS formula connected to the 4 filter cells."""
    crit_z = override_ref if override_dim == "ZONA" else f'IF({f_zona}="TODOS","*",{f_zona})'
    crit_c = override_ref if override_dim == "CANAL" else f'IF({f_canal}="TODOS","*",{f_canal})'
    crit_p = override_ref if override_dim == "PROD" else f'IF({f_prod}="TODOS","*",{f_prod})'
    crit_m = override_ref if override_dim == "MES" else f'IF({f_mes}="TODOS","*",{f_mes})'

    parts = [
        RNG_VENTA,
        RNG_ZONA, crit_z,
        RNG_CANAL, crit_c,
        RNG_PROD, crit_p,
        RNG_MES, crit_m,
    ]
    if extra_dim == "ESTADO" and extra_ref is not None:
        parts.extend([RNG_ESTADO, extra_ref])
    return f"SUMIFS({','.join(parts)})"


def _countifs_filtered(
    f_zona: str,
    f_canal: str,
    f_prod: str,
    f_mes: str,
    override_dim: str | None = None,
    override_ref: str | None = None,
) -> str:
    """Build a standard English COUNTIFS formula connected to the 4 filter cells."""
    crit_z = override_ref if override_dim == "ZONA" else f'IF({f_zona}="TODOS","*",{f_zona})'
    crit_c = override_ref if override_dim == "CANAL" else f'IF({f_canal}="TODOS","*",{f_canal})'
    crit_p = override_ref if override_dim == "PROD" else f'IF({f_prod}="TODOS","*",{f_prod})'
    crit_m = override_ref if override_dim == "MES" else f'IF({f_mes}="TODOS","*",{f_mes})'

    parts = [
        RNG_ZONA, crit_z,
        RNG_CANAL, crit_c,
        RNG_PROD, crit_p,
        RNG_MES, crit_m,
    ]
    return f"COUNTIFS({','.join(parts)})"


def _smart_dim_formula(
    fn_type: str,
    dim_key: str,
    filter_cell: str,
    row_ref: str,
    f_zona: str,
    f_canal: str,
    f_prod: str,
    f_mes: str,
) -> str:
    """Return IF(filter='TODOS', AGG(...), IF(filter=row_ref, AGG(...), 0)) formula."""
    if fn_type == "SUMIFS":
        inner = _sumifs_filtered(f_zona, f_canal, f_prod, f_mes, override_dim=dim_key, override_ref=row_ref)
    else:
        inner = _countifs_filtered(f_zona, f_canal, f_prod, f_mes, override_dim=dim_key, override_ref=row_ref)
    return f'=IF({filter_cell}="TODOS",{inner},IF({filter_cell}={row_ref},{inner},0))'


def build_dashboard_sheet(wb: xlsxwriter.Workbook, fmt: dict, metrics: dict) -> None:
    """Build Sheet 1: Interactive Dashboard with 4 dropdowns, 5 KPIs, 5 tables, and 5 charts."""
    ws = wb.add_worksheet("Dashboard")
    ws.hide_gridlines(2)
    ws.set_zoom(85)

    # Column widths (A margin, B..E reactive tables, F gutter, G..P chart canvas)
    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 16)
    ws.set_column("C:C", 18)
    ws.set_column("D:D", 16)
    ws.set_column("E:E", 15)
    ws.set_column("F:F", 3)
    ws.set_column("G:P", 12)

    # Row heights
    ws.set_row(0, 28)
    ws.set_row(1, 20)
    ws.set_row(2, 8)
    ws.set_row(3, 19)
    ws.set_row(4, 24)
    ws.set_row(5, 8)
    ws.set_row(6, 18)
    ws.set_row(7, 30)
    ws.set_row(8, 17)
    ws.set_row(9, 10)

    # 1. Corporate Banner
    ws.merge_range("B1:P1", "TECHPRO — DASHBOARD EJECUTIVO DE VENTAS 2027 | JUNTA DIRECTIVA", fmt["banner_title"])
    ws.merge_range(
        "B2:P2",
        "Panel interactivo conectado a 'DB TechPro' (42,066 transacciones | Total Oficial: $234,045,986.47 USD | Fórmulas SUMIFS/COUNTIFS)",
        fmt["banner_sub"],
    )

    # 2. Interactive Filter Panel (B4:E5) + Guidance Note (G4:P5)
    filters = [
        ("B", "ZONA", ["TODOS", "CENTER", "EAST", "WEST"]),
        ("C", "CANAL", ["TODOS", "DEALER", "APP", "RETAIL", "OWN STORES"]),
        ("D", "TIPO PRODUCTO", ["TODOS", "SOFTWARE", "HARDWARE"]),
        ("E", "MES", ["TODOS"] + MONTH_ORDER),
    ]
    for col, label, options in filters:
        ws.write(f"{col}4", label, fmt["filter_lbl"])
        ws.write(f"{col}5", "TODOS", fmt["filter_val"])
        ws.data_validation(
            f"{col}5",
            {
                "validate": "list",
                "source": options,
                "input_title": f"Filtro {label}",
                "input_message": f"Seleccione {label} o 'TODOS' para vista global.",
            },
        )

    ws.merge_range(
        "G4:P5",
        "FILTROS INTERACTIVOS (B5:E5): Seleccione Zona, Canal, Tipo de Producto o Mes. "
        "Las 5 tarjetas KPI, las 5 tablas resumen y los 5 gráficos nativos se recalculan automáticamente "
        "sin funciones volátiles. Restablezca cualquier selector a 'TODOS' para ver el acumulado anual completo.",
        fmt["note_box"],
    )

    f_zona, f_canal, f_prod, f_mes = "$B$5", "$C$5", "$D$5", "$E$5"

    by_month = {r["MES_NUM"]: r for r in metrics["monthly"]}
    by_ch = {r["CANAL"]: r for r in metrics["by_channel"]}
    by_prod = {r["TIPO_PRODUCTO"]: r for r in metrics["by_product"]}
    by_zone = {r["ZONA"]: r for r in metrics["by_zone"]}
    kpis = metrics["kpis"]
    total_sales = float(kpis["total_sales"])
    total_rows = int(kpis["total_rows"])
    avg_ticket = float(kpis["avg_ticket"])
    sw_share = float(kpis["software_share_pct"]) / 100.0

    # 3. 5 Dynamic KPI Cards (Rows 7..9 across B..P) with cached initial values
    sum_all = _sumifs_filtered(f_zona, f_canal, f_prod, f_mes)
    cnt_all = _countifs_filtered(f_zona, f_canal, f_prod, f_mes)
    sum_sw = _sumifs_filtered(f_zona, f_canal, f_prod, f_mes, override_dim="PROD", override_ref='"SOFTWARE"')

    kpi_specs = [
        ("B7:C7", "B8:C8", "B9:C9", "VENTA TOTAL FILTRADA", f"={sum_all}", total_sales, fmt["kpi_curr"], "USD Oficial / Selección"),
        ("D7:F7", "D8:F8", "D9:F9", "% DEL TOTAL ANUAL", f"=IFERROR(B8/SUM({RNG_VENTA}),0)", 1.0, fmt["kpi_pct"], "Base: $234,045,986.47"),
        ("G7:I7", "G8:I8", "G9:I9", "REGISTROS / TRANSACCIONES", f"={cnt_all}", total_rows, fmt["kpi_int"], "Filas activas en selección"),
        ("J7:L7", "J8:L8", "J9:L9", "TICKET PROMEDIO", "=IF(G8>0,B8/G8,0)", avg_ticket, fmt["kpi_curr"], "Venta Filtrada / Registros"),
        (
            "M7:P7",
            "M8:P8",
            "M9:P9",
            "% SOFTWARE EN SELECCIÓN",
            f'=IF(B8>0,IF({f_prod}="HARDWARE",0,{sum_sw})/B8,0)',
            sw_share,
            fmt["kpi_pct"],
            "Participación Software vs Total",
        ),
    ]
    for r_lbl, r_val, r_sub, title, formula, cached_val, val_fmt, sub in kpi_specs:
        ws.merge_range(r_lbl, title, fmt["kpi_lbl"])
        ws.merge_range(r_val, "", val_fmt)
        top_left = r_val.split(":")[0]
        ws.write_formula(top_left, formula, val_fmt, cached_val)
        ws.merge_range(r_sub, sub, fmt["kpi_sub"])

    # 4. Reactive Summary Tables (Left column block B..E, rows 11..64)
    # --- Table 1: Monthly (rows 11..25) ---
    ws.set_row(10, 22)
    ws.set_row(11, 22)
    ws.merge_range("B11:E11", "1. EVOLUCIÓN MENSUAL DE VENTAS", fmt["section_hdr"])
    for idx, hdr in enumerate(["Mes", "Venta USD", "% Part.", "Registros"]):
        ws.write(11, 1 + idx, hdr, fmt["tbl_hdr"])

    for i, mes in enumerate(MONTH_ORDER):
        r = 12 + i  # 0-based (Excel row 13..24)
        er = r + 1
        alt = i % 2 == 1
        rm = by_month[i + 1]
        ws.set_row(r, 18)
        ws.write(r, 1, mes, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(
            r,
            2,
            _smart_dim_formula("SUMIFS", "MES", f_mes, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rm["VENTA"]),
        )
        ws.write_formula(
            r,
            3,
            f"=IF($C$25>0,C{er}/$C$25,0)",
            fmt["cell_pct_alt"] if alt else fmt["cell_pct"],
            float(rm["VENTA"]) / total_sales,
        )
        ws.write_formula(
            r,
            4,
            _smart_dim_formula("COUNTIFS", "MES", f_mes, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_int_alt"] if alt else fmt["cell_int"],
            int(rm["REGISTROS"]),
        )

    ws.set_row(24, 20)
    ws.write(24, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(24, 2, "=SUM(C13:C24)", fmt["tot_curr"], total_sales)
    ws.write_formula(24, 3, "=SUM(D13:D24)", fmt["tot_pct"], 1.0)
    ws.write_formula(24, 4, "=SUM(E13:E24)", fmt["tot_int"], total_rows)
    ws.set_row(25, 10)

    # --- Table 2: Canal (rows 27..33) ---
    ws.set_row(26, 22)
    ws.set_row(27, 22)
    ws.merge_range("B27:E27", "2. VENTAS POR CANAL", fmt["section_hdr"])
    for idx, hdr in enumerate(["Canal", "Venta USD", "% Part.", "Ticket Prom."]):
        ws.write(27, 1 + idx, hdr, fmt["tbl_hdr"])

    channels = ["DEALER", "APP", "RETAIL", "OWN STORES"]
    for i, ch in enumerate(channels):
        r = 28 + i  # Excel rows 29..32
        er = r + 1
        alt = i % 2 == 1
        rc = by_ch[ch]
        ws.set_row(r, 19)
        cnt_ch = _smart_dim_formula("COUNTIFS", "CANAL", f_canal, f"B{er}", f_zona, f_canal, f_prod, f_mes)[1:]
        ws.write(r, 1, ch, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(
            r,
            2,
            _smart_dim_formula("SUMIFS", "CANAL", f_canal, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rc["VENTA"]),
        )
        ws.write_formula(
            r,
            3,
            f"=IF($C$33>0,C{er}/$C$33,0)",
            fmt["cell_pct_alt"] if alt else fmt["cell_pct"],
            float(rc["VENTA"]) / total_sales,
        )
        ws.write_formula(
            r,
            4,
            f"=IF(({cnt_ch})>0,C{er}/({cnt_ch}),0)",
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rc["TICKET_PROM"]),
        )

    ws.set_row(32, 20)
    ws.write(32, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(32, 2, "=SUM(C29:C32)", fmt["tot_curr"], total_sales)
    ws.write_formula(32, 3, "=SUM(D29:D32)", fmt["tot_pct"], 1.0)
    ws.write_formula(32, 4, "=IF($G$8>0,C33/$G$8,0)", fmt["tot_curr"], avg_ticket)
    ws.set_row(33, 10)

    # --- Table 3: Mix Producto (rows 35..39) ---
    ws.set_row(34, 22)
    ws.set_row(35, 22)
    ws.merge_range("B35:E35", "3. MIX DE PRODUCTO", fmt["section_hdr"])
    for idx, hdr in enumerate(["Producto", "Venta USD", "% Part.", "Ticket Prom."]):
        ws.write(35, 1 + idx, hdr, fmt["tbl_hdr"])

    products = ["SOFTWARE", "HARDWARE"]
    for i, prod in enumerate(products):
        r = 36 + i  # Excel rows 37..38
        er = r + 1
        alt = i % 2 == 1
        rp = by_prod[prod]
        ws.set_row(r, 19)
        cnt_p = _smart_dim_formula("COUNTIFS", "PROD", f_prod, f"B{er}", f_zona, f_canal, f_prod, f_mes)[1:]
        ws.write(r, 1, prod, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(
            r,
            2,
            _smart_dim_formula("SUMIFS", "PROD", f_prod, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rp["VENTA"]),
        )
        ws.write_formula(
            r,
            3,
            f"=IF($C$39>0,C{er}/$C$39,0)",
            fmt["cell_pct_alt"] if alt else fmt["cell_pct"],
            float(rp["VENTA"]) / total_sales,
        )
        ws.write_formula(
            r,
            4,
            f"=IF(({cnt_p})>0,C{er}/({cnt_p}),0)",
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rp["TICKET_PROM"]),
        )

    ws.set_row(38, 20)
    ws.write(38, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(38, 2, "=SUM(C37:C38)", fmt["tot_curr"], total_sales)
    ws.write_formula(38, 3, "=SUM(D37:D38)", fmt["tot_pct"], 1.0)
    ws.write_formula(38, 4, "=IF($G$8>0,C39/$G$8,0)", fmt["tot_curr"], avg_ticket)
    ws.set_row(39, 10)

    # --- Table 4: Zona (rows 41..46) ---
    ws.set_row(40, 22)
    ws.set_row(41, 22)
    ws.merge_range("B41:E41", "4. VENTAS POR ZONA", fmt["section_hdr"])
    for idx, hdr in enumerate(["Zona", "Venta USD", "% Part.", "Registros"]):
        ws.write(41, 1 + idx, hdr, fmt["tbl_hdr"])

    zones = ["CENTER", "EAST", "WEST"]
    for i, zn in enumerate(zones):
        r = 42 + i  # Excel rows 43..45
        er = r + 1
        alt = i % 2 == 1
        rz = by_zone[zn]
        ws.set_row(r, 19)
        ws.write(r, 1, zn, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(
            r,
            2,
            _smart_dim_formula("SUMIFS", "ZONA", f_zona, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(rz["VENTA"]),
        )
        ws.write_formula(
            r,
            3,
            f"=IF($C$46>0,C{er}/$C$46,0)",
            fmt["cell_pct_alt"] if alt else fmt["cell_pct"],
            float(rz["VENTA"]) / total_sales,
        )
        ws.write_formula(
            r,
            4,
            _smart_dim_formula("COUNTIFS", "ZONA", f_zona, f"B{er}", f_zona, f_canal, f_prod, f_mes),
            fmt["cell_int_alt"] if alt else fmt["cell_int"],
            int(rz["REGISTROS"]),
        )

    ws.set_row(45, 20)
    ws.write(45, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(45, 2, "=SUM(C43:C45)", fmt["tot_curr"], total_sales)
    ws.write_formula(45, 3, "=SUM(D43:D45)", fmt["tot_pct"], 1.0)
    ws.write_formula(45, 4, "=SUM(E43:E45)", fmt["tot_int"], total_rows)
    ws.set_row(46, 10)

    # --- Table 5: 14 Estados (rows 48..64) ---
    ws.set_row(47, 22)
    ws.set_row(48, 22)
    ws.merge_range("B48:E48", "5. DESEMPEÑO POR ESTADO (14 ESTADOS)", fmt["section_hdr"])
    for idx, hdr in enumerate(["Zona", "Estado", "Venta USD", "% Part."]):
        ws.write(48, 1 + idx, hdr, fmt["tbl_hdr"])

    states = metrics["by_state"]
    for i, st in enumerate(states):
        r = 49 + i  # Excel rows 50..63
        er = r + 1
        alt = i % 2 == 1
        ws.set_row(r, 18)
        ws.write(r, 1, st["ZONA"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 2, st["ESTADO"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(
            r,
            3,
            f"={_sumifs_filtered(f_zona, f_canal, f_prod, f_mes, extra_dim='ESTADO', extra_ref=f'C{er}')}",
            fmt["cell_curr_alt"] if alt else fmt["cell_curr"],
            float(st["VENTA"]),
        )
        ws.write_formula(
            r,
            4,
            f"=IF($D$64>0,D{er}/$D$64,0)",
            fmt["cell_pct_alt"] if alt else fmt["cell_pct"],
            float(st["VENTA"]) / total_sales,
        )

    ws.set_row(63, 20)
    ws.write(63, 1, "TOTAL", fmt["tot_txt"])
    ws.write(63, 2, "14 ESTADOS", fmt["tot_txt"])
    ws.write_formula(63, 3, "=SUM(D50:D63)", fmt["tot_curr"], total_sales)
    ws.write_formula(63, 4, "=SUM(E50:E63)", fmt["tot_pct"], 1.0)

    # 5. Native Excel Charts (Right canvas G..P, non-overlapping)
    navy = PALETTE["NAVY"]
    cyan = PALETTE["CYAN"]
    dark = PALETTE["DARK"]
    border = PALETTE["BORDER"]

    # Chart 1: Evolución Mensual (Line with markers) -> G11:P25
    dyn_lbl_fmt = '[>=1000000]$#,##0.0,,"M";[>=1000]$#,##0,"K";$#,##0'
    ch1 = wb.add_chart({"type": "line"})
    ch1.add_series(
        {
            "name": "Venta Mensual USD",
            "categories": "=Dashboard!$B$13:$B$24",
            "values": "=Dashboard!$C$13:$C$24",
            "line": {"color": navy, "width": 2.5},
            "marker": {"type": "circle", "size": 6, "border": {"color": navy}, "fill": {"color": cyan}},
        }
    )
    ch1.set_title({"name": "1. Evolución Mensual de Ventas 2027 (USD)", "name_font": {"name": "Segoe UI", "size": 11, "bold": True, "color": dark}})
    ch1.set_legend({"none": True})
    ch1.set_x_axis({"num_font": {"name": "Segoe UI", "size": 8.5, "color": dark}})
    ch1.set_y_axis({"num_format": "$#,##0.0,,\"M\"", "num_font": {"name": "Segoe UI", "size": 8.5, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch1.set_chartarea({"border": {"color": border, "width": 1}})
    ch1.set_plotarea({"border": {"none": True}})
    ch1.set_size({"width": 870, "height": 330})
    ws.insert_chart("G11", ch1, {"x_offset": 2, "y_offset": 2})

    # Chart 2: Ventas por Canal (Horizontal Bar) -> G27:K39
    ch2 = wb.add_chart({"type": "bar"})
    ch2.add_series(
        {
            "name": "Venta USD",
            "categories": "=Dashboard!$B$29:$B$32",
            "values": "=Dashboard!$C$29:$C$32",
            "fill": {"color": navy},
            "border": {"none": True},
            "data_labels": {"value": True, "num_format": dyn_lbl_fmt, "font": {"name": "Segoe UI", "size": 8.5, "color": dark}},
        }
    )
    ch2.set_title({"name": "2. Ventas por Canal (USD)", "name_font": {"name": "Segoe UI", "size": 10.5, "bold": True, "color": dark}})
    ch2.set_legend({"none": True})
    ch2.set_y_axis({"reverse": True, "num_font": {"name": "Segoe UI", "size": 8.5, "color": dark}})
    ch2.set_x_axis({"num_format": "$#,##0.0,,\"M\"", "num_font": {"name": "Segoe UI", "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch2.set_chartarea({"border": {"color": border, "width": 1}})
    ch2.set_plotarea({"border": {"none": True}})
    ch2.set_size({"width": 430, "height": 285})
    ws.insert_chart("G27", ch2, {"x_offset": 2, "y_offset": 2})

    # Chart 3: Mix de Producto (Doughnut) -> L27:P39
    ch3 = wb.add_chart({"type": "doughnut"})
    ch3.add_series(
        {
            "name": "Mix de Producto",
            "categories": "=Dashboard!$B$37:$B$38",
            "values": "=Dashboard!$C$37:$C$38",
            "points": [{"fill": {"color": navy}}, {"fill": {"color": cyan}}],
            "data_labels": {"percentage": True, "category": True, "font": {"name": "Segoe UI", "size": 9, "bold": True}},
        }
    )
    ch3.set_title({"name": "3. Mix de Producto (Software vs Hardware)", "name_font": {"name": "Segoe UI", "size": 10.5, "bold": True, "color": dark}})
    ch3.set_legend({"position": "bottom", "font": {"name": "Segoe UI", "size": 8.5, "color": dark}})
    ch3.set_hole_size(55)
    ch3.set_chartarea({"border": {"color": border, "width": 1}})
    ch3.set_size({"width": 430, "height": 285})
    ws.insert_chart("L27", ch3, {"x_offset": 4, "y_offset": 2})

    # Chart 4: Ventas por Zona (Column) -> G41:K52
    ch4 = wb.add_chart({"type": "column"})
    ch4.add_series(
        {
            "name": "Venta USD",
            "categories": "=Dashboard!$B$43:$B$45",
            "values": "=Dashboard!$C$43:$C$45",
            "points": [
                {"fill": {"color": navy}},
                {"fill": {"color": cyan}},
                {"fill": {"color": "#7A93B5"}},
            ],
            "data_labels": {"value": True, "num_format": dyn_lbl_fmt, "font": {"name": "Segoe UI", "size": 8.5, "color": dark}},
        }
    )
    ch4.set_title({"name": "4. Ventas por Zona (USD)", "name_font": {"name": "Segoe UI", "size": 10.5, "bold": True, "color": dark}})
    ch4.set_legend({"none": True})
    ch4.set_x_axis({"num_font": {"name": "Segoe UI", "size": 9, "color": dark}})
    ch4.set_y_axis({"num_format": "$#,##0.0,,\"M\"", "num_font": {"name": "Segoe UI", "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch4.set_chartarea({"border": {"color": border, "width": 1}})
    ch4.set_plotarea({"border": {"none": True}})
    ch4.set_size({"width": 430, "height": 265})
    ws.insert_chart("G41", ch4, {"x_offset": 2, "y_offset": 2})

    # Chart 5: Desempeño por Estado (Horizontal Bar, 14 Estados) -> L41:P64
    ch5 = wb.add_chart({"type": "bar"})
    ch5.add_series(
        {
            "name": "Venta USD",
            "categories": "=Dashboard!$C$50:$C$63",
            "values": "=Dashboard!$D$50:$D$63",
            "fill": {"color": cyan},
            "border": {"none": True},
        }
    )
    ch5.set_title({"name": "5. Desempeño por Estado — 14 Estados (USD)", "name_font": {"name": "Segoe UI", "size": 10.5, "bold": True, "color": dark}})
    ch5.set_legend({"none": True})
    ch5.set_y_axis({"reverse": True, "num_font": {"name": "Segoe UI", "size": 8, "color": dark}})
    ch5.set_x_axis({"num_format": "$#,##0.0,,\"M\"", "num_font": {"name": "Segoe UI", "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2E8F0"}}})
    ch5.set_chartarea({"border": {"color": border, "width": 1}})
    ch5.set_plotarea({"border": {"none": True}})
    ch5.set_size({"width": 430, "height": 545})
    ws.insert_chart("L41", ch5, {"x_offset": 4, "y_offset": 2})

    # Executive Takeaways Box under Chart 4 (G54:K64)
    ws.merge_range("G54:K54", "HALLAZGOS CLAVE PARA JUNTA DIRECTIVA", fmt["insight_hdr"])
    insights = [
        "• Estacionalidad Diciembre: $29.15M (+56.5% vs prom. Ene-Nov $18.63M), impulsado por Hardware (+358.2%) y App (+103.5%).",
        "• Alerta Own Stores: Erosión estructural de -58.8% Ene-Dic ($363K -> $149K, piso en Nov) y -31.8% en Dic vs prom. Ene-Nov.",
        "• Mix y Canales: Software pesa 88.4% ($206.82M). Dealer lidera Software (51.8%), pero App lidera Hardware (54.4% del HW total).",
        "• Brechas y Pareto: Top 5 estados (TX, CA, NY, LA, NV) = 59.9%. Oportunidades claras en West Retail (7.5%) y East App (27.2%).",
        "• Calidad de Datos: Base íntegra (42,066 filas, 0 nulos); anomalías representan <0.0003% de materialidad neta.",
    ]
    for idx, text in enumerate(insights):
        r0 = 54 + idx * 2
        ws.merge_range(r0, 6, r0 + 1, 10, text, fmt["insight_txt"])


def build_tablas_resumen_sheet(wb: xlsxwriter.Workbook, fmt: dict, metrics: dict) -> None:
    """Build Sheet 2: Tablas_Resumen with 7 formula-driven executive cross-tabs."""
    ws = wb.add_worksheet("Tablas_Resumen")
    ws.hide_gridlines(2)
    ws.set_zoom(90)

    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 16)
    ws.set_column("C:H", 16)
    ws.set_column("I:I", 3)
    ws.set_column("J:P", 15)

    ws.set_row(0, 26)
    ws.set_row(1, 18)
    ws.merge_range("B1:P1", "TECHPRO 2027 — TABLAS RESUMEN EJECUTIVAS (FÓRMULAS SUMIFS SOBRE 'DB TechPro')", fmt["banner_title"])
    ws.merge_range("B2:P2", "Todas las cifras se calculan dinámicamente con SUMIFS / SUM / AVERAGE sobre las 42,066 filas oficiales ($234,045,986.47)", fmt["banner_sub"])

    # Precomputed lookups for exact cached formula values
    mp_map = {r["MES_NUM"]: r for r in metrics["mes_producto"]}
    mc_map = {r["MES_NUM"]: r for r in metrics["mes_canal"]}
    cp_map = {r["CANAL"]: r for r in metrics["canal_producto"]}
    zc_map = {r["ZONA"]: r for r in metrics["zona_canal"]}
    zp_map = {r["ZONA"]: r for r in metrics["zona_producto"]}
    total_sales = float(metrics["kpis"]["total_sales"])
    sw_total = float(metrics["kpis"]["software_sales"])
    hw_total = float(metrics["kpis"]["hardware_sales"])

    # --- 1. Mes x Tipo de Producto (B4:G18) ---
    ws.merge_range("B4:G4", "1. MES x TIPO DE PRODUCTO", fmt["section_hdr"])
    for idx, h in enumerate(["Mes", "SOFTWARE", "HARDWARE", "TOTAL", "% Hardware", "% Software"]):
        ws.write(4, 1 + idx, h, fmt["tbl_hdr"])
    for i, mes in enumerate(MONTH_ORDER):
        r = 5 + i  # Excel rows 6..17
        er = r + 1
        alt = i % 2 == 1
        rm = mp_map[i + 1]
        sw_v, hw_v, tot_v = float(rm["SOFTWARE"]), float(rm["HARDWARE"]), float(rm["TOTAL"])
        ws.write(r, 1, mes, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 2, f"=SUMIFS({RNG_VENTA},{RNG_MES},B{er},{RNG_PROD},\"SOFTWARE\")", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], sw_v)
        ws.write_formula(r, 3, f"=SUMIFS({RNG_VENTA},{RNG_MES},B{er},{RNG_PROD},\"HARDWARE\")", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], hw_v)
        ws.write_formula(r, 4, f"=SUM(C{er}:D{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], tot_v)
        ws.write_formula(r, 5, f"=IFERROR(D{er}/E{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], hw_v / tot_v if tot_v else 0.0)
        ws.write_formula(r, 6, f"=IFERROR(C{er}/E{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], sw_v / tot_v if tot_v else 0.0)
    ws.write(17, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(17, 2, "=SUM(C6:C17)", fmt["tot_curr_dec"], sw_total)
    ws.write_formula(17, 3, "=SUM(D6:D17)", fmt["tot_curr_dec"], hw_total)
    ws.write_formula(17, 4, "=SUM(E6:E17)", fmt["tot_curr_dec"], total_sales)
    ws.write_formula(17, 5, "=IFERROR(D18/E18,0)", fmt["tot_pct"], hw_total / total_sales)
    ws.write_formula(17, 6, "=IFERROR(C18/E18,0)", fmt["tot_pct"], sw_total / total_sales)

    # --- 2. Mes x Canal (J4:O18) ---
    ws.merge_range("J4:O4", "2. MES x CANAL", fmt["section_hdr"])
    ch_cols = ["DEALER", "APP", "RETAIL", "OWN STORES"]
    for idx, h in enumerate(["Mes"] + ch_cols + ["TOTAL"]):
        ws.write(4, 9 + idx, h, fmt["tbl_hdr"])
    for i, mes in enumerate(MONTH_ORDER):
        r = 5 + i  # Excel rows 6..17
        er = r + 1
        alt = i % 2 == 1
        rm = mc_map[i + 1]
        ws.write(r, 9, mes, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        for c_idx, ch in enumerate(ch_cols):
            ws.write_formula(
                r,
                10 + c_idx,
                f'=SUMIFS({RNG_VENTA},{RNG_MES},J{er},{RNG_CANAL},"{ch}")',
                fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"],
                float(rm[ch]),
            )
        ws.write_formula(r, 14, f"=SUM(K{er}:N{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], float(rm["TOTAL"]))
    ws.write(17, 9, "TOTAL", fmt["tot_txt"])
    ch_totals = [float(cp_map[ch]["TOTAL"]) for ch in ch_cols] + [total_sales]
    for c_idx, c_tot in enumerate(ch_totals):
        col_let = chr(ord("K") + c_idx)
        ws.write_formula(17, 10 + c_idx, f"=SUM({col_let}6:{col_let}17)", fmt["tot_curr_dec"], c_tot)

    # --- 3. Canal x Tipo de Producto (B20:H26) ---
    ws.merge_range("B20:H20", "3. CANAL x TIPO DE PRODUCTO", fmt["section_hdr"])
    for idx, h in enumerate(["Canal", "SOFTWARE", "HARDWARE", "TOTAL", "% Participación", "% Software", "% Hardware"]):
        ws.write(20, 1 + idx, h, fmt["tbl_hdr"])
    for i, ch in enumerate(ch_cols):
        r = 21 + i  # Excel rows 22..25
        er = r + 1
        alt = i % 2 == 1
        rc = cp_map[ch]
        sw_v, hw_v, tot_v = float(rc["SOFTWARE"]), float(rc["HARDWARE"]), float(rc["TOTAL"])
        ws.write(r, 1, ch, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 2, f'=SUMIFS({RNG_VENTA},{RNG_CANAL},B{er},{RNG_PROD},"SOFTWARE")', fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], sw_v)
        ws.write_formula(r, 3, f'=SUMIFS({RNG_VENTA},{RNG_CANAL},B{er},{RNG_PROD},"HARDWARE")', fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], hw_v)
        ws.write_formula(r, 4, f"=SUM(C{er}:D{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], tot_v)
        ws.write_formula(r, 5, f"=IFERROR(E{er}/$E$26,0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], tot_v / total_sales)
        ws.write_formula(r, 6, f"=IFERROR(C{er}/E{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], sw_v / tot_v)
        ws.write_formula(r, 7, f"=IFERROR(D{er}/E{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], hw_v / tot_v)
    ws.write(25, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(25, 2, "=SUM(C22:C25)", fmt["tot_curr_dec"], sw_total)
    ws.write_formula(25, 3, "=SUM(D22:D25)", fmt["tot_curr_dec"], hw_total)
    ws.write_formula(25, 4, "=SUM(E22:E25)", fmt["tot_curr_dec"], total_sales)
    ws.write_formula(25, 5, "=SUM(F22:F25)", fmt["tot_pct"], 1.0)
    ws.write_formula(25, 6, "=IFERROR(C26/E26,0)", fmt["tot_pct"], sw_total / total_sales)
    ws.write_formula(25, 7, "=IFERROR(D26/E26,0)", fmt["tot_pct"], hw_total / total_sales)

    # --- 4. Zona x Canal (J20:P25) ---
    ws.merge_range("J20:P20", "4. ZONA x CANAL", fmt["section_hdr"])
    for idx, h in enumerate(["Zona"] + ch_cols + ["TOTAL", "% Participación"]):
        ws.write(20, 9 + idx, h, fmt["tbl_hdr"])
    zones = ["CENTER", "EAST", "WEST"]
    for i, zn in enumerate(zones):
        r = 21 + i  # Excel rows 22..24
        er = r + 1
        alt = i % 2 == 1
        rz = zc_map[zn]
        z_tot = float(rz["TOTAL"])
        ws.write(r, 9, zn, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        for c_idx, ch in enumerate(ch_cols):
            ws.write_formula(
                r,
                10 + c_idx,
                f'=SUMIFS({RNG_VENTA},{RNG_ZONA},J{er},{RNG_CANAL},"{ch}")',
                fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"],
                float(rz[ch]),
            )
        ws.write_formula(r, 14, f"=SUM(K{er}:N{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], z_tot)
        ws.write_formula(r, 15, f"=IFERROR(O{er}/$O$25,0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], z_tot / total_sales)
    ws.write(24, 9, "TOTAL", fmt["tot_txt"])
    for c_idx, c_tot in enumerate(ch_totals):
        col_let = chr(ord("K") + c_idx)
        ws.write_formula(24, 10 + c_idx, f"=SUM({col_let}22:{col_let}24)", fmt["tot_curr_dec"], c_tot)
    ws.write_formula(24, 15, "=SUM(P22:P24)", fmt["tot_pct"], 1.0)

    # --- 5. Zona x Tipo de Producto (B28:G33) ---
    ws.merge_range("B28:G28", "5. ZONA x TIPO DE PRODUCTO", fmt["section_hdr"])
    for idx, h in enumerate(["Zona", "SOFTWARE", "HARDWARE", "TOTAL", "% Participación", "% Hardware"]):
        ws.write(28, 1 + idx, h, fmt["tbl_hdr"])
    for i, zn in enumerate(zones):
        r = 29 + i  # Excel rows 30..32
        er = r + 1
        alt = i % 2 == 1
        rzp = zp_map[zn]
        sw_v, hw_v, tot_v = float(rzp["SOFTWARE"]), float(rzp["HARDWARE"]), float(rzp["TOTAL"])
        ws.write(r, 1, zn, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 2, f'=SUMIFS({RNG_VENTA},{RNG_ZONA},B{er},{RNG_PROD},"SOFTWARE")', fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], sw_v)
        ws.write_formula(r, 3, f'=SUMIFS({RNG_VENTA},{RNG_ZONA},B{er},{RNG_PROD},"HARDWARE")', fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], hw_v)
        ws.write_formula(r, 4, f"=SUM(C{er}:D{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], tot_v)
        ws.write_formula(r, 5, f"=IFERROR(E{er}/$E$33,0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], tot_v / total_sales)
        ws.write_formula(r, 6, f"=IFERROR(D{er}/E{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], hw_v / tot_v)
    ws.write(32, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(32, 2, "=SUM(C30:C32)", fmt["tot_curr_dec"], sw_total)
    ws.write_formula(32, 3, "=SUM(D30:D32)", fmt["tot_curr_dec"], hw_total)
    ws.write_formula(32, 4, "=SUM(E30:E32)", fmt["tot_curr_dec"], total_sales)
    ws.write_formula(32, 5, "=SUM(F30:F32)", fmt["tot_pct"], 1.0)
    ws.write_formula(32, 6, "=IFERROR(D33/E33,0)", fmt["tot_pct"], hw_total / total_sales)

    # --- 7a. Lift Diciembre por Canal (B35:F41) ---
    dec_ch_map = {r["CANAL"]: r for r in metrics["dec_lift_channel"]}
    dec_pr_map = {r["TIPO_PRODUCTO"]: r for r in metrics["dec_lift_product"]}
    avg_tot_1_11 = float(metrics["kpis"]["avg_jan_nov_sales"])
    dec_tot = float(metrics["kpis"]["december_sales"])

    ws.merge_range("B35:F35", "7A. LIFT DICIEMBRE VS PROMEDIO ENE–NOV (POR CANAL)", fmt["section_hdr"])
    for idx, h in enumerate(["Canal", "Prom. Ene–Nov", "Diciembre", "Diferencia USD", "Lift %"]):
        ws.write(35, 1 + idx, h, fmt["tbl_hdr"])
    for i, (ch, col_let) in enumerate(zip(ch_cols, ["K", "L", "M", "N"])):
        r = 36 + i  # Excel rows 37..40
        er = r + 1
        alt = i % 2 == 1
        drc = dec_ch_map[ch]
        avg_v, dec_v = float(drc["PROM_ENE_NOV"]), float(drc["DICIEMBRE"])
        ws.write(r, 1, ch, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 2, f"=AVERAGE({col_let}6:{col_let}16)", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], avg_v)
        ws.write_formula(r, 3, f"={col_let}17", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], dec_v)
        ws.write_formula(r, 4, f"=D{er}-C{er}", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], dec_v - avg_v)
        ws.write_formula(r, 5, f"=IFERROR((D{er}-C{er})/C{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], (dec_v - avg_v) / avg_v)
    ws.write(40, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(40, 2, "=AVERAGE(O6:O16)", fmt["tot_curr_dec"], avg_tot_1_11)
    ws.write_formula(40, 3, "=O17", fmt["tot_curr_dec"], dec_tot)
    ws.write_formula(40, 4, "=D41-C41", fmt["tot_curr_dec"], dec_tot - avg_tot_1_11)
    ws.write_formula(40, 5, "=IFERROR((D41-C41)/C41,0)", fmt["tot_pct"], (dec_tot - avg_tot_1_11) / avg_tot_1_11)

    # --- 7b. Lift Diciembre por Producto (B43:F47) ---
    ws.merge_range("B43:F43", "7B. LIFT DICIEMBRE VS PROMEDIO ENE–NOV (POR PRODUCTO)", fmt["section_hdr"])
    for idx, h in enumerate(["Tipo Producto", "Prom. Ene–Nov", "Diciembre", "Diferencia USD", "Lift %"]):
        ws.write(43, 1 + idx, h, fmt["tbl_hdr"])
    for i, (prod, col_let) in enumerate([("SOFTWARE", "C"), ("HARDWARE", "D")]):
        r = 44 + i  # Excel rows 45..46
        er = r + 1
        alt = i % 2 == 1
        drp = dec_pr_map[prod]
        avg_v, dec_v = float(drp["PROM_ENE_NOV"]), float(drp["DICIEMBRE"])
        ws.write(r, 1, prod, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 2, f"=AVERAGE({col_let}6:{col_let}16)", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], avg_v)
        ws.write_formula(r, 3, f"={col_let}17", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], dec_v)
        ws.write_formula(r, 4, f"=D{er}-C{er}", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], dec_v - avg_v)
        ws.write_formula(r, 5, f"=IFERROR((D{er}-C{er})/C{er},0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], (dec_v - avg_v) / avg_v)
    ws.write(46, 1, "TOTAL", fmt["tot_txt"])
    ws.write_formula(46, 2, "=AVERAGE(E6:E16)", fmt["tot_curr_dec"], avg_tot_1_11)
    ws.write_formula(46, 3, "=E17", fmt["tot_curr_dec"], dec_tot)
    ws.write_formula(46, 4, "=D47-C47", fmt["tot_curr_dec"], dec_tot - avg_tot_1_11)
    ws.write_formula(46, 5, "=IFERROR((D47-C47)/C47,0)", fmt["tot_pct"], (dec_tot - avg_tot_1_11) / avg_tot_1_11)

    # --- 6. Ranking 14 Estados + Pareto (J28:O44) ---
    ws.merge_range("J28:O28", "6. RANKING 14 ESTADOS & PARETO ACUMULADO", fmt["section_hdr"])
    for idx, h in enumerate(["Rank", "Zona", "Estado", "Venta USD", "% Participación", "% Acum. Pareto"]):
        ws.write(28, 9 + idx, h, fmt["tbl_hdr"])
    states = metrics["by_state"]
    cum_pct = 0.0
    for i, st in enumerate(states):
        r = 29 + i  # Excel rows 30..43
        er = r + 1
        alt = i % 2 == 1
        st_v = float(st["VENTA"])
        sh_v = st_v / total_sales
        cum_pct += sh_v
        ws.write(r, 9, st["RANK"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 10, st["ZONA"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 11, st["ESTADO"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write_formula(r, 12, f"=SUMIFS({RNG_VENTA},{RNG_ZONA},K{er},{RNG_ESTADO},L{er})", fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], st_v)
        ws.write_formula(r, 13, f"=IFERROR(M{er}/$M$44,0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], sh_v)
        ws.write_formula(r, 14, f"=SUM($N$30:N{er})", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], cum_pct)
    ws.write(43, 9, "-", fmt["tot_txt"])
    ws.write(43, 10, "3 ZONAS", fmt["tot_txt"])
    ws.write(43, 11, "TOTAL 14 ESTADOS", fmt["tot_txt"])
    ws.write_formula(43, 12, "=SUM(M30:M43)", fmt["tot_curr_dec"], total_sales)
    ws.write_formula(43, 13, "=SUM(N30:N43)", fmt["tot_pct"], 1.0)
    ws.write_formula(43, 14, "=O43", fmt["tot_pct"], 1.0)


def build_data_quality_sheet(
    wb: xlsxwriter.Workbook, fmt: dict, dq_report: dict, anomalies_df: pd.DataFrame
) -> None:
    """Build Sheet 3: Data_Quality scorecard, anomaly quantification, zero breakdown, critical rows & recs."""
    ws = wb.add_worksheet("Data_Quality")
    ws.hide_gridlines(2)
    ws.set_zoom(90)

    ws.set_column("A:A", 2.5)
    ws.set_column("B:B", 18)
    ws.set_column("C:C", 14)
    ws.set_column("D:D", 14)
    ws.set_column("E:E", 13)
    ws.set_column("F:F", 18)
    ws.set_column("G:G", 16)
    ws.set_column("H:H", 16)
    ws.set_column("I:I", 15)
    ws.set_column("J:J", 18)
    ws.set_column("K:K", 14)
    ws.set_column("L:L", 42)

    ws.set_row(0, 26)
    ws.set_row(1, 18)
    ws.merge_range("B1:L1", "AUDITORÍA DE CALIDAD DE DATOS — DB TECHPRO & DB STREAMING", fmt["banner_title"])
    ws.merge_range(
        "B2:L2",
        "Fuente única de verdad: data_quality_report.json & anomalies_detail.csv | Base oficial preservada 100% intacta (42,066 filas / $234,045,986.47)",
        fmt["banner_sub"],
    )

    tp = dq_report["techpro"]
    anom = tp["anomalies"]

    # 1. Scorecard (B4:F14)
    ws.merge_range("B4:F4", "1. SCORECARD DE CALIDAD DE DATOS", fmt["section_hdr"])
    for idx, h in enumerate(["Dimensión / Métrica", "Valor Observado", "Referencia / Meta", "Estado", "Nota"]):
        ws.write(4, 1 + idx, h, fmt["tbl_hdr"])

    total_sales_dq = float(tp["sales_distribution"]["total_sales"])
    neg_cnt = int(anom["negative_sales"]["count"])
    neg_usd = float(anom["negative_sales"]["amount_usd"])
    zero_cnt = int(anom["zero_sales"]["count"])

    scorecard_rows = [
        ("Registros DB TechPro", f"=COUNTA('DB TechPro'!$A$2:$A${TECHPRO_LAST_ROW})", int(tp["rows"]), "42,066 filas", "OK", "Rango 2027-01-01 a 2027-12-31 (365 días)", fmt["cell_int"], fmt["badge_ok"]),
        ("Venta Total Oficial (USD)", f"=SUM({RNG_VENTA})", total_sales_dq, "$234,045,986.47", "OK", "Base oficial intacta al 100%", fmt["cell_curr_dec"], fmt["badge_ok"]),
        ("Valores Nulos (7 columnas)", tp["completeness"]["total_nulls"], None, "0 esperados", "OK", "100% completitud en las 7 columnas", fmt["cell_int"], fmt["badge_ok"]),
        ("Espacios / Whitespace", sum(tp["completeness"]["whitespace_issues"].values()), None, "0 esperados", "OK", "Sin espacios al inicio/fin", fmt["cell_int"], fmt["badge_ok"]),
        ("Descalces ANIO_MES vs FECHA", tp["consistency"]["anio_mes_vs_fecha_mismatches"], None, "0 esperados", "OK", "100% consistencia temporal", fmt["cell_int"], fmt["badge_ok"]),
        ("Conflictos ESTADO -> ZONA", len(tp["consistency"]["state_to_multiple_zones"]), None, "0 esperados", "OK", "14 estados mapean 1:1 a 3 zonas", fmt["cell_int"], fmt["badge_ok"]),
        ("Ventas Negativas (VENTA < 0)", f'=COUNTIF({RNG_VENTA},"<0")', neg_cnt, "0 ideal", "REVISAR", "1 fila (-$699.51), posible devolución", fmt["cell_int"], fmt["badge_warn"]),
        ("Registros en Cero (VENTA = 0)", f'=COUNTIF({RNG_VENTA},"=0")', zero_cnt, "Monitoreo", "INFO", "237 filas ($0.00), sesga ticket prom.", fmt["cell_int"], fmt["badge_info"]),
        ("Duplicados Exactos (7 cols)", anom["exact_duplicates"]["extra_duplicate_rows"], None, "0 ideal", "REVISAR", "5 filas extra ($144.40), sin transaction_id", fmt["cell_int"], fmt["badge_warn"]),
        ("Registros DB Streaming", 40, None, "4 x 10 filas", "OK", "4 plataformas limpias, 0 nulos", fmt["cell_int"], fmt["badge_ok"]),
    ]
    for i, (metric, val, cached_v, target, status, note, val_fmt, st_fmt) in enumerate(scorecard_rows):
        r = 5 + i
        alt = i % 2 == 1
        ws.set_row(r, 19)
        ws.write(r, 1, metric, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        if isinstance(val, str) and val.startswith("="):
            ws.write_formula(r, 2, val, val_fmt, cached_v)
        else:
            ws.write(r, 2, val, val_fmt)
        ws.write(r, 3, target, fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 4, status, st_fmt)
        ws.write(r, 5, note, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])

    # 2. Tabla de Anomalías Cuantificadas (H4:L10)
    ws.merge_range("H4:L4", "2. ANOMALÍAS CUANTIFICADAS Y MATERIALIDAD", fmt["section_hdr"])
    for idx, h in enumerate(["Tipo de Anomalía", "Conteo", "% Filas", "Monto USD", "Decisión / Materialidad"]):
        ws.write(4, 7 + idx, h, fmt["tbl_hdr"])

    anom_rows = [
        ("Venta Negativa (< $0)", f'=COUNTIF({RNG_VENTA},"<0")', neg_cnt, anom["negative_sales"]["pct_rows"] / 100.0, f'=SUMIF({RNG_VENTA},"<0")', neg_usd, "Base intacta (-0.0003% de ventas)"),
        ("Registros en Cero (= $0)", f'=COUNTIF({RNG_VENTA},"=0")', zero_cnt, anom["zero_sales"]["pct_rows"] / 100.0, 0.0, 0.0, "Base intacta (0.0000% de ventas)"),
        ("Duplicados Exactos (extra)", anom["exact_duplicates"]["extra_duplicate_rows"], None, anom["exact_duplicates"]["pct_rows"] / 100.0, anom["exact_duplicates"]["amount_usd"], None, "Base intacta (+0.0001% de ventas)"),
    ]
    for i, (typ, cnt, cnt_c, pct_r, usd, usd_c, dec) in enumerate(anom_rows):
        r = 5 + i
        alt = i % 2 == 1
        ws.write(r, 7, typ, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        if isinstance(cnt, str) and cnt.startswith("="):
            ws.write_formula(r, 8, cnt, fmt["cell_int_alt"] if alt else fmt["cell_int"], cnt_c)
        else:
            ws.write(r, 8, cnt, fmt["cell_int_alt"] if alt else fmt["cell_int"])
        ws.write(r, 9, pct_r, fmt["cell_pct2"])
        if isinstance(usd, str) and usd.startswith("="):
            ws.write_formula(r, 10, usd, fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"], usd_c)
        else:
            ws.write(r, 10, usd, fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"])
        ws.write(r, 11, dec, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])

    # Conciliación Oficial vs Depurada (H10:L12)
    ws.merge_range("H10:K10", "Total Oficial Preservado (Base Completa)", fmt["tot_txt"])
    ws.write(9, 11, anom["total_official_preserved"], fmt["tot_curr_dec"])
    ws.merge_range("H11:K11", "Total Hipotético Depurado (sin -1 neg ni 5 dup)", fmt["cell_txt"])
    ws.write(10, 11, anom["hypothetical_cleaned_total"], fmt["cell_curr_dec"])
    ws.merge_range("H12:K12", "Diferencia Neta / Materialidad Total", fmt["cell_txt_alt"])
    ws.write_formula(11, 11, "=L11-L10", fmt["cell_curr_dec_alt"], round(anom["hypothetical_cleaned_total"] - anom["total_official_preserved"], 2))

    # 3. Desglose de registros $0 por Canal y Producto (B16:F25) — dinámico con COUNTIFS
    ws.merge_range("B16:F16", "3. DESGLOSE DE REGISTROS $0.00 POR CANAL Y PRODUCTO (237 FILAS)", fmt["section_hdr"])
    for idx, h in enumerate(["Canal", "Tipo Producto", "Registros $0.00", "% del Total Ceros", "Impacto en Análisis"]):
        ws.write(16, 1 + idx, h, fmt["tbl_hdr"])
    zero_bd = anom["zero_sales"]["breakdown_canal_producto"]
    for i, item in enumerate(zero_bd):
        r = 17 + i  # Excel rows 18..24
        er = r + 1
        alt = i % 2 == 1
        cnt_z = int(item["REGISTROS_CERO"])
        ws.set_row(r, 18)
        ws.write(r, 1, item["CANAL"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write(r, 2, item["TIPO_PRODUCTO"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write_formula(
            r,
            3,
            f"=COUNTIFS({RNG_CANAL},B{er},{RNG_PROD},C{er},{RNG_VENTA},0)",
            fmt["cell_int_alt"] if alt else fmt["cell_int"],
            cnt_z,
        )
        ws.write_formula(r, 4, f"=IFERROR(D{er}/$D$25,0)", fmt["cell_pct_alt"] if alt else fmt["cell_pct"], cnt_z / zero_cnt)
        impacto = "Concentra 78.1% de ceros (sesga ticket)" if item["CANAL"] == "DEALER" and item["TIPO_PRODUCTO"] == "SOFTWARE" else "Baja incidencia"
        ws.write(r, 5, impacto, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
    ws.write(24, 1, "TOTAL", fmt["tot_txt"])
    ws.write(24, 2, "TODOS", fmt["tot_txt"])
    ws.write_formula(24, 3, "=SUM(D18:D24)", fmt["tot_int"], zero_cnt)
    ws.write_formula(24, 4, "=SUM(E18:E24)", fmt["tot_pct"], 1.0)
    ws.write(24, 5, "0.56% de las filas totales", fmt["tot_txt"])

    # 5. Recomendaciones de Ingeniería de Datos (H16:L21)
    ws.merge_range("H16:L16", "4. RECOMENDACIONES DE INGENIERÍA DE DATOS", fmt["section_hdr"])
    ws.write(16, 7, "#", fmt["tbl_hdr"])
    ws.write(16, 8, "Prioridad", fmt["tbl_hdr"])
    ws.merge_range("J17:L17", "Acción Recomendada", fmt["tbl_hdr"])
    priorities = ["ALTA", "ALTA", "MEDIA", "ALTA"]
    for i, rec in enumerate(tp["engineering_recommendations"]):
        r = 17 + i
        ws.set_row(r, 30)
        ws.write(r, 7, i + 1, fmt["cell_ctr"])
        ws.write(r, 8, priorities[i], fmt["badge_warn"] if priorities[i] == "ALTA" else fmt["badge_info"])
        ws.merge_range(r, 9, r, 11, rec, fmt["note_box"])

    # 4. Detalle exacto de los registros críticos (B27:L39)
    crit_df = anomalies_df[anomalies_df["TIPO_ANOMALIA"].isin(["VENTA_NEGATIVA", "DUPLICADO_EXACTO"])].copy()
    ws.merge_range("B27:L27", "5. DETALLE EXACTO DE REGISTROS CRÍTICOS (VENTA < 0 Y PARES DUPLICADOS EXACTOS)", fmt["section_hdr"])
    crit_headers = [
        "Fila Excel", "ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL",
        "TIPO_PRODUCTO", "VENTA USD", "TIPO_ANOMALIA", "SEVERIDAD", "OBSERVACION"
    ]
    for idx, h in enumerate(crit_headers):
        ws.write(27, 1 + idx, h, fmt["tbl_hdr"])
    for i, (_, row) in enumerate(crit_df.iterrows()):
        r = 28 + i
        alt = i % 2 == 1
        ws.set_row(r, 19)
        ws.write(r, 1, int(row["EXCEL_ROW"]), fmt["cell_int_alt"] if alt else fmt["cell_int"])
        ws.write(r, 2, row["ANIO_MES"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write(r, 3, row["FECHA"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 4, row["ZONA"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 5, row["ESTADO"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write(r, 6, row["CANAL"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
        ws.write(r, 7, row["TIPO_PRODUCTO"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 8, float(row["VENTA"]), fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"])
        ws.write(r, 9, row["TIPO_ANOMALIA"], fmt["badge_warn"] if row["TIPO_ANOMALIA"] == "VENTA_NEGATIVA" else fmt["badge_info"])
        ws.write(r, 10, row["SEVERIDAD"], fmt["cell_ctr_alt"] if alt else fmt["cell_ctr"])
        ws.write(r, 11, row["OBSERVACION"], fmt["cell_txt_alt"] if alt else fmt["cell_txt"])


def build_techpro_sheet(wb: xlsxwriter.Workbook, fmt: dict, df_techpro: pd.DataFrame) -> None:
    """Build Sheet 4: DB TechPro with all 42,066 exact original rows intact."""
    ws = wb.add_worksheet("DB TechPro")
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(df_techpro), 6)

    widths = [14, 14, 12, 18, 15, 16, 16]
    for col_idx, w in enumerate(widths):
        ws.set_column(col_idx, col_idx, w)

    headers = ["ANIO_MES", "FECHA", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]
    ws.set_row(0, 24)
    for col_idx, h in enumerate(headers):
        ws.write(0, col_idx, h, fmt["tbl_hdr"])

    fechas = pd.to_datetime(df_techpro["FECHA"]).dt.to_pydatetime()
    records = df_techpro[["ANIO_MES", "ZONA", "ESTADO", "CANAL", "TIPO_PRODUCTO", "VENTA"]].itertuples(index=False, name=None)

    for row_idx, ((anio_mes, zona, estado, canal, prod, venta), fecha_dt) in enumerate(zip(records, fechas), start=1):
        ws.write_string(row_idx, 0, str(anio_mes), fmt["raw_txt"])
        ws.write_datetime(row_idx, 1, fecha_dt, fmt["raw_date"])
        ws.write_string(row_idx, 2, str(zona), fmt["raw_txt"])
        ws.write_string(row_idx, 3, str(estado), fmt["raw_txt"])
        ws.write_string(row_idx, 4, str(canal), fmt["raw_txt"])
        ws.write_string(row_idx, 5, str(prod), fmt["raw_txt"])
        ws.write_number(row_idx, 6, float(venta), fmt["raw_curr"])


def build_streaming_sheet(wb: xlsxwriter.Workbook, fmt: dict, raw_wb: openpyxl.Workbook) -> None:
    """Build Sheet 5: DB Streaming with the exact 4 original platform tables cleanly formatted."""
    ws = wb.add_worksheet("DB Streaming")
    ws.hide_gridlines(2)

    ws.set_column("A:A", 2.5)
    for c_start in [1, 5, 9, 13]:  # 0-based cols B, F, J, N
        ws.set_column(c_start, c_start, 15)      # Plataforma
        ws.set_column(c_start + 1, c_start + 1, 13)  # Cliente
        ws.set_column(c_start + 2, c_start + 2, 11)  # Precio
    for spacer in [4, 8, 12]:  # E, I, M
        ws.set_column(spacer, spacer, 3)

    ws.set_row(0, 26)
    ws.set_row(1, 20)
    ws.set_row(2, 22)
    ws.merge_range("B1:P1", "DB STREAMING — TABLAS BASE DE SUSCRIPTORES POR PLATAFORMA", fmt["banner_title"])

    raw_ws = raw_wb["DB Streaming"]
    tables_meta = [
        ("Netflix", 2, 1),       # raw col 2 (B), 0-based col 1 (B)
        ("Amazon Prime", 6, 5),  # raw col 6 (F), 0-based col 5 (F)
        ("Disney +", 10, 9),     # raw col 10 (J), 0-based col 9 (J)
        ("HBO Max", 14, 13),     # raw col 14 (N), 0-based col 13 (N)
    ]

    for title, raw_col, out_col in tables_meta:
        ws.merge_range(1, out_col, 1, out_col + 2, title.upper(), fmt["tbl_hdr_cyan"])
        for offset, hdr in enumerate(["Plataforma", "Cliente", "Precio"]):
            ws.write(2, out_col + offset, hdr, fmt["tbl_hdr"])

        prices = []
        for i, raw_r in enumerate(range(4, 14)):
            out_r = 3 + i  # Excel rows 4..13
            alt = i % 2 == 1
            ws.set_row(out_r, 19)
            plat = raw_ws.cell(raw_r, raw_col).value
            cli = raw_ws.cell(raw_r, raw_col + 1).value
            prc = float(raw_ws.cell(raw_r, raw_col + 2).value)
            prices.append(prc)
            ws.write(out_r, out_col, plat, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
            ws.write(out_r, out_col + 1, cli, fmt["cell_txt_alt"] if alt else fmt["cell_txt"])
            ws.write(out_r, out_col + 2, prc, fmt["cell_curr_dec_alt"] if alt else fmt["cell_curr_dec"])

        # Summary rows below each table (row 14 Total, row 15 Precio Promedio)
        c1 = xlsxwriter.utility.xl_col_to_name(out_col + 1)
        c2 = xlsxwriter.utility.xl_col_to_name(out_col + 2)
        tot_prc = round(sum(prices), 2)
        avg_prc = round(tot_prc / len(prices), 2)
        ws.set_row(13, 20)
        ws.write(13, out_col, "Total", fmt["tot_txt"])
        ws.write_formula(13, out_col + 1, f'=COUNTA({c1}4:{c1}13)&" suscr."', fmt["tot_txt"], f"{len(prices)} suscr.")
        ws.write_formula(13, out_col + 2, f"=SUM({c2}4:{c2}13)", fmt["tot_curr_dec"], tot_prc)

        ws.set_row(14, 19)
        ws.write(14, out_col, "Precio Prom.", fmt["cell_txt_alt"])
        ws.write(14, out_col + 1, "ARPU", fmt["cell_ctr_alt"])
        ws.write_formula(14, out_col + 2, f"=AVERAGE({c2}4:{c2}13)", fmt["cell_curr_dec_alt"], avg_prc)


def main() -> None:
    """Load processed JSON/CSV and raw Excel data, then build the final deliverable workbook."""
    OUT_XLSX_PATH.parent.mkdir(parents=True, exist_ok=True)

    with open(DATA_PROCESSED_DIR / "commercial_metrics.json", encoding="utf-8") as f:
        metrics = json.load(f)
    with open(DATA_PROCESSED_DIR / "data_quality_report.json", encoding="utf-8") as f:
        dq_report = json.load(f)
    anomalies_df = pd.read_csv(DATA_PROCESSED_DIR / "anomalies_detail.csv")

    df_techpro = pd.read_excel(RAW_XLSX_PATH, sheet_name="DB TechPro")
    assert len(df_techpro) == 42066, f"Expected 42,066 rows, found {len(df_techpro)}"
    assert round(float(df_techpro["VENTA"].sum()), 2) == 234045986.47

    raw_wb = openpyxl.load_workbook(RAW_XLSX_PATH, data_only=True)

    wb = xlsxwriter.Workbook(str(OUT_XLSX_PATH))
    fmt = create_formats(wb)

    build_dashboard_sheet(wb, fmt, metrics)
    build_tablas_resumen_sheet(wb, fmt, metrics)
    build_data_quality_sheet(wb, fmt, dq_report, anomalies_df)
    build_techpro_sheet(wb, fmt, df_techpro)
    build_streaming_sheet(wb, fmt, raw_wb)

    wb.close()
    raw_wb.close()
    print(f"Workbook generated successfully: {OUT_XLSX_PATH}")


if __name__ == "__main__":
    main()
