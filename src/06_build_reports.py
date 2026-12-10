"""Build thesis-grade academic monograph executive reports (.docx and .pdf) from verified JSON/CSV outputs."""

import csv
import json
from collections import Counter
from pathlib import Path
from typing import Any

from PIL import Image as PILImage

# python-docx imports
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

# reportlab imports
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    Flowable,
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table as RLTable,
    TableStyle as RLTableStyle,
)

from config import (
    ASSETS_DIR,
    CHARTS_DIR,
    DATA_PROCESSED_DIR,
    DELIVERABLES_DIR,
    OUT_DOCX_PATH,
    OUT_PDF_PATH,
    PALETTE,
)


# Editorial font families
DOCX_SERIF = "Georgia"
DOCX_SANS = "Segoe UI"
DOCX_MONO = "Consolas"

PDF_SERIF = "Times-Roman"
PDF_SERIF_BOLD = "Times-Bold"
PDF_SERIF_ITALIC = "Times-Italic"
PDF_SANS = "Helvetica"
PDF_SANS_BOLD = "Helvetica-Bold"
PDF_MONO = "Courier"


# ---------------------------------------------------------------------------
# Data loading & formatting helpers (Single Source of Truth)
# ---------------------------------------------------------------------------


def load_all_sources() -> dict[str, Any]:
    """Load verified JSON metrics, quality audit, SQL results, and anomalies CSV."""
    with open(DATA_PROCESSED_DIR / "commercial_metrics.json", encoding="utf-8") as fh:
        commercial = json.load(fh)
    with open(DATA_PROCESSED_DIR / "data_quality_report.json", encoding="utf-8") as fh:
        quality = json.load(fh)
    with open(DATA_PROCESSED_DIR / "sql_results.json", encoding="utf-8") as fh:
        sql_results = json.load(fh)

    anomaly_counts: Counter[str] = Counter()
    with open(DATA_PROCESSED_DIR / "anomalies_detail.csv", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            anomaly_counts[row["TIPO_ANOMALIA"]] += 1

    return {
        "commercial": commercial,
        "quality": quality,
        "sql_results": sql_results,
        "anomaly_csv_counts": dict(anomaly_counts),
    }


def fmt_usd(val: float, decimals: int = 2) -> str:
    """Format dollar amount with thousands separator."""
    return f"${val:,.{decimals}f}"


def fmt_m(val: float, decimals: int = 2) -> str:
    """Format dollar amount in millions."""
    return f"${val / 1e6:,.{decimals}f}M"


def fmt_pct(val: float, decimals: int = 1, signed: bool = False) -> str:
    """Format percentage string."""
    if val is None or (isinstance(val, float) and val != val):  # NaN check
        return "—"
    prefix = "+" if signed and val > 0 else ""
    return f"{prefix}{val:.{decimals}f}%"


def hex_to_rgb(hex_color: str) -> RGBColor:
    """Convert #RRGGBB hex string to python-docx RGBColor."""
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def image_aspect_height(img_path: Path, target_width_pts: float) -> float:
    """Compute proportional height for an image given a target width."""
    with PILImage.open(img_path) as im:
        w, h = im.size
    return target_width_pts * (h / w)


# ---------------------------------------------------------------------------
# Shared Structured Content Builders (prevents DOCX / PDF divergence)
# ---------------------------------------------------------------------------


def build_monthly_table_rows(commercial: dict[str, Any]) -> list[list[str]]:
    """Build 12-month + Total summary table rows."""
    by_month = {r["MES_NUM"]: r for r in commercial["monthly"]}
    by_prod = {r["MES_NUM"]: r for r in commercial["mes_producto"]}
    rows: list[list[str]] = []
    tot_sw = 0.0
    tot_hw = 0.0
    tot_reg = 0
    tot_sales = 0.0

    for m in range(1, 13):
        rm = by_month[m]
        rp = by_prod[m]
        tot_sw += rp["SOFTWARE"]
        tot_hw += rp["HARDWARE"]
        tot_reg += rm["REGISTROS"]
        tot_sales += rm["VENTA"]
        rows.append(
            [
                rm["ANIO_MES"].capitalize(),
                fmt_m(rm["VENTA"]),
                fmt_pct(rm["SHARE_PCT"], 1),
                fmt_pct(rm["MOM_PCT"], 1, signed=True),
                f"{rm['REGISTROS']:,}",
                fmt_usd(rm["TICKET_PROM"]),
                fmt_m(rp["SOFTWARE"]),
                fmt_m(rp["HARDWARE"]),
            ]
        )

    rows.append(
        [
            "TOTAL 2027",
            fmt_m(tot_sales),
            "100.0%",
            "—",
            f"{tot_reg:,}",
            fmt_usd(commercial["kpis"]["avg_ticket"]),
            fmt_m(tot_sw),
            fmt_m(tot_hw),
        ]
    )
    return rows


def build_channel_table_rows(commercial: dict[str, Any]) -> list[list[str]]:
    """Build channel performance + product mix table rows."""
    by_ch = {r["CANAL"]: r for r in commercial["by_channel"]}
    by_cp = {r["CANAL"]: r for r in commercial["canal_producto"]}
    order = ["DEALER", "APP", "RETAIL", "OWN STORES"]
    rows: list[list[str]] = []
    for ch in order:
        c = by_ch[ch]
        cp = by_cp[ch]
        rows.append(
            [
                ch,
                fmt_m(c["VENTA"]),
                fmt_pct(c["SHARE_PCT"], 1),
                f"{c['REGISTROS']:,}",
                fmt_usd(c["TICKET_PROM"]),
                f"{fmt_m(cp['SOFTWARE'])} ({cp['SOFTWARE_PCT']:.1f}%)",
                f"{fmt_m(cp['HARDWARE'])} ({cp['HARDWARE_PCT']:.1f}%)",
            ]
        )
    rows.append(
        [
            "TOTAL",
            fmt_m(commercial["kpis"]["total_sales"]),
            "100.0%",
            f"{commercial['kpis']['total_rows']:,}",
            fmt_usd(commercial["kpis"]["avg_ticket"]),
            f"{fmt_m(commercial['kpis']['software_sales'])} (88.4%)",
            f"{fmt_m(commercial['kpis']['hardware_sales'])} (11.6%)",
        ]
    )
    return rows


def build_state_table_rows(commercial: dict[str, Any]) -> list[list[str]]:
    """Build all 14 states ranked table rows."""
    rows: list[list[str]] = []
    for r in sorted(commercial["by_state"], key=lambda x: x["RANK"]):
        rows.append(
            [
                f"#{r['RANK']}",
                r["ESTADO"].title(),
                r["ZONA"],
                fmt_usd(r["VENTA"]),
                fmt_pct(r["SHARE_PCT"], 1),
                fmt_pct(r["CUM_SHARE_PCT"], 1),
                f"{r['REGISTROS']:,}",
                fmt_usd(r["TICKET_PROM"]),
            ]
        )
    return rows


def build_top_combos_rows(commercial: dict[str, Any], limit: int = 6) -> list[list[str]]:
    """Build top State-Channel-Product combination rows."""
    rows: list[list[str]] = []
    for idx, r in enumerate(commercial["top_10_combos"][:limit], start=1):
        rows.append(
            [
                f"#{idx}",
                f"{r['ESTADO'].title()} ({r['ZONA']})",
                r["CANAL"],
                r["TIPO_PRODUCTO"],
                fmt_m(r["VENTA"]),
                f"{r['REGISTROS']:,}",
                fmt_pct(r["SHARE_PCT"], 2),
            ]
        )
    return rows


def get_recommendations_rows() -> list[list[str]]:
    """Return prioritized commercial recommendations for 2028."""
    return [
        [
            "ALTA",
            "Auditoría operativa y reconversión de Own Stores antes de Q4",
            "Contracción continua en H2 (-58.8% Ene–Dic), piso en Nov ($102.1K) y caída de -31.8% en Dic; ticket de apenas $649.73 (1.1% share).",
            "Auditar tráfico, surtido y costo por tienda en Q1–Q2; reconvertir ubicaciones de bajo tráfico en hubs de retiro click-and-collect y soporte posventa.",
            "Frenar caída H2 y llevar lift Dic de -31.8% a >= +10%.",
        ],
        [
            "ALTA",
            "Plan de expansión Retail en zona West (California y Washington)",
            "Retail aporta solo 7.5% ($5.71M) en West frente a 19.6% en Center ($15.73M) y 18.1% en East ($13.96M).",
            "Cerrar alianzas con cadenas electrónicas y supermercados en CA ($27.29M mercado) y WA ($18.80M) con exhibidores de licencias/tarjetas de software y bundles Hardware+Software.",
            "Elevar participación Retail en West del 7.5% al 14%–15% (+$6M–$8M USD).",
        ],
        [
            "ALTA",
            "Campaña de migración digital App en zona East (NY, Virginia, Florida)",
            "App representa solo 27.2% ($20.93M) en East vs. 38.2% en West ($29.27M) y 36.7% en Center ($29.54M).",
            "Desplegar incentivos de primera recarga/compra in-app, referral digital y bundles exclusivos Hardware+Software vía Dealer/Retail hacia App.",
            "Subir share de App en East de 27.2% a >= 34% (+$5M+ USD).",
        ],
        [
            "MEDIA",
            "Cross-selling Hardware en red Dealer y preparación de stock Q4",
            "Dealer genera $107.22M en Software (92.1% de su mix), pero solo $9.14M en Hardware (7.9%). En Dic, Hardware salta +358.2% ($8.01M).",
            "Introducir metas de attach-rate Hardware en Dealers Tier-1 (Texas, CA, VA) y asegurar inventario y logística Q4 desde septiembre.",
            "Elevar mix Hardware en Dealer de 7.9% a 11% y evitar quiebres en Dic.",
        ],
    ]


def build_dq_findings_rows(quality: dict[str, Any]) -> list[list[str]]:
    """Build Data Quality audit findings table rows."""
    tech = quality["techpro"]
    an = tech["anomalies"]
    neg = an["negative_sales"]
    zero = an["zero_sales"]
    dup = an["exact_duplicates"]
    cons = tech["consistency"]
    return [
        [
            "Completitud y Consistencia de Esquema",
            "0 nulos / 0 descalces",
            "0.00%",
            "OK",
            "42,066 filas íntegras (365 días de 2027); 0 errores en ANIO_MES vs. FECHA ni en mapeo ESTADO–ZONA.",
        ],
        [
            "Venta Negativa (Posible Devolución)",
            f"{neg['count']} registro",
            f"{neg['amount_usd']:,.2f} USD ({neg['materiality_pct_sales']:.4f}%)",
            "MEDIA",
            "Fila Excel 36,993 (2027-11-19, EAST / FLORIDA / DEALER / SOFTWARE, -$699.51). Impacto inmaterial en el total.",
        ],
        [
            "Registros con Monto $0.00",
            f"{zero['count']} registros",
            "$0.00 (0.56% filas)",
            "INFO",
            "185 de 237 en DEALER–SOFTWARE. Reducen ticket promedio global de $5,595.30 (sin ceros) / $5,595.45 (> $0) a $5,563.78.",
        ],
        [
            "Duplicados Exactos en Grano Diario",
            f"{dup['extra_duplicate_rows']} filas extra ({dup['total_involved_rows']} totales)",
            f"${dup['amount_usd']:,.2f} ({dup['materiality_pct_sales']:.5f}%)",
            "BAJA",
            "4 casos de $28.32 (NY, TX, FL, ME) y 1 de $31.13 (WA) todos en DEALER; requieren transaction_id para confirmar.",
        ],
        [
            "Grano Multi-Transacción Diario",
            f"{cons['multi_row_grain_groups']:,} grupos ({cons['multi_row_grain_extra_rows']:,} filas extra)",
            f"Hasta {cons['max_rows_per_grain']} filas/día-cruce",
            "ESTRUCT.",
            "Confirma que la tabla registra transacciones/lotes individuales y no un agregado diario único.",
        ],
    ]


def build_venn_mapping_rows(sql_results: dict[str, Any]) -> list[list[str]]:
    """Build explanatory mapping table for Question 1 (Venn diagrams)."""
    return [
        [
            "a",
            sql_results["literal_a"]["title"],
            sql_results["literal_a"]["diagram_position"],
            sql_results["literal_a"]["join_type"],
            "Intersección estricta (A ∩ B): devuelve solo los clientes presentes simultáneamente en Netflix y HBO Max (4 suscriptores).",
        ],
        [
            "b",
            sql_results["literal_b"]["title"],
            sql_results["literal_b"]["diagram_position"],
            sql_results["literal_b"]["join_type"],
            "Exclusión izquierda (A \\ B): toma toda la base de Amazon Prime y filtra donde no existe coincidencia en Netflix (5 suscriptores).",
        ],
        [
            "c",
            sql_results["literal_c"]["title"],
            sql_results["literal_c"]["diagram_position"],
            sql_results["literal_c"]["join_type"],
            "Preservación izquierda (A y coincidencias A ∩ B): lista los 10 clientes de Netflix y agrega datos de Disney+ para los 3 coincidentes (NULL en el resto).",
        ],
    ]


# ---------------------------------------------------------------------------
# DOCX Builder (python-docx)
# ---------------------------------------------------------------------------


def set_cell_shading(cell: Any, fill_hex: str) -> None:
    """Apply background shading to a python-docx table cell."""
    fill = fill_hex.lstrip("#")
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell: Any, top: int = 75, bottom: int = 75, left: int = 100, right: int = 100) -> None:
    """Set cell padding in dxa (twips)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_booktabs_borders(table: Any) -> None:
    """Apply clean booktabs horizontal rules (no vertical grid lines)."""
    navy = PALETTE["NAVY"].lstrip("#")
    border = PALETTE["BORDER"].lstrip("#")
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="10" w:space="0" w:color="{navy}"/>'
        f'<w:bottom w:val="single" w:sz="10" w:space="0" w:color="{navy}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_cell_horizontal_border(cell: Any, side: str, color_hex: str, sz: str) -> None:
    """Set top or bottom border on a specific table cell."""
    c = color_hex.lstrip("#")
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    el = parse_xml(f'<w:{side} {nsdecls("w")} w:val="single" w:sz="{sz}" w:space="0" w:color="{c}"/>')
    tcBorders.append(el)


def prevent_row_split(row: Any, repeat_header: bool = False) -> None:
    """Prevent table row from splitting across pages and optionally repeat header."""
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if repeat_header:
        trPr.append(OxmlElement("w:tblHeader"))


def _append_docx_field(paragraph: Any, field_name: str, font_name: str, size_pt: float, color_hex: str, bold: bool = False) -> None:
    """Insert a dynamic Word XML field (e.g., PAGE or NUMPAGES) into a paragraph."""
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = field_name
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    run = paragraph.add_run()
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = hex_to_rgb(color_hex)
    run.bold = bold
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def add_page_number_field(paragraph: Any) -> None:
    """Insert dynamic 'Página [PAGE] de [NUMPAGES]' footer field."""
    pPr = paragraph._p.get_or_add_pPr()
    border_hex = PALETTE["BORDER"].lstrip("#")
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="4" w:color="{border_hex}"/></w:pBdr>'
        )
    )
    r_pre = paragraph.add_run("Prepaid Commercial Analytics Intern — Diego Escobar   |   Página ")
    r_pre.font.name = DOCX_SANS
    r_pre.font.size = Pt(8.0)
    r_pre.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])

    _append_docx_field(paragraph, "PAGE", DOCX_SANS, 8.0, PALETTE["NAVY"], bold=True)

    r_mid = paragraph.add_run(" de ")
    r_mid.font.name = DOCX_SANS
    r_mid.font.size = Pt(8.0)
    r_mid.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])

    _append_docx_field(paragraph, "NUMPAGES", DOCX_SANS, 8.0, PALETTE["NAVY"], bold=True)


def add_docx_rule(doc: Document, color_hex: str, sz: str, space_before: float = 0.0, space_after: float = 4.0) -> None:
    """Render a crisp full-width horizontal rule paragraph."""
    c = color_hex.lstrip("#")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.0
    pPr = p._p.get_or_add_pPr()
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{c}"/></w:pBdr>'
        )
    )
    r = p.add_run("")
    r.font.size = Pt(1)


def add_docx_double_rule(doc: Document, invert: bool = False, space_before: float = 0.0, space_after: float = 10.0) -> None:
    """Render double Oxford Navy horizontal rule (thick 2.2pt + thin 0.6pt)."""
    thick, thin = ("5", "18") if invert else ("18", "5")
    add_docx_rule(doc, PALETTE["NAVY"], sz=thick, space_before=space_before, space_after=1.5)
    add_docx_rule(doc, PALETTE["NAVY"], sz=thin, space_before=0.0, space_after=space_after)


def add_docx_heading(doc: Document, text: str, level: int = 1) -> None:
    """Add styled Oxford Navy serif section or subsection heading."""
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(7)
        pPr = p._p.get_or_add_pPr()
        navy_hex = PALETTE["NAVY"].lstrip("#")
        pPr.append(
            parse_xml(
                f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="4" w:color="{navy_hex}"/></w:pBdr>'
            )
        )
        run = p.add_run(text)
        run.font.name = DOCX_SERIF
        run.font.size = Pt(15)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])
    elif level == 2:
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = DOCX_SERIF
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])
    else:
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(text)
        run.font.name = DOCX_SERIF
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(PALETTE["DARK"])


def add_docx_body(doc: Document, text: str, bold_prefix: str = "", space_after: float = 5.5) -> None:
    """Add justified serif body paragraph with optional bold lead-in."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.18
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = DOCX_SERIF
        rb.font.size = Pt(10)
        rb.font.bold = True
        rb.font.color.rgb = hex_to_rgb(PALETTE["DARK"])
    r = p.add_run(text)
    r.font.name = DOCX_SERIF
    r.font.size = Pt(10)
    r.font.color.rgb = hex_to_rgb(PALETTE["DARK"])


def add_docx_callout(
    doc: Document,
    title: str,
    text: str,
    border_hex: str | None = None,
    bg_hex: str | None = None,
    trailing_spacer: bool = True,
) -> None:
    """Render a sober academic callout box in Ivory or Warm Stone with crisp left rule."""
    b_hex = (border_hex or PALETTE["NAVY"]).lstrip("#")
    fill_hex = bg_hex or PALETTE["IVORY"]

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.8)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=110, bottom=110, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="20" w:space="0" w:color="{b_hex}"/>'
            f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
            f"</w:tcBorders>"
        )
    )
    prevent_row_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    rt = p.add_run(title + "\n")
    rt.font.name = DOCX_SERIF
    rt.font.size = Pt(9.8)
    rt.font.bold = True
    rt.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])
    rb = p.add_run(text)
    rb.font.name = DOCX_SERIF
    rb.font.size = Pt(9.2)
    rb.font.color.rgb = hex_to_rgb(PALETTE["DARK"])
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    if trailing_spacer:
        sp.paragraph_format.space_after = Pt(4)
    else:
        sp.paragraph_format.space_after = Pt(0)
        sp.paragraph_format.line_spacing = Pt(1)
        r_min = sp.add_run("")
        r_min.font.size = Pt(1)


def add_docx_kpi_grid(doc: Document, cards: list[tuple[str, str, str]]) -> None:
    """Render 1x4 or 2x4 sober executive KPI cards with Warm Stone fill and Oxford Navy top rule."""
    cols = 4
    rows_needed = (len(cards) + cols - 1) // cols
    tbl = doc.add_table(rows=rows_needed, cols=cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    border_c = PALETTE["BORDER"].lstrip("#")
    navy_c = PALETTE["NAVY"].lstrip("#")
    tbl_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="16" w:space="0" w:color="{navy_c}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
        f"</w:tblBorders>"
    )
    tbl._tbl.tblPr.append(tbl_borders)

    for idx, (label, big_val, sub) in enumerate(cards):
        r_i, c_i = divmod(idx, cols)
        cell = tbl.cell(r_i, c_i)
        cell.width = Inches(1.7)
        set_cell_shading(cell, PALETTE["LIGHT_BG"])
        set_cell_margins(cell, top=85, bottom=85, left=95, right=95)
        if r_i > 0:
            set_cell_horizontal_border(cell, "top", PALETTE["NAVY"], "16")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1)
        rl = p.add_run(label.upper() + "\n")
        rl.font.name = DOCX_SANS
        rl.font.size = Pt(7.0)
        rl.font.bold = True
        rl.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])
        rv = p.add_run(big_val + "\n")
        rv.font.name = DOCX_SANS
        rv.font.size = Pt(13.0)
        rv.font.bold = True
        rv.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])
        rs = p.add_run(sub)
        rs.font.name = DOCX_SANS
        rs.font.size = Pt(7.6)
        rs.font.color.rgb = hex_to_rgb(PALETTE["STEEL"])

    for row in tbl.rows:
        prevent_row_split(row)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_docx_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_in: list[float],
    right_align_cols: set[int] | None = None,
    highlight_last_row: bool = False,
    font_size_pt: float = 8.4,
) -> None:
    """Create a booktabs-styled table with repeating Oxford Navy header and subtle zebra rows."""
    right_cols = right_align_cols or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_booktabs_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row, repeat_header=True)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths_in[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, PALETTE["NAVY"])
        set_cell_horizontal_border(cell, "bottom", PALETTE["STEEL"], "8")
        set_cell_margins(cell, top=75, bottom=75, left=75, right=75)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(h_text)
        run.font.name = DOCX_SANS
        run.font.size = Pt(font_size_pt)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_total = highlight_last_row and (i == len(rows) - 1)
        bg = PALETTE["LIGHT_BLUE"] if is_total else (PALETTE["LIGHT_BG"] if i % 2 == 1 else "#FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.width = Inches(col_widths_in[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            if is_total:
                set_cell_horizontal_border(cell, "top", PALETTE["STEEL"], "6")
            set_cell_margins(cell, top=58, bottom=58, left=75, right=75)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.font.name = DOCX_SANS
            run.font.size = Pt(font_size_pt)
            run.font.bold = is_total
            run.font.color.rgb = hex_to_rgb(PALETTE["NAVY"] if is_total else PALETTE["DARK"])

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_docx_figure(doc: Document, img_path: Path, caption: str, width_in: float = 6.5) -> None:
    """Insert high-res chart kept together with its italic serif caption."""
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.font.name = DOCX_SERIF
    rc.font.size = Pt(8.5)
    rc.font.italic = True
    rc.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])


def add_docx_sql_block(doc: Document, sql_text: str) -> None:
    """Render monospaced SQL query inside a sober Warm Stone code block."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.8)
    set_cell_shading(cell, PALETTE["LIGHT_BG"])
    set_cell_margins(cell, top=85, bottom=85, left=125, right=110)
    navy_c = PALETTE["NAVY"].lstrip("#")
    border_c = PALETTE["BORDER"].lstrip("#")
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{navy_c}"/>'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_c}"/>'
            f"</w:tcBorders>"
        )
    )
    prevent_row_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.1
    run = p.add_run(sql_text)
    run.font.name = DOCX_MONO
    run.font.size = Pt(8.4)
    run.font.color.rgb = hex_to_rgb(PALETTE["DARK"])
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def build_docx_report(data: dict[str, Any], out_path: Path) -> None:
    """Build the thesis-grade Word (.docx) deliverable."""
    commercial = data["commercial"]
    quality = data["quality"]
    sql_results = data["sql_results"]

    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.different_first_page_header_footer = True

    # Running Header & Footer (pages 2+)
    hdr_p = section.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    steel_hex = PALETTE["STEEL"].lstrip("#")
    hdr_p._p.get_or_add_pPr().append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="4" w:color="{steel_hex}"/></w:pBdr>'
        )
    )
    r_hdr = hdr_p.add_run("Prueba Técnica y Comercial — TechPro 2027 & DB Streaming SQL")
    r_hdr.font.name = DOCX_SERIF
    r_hdr.font.size = Pt(8.0)
    r_hdr.font.italic = True
    r_hdr.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])

    ftr_p = section.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_number_field(ftr_p)

    # ---------------- PORTADA ACADÉMICA SOBRIA ----------------
    add_docx_double_rule(doc, invert=False, space_before=8.0, space_after=14.0)

    p_kicker = doc.add_paragraph()
    p_kicker.paragraph_format.space_before = Pt(4)
    p_kicker.paragraph_format.space_after = Pt(8)
    rk = p_kicker.add_run("MONOGRAFÍA EJECUTIVA — ANALÍTICA COMERCIAL E INGENIERÍA DE DATOS")
    rk.font.name = DOCX_SANS
    rk.font.size = Pt(8.5)
    rk.font.bold = True
    rk.font.color.rgb = hex_to_rgb(PALETTE["STEEL"])

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(2)
    p_title.paragraph_format.space_after = Pt(8)
    p_title.paragraph_format.line_spacing = 1.12
    rt = p_title.add_run("Prueba Técnica y Comercial\nPrepaid Commercial Analytics Intern")
    rt.font.name = DOCX_SERIF
    rt.font.size = Pt(22)
    rt.font.bold = True
    rt.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(14)
    p_sub.paragraph_format.line_spacing = 1.2
    rs = p_sub.add_run("Caso de Estudio: TechPro 2027 (Análisis Comercial & Auditoría de Datos) y DB Streaming (SQL Joins)")
    rs.font.name = DOCX_SERIF
    rs.font.size = Pt(11.5)
    rs.font.italic = True
    rs.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])

    add_docx_rule(doc, PALETTE["BORDER"], sz="6", space_before=0.0, space_after=18.0)

    # Booktabs metadata table (no dark fill header — clean editorial style)
    meta_tbl = doc.add_table(rows=5, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_booktabs_borders(meta_tbl)
    meta_hdr = meta_tbl.rows[0]
    prevent_row_split(meta_hdr)
    for j, col_lbl in enumerate(("Atributo", "Detalle del Entregable")):
        cell = meta_hdr.cells[j]
        cell.width = Inches(1.85 if j == 0 else 4.95)
        set_cell_shading(cell, PALETTE["LIGHT_BG"])
        set_cell_horizontal_border(cell, "bottom", PALETTE["STEEL"], "8")
        set_cell_margins(cell, top=75, bottom=75, left=100, right=100)
        run = cell.paragraphs[0].add_run(col_lbl)
        run.font.name = DOCX_SANS
        run.font.size = Pt(8.5)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])

    meta_items = [
        ("Candidato", "Diego Escobar"),
        ("Posición", "Prepaid Commercial Analytics Intern"),
        ("Fecha de Entrega", "Diciembre 2026"),
        ("Fuentes Auditadas", "DB TechPro 2027 (42,066 registros | $234.05M USD) & DB Streaming (4 tablas, 40 registros)"),
    ]
    for i, (k, v) in enumerate(meta_items, start=1):
        row = meta_tbl.rows[i]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Inches(1.85), Inches(4.95)
        set_cell_shading(c0, "#FFFFFF")
        set_cell_shading(c1, "#FFFFFF")
        set_cell_margins(c0, top=80, bottom=80, left=100, right=100)
        set_cell_margins(c1, top=80, bottom=80, left=100, right=100)
        rk_cell = c0.paragraphs[0].add_run(k)
        rk_cell.font.name = DOCX_SANS
        rk_cell.font.size = Pt(9.2)
        rk_cell.font.bold = True
        rk_cell.font.color.rgb = hex_to_rgb(PALETTE["NAVY"])
        rv_cell = c1.paragraphs[0].add_run(v)
        rv_cell.font.name = DOCX_SANS
        rv_cell.font.size = Pt(9.2)
        rv_cell.font.color.rgb = hex_to_rgb(PALETTE["DARK"])

    sp_cov = doc.add_paragraph()
    sp_cov.paragraph_format.space_before = Pt(14)
    sp_cov.paragraph_format.space_after = Pt(0)

    add_docx_kpi_grid(
        doc,
        [
            ("Facturación Oficial 2027", "$234.05M", "42,066 registros"),
            ("Calidad de Datos", "0 Nulos", "Materialidad <0.0003%"),
            ("Estacionalidad Dic.", "+358.2% HW", "+103.5% en App"),
            ("Prueba Técnica SQL", "3 / 3 Valid.", "DuckDB + Diagrama Venn"),
        ],
    )

    sp_cov2 = doc.add_paragraph()
    sp_cov2.paragraph_format.space_before = Pt(6)
    sp_cov2.paragraph_format.space_after = Pt(0)

    add_docx_callout(
        doc,
        "Estructura de la Monografía",
        "• Parte I — Prueba Comercial (TechPro 2027): KPIs para Junta Directiva, estacionalidad mensual y salto de diciembre, mix canal/producto, geografía (zonas, Pareto estatal y brechas), plan accionable 2028 y auditoría de calidad de datos.\n"
        "• Parte II — Prueba Técnica (SQL & Diagramas de Venn): Mapeo visual de joins sobre diagramas de Venn, sentencias SQL ANSI validadas en DuckDB sobre DB Streaming, conclusiones generales y nota metodológica.",
        border_hex=PALETTE["NAVY"],
        bg_hex=PALETTE["IVORY"],
    )

    p_colophon = doc.add_paragraph()
    p_colophon.paragraph_format.space_before = Pt(18)
    p_colophon.paragraph_format.space_after = Pt(4)
    p_colophon.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_col = p_colophon.add_run("Documento auditado y reproducible · Pipeline Python / DuckDB / Excel / Looker Studio")
    r_col.font.name = DOCX_SERIF
    r_col.font.size = Pt(8.5)
    r_col.font.italic = True
    r_col.font.color.rgb = hex_to_rgb(PALETTE["SLATE"])

    add_docx_double_rule(doc, invert=True, space_before=0.0, space_after=0.0)
    doc.add_page_break()

    # ---------------- PARTE I: PRUEBA COMERCIAL ----------------
    add_docx_heading(doc, "Parte I — Prueba Comercial (TechPro 2027)", level=1)

    add_docx_heading(doc, "1.1 Resumen Ejecutivo y KPIs para Junta Directiva", level=2)
    add_docx_body(
        doc,
        "Durante el año fiscal 2027, TechPro alcanzó ventas totales oficiales por $234,045,986.47 USD ($234.05M) distribuidas en 42,066 registros diarios a lo largo de 3 zonas, 14 estados, 4 canales y 2 líneas de producto. El ticket promedio global se ubicó en $5,563.78 USD (mediana $1,180.39 USD), reflejando una operación altamente concentrada en Software (88.4% del ingreso) y apalancada en los canales Dealer (49.7%) y App (34.1%).",
    )

    kpi_cards = [
        ("Ventas Totales 2027", "$234.05M", "$234,045,986.47 USD"),
        ("Registros Auditados", "42,066", "365 días · 0 nulos"),
        ("Ticket Promedio", "$5,563.78", "$5,595.45 en > $0"),
        ("Mix Producto (SW / HW)", "88.4% / 11.6%", "$206.82M SW · $27.23M HW"),
        ("Canal Líder (Dealer)", "49.7%", "$116.36M · 51.8% del SW"),
        ("Canal Digital (App)", "34.1%", "$79.74M · 54.4% del HW"),
        ("Zona Líder (Center)", "34.4%", "$80.42M (4 estados)"),
        ("Estado #1 (Texas)", "18.7%", "$43.84M · Top 5 = 59.9%"),
    ]
    add_docx_kpi_grid(doc, kpi_cards)

    add_docx_callout(
        doc,
        "Tres Mensajes Clave para la Junta Directiva",
        "1) Estacionalidad extrema en Q4: Diciembre genera $29.15M (+45.2% MoM), impulsado por una explosión de +358.2% en Hardware ($1.75M -> $8.01M) y +103.5% en App.\n"
        "2) Divergencia estructural de canales: App lidera el crecimiento (+126.5% Ene–Dic) y domina Hardware (54.4%), mientras Own Stores (1.1% share) cae -31.8% en diciembre.\n"
        "3) Brechas geográficas accionables: Retail está subdesarrollado en West (7.5% vs. 19.6% en Center) y App rezagado en East (27.2% vs. 38.2% en West).",
        border_hex=PALETTE["STEEL"],
        bg_hex=PALETTE["IVORY"],
    )

    # 1.2 Tendencia Mensual
    add_docx_heading(doc, "1.2 Tendencia Mensual y Estacionalidad", level=2)
    add_docx_body(
        doc,
        "La facturación exhibe una meseta operativa estable entre enero y noviembre (promedio $18.63M/mes; rango $16.61M–$20.50M), con piso anual en febrero ($16.61M, -11.8% MoM) y un máximo intermedio en julio ($20.50M). El cuarto trimestre concentra el 29.4% de las ventas ($68.73M) gracias a un pico extraordinario en diciembre ($29.15M, 12.5% del año, +45.2% MoM), donde el ticket promedio salta de $5,810.96 en noviembre a $7,762.52. A nivel semanal, los lunes concentran el mayor volumen ($39.09M, 16.7%) frente al piso de los martes ($24.05M, 10.3%).",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "01_monthly_trend_dec_spike.png",
        "Figura 1. Evolución mensual de ventas 2027 (Software + Hardware) mostrando el salto de Hardware (+358.2%) en diciembre.",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "05_dec_lift_channels.png",
        "Figura 2. Lift porcentual de diciembre vs. promedio Ene–Nov por canal: aceleración digital en App frente a contracción en Own Stores.",
    )
    add_docx_table(
        doc,
        ["Mes", "Ventas USD", "% Año", "Var. MoM", "Registros", "Ticket Prom.", "Software", "Hardware"],
        build_monthly_table_rows(commercial),
        [1.05, 0.85, 0.62, 0.72, 0.72, 0.88, 0.90, 0.86],
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
        highlight_last_row=True,
        font_size_pt=8.2,
    )

    # 1.3 Desempeño por Canal y Producto
    add_docx_heading(doc, "1.3 Desempeño por Canal y Tipo de Producto", level=2)
    add_docx_body(
        doc,
        "El mix de producto muestra una clara especialización de canales. Dealer domina la comercialización de Software con $107.22M (51.8% del Software total y 92.1% de su propio portafolio), mientras que App se consolida como el motor principal de Hardware con $14.81M (54.4% de todo el Hardware de la compañía y 18.6% de sus ventas). Retail aporta $35.39M (15.1%, ticket $3,837.78), mientras Own Stores representa apenas $2.55M (1.1%, ticket $649.73) y acumula una contracción sostenida de -58.8% entre enero ($362.5K) y diciembre ($149.2K), tocando piso en noviembre ($102.1K).",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "02_channel_product_mix.png",
        "Figura 3. Participación y composición Software/Hardware por canal de venta en 2027.",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "06_own_stores_vs_app_monthly.png",
        "Figura 4. Divergencia mensual 2027 (índice Ene=100 y ventas absolutas): expansión de App vs. erosión de Own Stores.",
    )
    add_docx_table(
        doc,
        ["Canal", "Ventas USD", "% Total", "Registros", "Ticket Prom.", "Software (% Canal)", "Hardware (% Canal)"],
        build_channel_table_rows(commercial),
        [0.95, 0.85, 0.62, 0.72, 0.85, 1.35, 1.36],
        right_align_cols={1, 2, 3, 4, 5, 6},
        highlight_last_row=True,
        font_size_pt=8.2,
    )

    # 1.4 Desempeño Geográfico
    add_docx_heading(doc, "1.4 Desempeño Geográfico (Zonas, Estados y Cruces)", level=2)
    add_docx_body(
        doc,
        "Las tres zonas exhiben un balance agregado notable: Center lidera con $80.42M (34.4%, 4 estados, $20.10M/estado), seguido de East con $77.07M (32.9%, 6 estados, $12.85M/estado) y West con $76.56M (32.7%, 4 estados, $19.14M/estado). Sin embargo, el ingreso está fuertemente concentrado a nivel estatal: los 5 primeros estados (Texas, California, New York, Louisiana y Nevada) aportan 59.9% ($140.10M), destacando Texas con $43.84M (18.7%) y un ticket promedio de $11,810.48 (2.1x la media nacional). El cruce Zona × Canal revela dos brechas inmediatas: Retail en West alcanza solo 7.5% ($5.71M) y App en East se rezaga en 27.2% ($20.93M).",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "03_zone_channel_matrix.png",
        "Figura 5. Matriz Zona × Canal con detección de brechas estratégicas en West Retail (7.5%) y East App (27.2%).",
    )
    add_docx_figure(
        doc,
        CHARTS_DIR / "04_state_pareto.png",
        "Figura 6. Ranking Pareto de los 14 estados (2027): Top 5 concentra 59.9% de la facturación anual.",
    )

    add_docx_heading(doc, "Top 6 Combinaciones Estado – Canal – Producto", level=3)
    add_docx_table(
        doc,
        ["Rank", "Estado (Zona)", "Canal", "Producto", "Ventas USD", "Registros", "% Total"],
        build_top_combos_rows(commercial, limit=6),
        [0.48, 1.75, 0.90, 0.95, 0.95, 0.80, 0.77],
        right_align_cols={4, 5, 6},
        font_size_pt=8.2,
    )

    add_docx_heading(doc, "Detalle Completo de los 14 Estados (2027)", level=3)
    add_docx_table(
        doc,
        ["Rank", "Estado", "Zona", "Ventas USD", "% Share", "% Acum.", "Registros", "Ticket Prom."],
        build_state_table_rows(commercial),
        [0.46, 1.25, 0.75, 1.15, 0.68, 0.70, 0.75, 0.86],
        right_align_cols={3, 4, 5, 6, 7},
        font_size_pt=8.1,
    )

    # 1.5 Recomendaciones 2028
    add_docx_heading(doc, "1.5 Recomendaciones Comerciales Accionables (Plan 2028)", level=2)
    add_docx_body(
        doc,
        "Con base en los hallazgos cuantitativos de 2027, se proponen cuatro iniciativas priorizadas para capturar crecimiento incremental y corregir fugas operativas durante 2028:",
    )
    add_docx_table(
        doc,
        ["Prioridad", "Iniciativa 2028", "Diagnóstico Cuantitativo", "Acción Concreta", "KPI Objetivo"],
        get_recommendations_rows(),
        [0.65, 1.35, 1.55, 1.85, 1.30],
        font_size_pt=8.0,
    )

    # 1.6 Auditoría de Calidad de Datos
    add_docx_heading(doc, "1.6 Auditoría de Calidad de Datos (Data Engineering)", level=2)
    add_docx_body(
        doc,
        "La auditoría integral sobre DB TechPro (42,066 registros, 7 columnas) confirma que la base oficial ($234,045,986.47 USD) se encuentra estructuralmente sana, con 0 nulos, 0 espacios residuales, 0 inconsistencias ANIO_MES vs. FECHA y 0 conflictos en la jerarquía ESTADO–ZONA. Se preservaron todos los registros originales para reportar la cifra oficial, documentando cuatro hallazgos de ingeniería de datos cuyo impacto neto conjunto es de apenas +$555.11 USD (0.00024%, total depurado hipotético $234,046,541.58 USD):",
    )
    add_docx_table(
        doc,
        ["Hallazgo", "Volumen", "Impacto USD / %", "Severidad", "Detalle Técnico Auditado"],
        build_dq_findings_rows(quality),
        [1.25, 0.95, 1.15, 0.90, 2.45],
        font_size_pt=8.0,
    )
    add_docx_callout(
        doc,
        "Recomendaciones de Gobernanza de Datos",
        "1) Incorporar clave primaria transaction_id / order_id para distinguir repeticiones legítimas de duplicados de ingesta.\n"
        "2) Separar devoluciones/notas de crédito mediante un campo flag_devolucion o tipo_movimiento en lugar de valores negativos en VENTA.\n"
        "3) Excluir o etiquetar registros en $0.00 al calcular KPIs de ticket promedio (evita sesgo en Dealer–Software: $5,563.78 vs. $5,595.30 sin ceros).\n"
        "4) Implementar pruebas automatizadas de esquema (dbt tests / Great Expectations) en cada carga diaria.",
        border_hex=PALETTE["NAVY"],
        bg_hex=PALETTE["LIGHT_BG"],
    )

    doc.add_page_break()

    # ---------------- PARTE II: PRUEBA TÉCNICA SQL ----------------
    add_docx_heading(doc, "Parte II — Prueba Técnica (SQL & Diagramas de Venn)", level=1)

    add_docx_heading(doc, "2.1 Pregunta 1: Representación Gráfica en Diagramas de Venn", level=2)
    add_docx_body(
        doc,
        "Utilizando el diagrama de referencia de SQL Joins, se señalaron en la Figura 7 los tres literales solicitados (a en azul marino, b en ámbar y c en verde), junto con su correspondencia exacta en álgebra relacional:",
    )
    add_docx_figure(
        doc,
        ASSETS_DIR / "sql_joins_marked.png",
        "Figura 7. Diagrama de SQL Joins marcado para los literales a (Centro), b (Izquierda medio) y c (Arriba izquierda).",
        width_in=6.0,
    )
    add_docx_table(
        doc,
        ["Literal", "Requerimiento", "Posición Diagrama", "Tipo de Join", "Justificación Relacional"],
        build_venn_mapping_rows(sql_results),
        [0.50, 1.55, 1.05, 1.35, 2.25],
        font_size_pt=8.2,
    )

    add_docx_heading(doc, "2.2 Pregunta 2: Sentencias SQL ANSI y Resultados Validados", level=2)
    add_docx_body(
        doc,
        "Las consultas se ejecutaron y validaron en DuckDB directamente sobre las 4 tablas de DB Streaming (Netflix, Amazon Prime, Disney + y HBO Max; 10 suscriptores únicos por tabla, 0 valores nulos). A continuación se presentan las sentencias SQL ANSI y las salidas exactas obtenidas:",
    )

    # Literal A
    la = sql_results["literal_a"]
    add_docx_heading(doc, f"Literal a) {la['title']} ({la['row_count']} filas)", level=3)
    add_docx_sql_block(doc, la["sql"])
    add_docx_table(
        doc,
        ["Cliente", "plataforma_netflix", "precio_netflix", "plataforma_hbo", "precio_hbo"],
        [[r["Cliente"], r["plataforma_netflix"], fmt_usd(r["precio_netflix"]), r["plataforma_hbo"], fmt_usd(r["precio_hbo"])] for r in la["rows"]],
        [1.40, 1.40, 1.25, 1.40, 1.25],
        right_align_cols={2, 4},
        font_size_pt=8.4,
    )

    # Literal B
    lb = sql_results["literal_b"]
    add_docx_heading(doc, f"Literal b) {lb['title']} ({lb['row_count']} filas)", level=3)
    add_docx_body(
        doc,
        "Nota relacional: En correspondencia directa con el diagrama de 2 conjuntos y la condición \"y no tienen Netflix\", la exclusión se aplica de forma bilateral (Amazon Prime \\ Netflix).",
        space_after=3.0,
    )
    add_docx_sql_block(doc, lb["sql"])
    add_docx_table(
        doc,
        ["Cliente", "Plataforma", "Precio"],
        [[r["Cliente"], r["Plataforma"], fmt_usd(r["Precio"])] for r in lb["rows"]],
        [2.20, 2.50, 2.00],
        right_align_cols={2},
        font_size_pt=8.4,
    )

    # Literal C
    lc = sql_results["literal_c"]
    add_docx_heading(
        doc,
        f"Literal c) {lc['title']} ({lc['row_count']} filas; {lc['matched_disney_count']} coincidencias en Disney+)",
        level=3,
    )
    add_docx_sql_block(doc, lc["sql"])
    add_docx_table(
        doc,
        ["Cliente", "plataforma_netflix", "precio_netflix", "plataforma_disney", "precio_disney"],
        [
            [
                r["Cliente"],
                r["plataforma_netflix"],
                fmt_usd(r["precio_netflix"]),
                r["plataforma_disney"] if r["plataforma_disney"] is not None else "NULL",
                fmt_usd(r["precio_disney"]) if r["precio_disney"] is not None else "NULL",
            ]
            for r in lc["rows"]
        ],
        [1.40, 1.40, 1.25, 1.40, 1.25],
        right_align_cols={2, 4},
        font_size_pt=8.3,
    )

    # 2.3 Conclusiones Generales y Nota Metodológica
    add_docx_heading(doc, "2.3 Conclusiones Generales y Nota Metodológica", level=2)
    add_docx_body(
        doc,
        "En el frente comercial, TechPro 2027 combina una base sólida de ingresos ($234.05M) con tres palancas claras de expansión para 2028: (1) capturar el impulso digital de App (+126.5% Ene–Dic; 54.4% del Hardware) en la zona rezagada de East (27.2%) y asegurar inventario Hardware antes del pico estacional de diciembre (+358.2%); (2) escalar el canal Retail en West (7.5% vs. 19.6% en Center) aprovechando plazas de alto volumen como California y Washington; y (3) reconvertir la red Own Stores (1.1% share, -58.8% Ene–Dic y -31.8% en diciembre) hacia un modelo de retiro omnicanal y soporte posventa.",
    )
    add_docx_callout(
        doc,
        "Nota Metodológica y Reproducibilidad",
        "Todo el análisis se ejecutó mediante un flujo reproducible en Python (pandas, DuckDB, matplotlib, python-docx y ReportLab) con validación cruzada en Excel y arquitectura de indicadores diseñada para Looker Studio. Se preservaron íntegramente los 42,066 registros oficiales de DB TechPro 2027 ($234,045,986.47 USD), separando el diagnóstico de calidad de datos (materialidad neta <0.0003%). Las consultas SQL ANSI de DB Streaming fueron verificadas en DuckDB sobre las 4 tablas originales, confirmando exactitud entre los diagramas de Venn y las salidas de 4, 5 y 10 filas.",
        border_hex=PALETTE["STEEL"],
        bg_hex=PALETTE["IVORY"],
        trailing_spacer=False,
    )

    DELIVERABLES_DIR.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# ---------------------------------------------------------------------------
# PDF Builder (ReportLab Platypus + NumberedCanvas)
# ---------------------------------------------------------------------------


class DoubleRule(Flowable):
    """Draw a crisp double horizontal rule (thick + thin) in Oxford Navy or single rule."""

    def __init__(
        self,
        width: float,
        color_hex: str,
        thick: float = 2.2,
        thin: float = 0.6,
        gap: float = 2.5,
        invert: bool = False,
        single: bool = False,
    ) -> None:
        super().__init__()
        self.width = width
        self.color = colors.HexColor(color_hex)
        self.thick = thick
        self.thin = thin
        self.gap = gap
        self.invert = invert
        self.single = single
        self.height = thick if single else (thick + gap + thin)

    def draw(self) -> None:
        c = self.canv
        c.saveState()
        c.setStrokeColor(self.color)
        if self.single:
            c.setLineWidth(self.thick)
            y = self.height / 2.0
            c.line(0, y, self.width, y)
        else:
            top_w, bot_w = (self.thin, self.thick) if self.invert else (self.thick, self.thin)
            y_top = self.height - top_w / 2.0
            y_bot = bot_w / 2.0
            c.setLineWidth(top_w)
            c.line(0, y_top, self.width, y_top)
            c.setLineWidth(bot_w)
            c.line(0, y_bot, self.width, y_bot)
        c.restoreState()


class NumberedCanvas(rl_canvas.Canvas):
    """Canvas subclass that records page states and draws running chrome with 'Página X de Y' on pages 2..N."""

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self._saved_page_states: list[dict[str, Any]] = []

    def showPage(self) -> None:
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self) -> None:
        total_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_running_chrome(total_pages)
            super().showPage()
        super().save()

    def _draw_running_chrome(self, total_pages: int) -> None:
        page_num = self.getPageNumber()
        if page_num == 1:
            return
        self.saveState()
        w, h = letter
        navy = colors.HexColor(PALETTE["NAVY"])
        steel = colors.HexColor(PALETTE["STEEL"])
        slate = colors.HexColor(PALETTE["SLATE"])
        border = colors.HexColor(PALETTE["BORDER"])

        # Sober running header (serif italic + fine Steel Blue rule)
        self.setFont(PDF_SERIF_ITALIC, 8.0)
        self.setFillColor(slate)
        self.drawRightString(
            w - 0.65 * inch,
            h - 0.42 * inch,
            "Prueba Técnica y Comercial — TechPro 2027 & DB Streaming SQL",
        )
        self.setStrokeColor(steel)
        self.setLineWidth(0.65)
        self.line(0.65 * inch, h - 0.50 * inch, w - 0.65 * inch, h - 0.50 * inch)

        # Sober running footer (fine rule + candidate + Página X de Y)
        self.setStrokeColor(border)
        self.setLineWidth(0.55)
        self.line(0.65 * inch, 0.55 * inch, w - 0.65 * inch, 0.55 * inch)
        self.setFont(PDF_SERIF, 8.0)
        self.setFillColor(slate)
        self.drawString(0.65 * inch, 0.38 * inch, "Prepaid Commercial Analytics Intern — Candidato: Diego Escobar")
        self.setFont(PDF_SANS_BOLD, 8.0)
        self.setFillColor(navy)
        self.drawRightString(w - 0.65 * inch, 0.38 * inch, f"Página {page_num} de {total_pages}")
        self.restoreState()


def build_pdf_styles() -> dict[str, ParagraphStyle]:
    """Create thesis-grade ReportLab paragraph styles (serif prose, sans tables/KPIs, mono SQL)."""
    base = getSampleStyleSheet()
    navy = colors.HexColor(PALETTE["NAVY"])
    steel = colors.HexColor(PALETTE["STEEL"])
    dark = colors.HexColor(PALETTE["DARK"])
    slate = colors.HexColor(PALETTE["SLATE"])

    return {
        "h1": ParagraphStyle(
            "ThesisH1",
            parent=base["Heading1"],
            fontName=PDF_SERIF_BOLD,
            fontSize=15,
            leading=19,
            textColor=navy,
            spaceBefore=4,
            spaceAfter=3,
            keepWithNext=True,
        ),
        "h2": ParagraphStyle(
            "ThesisH2",
            parent=base["Heading2"],
            fontName=PDF_SERIF_BOLD,
            fontSize=11.8,
            leading=15,
            textColor=navy,
            spaceBefore=10,
            spaceAfter=4,
            keepWithNext=True,
        ),
        "h3": ParagraphStyle(
            "ThesisH3",
            parent=base["Heading3"],
            fontName=PDF_SERIF_BOLD,
            fontSize=10.2,
            leading=13.5,
            textColor=dark,
            spaceBefore=8,
            spaceAfter=3,
            keepWithNext=True,
        ),
        "body": ParagraphStyle(
            "ThesisBody",
            parent=base["Normal"],
            fontName=PDF_SERIF,
            fontSize=9.8,
            leading=13.6,
            textColor=dark,
            alignment=TA_JUSTIFY,
            spaceAfter=5,
        ),
        "caption": ParagraphStyle(
            "ThesisCaption",
            parent=base["Normal"],
            fontName=PDF_SERIF_ITALIC,
            fontSize=8.2,
            leading=10.8,
            textColor=slate,
            alignment=TA_CENTER,
            spaceAfter=8,
        ),
        "code": ParagraphStyle(
            "ThesisCode",
            parent=base["Normal"],
            fontName=PDF_MONO,
            fontSize=8.0,
            leading=10.5,
            leftIndent=0,
            firstLineIndent=0,
            textColor=dark,
            alignment=TA_LEFT,
        ),
        "tbl_hdr": ParagraphStyle(
            "TblHdr",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=7.7,
            leading=9.6,
            textColor=colors.white,
        ),
        "tbl_hdr_r": ParagraphStyle(
            "TblHdrR",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=7.7,
            leading=9.6,
            textColor=colors.white,
            alignment=TA_RIGHT,
        ),
        "tbl_hdr_light": ParagraphStyle(
            "TblHdrLight",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=8.0,
            leading=10.0,
            textColor=navy,
        ),
        "tbl_cell": ParagraphStyle(
            "TblCell",
            parent=base["Normal"],
            fontName=PDF_SANS,
            fontSize=7.6,
            leading=9.6,
            textColor=dark,
        ),
        "tbl_cell_r": ParagraphStyle(
            "TblCellR",
            parent=base["Normal"],
            fontName=PDF_SANS,
            fontSize=7.6,
            leading=9.6,
            textColor=dark,
            alignment=TA_RIGHT,
        ),
        "tbl_cell_b": ParagraphStyle(
            "TblCellB",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=7.6,
            leading=9.6,
            textColor=navy,
        ),
        "tbl_cell_br": ParagraphStyle(
            "TblCellBR",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=7.6,
            leading=9.6,
            textColor=navy,
            alignment=TA_RIGHT,
        ),
        "callout_title": ParagraphStyle(
            "CalloutTitle",
            parent=base["Normal"],
            fontName=PDF_SERIF_BOLD,
            fontSize=9.6,
            leading=12.4,
            textColor=navy,
            spaceAfter=2,
        ),
        "callout_body": ParagraphStyle(
            "CalloutBody",
            parent=base["Normal"],
            fontName=PDF_SERIF,
            fontSize=9.0,
            leading=12.6,
            textColor=dark,
        ),
        "kpi_lbl": ParagraphStyle(
            "KpiLbl",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=6.7,
            leading=8.5,
            textColor=slate,
        ),
        "kpi_val": ParagraphStyle(
            "KpiVal",
            parent=base["Normal"],
            fontName=PDF_SANS_BOLD,
            fontSize=12.4,
            leading=15,
            textColor=navy,
        ),
        "kpi_sub": ParagraphStyle(
            "KpiSub",
            parent=base["Normal"],
            fontName=PDF_SANS,
            fontSize=7.2,
            leading=9,
            textColor=steel,
        ),
    }


def rl_h1(title: str, styles: dict[str, ParagraphStyle], width: float) -> RLTable:
    """Render an H1 section header with a crisp Oxford Navy bottom rule."""
    tbl = RLTable([[Paragraph(title, styles["h1"])]], colWidths=[width])
    tbl.setStyle(
        RLTableStyle(
            [
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("LINEBELOW", (0, 0), (-1, -1), 1.0, colors.HexColor(PALETTE["NAVY"])),
            ]
        )
    )
    return tbl


def rl_callout(
    title: str,
    body_html: str,
    styles: dict[str, ParagraphStyle],
    width: float,
    border_hex: str | None = None,
    bg_hex: str | None = None,
) -> RLTable:
    """Build a sober Ivory/Warm Stone callout box with a crisp 2.5pt left rule."""
    b_hex = border_hex or PALETTE["NAVY"]
    fill_hex = bg_hex or PALETTE["IVORY"]
    content = [[Paragraph(title, styles["callout_title"])], [Paragraph(body_html, styles["callout_body"])]]
    tbl = RLTable(content, colWidths=[width])
    tbl.setStyle(
        RLTableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(fill_hex)),
                ("LINEBEFORE", (0, 0), (0, -1), 2.5, colors.HexColor(b_hex)),
                ("TOPPADDING", (0, 0), (-1, 0), 7),
                ("BOTTOMPADDING", (0, -1), (-1, -1), 7),
                ("TOPPADDING", (0, 1), (-1, 1), 1),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 2),
                ("LEFTPADDING", (0, 0), (-1, -1), 11),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    return tbl


def rl_kpi_grid(cards: list[tuple[str, str, str]], styles: dict[str, ParagraphStyle], total_width: float) -> RLTable:
    """Build 1x4 or 2x4 sober KPI box grid with Warm Stone fill and Oxford Navy top rule."""
    col_w = total_width / 4.0
    grid_rows: list[list[Any]] = []
    for r_start in range(0, len(cards), 4):
        row_cells = []
        for label, val, sub in cards[r_start : r_start + 4]:
            cell_tbl = RLTable(
                [
                    [Paragraph(label.upper(), styles["kpi_lbl"])],
                    [Paragraph(val, styles["kpi_val"])],
                    [Paragraph(sub, styles["kpi_sub"])],
                ],
                colWidths=[col_w - 6],
            )
            cell_tbl.setStyle(
                RLTableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(PALETTE["LIGHT_BG"])),
                        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor(PALETTE["BORDER"])),
                        ("LINEABOVE", (0, 0), (-1, 0), 2.0, colors.HexColor(PALETTE["NAVY"])),
                        ("TOPPADDING", (0, 0), (-1, 0), 5),
                        ("BOTTOMPADDING", (0, -1), (-1, -1), 5),
                        ("TOPPADDING", (0, 1), (-1, -1), 1),
                        ("BOTTOMPADDING", (0, 0), (-1, 1), 1),
                        ("LEFTPADDING", (0, 0), (-1, -1), 6),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ]
                )
            )
            row_cells.append(cell_tbl)
        grid_rows.append(row_cells)

    outer = RLTable(grid_rows, colWidths=[col_w] * 4)
    outer.setStyle(
        RLTableStyle(
            [
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
        )
    )
    return outer


def rl_table(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float],
    styles: dict[str, ParagraphStyle],
    right_cols: set[int] | None = None,
    highlight_last: bool = False,
    light_header: bool = False,
) -> RLTable:
    """Create a booktabs-styled ReportLab table (no vertical grid lines, repeating header)."""
    r_cols = right_cols or set()
    data: list[list[Any]] = []
    if light_header:
        hdr_row = [Paragraph(h, styles["tbl_hdr_light"]) for h in headers]
    else:
        hdr_row = [Paragraph(h, styles["tbl_hdr_r"] if j in r_cols else styles["tbl_hdr"]) for j, h in enumerate(headers)]
    data.append(hdr_row)

    for i, r in enumerate(rows):
        is_last = highlight_last and (i == len(rows) - 1)
        row_cells = []
        for j, val in enumerate(r):
            st_key = ("tbl_cell_br" if j in r_cols else "tbl_cell_b") if is_last else ("tbl_cell_r" if j in r_cols else "tbl_cell")
            safe_val = str(val).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            row_cells.append(Paragraph(safe_val, styles[st_key]))
        data.append(row_cells)

    tbl = RLTable(data, colWidths=col_widths, repeatRows=1)
    hdr_bg = PALETTE["LIGHT_BG"] if light_header else PALETTE["NAVY"]
    cmds: list[Any] = [
        ("LINEABOVE", (0, 0), (-1, 0), 1.2, colors.HexColor(PALETTE["NAVY"])),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(hdr_bg)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 5),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
        ("TOPPADDING", (0, 1), (-1, -1), 3.6),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 3.6),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("LINEBELOW", (0, 0), (-1, 0), 1.0, colors.HexColor(PALETTE["STEEL"])),
        ("LINEBELOW", (0, 1), (-1, -2), 0.4, colors.HexColor(PALETTE["BORDER"])),
        ("LINEBELOW", (0, -1), (-1, -1), 1.2, colors.HexColor(PALETTE["NAVY"])),
    ]
    if light_header:
        # Bold first column on metadata table for crisp readability
        for i in range(1, len(data)):
            cmds.append(("FONTNAME", (0, i), (0, i), PDF_SANS_BOLD))
    else:
        for i in range(1, len(data)):
            if highlight_last and i == len(data) - 1:
                cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor(PALETTE["LIGHT_BLUE"])))
                cmds.append(("LINEABOVE", (0, i), (-1, i), 0.8, colors.HexColor(PALETTE["STEEL"])))
            elif i % 2 == 0:
                cmds.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor(PALETTE["LIGHT_BG"])))

    tbl.setStyle(RLTableStyle(cmds))
    return tbl


def rl_figure(img_path: Path, caption: str, styles: dict[str, ParagraphStyle], target_width: float) -> KeepTogether:
    """Create a KeepTogether block pairing a scaled image with its italic serif caption."""
    h_pts = image_aspect_height(img_path, target_width)
    img = RLImage(str(img_path), width=target_width, height=h_pts)
    cap = Paragraph(caption, styles["caption"])
    return KeepTogether([img, Spacer(1, 3), cap])


def rl_sql_block(sql_text: str, styles: dict[str, ParagraphStyle], width: float) -> RLTable:
    """Render monospaced SQL query in a sober Warm Stone code box."""
    clean_lines = [ln.rstrip() for ln in sql_text.strip().splitlines()]
    escaped_lines = [
        ln.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace(" ", "&nbsp;")
        for ln in clean_lines
    ]
    html_sql = "<br/>".join(escaped_lines)
    tbl = RLTable([[Paragraph(html_sql, styles["code"])]], colWidths=[width])
    tbl.setStyle(
        RLTableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(PALETTE["LIGHT_BG"])),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor(PALETTE["BORDER"])),
                ("LINEBEFORE", (0, 0), (0, -1), 2.5, colors.HexColor(PALETTE["NAVY"])),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 9),
            ]
        )
    )
    return tbl


def build_pdf_report(data: dict[str, Any], out_path: Path) -> None:
    """Build the thesis-grade PDF deliverable using ReportLab Platypus and NumberedCanvas."""
    commercial = data["commercial"]
    quality = data["quality"]
    sql_results = data["sql_results"]
    styles = build_pdf_styles()

    margin = 0.65 * inch
    content_w = letter[0] - 2 * margin  # 7.2 inches = 518.4 pt

    DELIVERABLES_DIR.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=letter,
        leftMargin=margin,
        rightMargin=margin,
        topMargin=0.68 * inch,
        bottomMargin=0.70 * inch,
        title="Prueba Técnica y Comercial — Prepaid Commercial Analytics Intern",
        author="Diego Escobar",
    )

    story: list[Any] = []

    # ---------------- PORTADA ACADÉMICA SOBRIA (PÁGINA 1) ----------------
    cover_kicker = ParagraphStyle(
        "CovKicker",
        fontName=PDF_SANS_BOLD,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor(PALETTE["STEEL"]),
        spaceAfter=8,
    )
    cover_title = ParagraphStyle(
        "CovTitle",
        fontName=PDF_SERIF_BOLD,
        fontSize=22,
        leading=27,
        textColor=colors.HexColor(PALETTE["NAVY"]),
        spaceAfter=8,
    )
    cover_sub = ParagraphStyle(
        "CovSub",
        fontName=PDF_SERIF_ITALIC,
        fontSize=11.5,
        leading=15.5,
        textColor=colors.HexColor(PALETTE["SLATE"]),
        spaceAfter=14,
    )
    cover_colophon = ParagraphStyle(
        "CovColophon",
        fontName=PDF_SERIF_ITALIC,
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor(PALETTE["SLATE"]),
        spaceAfter=4,
    )

    story.append(Spacer(1, 0.15 * inch))
    story.append(DoubleRule(content_w, PALETTE["NAVY"], thick=2.2, thin=0.6, gap=2.5, invert=False))
    story.append(Spacer(1, 0.22 * inch))

    story.append(Paragraph("MONOGRAFÍA EJECUTIVA — ANALÍTICA COMERCIAL E INGENIERÍA DE DATOS", cover_kicker))
    story.append(Paragraph("Prueba Técnica y Comercial<br/>Prepaid Commercial Analytics Intern", cover_title))
    story.append(
        Paragraph(
            "Caso de Estudio: TechPro 2027 (Análisis Comercial &amp; Auditoría de Datos) y DB Streaming (SQL Joins)",
            cover_sub,
        )
    )
    story.append(DoubleRule(content_w, PALETTE["BORDER"], thick=0.75, single=True))
    story.append(Spacer(1, 0.26 * inch))

    meta_rows = [
        ["Candidato", "Diego Escobar"],
        ["Posición", "Prepaid Commercial Analytics Intern"],
        ["Fecha de Entrega", "Diciembre 2026"],
        ["Fuentes Auditadas", "DB TechPro 2027 (42,066 registros | $234.05M USD) & DB Streaming (4 tablas, 40 registros)"],
    ]
    story.append(
        rl_table(
            ["Atributo", "Detalle del Entregable"],
            meta_rows,
            [content_w * 0.25, content_w * 0.75],
            styles,
            light_header=True,
        )
    )
    story.append(Spacer(1, 0.24 * inch))
    story.append(
        rl_kpi_grid(
            [
                ("Facturación Oficial 2027", "$234.05M", "42,066 registros"),
                ("Calidad de Datos", "0 Nulos", "Materialidad <0.0003%"),
                ("Estacionalidad Dic.", "+358.2% HW", "+103.5% en App"),
                ("Prueba Técnica SQL", "3 / 3 Valid.", "DuckDB + Diagrama Venn"),
            ],
            styles,
            content_w,
        )
    )
    story.append(Spacer(1, 0.24 * inch))
    story.append(
        rl_callout(
            "Estructura de la Monografía",
            "• <b>Parte I — Prueba Comercial (TechPro 2027):</b> KPIs para Junta Directiva, estacionalidad mensual y salto de diciembre, mix canal/producto, geografía (zonas, Pareto estatal y brechas), plan accionable 2028 y auditoría de calidad de datos.<br/>"
            "• <b>Parte II — Prueba Técnica (SQL &amp; Diagramas de Venn):</b> Mapeo visual de joins sobre diagramas de Venn, sentencias SQL ANSI validadas en DuckDB sobre DB Streaming, conclusiones generales y nota metodológica.",
            styles,
            content_w,
            border_hex=PALETTE["NAVY"],
            bg_hex=PALETTE["IVORY"],
        )
    )
    story.append(Spacer(1, 1.35 * inch))
    story.append(
        Paragraph(
            "Documento auditado y reproducible · Pipeline Python / DuckDB / Excel / Looker Studio",
            cover_colophon,
        )
    )
    story.append(DoubleRule(content_w, PALETTE["NAVY"], thick=2.2, thin=0.6, gap=2.5, invert=True))
    story.append(PageBreak())

    # ---------------- PARTE I: PRUEBA COMERCIAL ----------------
    story.append(
        KeepTogether(
            [
                rl_h1("Parte I — Prueba Comercial (TechPro 2027)", styles, content_w),
                Spacer(1, 4),
                Paragraph("1.1 Resumen Ejecutivo y KPIs para Junta Directiva", styles["h2"]),
            ]
        )
    )
    story.append(
        Paragraph(
            "Durante el año fiscal 2027, TechPro alcanzó ventas totales oficiales por <b>$234,045,986.47 USD ($234.05M)</b> "
            "distribuidas en <b>42,066 registros</b> a lo largo de 3 zonas, 14 estados, 4 canales y 2 líneas de producto. "
            "El ticket promedio global se ubicó en <b>$5,563.78 USD</b> (mediana $1,180.39 USD), reflejando una operación "
            "fuertemente apoyada en Software (<b>88.4%</b> del ingreso) y liderada por los canales Dealer (<b>49.7%</b>) y App (<b>34.1%</b>).",
            styles["body"],
        )
    )

    kpi_cards = [
        ("Ventas Totales 2027", "$234.05M", "$234,045,986.47 USD"),
        ("Registros Auditados", "42,066", "365 días · 0 nulos"),
        ("Ticket Promedio", "$5,563.78", "$5,595.45 en > $0"),
        ("Mix Producto (SW / HW)", "88.4% / 11.6%", "$206.82M SW · $27.23M HW"),
        ("Canal Líder (Dealer)", "49.7%", "$116.36M · 51.8% del SW"),
        ("Canal Digital (App)", "34.1%", "$79.74M · 54.4% del HW"),
        ("Zona Líder (Center)", "34.4%", "$80.42M (4 estados)"),
        ("Estado #1 (Texas)", "18.7%", "$43.84M · Top 5 = 59.9%"),
    ]
    story.append(rl_kpi_grid(kpi_cards, styles, content_w))
    story.append(Spacer(1, 6))
    story.append(
        rl_callout(
            "Tres Mensajes Clave para la Junta Directiva",
            "<b>1) Estacionalidad extrema en Q4:</b> Diciembre genera $29.15M (+45.2% MoM), impulsado por un salto de +358.2% en Hardware ($1.75M -&gt; $8.01M) y +103.5% en App.<br/>"
            "<b>2) Divergencia estructural de canales:</b> App crece +126.5% Ene–Dic y domina Hardware (54.4%), mientras Own Stores (1.1% share) cae -31.8% en diciembre.<br/>"
            "<b>3) Brechas geográficas accionables:</b> Retail está subdesarrollado en West (7.5% vs. 19.6% en Center) y App rezagado en East (27.2% vs. 38.2% en West).",
            styles,
            content_w,
            border_hex=PALETTE["STEEL"],
            bg_hex=PALETTE["IVORY"],
        )
    )

    # 1.2 Tendencia Mensual
    story.append(Paragraph("1.2 Tendencia Mensual y Estacionalidad", styles["h2"]))
    story.append(
        Paragraph(
            "La facturación mantiene una meseta estable entre enero y noviembre (promedio <b>$18.63M/mes</b>; rango $16.61M–$20.50M), "
            "con piso anual en febrero (<b>$16.61M</b>, -11.8% MoM) y máximo intermedio en julio ($20.50M). El cuarto trimestre concentra "
            "<b>29.4%</b> del año ($68.73M) gracias al pico extraordinario de diciembre (<b>$29.15M</b>, +45.2% MoM, 12.5% del año), "
            "donde el ticket promedio sube a $7,762.52. Semanalmente, el lunes marca el pico operativo ($39.09M, 16.7%) frente al piso del martes ($24.05M, 10.3%).",
            styles["body"],
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "01_monthly_trend_dec_spike.png",
            "Figura 1. Evolución mensual de ventas 2027 (Software + Hardware) destacando el salto de Hardware (+358.2%) en diciembre.",
            styles,
            content_w,
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "05_dec_lift_channels.png",
            "Figura 2. Lift porcentual de diciembre vs. promedio Ene–Nov por canal: aceleración en App frente a contracción en Own Stores.",
            styles,
            content_w * 0.96,
        )
    )
    story.append(
        KeepTogether(
            [
                rl_table(
                    ["Mes", "Ventas USD", "% Año", "Var. MoM", "Registros", "Ticket Prom.", "Software", "Hardware"],
                    build_monthly_table_rows(commercial),
                    [content_w * p for p in (0.16, 0.13, 0.09, 0.11, 0.11, 0.14, 0.13, 0.13)],
                    styles,
                    right_cols={1, 2, 3, 4, 5, 6, 7},
                    highlight_last=True,
                )
            ]
        )
    )

    # 1.3 Canales y Producto
    story.append(Paragraph("1.3 Desempeño por Canal y Tipo de Producto", styles["h2"]))
    story.append(
        Paragraph(
            "El análisis cruzado revela una clara especialización: <b>Dealer</b> domina Software con <b>$107.22M</b> (51.8% del Software total; "
            "92.1% de su mix), mientras <b>App lidera Hardware</b> con <b>$14.81M</b> (54.4% del Hardware total; 18.6% de su mix). "
            "<b>Retail</b> aporta $35.39M (15.1%, ticket $3,837.78), mientras <b>Own Stores</b> representa apenas $2.55M (1.1%, ticket $649.73) "
            "y sufre una erosión continua de -58.8% entre enero ($362.5K) y diciembre ($149.2K), con piso en noviembre ($102.1K).",
            styles["body"],
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "02_channel_product_mix.png",
            "Figura 3. Participación y composición Software/Hardware por canal de venta en 2027.",
            styles,
            content_w,
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "06_own_stores_vs_app_monthly.png",
            "Figura 4. Divergencia mensual 2027 (índice Ene=100 y ventas absolutas): crecimiento sostenido de App vs. caída de Own Stores.",
            styles,
            content_w,
        )
    )
    story.append(
        KeepTogether(
            [
                rl_table(
                    ["Canal", "Ventas USD", "% Total", "Registros", "Ticket Prom.", "Software (% Canal)", "Hardware (% Canal)"],
                    build_channel_table_rows(commercial),
                    [content_w * p for p in (0.14, 0.12, 0.09, 0.11, 0.13, 0.21, 0.20)],
                    styles,
                    right_cols={1, 2, 3, 4, 5, 6},
                    highlight_last=True,
                )
            ]
        )
    )

    # 1.4 Geografía
    story.append(Paragraph("1.4 Desempeño Geográfico (Zonas, Estados y Cruces)", styles["h2"]))
    story.append(
        Paragraph(
            "Las tres zonas muestran equilibrio en volumen total: <b>Center $80.42M</b> (34.4%, 4 estados), <b>East $77.07M</b> (32.9%, 6 estados) "
            "y <b>West $76.56M</b> (32.7%, 4 estados). No obstante, la facturación estatal está altamente concentrada: el <b>Top 5</b> "
            "(Texas, California, New York, Louisiana y Nevada) representa <b>59.9%</b> ($140.10M), liderado por <b>Texas ($43.84M, 18.7%)</b> "
            "con ticket promedio de $11,810.48. La matriz Zona × Canal evidencia dos brechas claras: <b>Retail en West (7.5%, $5.71M)</b> "
            "y <b>App en East (27.2%, $20.93M)</b>.",
            styles["body"],
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "03_zone_channel_matrix.png",
            "Figura 5. Matriz Zona × Canal destacando las brechas de West Retail (7.5%) y East App (27.2%).",
            styles,
            content_w * 0.96,
        )
    )
    story.append(
        rl_figure(
            CHARTS_DIR / "04_state_pareto.png",
            "Figura 6. Ranking Pareto de los 14 estados (2027): Top 5 concentra 59.9% de la facturación anual.",
            styles,
            content_w * 0.96,
        )
    )
    story.append(
        KeepTogether(
            [
                Paragraph("Top 6 Combinaciones Estado – Canal – Producto", styles["h3"]),
                rl_table(
                    ["Rank", "Estado (Zona)", "Canal", "Producto", "Ventas USD", "Registros", "% Total"],
                    build_top_combos_rows(commercial, limit=6),
                    [content_w * p for p in (0.07, 0.27, 0.14, 0.15, 0.14, 0.12, 0.11)],
                    styles,
                    right_cols={4, 5, 6},
                ),
            ]
        )
    )
    story.append(Spacer(1, 6))
    story.append(
        KeepTogether(
            [
                Paragraph("Detalle Completo de los 14 Estados (2027)", styles["h3"]),
                rl_table(
                    ["Rank", "Estado", "Zona", "Ventas USD", "% Share", "% Acum.", "Registros", "Ticket Prom."],
                    build_state_table_rows(commercial),
                    [content_w * p for p in (0.07, 0.19, 0.11, 0.18, 0.10, 0.10, 0.11, 0.14)],
                    styles,
                    right_cols={3, 4, 5, 6, 7},
                ),
            ]
        )
    )

    # 1.5 Recomendaciones 2028 (KeepTogether evita fila huérfana)
    story.append(
        KeepTogether(
            [
                Paragraph("1.5 Recomendaciones Comerciales Accionables (Plan 2028)", styles["h2"]),
                Paragraph(
                    "A partir del diagnóstico cuantitativo, se priorizan cuatro líneas de acción para capturar crecimiento incremental y corregir vulnerabilidades operativas durante 2028:",
                    styles["body"],
                ),
                rl_table(
                    ["Prioridad", "Iniciativa 2028", "Diagnóstico Cuantitativo", "Acción Concreta", "KPI Objetivo"],
                    get_recommendations_rows(),
                    [content_w * p for p in (0.09, 0.20, 0.23, 0.28, 0.20)],
                    styles,
                ),
            ]
        )
    )

    # 1.6 Auditoría Data Quality
    story.append(Paragraph("1.6 Auditoría de Calidad de Datos (Data Engineering)", styles["h2"]))
    story.append(
        Paragraph(
            "La auditoría técnica de DB TechPro (42,066 filas, 7 columnas) confirma que la base oficial (<b>$234,045,986.47 USD</b>) "
            "no presenta nulos, espacios residuales ni descalces de calendario o geografía. Las anomalías identificadas suman un impacto "
            "neto de apenas <b>+$555.11 USD (0.00024%)</b> frente a un total hipotético depurado de $234,046,541.58 USD, por lo que se mantiene íntegra la cifra oficial:",
            styles["body"],
        )
    )
    story.append(
        rl_table(
            ["Hallazgo", "Volumen", "Impacto USD / %", "Severidad", "Detalle Técnico Auditado"],
            build_dq_findings_rows(quality),
            [content_w * p for p in (0.18, 0.14, 0.17, 0.13, 0.38)],
            styles,
        )
    )
    story.append(Spacer(1, 6))
    story.append(
        rl_callout(
            "Recomendaciones de Gobernanza de Datos",
            "1) Incorporar clave primaria <b>transaction_id / order_id</b> para diferenciar repeticiones legítimas de duplicados de ingesta.<br/>"
            "2) Separar notas de crédito mediante un atributo <b>flag_devolucion</b> en lugar de registrar montos negativos en VENTA.<br/>"
            "3) Filtrar o etiquetar registros en $0.00 al reportar tickets promedio (evita sesgo en Dealer–Software: $5,563.78 vs. $5,595.30 sin ceros).<br/>"
            "4) Automatizar validaciones de esquema (dbt tests / Great Expectations) en cada carga.",
            styles,
            content_w,
            border_hex=PALETTE["NAVY"],
            bg_hex=PALETTE["LIGHT_BG"],
        )
    )

    story.append(PageBreak())

    # ---------------- PARTE II: PRUEBA TÉCNICA SQL ----------------
    story.append(
        KeepTogether(
            [
                rl_h1("Parte II — Prueba Técnica (SQL &amp; Diagramas de Venn)", styles, content_w),
                Spacer(1, 4),
                Paragraph("2.1 Pregunta 1: Representación Gráfica en Diagramas de Venn", styles["h2"]),
            ]
        )
    )
    story.append(
        Paragraph(
            "Sobre el diagrama estándar de SQL Joins se marcaron los literales solicitados (<b>a</b> en azul marino, <b>b</b> en ámbar y <b>c</b> en verde) "
            "junto con su definición relacional:",
            styles["body"],
        )
    )
    story.append(
        rl_figure(
            ASSETS_DIR / "sql_joins_marked.png",
            "Figura 7. Diagrama de SQL Joins marcado para los literales a (Centro), b (Izquierda medio) y c (Arriba izquierda).",
            styles,
            content_w * 0.84,
        )
    )
    story.append(
        rl_table(
            ["Literal", "Requerimiento", "Posición Diagrama", "Tipo de Join", "Justificación Relacional"],
            build_venn_mapping_rows(sql_results),
            [content_w * p for p in (0.07, 0.23, 0.15, 0.20, 0.35)],
            styles,
        )
    )

    story.append(Paragraph("2.2 Pregunta 2: Sentencias SQL ANSI y Resultados Validados", styles["h2"]))
    story.append(
        Paragraph(
            "Las sentencias fueron ejecutadas y verificadas en DuckDB sobre las 4 tablas de <b>DB Streaming</b> (Netflix, Amazon Prime, Disney + y HBO Max; "
            "10 suscriptores únicos por plataforma y 0 nulos):",
            styles["body"],
        )
    )

    # Literal A
    la = sql_results["literal_a"]
    tbl_a = rl_table(
        ["Cliente", "plataforma_netflix", "precio_netflix", "plataforma_hbo", "precio_hbo"],
        [[r["Cliente"], r["plataforma_netflix"], fmt_usd(r["precio_netflix"]), r["plataforma_hbo"], fmt_usd(r["precio_hbo"])] for r in la["rows"]],
        [content_w * p for p in (0.20, 0.22, 0.18, 0.22, 0.18)],
        styles,
        right_cols={2, 4},
    )
    story.append(
        KeepTogether(
            [
                Paragraph(f"Literal a) {la['title']} ({la['row_count']} filas)", styles["h3"]),
                rl_sql_block(la["sql"], styles, content_w),
                Spacer(1, 4),
                tbl_a,
                Spacer(1, 6),
            ]
        )
    )

    # Literal B
    lb = sql_results["literal_b"]
    tbl_b = rl_table(
        ["Cliente", "Plataforma", "Precio"],
        [[r["Cliente"], r["Plataforma"], fmt_usd(r["Precio"])] for r in lb["rows"]],
        [content_w * p for p in (0.34, 0.40, 0.26)],
        styles,
        right_cols={2},
    )
    story.append(
        KeepTogether(
            [
                Paragraph(f"Literal b) {lb['title']} ({lb['row_count']} filas)", styles["h3"]),
                Paragraph(
                    "<i>Nota relacional:</i> En correspondencia directa con el diagrama de 2 conjuntos y la condición \"y no tienen Netflix\", la exclusión se aplica de forma bilateral (Amazon Prime \\ Netflix).",
                    styles["body"],
                ),
                rl_sql_block(lb["sql"], styles, content_w),
                Spacer(1, 4),
                tbl_b,
                Spacer(1, 6),
            ]
        )
    )

    # Literal C
    lc = sql_results["literal_c"]
    tbl_c = rl_table(
        ["Cliente", "plataforma_netflix", "precio_netflix", "plataforma_disney", "precio_disney"],
        [
            [
                r["Cliente"],
                r["plataforma_netflix"],
                fmt_usd(r["precio_netflix"]),
                r["plataforma_disney"] if r["plataforma_disney"] is not None else "NULL",
                fmt_usd(r["precio_disney"]) if r["precio_disney"] is not None else "NULL",
            ]
            for r in lc["rows"]
        ],
        [content_w * p for p in (0.20, 0.22, 0.18, 0.22, 0.18)],
        styles,
        right_cols={2, 4},
    )
    story.append(
        KeepTogether(
            [
                Paragraph(
                    f"Literal c) {lc['title']} ({lc['row_count']} filas; {lc['matched_disney_count']} coincidencias en Disney+)",
                    styles["h3"],
                ),
                rl_sql_block(lc["sql"], styles, content_w),
                Spacer(1, 4),
                tbl_c,
            ]
        )
    )

    # 2.3 Conclusiones Generales y Nota Metodológica
    story.append(
        KeepTogether(
            [
                Paragraph("2.3 Conclusiones Generales y Nota Metodológica", styles["h2"]),
                Paragraph(
                    "En el frente comercial, TechPro 2027 combina una base sólida de ingresos (<b>$234.05M</b>) con tres palancas claras "
                    "de expansión para 2028: (1) capturar el impulso digital de <b>App</b> (+126.5% Ene–Dic; 54.4% del Hardware) en la zona rezagada "
                    "de <b>East</b> (27.2%) y asegurar inventario Hardware antes del pico estacional de diciembre (+358.2%); (2) escalar el canal "
                    "<b>Retail en West</b> (7.5% vs. 19.6% en Center) aprovechando plazas de alto volumen como California y Washington; y "
                    "(3) reconvertir la red <b>Own Stores</b> (1.1% share, -58.8% Ene–Dic y -31.8% en diciembre) hacia un modelo de retiro omnicanal y soporte posventa.",
                    styles["body"],
                ),
                Spacer(1, 4),
                rl_callout(
                    "Nota Metodológica y Reproducibilidad",
                    "Todo el análisis se ejecutó mediante un flujo reproducible en <b>Python</b> (pandas, DuckDB, matplotlib, python-docx y ReportLab) "
                    "con validación cruzada en <b>Excel</b> y arquitectura de indicadores diseñada para <b>Looker Studio</b>. Se preservaron íntegramente "
                    "los <b>42,066 registros</b> oficiales de DB TechPro 2027 ($234,045,986.47 USD), separando el diagnóstico de calidad de datos "
                    "(materialidad neta &lt;0.0003%). Las consultas SQL ANSI de DB Streaming fueron verificadas en DuckDB sobre las 4 tablas originales, "
                    "confirmando exactitud entre los diagramas de Venn y las salidas de 4, 5 y 10 filas.",
                    styles,
                    content_w,
                    border_hex=PALETTE["STEEL"],
                    bg_hex=PALETTE["IVORY"],
                ),
            ]
        )
    )

    doc.build(story, canvasmaker=NumberedCanvas)


def main() -> None:
    """Load verified sources and build both .docx and .pdf executive deliverables."""
    data = load_all_sources()
    print(f"Loaded sources. Anomaly CSV counts: {data['anomaly_csv_counts']}")

    build_docx_report(data, OUT_DOCX_PATH)
    print(f"Generated DOCX: {OUT_DOCX_PATH} ({OUT_DOCX_PATH.stat().st_size:,} bytes)")

    build_pdf_report(data, OUT_PDF_PATH)
    print(f"Generated PDF : {OUT_PDF_PATH} ({OUT_PDF_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
