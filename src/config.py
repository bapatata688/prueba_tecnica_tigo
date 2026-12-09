"""Central configuration, file paths, corporate palette, and calendar mappings."""

from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_RAW_DIR = BASE_DIR / "data" / "raw"
DATA_PROCESSED_DIR = BASE_DIR / "data" / "processed"
SQL_DIR = BASE_DIR / "sql"
ASSETS_DIR = BASE_DIR / "assets"
CHARTS_DIR = ASSETS_DIR / "charts"
DELIVERABLES_DIR = BASE_DIR / "deliverables"
DOCS_DIR = BASE_DIR / "docs"

RAW_XLSX_NAME = "Prepaid Intern - Prueba Técnica y Comercial 2.xlsx"
RAW_DOCX_NAME = "Prepaid Intern - Prueba Técnica y Comercial 2.docx"
RAW_XLSX_PATH = DATA_RAW_DIR / RAW_XLSX_NAME
RAW_DOCX_PATH = DATA_RAW_DIR / RAW_DOCX_NAME

OUT_XLSX_PATH = DELIVERABLES_DIR / "Prepaid Intern - Prueba Técnica y Comercial 2.xlsx"
OUT_DOCX_PATH = DELIVERABLES_DIR / "Prepaid Intern - Prueba Técnica y Comercial 2.docx"
OUT_PDF_PATH = DELIVERABLES_DIR / "Prepaid Intern - Prueba Técnica y Comercial 2.pdf"

# Corporate color palette (Navy / Cyan / Slate)
PALETTE = {
    "NAVY": "#00377B",
    "CYAN": "#00A3E0",
    "DARK": "#0F172A",
    "SLATE": "#475569",
    "LIGHT_BG": "#F8FAFC",
    "GOLD": "#F59E0B",
    "CORAL": "#EF4444",
    "MINT": "#10B981",
    "BORDER": "#CBD5E1",
    "LIGHT_BLUE": "#E0F2FE",
}

MONTH_ORDER = [
    "ENERO",
    "FEBRERO",
    "MARZO",
    "ABRIL",
    "MAYO",
    "JUNIO",
    "JULIO",
    "AGOSTO",
    "SEPTIEMBRE",
    "OCTUBRE",
    "NOVIEMBRE",
    "DICIEMBRE",
]

MONTH_NUM_TO_NAME = {idx + 1: name for idx, name in enumerate(MONTH_ORDER)}
MONTH_NAME_TO_NUM = {name: idx + 1 for idx, name in enumerate(MONTH_ORDER)}

MONTH_ABBR = {
    1: "Ene",
    2: "Feb",
    3: "Mar",
    4: "Abr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Ago",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dic",
}

DAY_NAME_ES = {
    0: "Lunes",
    1: "Martes",
    2: "Miércoles",
    3: "Jueves",
    4: "Viernes",
    5: "Sábado",
    6: "Domingo",
}
