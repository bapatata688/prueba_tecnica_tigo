"""Validate SQL streaming queries in DuckDB and mark the SQL JOINS Venn diagram."""

import json
import zipfile
from io import BytesIO
import duckdb
import openpyxl
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from config import ASSETS_DIR, DATA_PROCESSED_DIR, RAW_DOCX_PATH, RAW_XLSX_PATH, SQL_DIR


def load_streaming_tables(xlsx_path) -> dict[str, pd.DataFrame]:
    """Load the 4 streaming platform tables from DB Streaming sheet."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["DB Streaming"]
    mapping = {
        "suscriptores_netflix": 2,
        "suscriptores_amazon": 6,
        "suscriptores_disney": 10,
        "suscriptores_hbo": 14,
    }
    tables = {}
    for table_name, col_start in mapping.items():
        rows = []
        for r in range(4, 14):
            rows.append(
                {
                    "Plataforma": ws.cell(r, col_start).value,
                    "Cliente": ws.cell(r, col_start + 1).value,
                    "Precio": float(ws.cell(r, col_start + 2).value),
                }
            )
        tables[table_name] = pd.DataFrame(rows)
    return tables


def parse_sql_statements(sql_path) -> list[str]:
    """Split streaming_queries.sql into executable SQL statements."""
    raw = sql_path.read_text(encoding="utf-8")
    lines = [ln for ln in raw.splitlines() if not ln.strip().startswith("--")]
    cleaned = "\n".join(lines)
    return [stmt.strip() for stmt in cleaned.split(";") if stmt.strip()]


def validate_queries(tables: dict[str, pd.DataFrame], statements: list[str]) -> dict:
    """Execute queries in DuckDB and assert expected row counts and clients."""
    con = duckdb.connect()
    for name, df in tables.items():
        con.register(name, df)

    assert len(statements) == 3, f"Expected 3 SQL statements, found {len(statements)}"
    df_a = con.execute(statements[0]).df()
    df_b = con.execute(statements[1]).df()
    df_c = con.execute(statements[2]).df()

    assert df_a["Cliente"].tolist() == ["Andrés", "Daniel", "Gerardo", "Juan"]
    assert df_b["Cliente"].tolist() == ["Karla", "Luis", "María", "Nadia", "Olga"]
    assert len(df_c) == 10
    matched_c = df_c[df_c["plataforma_disney"].notna()]["Cliente"].tolist()
    assert matched_c == ["Blanca", "Carlos", "Gerardo"]

    # Convert NaN to None for clean JSON serialization
    def df_to_records(frame: pd.DataFrame) -> list[dict]:
        return json.loads(frame.to_json(orient="records", force_ascii=False))

    return {
        "literal_a": {
            "title": "Suscriptores con Netflix y también HBO Max",
            "join_type": "INNER JOIN",
            "diagram_position": "Centro",
            "sql": statements[0] + ";",
            "row_count": int(len(df_a)),
            "rows": df_to_records(df_a),
        },
        "literal_b": {
            "title": "Suscriptores que sólo tienen Amazon Prime Video y no tienen Netflix",
            "join_type": "LEFT JOIN ... WHERE n.Cliente IS NULL",
            "diagram_position": "Izquierda medio",
            "sql": statements[1] + ";",
            "row_count": int(len(df_b)),
            "rows": df_to_records(df_b),
        },
        "literal_c": {
            "title": "Suscriptores de Netflix y suscriptores de Disney + que también están suscritos a Netflix",
            "join_type": "LEFT JOIN",
            "diagram_position": "Arriba izquierda",
            "sql": statements[2] + ";",
            "matched_disney_count": int(len(matched_c)),
            "row_count": int(len(df_c)),
            "rows": df_to_records(df_c),
        },
    }


def _load_font(size: int, bold: bool = False):
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for path in candidates:
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def mark_venn_diagram(docx_path, out_path) -> None:
    """Extract SQL JOINS diagram from docx and draw crisp labeled circles a, b, c."""
    with zipfile.ZipFile(docx_path, "r") as zf:
        raw_img = zf.read("word/media/image1.png")

    base = Image.open(BytesIO(raw_img)).convert("RGBA")
    scale = 2  # 2x supersampling for crisp edges + bottom legend bar
    pad_x = 14  # left/right breathing room so left-edge ellipses never clip
    w, h = base.size
    legend_h = 54
    canvas_w = (w + 2 * pad_x) * scale
    canvas_h = h * scale + legend_h * scale
    canvas = Image.new("RGBA", (canvas_w, canvas_h), (255, 255, 255, 255))
    resized = base.resize((w * scale, h * scale), Image.Resampling.LANCZOS)
    canvas.paste(resized, (pad_x * scale, 0))

    overlay = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    odraw = ImageDraw.Draw(overlay)
    font_badge = _load_font(22 * scale, bold=True)
    font_leg = _load_font(11 * scale, bold=True)

    # Measured pixel bounds in original 600x472 space shifted by pad_x:
    # c Venn: (0,22)-(160,124), c SQL: (23,120)-(137,179)
    # b Venn: (0,188)-(160,289), b SQL: (22,285)-(189,359)
    # a Venn: (224,121)-(383,219), a SQL: (242,215)-(365,280)
    selections = [
        {
            "label": "a",
            "bbox": (pad_x + 216, 114, pad_x + 392, 224),  # Center INNER JOIN Venn
            "badge_pos": (pad_x + 384, 118),
            "color": (27, 54, 93, 255),    # Oxford Navy #1B365D
            "fill": (27, 54, 93, 16),
            "desc": "a) Netflix y HBO Max (INNER)",
        },
        {
            "label": "b",
            "bbox": (pad_x - 8, 182, pad_x + 168, 290),  # Middle-left LEFT JOIN IS NULL
            "badge_pos": (pad_x + 164, 188),
            "color": (176, 125, 43, 255),  # Sober Ochre #B07D2B
            "fill": (176, 125, 43, 16),
            "desc": "b) Solo Amazon, sin Netflix",
        },
        {
            "label": "c",
            "bbox": (pad_x - 8, 16, pad_x + 168, 125),  # Top-left LEFT JOIN
            "badge_pos": (pad_x + 164, 22),
            "color": (46, 111, 94, 255),   # Sober Forest #2E6F5E
            "fill": (46, 111, 94, 16),
            "desc": "c) Netflix + Disney+ (en Netflix)",
        },
    ]

    for sel in selections:
        x0, y0, x1, y1 = [v * scale for v in sel["bbox"]]
        odraw.ellipse([x0, y0, x1, y1], fill=sel["fill"], outline=sel["color"], width=4 * scale)

        bx, by = [v * scale for v in sel["badge_pos"]]
        r = 15 * scale
        odraw.ellipse([bx - r, by - r, bx + r, by + r], fill=sel["color"], outline=(255, 255, 255, 255), width=2 * scale)
        odraw.text((bx, by), sel["label"], fill=(255, 255, 255, 255), font=font_badge, anchor="mm")

    canvas = Image.alpha_composite(canvas, overlay)
    draw = ImageDraw.Draw(canvas)

    # Legend bar at bottom
    bar_y0 = h * scale + 8 * scale
    draw.rectangle(
        [14 * scale, bar_y0, canvas_w - 14 * scale, canvas.height - 8 * scale],
        fill=(245, 246, 248, 255),
        outline=(203, 210, 217, 255),
        width=2 * scale,
    )
    ly = bar_y0 + 19 * scale
    x_offsets = [32, 224, 414]
    for idx, sel in enumerate(selections):
        dot_r = 7 * scale
        cx = x_offsets[idx] * scale
        draw.ellipse([cx - dot_r, ly - dot_r, cx + dot_r, ly + dot_r], fill=sel["color"])
        draw.text((cx + 12 * scale, ly), sel["desc"], fill=(30, 36, 43, 255), font=font_leg, anchor="lm")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.convert("RGB").save(out_path, format="PNG", dpi=(300, 300))


def main() -> None:
    DATA_PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)

    tables = load_streaming_tables(RAW_XLSX_PATH)
    statements = parse_sql_statements(SQL_DIR / "streaming_queries.sql")
    results = validate_queries(tables, statements)

    out_json = DATA_PROCESSED_DIR / "sql_results.json"
    out_json.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")

    out_img = ASSETS_DIR / "sql_joins_marked.png"
    mark_venn_diagram(RAW_DOCX_PATH, out_img)

    print(f"[03_sql_streaming] Validated SQL -> {out_json}")
    print(f"  Literal a rows: {results['literal_a']['row_count']} -> {[r['Cliente'] for r in results['literal_a']['rows']]}")
    print(f"  Literal b rows: {results['literal_b']['row_count']} -> {[r['Cliente'] for r in results['literal_b']['rows']]}")
    print(f"  Literal c rows: {results['literal_c']['row_count']} (matched Disney+: {results['literal_c']['matched_disney_count']})")
    print(f"[03_sql_streaming] Marked Venn diagram -> {out_img}")


if __name__ == "__main__":
    main()
