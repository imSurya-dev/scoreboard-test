"""Convert Scoreboard Test.xlsx into a usable JSON file.

Output shape:
    {
        "source": { file, sheet, currency, weeks_count, metrics_count },
        "metric_metadata": { "<label>": { focus, source, role, unit, target, section } },
        "weeks": [ { "week_ending": "YYYY-MM-DD", "metrics": { "<label>": <value> } } ]
    }
"""
from __future__ import annotations

import json
import re
import sys
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
INPUT_FILE = SCRIPT_DIR / "support_data" / "Scoreboard Test.xlsx"
OUTPUT_FILE = SCRIPT_DIR / "output.json"
SHEET = "SCOREBOARD"
CURRENCY = "CAD"

LABEL_ROW = 2
FOCUS_ROW = 3
SOURCE_ROW = 4
ROLE_ROW = 5
TARGET_ROW = 7
DATA_START_ROW = 8


def clean_label(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def slugify(label: str) -> str:
    """Turn a human label into a stable snake_case identifier.

    Rules:
      - lowercase
      - % -> pct, > -> gt, < -> lt, & -> and, / -> per
      - any other non-alphanumeric character becomes a separator
      - collapse repeated _ and strip leading/trailing _
    """
    s = label.lower()
    s = s.replace("%", " pct ")
    s = s.replace(">", " gt ")
    s = s.replace("<", " lt ")
    s = s.replace("&", " and ")
    s = s.replace("/", " per ")
    s = re.sub(r"[^a-z0-9]+", "_", s)
    return s.strip("_")


def clean_str(value):
    if value is None:
        return None
    s = re.sub(r"\s+", " ", str(value)).strip()
    return s or None


def clean_cell_value(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, str):
        s = v.strip()
        if not s or s.startswith("#"):
            return None
        try:
            f = float(s)
            return int(f) if f.is_integer() else f
        except ValueError:
            return s
    if isinstance(v, float):
        return int(v) if v.is_integer() else v
    return v


def parse_target(value):
    if value is None:
        return {"value": None, "note": None}
    if isinstance(value, (int, float)):
        return {"value": value, "note": None}
    s = clean_str(value)
    if s is None or sum(1 for c in s if c.isalnum()) < 2:
        return {"value": None, "note": None}
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", s)
    if m:
        return {"value": float(m.group(1)) / 100, "note": s}
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    if m:
        num = float(m.group(1))
        return {"value": int(num) if num.is_integer() else num, "note": s}
    return {"value": None, "note": s}


def infer_unit(label: str, fmt: str | None) -> str:
    fmt_l = (fmt or "").lower()
    label_l = label.lower()

    if "%" in fmt_l:
        return "percent"
    if "$" in fmt_l:
        return "currency"

    if "rate" in label_l or "%" in label_l:
        return "percent"
    if "utilization" in label_l or "conversion" in label_l:
        return "percent"
    if any(k in label_l for k in ("revenue", "payment", "collected at", "total ar", "ar >", "$$/")):
        return "currency"
    if "hours" in label_l:
        return "hours"
    if "pva" in label_l:
        return "ratio"
    if any(k in label_l for k in ("(#)", "# of", "total ax", "total tx", "total calls", "sold", "bookings")):
        return "count"
    return "number"


def detect_blocks(ws, max_col: int) -> list[list[int]]:
    blocks: list[list[int]] = []
    current: list[int] = []
    for col in range(2, max_col + 1):
        if clean_label(ws.cell(LABEL_ROW, col).value):
            current.append(col)
        elif current:
            blocks.append(current)
            current = []
    if current:
        blocks.append(current)
    return blocks


def section_for_block(ws, cols: list[int]) -> str | None:
    block_set = set(cols)
    for mr in ws.merged_cells.ranges:
        if mr.min_row == 1 and mr.max_row == 1:
            mr_cols = set(range(mr.min_col, mr.max_col + 1))
            if mr_cols & block_set:
                banner = ws.cell(1, mr.min_col).value
                if banner:
                    return clean_label(banner).title()

    labels = [clean_label(ws.cell(LABEL_ROW, c).value) for c in cols]
    prefixes = [
        ("pt ", "PT"),
        ("rmt", "RMT"),
        ("chiro", "CHIRO"),
        ("pelvic health", "Pelvic Health"),
    ]
    for prefix, name in prefixes:
        if sum(1 for l in labels if l.lower().startswith(prefix)) >= len(labels) / 2:
            return name
    return None


def main() -> None:
    if not INPUT_FILE.exists():
        print(f"Input file not found: {INPUT_FILE}", file=sys.stderr)
        sys.exit(1)

    wb = load_workbook(INPUT_FILE, data_only=True)
    ws = wb[SHEET]

    blocks = detect_blocks(ws, ws.max_column)
    col_section: dict[int, str | None] = {}
    for block in blocks:
        section = section_for_block(ws, block)
        for c in block:
            col_section[c] = section

    raw: list[tuple[int, str, str]] = []
    for col in sorted(col_section):
        label = clean_label(ws.cell(LABEL_ROW, col).value)
        if label:
            raw.append((col, label, slugify(label)))

    slug_counts: dict[str, int] = {}
    for _, _, slug in raw:
        slug_counts[slug] = slug_counts.get(slug, 0) + 1

    metric_cols: list[tuple[int, str, str]] = []
    metric_metadata: dict[str, dict] = {}
    seen: set[str] = set()

    for col, label, slug in raw:
        final_slug = slug
        if slug_counts[slug] > 1:
            section = col_section.get(col)
            if section:
                section_slug = slugify(section)
                if not slug.startswith(f"{section_slug}_") and slug != section_slug:
                    final_slug = f"{section_slug}_{slug}"
                else:
                    final_slug = f"{slug}_{get_column_letter(col).lower()}"
            else:
                final_slug = f"{slug}_{get_column_letter(col).lower()}"
        if final_slug in seen:
            final_slug = f"{final_slug}_{get_column_letter(col).lower()}"
        seen.add(final_slug)
        metric_cols.append((col, label, final_slug))

        fmt = ws.cell(DATA_START_ROW, col).number_format
        metric_metadata[final_slug] = {
            "label": label,
            "focus": clean_str(ws.cell(FOCUS_ROW, col).value),
            "source": clean_str(ws.cell(SOURCE_ROW, col).value),
            "role": clean_str(ws.cell(ROLE_ROW, col).value),
            "unit": infer_unit(label, fmt),
            "target": parse_target(ws.cell(TARGET_ROW, col).value),
            "section": col_section[col],
        }

    week_rows: list[tuple[int, str]] = []
    for row in range(DATA_START_ROW, ws.max_row + 1):
        cell = ws.cell(row, 1).value
        if isinstance(cell, datetime):
            week_rows.append((row, cell.date().isoformat()))
        elif isinstance(cell, date):
            week_rows.append((row, cell.isoformat()))

    week_rows.sort(key=lambda x: x[1])

    weeks = []
    for row, week_ending in week_rows:
        metrics = {slug: clean_cell_value(ws.cell(row, col).value) for col, _, slug in metric_cols}
        weeks.append({"week_ending": week_ending, "metrics": metrics})

    output = {
        "source": {
            "file": INPUT_FILE.name,
            "sheet": SHEET,
            "currency": CURRENCY,
            "weeks_count": len(weeks),
            "metrics_count": len(metric_metadata),
        },
        "metric_metadata": metric_metadata,
        "weeks": weeks,
    }

    OUTPUT_FILE.write_text(json.dumps(output, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Wrote {OUTPUT_FILE.name}: {len(metric_metadata)} metrics x {len(weeks)} weeks")


if __name__ == "__main__":
    main()
