#!/usr/bin/env python3
"""Validate Amazon Listing copy limits and render the final Excel workbook.

Usage:
    python generate_xlsx.py <input.json> <output.xlsx>

Input JSON schema:
{
  "product": "13-inch Christmas round placemat",      # short product label (any language)
  "title": "...",                                     # English title, <= 75 chars
  "bullet_points": [                                  # exactly 5 items
    {"subtitle": "FESTIVE TABLE DECOR", "body": "..."},
    ...
  ],
  "description": "...",                               # one short paragraph
  "backend_keywords": "...",                          # <= 249 UTF-8 bytes
  "translations": {                                   # Chinese translations
    "title": "...",
    "bullet_points": [{"subtitle": "...", "body": "..."}, ...],
    "description": "...",
    "backend_keywords": "...",                        # optional note
    "product": "..."                                  # optional
  }
}

Checks:
  - Title <= 75 characters
  - Each bullet point (subtitle + ": " + body) <= 125 characters
  - Backend Keywords <= 249 UTF-8 bytes
  - English fields are pure ASCII (no accented / special characters)
  - Exactly 5 bullet points

Violations are written into the workbook highlighted in red; the script
exits with code 1 if any limit is violated so the caller can revise.
"""

import json
import sys

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl is required. Install it into the Python environment first:")
    print("  pip install openpyxl")
    sys.exit(2)

TITLE_MAX_CHARS = 75
BULLET_MAX_CHARS = 125
BACKEND_MAX_BYTES = 249
BULLET_COUNT = 5

RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
RED_FONT = Font(color="9C0006")
HEADER_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
HEADER_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")


def styled(ws, row, col, value, red=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.alignment = WRAP
    if red:
        cell.fill = RED_FILL
        cell.font = RED_FONT
    return cell


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def header_row(ws, labels, widths):
    ws.append(labels)
    for c in ws[1]:
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = WRAP
    set_widths(ws, widths)


def check_ascii(name, text, violations):
    bad = sorted({ch for ch in text if ord(ch) > 127})
    if bad:
        violations.append(f"{name}: contains non-ASCII characters -> {' '.join(bad)}")


def validate(data):
    violations = []

    title = data.get("title", "")
    n = len(title)
    if n > TITLE_MAX_CHARS:
        violations.append(f"Title: {n} chars exceeds limit of {TITLE_MAX_CHARS}")
    check_ascii("Title", title, violations)

    bullets = data.get("bullet_points", [])
    if len(bullets) != BULLET_COUNT:
        violations.append(
            f"Bullet Points: expected {BULLET_COUNT} points, found {len(bullets)}"
        )
    for i, bp in enumerate(bullets, 1):
        full = f"{bp.get('subtitle', '')}: {bp.get('body', '')}"
        n = len(full)
        if n > BULLET_MAX_CHARS:
            violations.append(
                f"Bullet {i}: {n} chars exceeds Item Highlights limit of {BULLET_MAX_CHARS}"
            )
        check_ascii(f"Bullet {i} subtitle", bp.get("subtitle", ""), violations)
        check_ascii(f"Bullet {i} body", bp.get("body", ""), violations)

    desc = data.get("description", "")
    check_ascii("Description", desc, violations)

    kw = data.get("backend_keywords", "")
    b = len(kw.encode("utf-8"))
    if b > BACKEND_MAX_BYTES:
        violations.append(
            f"Backend Keywords: {b} bytes exceeds limit of {BACKEND_MAX_BYTES}"
        )
    check_ascii("Backend Keywords", kw, violations)

    return violations


def build_sheet_en(ws, data):
    title = data.get("title", "")
    bullets = data.get("bullet_points", [])
    desc = data.get("description", "")
    kw = data.get("backend_keywords", "")

    product = data.get("product", "")
    if product:
        ws.cell(row=1, column=1, value=f"Product: {product}").font = Font(bold=True)
        ws.cell(row=1, column=1).alignment = WRAP
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)

    header_row(ws, ["Field", "Content", "Count", "Limit", "Status"], (22, 80, 12, 12, 10))

    def add_row(label, content, count_str, limit_str, over):
        row = ws.max_row + 1
        styled(ws, row, 1, label)
        styled(ws, row, 2, content, red=over)
        styled(ws, row, 3, count_str)
        styled(ws, row, 4, limit_str)
        styled(ws, row, 5, "OVER" if over else "OK", red=over)

    n = len(title)
    add_row("Title", title, f"{n} chars", f"<= {TITLE_MAX_CHARS}", n > TITLE_MAX_CHARS)

    for i, bp in enumerate(bullets, 1):
        full = f"{bp.get('subtitle', '')}: {bp.get('body', '')}"
        n = len(full)
        add_row(
            f"Bullet {i} (Item Highlight)",
            full,
            f"{n} chars",
            f"<= {BULLET_MAX_CHARS}",
            n > BULLET_MAX_CHARS,
        )

    n = len(desc)
    add_row("Product Description", desc, f"{n} chars", "1 short para", False)

    b = len(kw.encode("utf-8"))
    add_row(
        "Backend Keywords",
        kw,
        f"{b} bytes",
        f"<= {BACKEND_MAX_BYTES}",
        b > BACKEND_MAX_BYTES,
    )


def build_sheet_zh(ws, data):
    tr = data.get("translations", {})
    header_row(ws, ["Field", "English", "Chinese Translation"], (24, 60, 60))

    rows = [("Product", data.get("product", ""), tr.get("product", "")),
            ("Title", data.get("title", ""), tr.get("title", ""))]
    for i, (en, zh) in enumerate(
        zip(data.get("bullet_points", []), tr.get("bullet_points", [])), 1
    ):
        rows.append(
            (
                f"Bullet {i}",
                f"{en.get('subtitle', '')}: {en.get('body', '')}",
                f"{zh.get('subtitle', '')} {zh.get('body', '')}".strip(),
            )
        )
    rows.append(("Description", data.get("description", ""), tr.get("description", "")))
    rows.append(("Backend Keywords", data.get("backend_keywords", ""),
                 tr.get("backend_keywords", "")))

    for label, en, zh in rows:
        r = ws.max_row + 1
        styled(ws, r, 1, label)
        styled(ws, r, 2, en)
        styled(ws, r, 3, zh)


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(2)
    src, dst = sys.argv[1], sys.argv[2]

    with open(src, "r", encoding="utf-8") as f:
        data = json.load(f)

    violations = validate(data)

    wb = Workbook()
    ws_en = wb.active
    ws_en.title = "Listing EN"
    build_sheet_en(ws_en, data)

    ws_zh = wb.create_sheet("Chinese Translation")
    build_sheet_zh(ws_zh, data)

    if violations:
        ws_v = wb.create_sheet("Validation")
        header_row(ws_v, ["#", "Issue"], (6, 100))
        for i, v in enumerate(violations, 1):
            row = ws_v.max_row + 1
            styled(ws_v, row, 1, i)
            styled(ws_v, row, 2, v, red=True)

    wb.save(dst)

    if violations:
        print(f"FAIL: {len(violations)} violation(s) written to 'Validation' sheet of {dst}")
        for v in violations:
            print(f"  - {v}")
        sys.exit(1)
    print(f"OK: all checks passed. Workbook written to {dst}")
    print(f"  Title: {len(data.get('title', ''))}/{TITLE_MAX_CHARS} chars")
    kw = data.get("backend_keywords", "")
    print(f"  Backend Keywords: {len(kw.encode('utf-8'))}/{BACKEND_MAX_BYTES} bytes")


if __name__ == "__main__":
    main()
