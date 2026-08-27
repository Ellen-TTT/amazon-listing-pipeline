---
name: amazon-listing-pipeline
description: This skill should be used when the user provides product images and/or product parameters (size, material, heat resistance, packaging, variants) and asks to generate Amazon Listing copy — including Title, five Bullet Points, Product Description, and Backend Keywords — or asks to build a complete Listing from pictures for seasonal products such as placemats. Triggers include phrases like "generate listing from images", "write title and bullets from product photos", "listing full pipeline", "produce Listing from product info", and Chinese equivalents ("generate Listing from images", "full pipeline copy", "generate title and bullet points"). It outputs validated, Seller Central-ready copy in an Excel workbook with English + Chinese translation and character-count checks.
agent_created: true
---

# Amazon Listing Pipeline

## Overview

This skill implements a full-pipeline workflow: input product images plus product parameters, then produce a complete, CDQ-compliant Amazon Listing — Title, five Bullet Points (with subtitles), Product Description, and Backend Keywords — delivered as an Excel workbook containing English copy, Chinese translation, and character-count validation. Target brand: PROMATTOO (home and kitchen products, e.g., round placemats). Output must pass Amazon field constraints on the first upload attempt.

## Workflow

Execute these steps in order. If the user asks for only part of the pipeline (e.g., only Title), run only the relevant steps but still apply all writing rules.

### Step 1: Gather Inputs

Collect from the user:

1. **Product images** — read each image file with the file-reading tool (multimodal) and record:
   - Objective product features: shape, color(s), material appearance, texture, size cues
   - Seasonal / thematic elements: holiday motifs (e.g., Christmas, Halloween), decorative style
   - Do NOT describe pattern details the user has not confirmed (see rules below)
2. **Product parameters** — dimensions (e.g., 13-inch round), material (e.g., faux leather), functional specs (waterproof, heat-resistant up to 212°F), set composition (4/6-piece parent-child variants), packaging (e.g., transparent bag), brand (default PROMATTOO)
3. **Season / occasion** — if images show holiday motifs, confirm the season with the user before leaning into seasonal copy

If either images or parameters are missing, ask for them before generating. If the user says pattern designs are not final, generate copy without specific pattern descriptions.

### Step 2: Apply Writing Rules

Read `references/listing-rules.md` in full before writing. It contains:

- Field constraints: Title ≤ 75 characters, Bullet Points with subtitles (Item Highlights ≤ 125 characters per point), Backend Keywords ≤ 249 bytes, Description as one short paragraph
- Language rules: pure ASCII English, no accented characters (É, é) or special symbols
- Seasonal product rules: emphasize holiday/decorative intent, do not pile up generic function words
- Prohibited patterns: no over-promising ("can be used for many years"), no unconfirmed pattern details, no duplication between Bullet Points and Description
- Standard English + Chinese translation dual-section output format

### Step 3: Generate the Listing Copy

Generate in this order, checking limits as you write:

1. **Title** (≤ 75 characters): Brand + product type + key spec + seasonal/theme keyword. Maximize keyword coverage without keyword stuffing.
2. **Five Bullet Points**: each with a short ALL-CAPS subtitle (e.g., `FESTIVE TABLE DECOR:`) followed by the body. Subtitle + body per point must respect the Item Highlights limit (≤ 125 characters) when used as Item Highlights. Cover distinct angles — do not repeat the same claim across points.
3. **Product Description**: one short paragraph only, focused on specs/material/function. No emotional or scene-setting language. No content already covered in Bullet Points.
4. **Backend Keywords** (≤ 249 bytes UTF-8): synonyms, misspellings, Spanish terms, long-tail phrases. No brand name, no words already in Title/Bullets, no commas between phrases beyond single spaces, no repeated words across the field.
5. **Chinese translation** for every field above.

### Step 4: Validate and Produce Excel Output

Write the generated copy to a JSON file matching the schema in `scripts/generate_xlsx.py` (fields: `title`, `bullet_points` (list of `{subtitle, body}`), `description`, `backend_keywords`, plus `translations`), then execute:

```
C:/Users/xiaohf/.workbuddy/binaries/python/envs/default/Scripts/python.exe scripts/generate_xlsx.py <input.json> <output.xlsx>
```

If that interpreter is unavailable, use any Python with `openpyxl` installed (`pip install openpyxl`).

The script:

- Computes character counts (Title, Item Highlights) and UTF-8 byte counts (Backend Keywords)
- Marks any field exceeding its limit in red so it can be fixed before upload
- Produces two sheets: "Listing EN" (ready to paste into Seller Central / Flat File) and "Chinese Translation" (EN + ZH side by side)

If the script reports violations, revise the offending copy and re-run until all checks pass. Present the final `.xlsx` to the user via the file-presentation mechanism.

### Step 5: Deliver

Summarize in chat: keyword strategy used, which seasonal intent words were chosen, and any input the user still needs to confirm (e.g., final pattern designs). Attach the Excel file.

## Iteration Rule

When the user requests revisions, follow the **add-not-replace** principle: append new phrasing to supplement existing expressions instead of replacing original wording, unless the user explicitly asks to replace a specific word. When the user gives word-level feedback, apply it verbatim across all affected fields.

## Resources

### references/
- `listing-rules.md` — Amazon field constraints, language rules, seasonal copywriting rules, prohibited patterns, output format spec. Read before generating any copy.

### scripts/
- `generate_xlsx.py` — validates character/byte limits and renders the final Excel workbook (English sheet + Chinese translation sheet). Requires `openpyxl`.
