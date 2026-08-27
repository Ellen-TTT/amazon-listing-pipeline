# Amazon Listing Writing Rules (PROMATTOO)

Read this document in full before generating any Listing copy. These rules encode Amazon Seller Central / CDQ compliance requirements and the brand's established copywriting conventions.

## 1. Field Constraints

| Field | Constraint | Validation Method |
|-------|-----------|-------------------|
| Title | ≤ 75 characters (including spaces) | character count |
| Bullet Points | 5 points, each with a subtitle | structure check |
| Item Highlights (bullet subtitle + body) | ≤ 125 characters per point | character count |
| Product Description | 1 short paragraph, 3–5 sentences | structure check |
| Backend Keywords | ≤ 249 bytes (UTF-8, not characters) | byte count |
| All English output | ASCII only | no accented/special characters |

Character counts are computed by `scripts/generate_xlsx.py`; never estimate by eye.

## 2. Language Rules

- Write pure English using ASCII characters only. No accented letters (É, é, ñ), no typographic symbols (–, —, ", ", ').
- Standard punctuation only: commas, periods, hyphens, colons.
- Numerals and units: use US conventions (13-inch, 212°F, 4/6-piece). Write F as "F" (e.g., "heat resistant up to 212F" is acceptable if the degree symbol must be avoided; prefer "212 degrees F" in bullets where ASCII is enforced).
- Every English deliverable is followed by a Chinese translation. Format: English block first, then Chinese translation of the same content.

## 3. Title Rules

- Structure: Brand (PROMATTOO) + product type + key spec + seasonal/theme keyword + set composition.
- Front-load the highest-volume search terms; put brand first per Amazon style.
- No promotional phrases (Best, Hot Sale, Free Shipping), no ALL CAPS words other than the brand, no subjective claims.
- Target 60–75 characters; use the remaining budget for keywords, not filler.

## 4. Bullet Point Rules

- Each point: short ALL-CAPS subtitle ending with a colon, then body text.
  - Example: `FESTIVE TABLE DECOR: ...`
- Five points cover five distinct angles. Recommended angle set (adapt per product):
  1. Seasonal / decorative intent
  2. Material + feel / quality
  3. Protection performance (waterproof, heat-resistant) — stated precisely, not hyped
  4. Size / set composition / fit
  5. Care / maintenance / gifting
- Do not repeat the same claim in two points. Do not duplicate Description content.
- For seasonal products (Christmas, Halloween): lead with holiday/decorative intent; do not pile up generic function words (waterproof, durable, easy clean) in every point.

## 5. Product Description Rules

- Exactly one short paragraph. Focus on specifications: size, material, function, set composition, packaging.
- No emotional language, no scene-setting storytelling, no holiday sentiment that duplicates bullets.
- No over-promising: avoid "can be used for many years", "lifetime", "never wears out". Use precise, bounded claims (e.g., "heat resistant up to 212 degrees F").
- Do not describe specific pattern/design details unless the user has confirmed the final design. When designs are unconfirmed, write only "festive Christmas design" / "seasonal themed prints" level descriptions.

## 6. Backend Keyword Rules

- Total ≤ 249 bytes UTF-8. Count bytes, not characters — Chinese or accented words cost more bytes.
- Include: synonyms, alternate names (placemat / place mat / table mat), misspellings, Spanish terms, long-tail phrases.
- Exclude: brand name, ASIN, competitor brand names, words already in Title or Bullet Points, offensive terms.
- Separate phrases with single spaces; no commas needed; no duplicated words within the field.

## 7. Seasonal Product Rules

- For Christmas/Halloween items, strengthen holiday and decorating intent words: "festive", "holiday table setting", "Christmas dinner decor", "seasonal accent".
- Keep functional claims (waterproof, heat resistant) to one or two points; surround them with usage occasions (holiday dinner, party table, gift).
- Packaging note only if relevant (e.g., "comes in a transparent bag" — state plainly, no marketing spin).

## 8. Revision Rules (add-not-replace)

- When iterating on copy at the user's request, append new phrasing to supplement existing expressions rather than replacing original wording, unless the user explicitly asks to replace a specific term.
- When the user gives word-level feedback ("change X to Y"), apply that exact substitution across every affected field (Title, Bullets, Description, Keywords), then recount characters.

## 9. Output Format

- Chat delivery: English copy first, then Chinese translation, then character-count report.
- File delivery: Excel workbook via `scripts/generate_xlsx.py` — Sheet 1 "Listing EN" (upload-ready), Sheet 2 "Chinese Translation" (EN + ZH side by side), with limit violations highlighted in red.
