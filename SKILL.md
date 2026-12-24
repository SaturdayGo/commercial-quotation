---
name: commercial-quotation
description: Use when turning messy PI/Commercial Invoice Excel drafts (including WPS DISPIMG), chat notes, or product price lists into formal, client-ready English commercial quotation PDFs with product photos, reconciled currency/unit math, DDP/tax breakdown, packaging specs, and optional company seal.
---

# Commercial Quotation Generator

## Overview

Convert rough Excel PI/Commercial Invoice drafts (often copied from bilingual FedEx/customs templates with WPS `DISPIMG` photos, mixed currencies, and confusing piece-vs-pair quantities) or ad-hoc chat notes into **executive-grade, human-readable A4 Commercial Quotation PDFs** ready to send directly to overseas clients.

## 4-Stage Workflow

```text
Stage 1: Ingest & Audit   ──►  parse_draft_pi.py (extract WPS DISPIMG + detect currency/math/CJK traps)
Stage 2: Reconcile JSON   ──►  Fix currency conflict, Pair-vs-Piece unit math, vehicle/terms metadata
Stage 3: Render A4 PDF    ──►  render_quotation.py (headless Chrome A4 PDF + local company profile & seal)
Stage 4: Visual Gate QA   ──►  Inspect rendered PNG via read_file (zero overflow, zero clipping, clean seal)
```

## Six Mandatory Commercial Audit Gates

Never blindly copy-paste raw draft cells into a client-facing quotation. Check all six gates before rendering:

1. **Currency Reconciliation Gate**:
   - Inspect every column header, freight row, tax row (`AU GST`, `VAT`), and total row.
   - Drafts copied from old customs templates frequently mix `Unit Value(USD)` + `Total Value(AUD)` + `Total Invoice Value(USD)`.
   - Resolve to **one unambiguous currency** (e.g., `AUD (A$)` when buyer is in Australia and `AU GST = 10%`), and **explicitly report any currency fix** to the user in your final message.
2. **Pair / Set vs. Piece Math Gate**:
   - Automotive lighting is typically priced per Pair/Set (Left + Right = 2 pcs), while customs templates write `No. of Items = 2`, `Unit Value = 459`, `Total Value = 459`.
   - Always make billable quantity × unit price equal the line total (`1 Pair (2 pcs · 1 Carton)` × `A$459.00 / pair` = `A$459.00`).
3. **Customs-Template & CJK Sanitization Gate**:
   - Strip internal Chinese labels (`商业发票`, `寄件人`, `货物名称（中英文）`, `箱数`, `美国联邦专线发票`) and raw blank buyer rows.
   - Keep practical customs/logistics facts (HS code, material, carton dimensions/weight/CBM, non-battery/neutral declaration) structured cleanly in the product specs and packaging summary card.
   - Format supplier phone with international dialing code (e.g., `+86 ...`).
4. **Image Extraction & Aspect-Ratio Gate**:
   - Extract WPS `=_xlfn.DISPIMG(...)` images via `xl/cellimages.xml` + `xl/_rels/cellimages.xml.rels` (never leave broken formula strings).
   - Trim white/drop-shadow screenshot margins, preserve aspect ratio (`object-fit: contain`), and optimize to crisp JPEG so final PDFs stay compact (~0.5–1.2 MB).
5. **Visual Verification Gate (Zero-Trust)**:
   - Always pass `--verify-png` to `render_quotation.py` and inspect the rendered PNG image directly before delivering.
   - Verify: exact 1-page A4 fit (for ≤3 items), no orphan word wraps, no bottom clipping, and the company red seal does not obstruct the `ISSUED & AUTHORIZED BY` heading.
6. **Privacy & Legal Seal Hygiene**:
   - Store the real company profile and transparent legal seal strictly inside `local_assets/` (`company_profile.json`, `company_stamp.png`), which is `.gitignore`d and never pushed to public GitHub repositories.

## Quick CLI Usage

### 1. Parse an Excel PI / CI Draft into Structured JSON

```bash
python3 ~/.agents/skills/commercial-quotation/scripts/parse_draft_pi.py \
  "/path/to/PI_draft.xlsx" \
  --out-json "/tmp/quote.json" \
  --media-dir "/tmp/quote_media"
```

Review the printed `AUDIT WARNINGS` and inspect/refine `/tmp/quote.json` (e.g., fill `vehicle_application`, confirm `currency`, refine `short_label` or `terms`).

### 2. Render Formal A4 PDF (+ Page-1 Verification PNG)

```bash
python3 ~/.agents/skills/commercial-quotation/scripts/render_quotation.py \
  "/tmp/quote.json" \
  --out-pdf "/path/to/Quotation_ClientName_Product.pdf" \
  --verify-png "/tmp/quote_verify_p1.png"
```

Optional flags:
- `--profile /path/to/company_profile.json` — override default `local_assets/company_profile.json`
- `--stamp /path/to/stamp.png` — override default `local_assets/company_stamp.png`
- `--no-stamp` — omit official seal

### 3. Build Directly from Chat / Price Notes (No Source Excel)

Create a JSON following [examples/sample_quotation.json](examples/sample_quotation.json) and invoke `render_quotation.py` directly.

## Local Company Profile Setup (`local_assets/`, gitignored)

Place your company defaults locally once so every quotation auto-loads your brand header and seal:
- `local_assets/company_profile.json` (`badge`, `name`, `address_lines`, `contact`, `phone`, optional `email`/`website`)
- `local_assets/company_stamp.png` (transparent PNG seal)

## Requirements

- Python 3.10+ with `openpyxl`, `Pillow`, `pymupdf` (`fitz`)
- Google Chrome / Chromium installed locally (for deterministic headless A4 PDF rendering)
