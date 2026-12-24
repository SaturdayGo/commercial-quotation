#!/usr/bin/env python3
"""Render a formal, executive-grade Commercial Quotation PDF (via headless Chrome)
and optional formula-driven Excel (.xlsx) from structured quotation JSON.
"""

import argparse
import base64
import html as html_lib
import json
import os
import subprocess
import sys
from pathlib import Path

from PIL import Image as PILImage

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_LOCAL_PROFILE = SKILL_ROOT / "local_assets" / "company_profile.json"
DEFAULT_LOCAL_STAMP = SKILL_ROOT / "local_assets" / "company_stamp.png"

CHROME_CANDIDATES = [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "google-chrome",
    "chromium",
]


def find_chrome() -> str:
    for c in CHROME_CANDIDATES:
        if os.path.exists(c):
            return c
    raise FileNotFoundError("Google Chrome / Chromium not found. Install Chrome to render print-ready PDFs.")


def b64_uri(path: Path) -> str:
    ext = path.suffix.lower().lstrip(".")
    mime = "image/png" if ext == "png" else "image/jpeg"
    data = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{data}"


def fmt_money(val: float, sym: str) -> str:
    return f"{sym}{val:,.2f}"


def esc(s: object) -> str:
    return html_lib.escape(str(s or ""))


def merge_company_profile(data: dict, profile_path: Path | None) -> dict:
    if profile_path and profile_path.exists():
        prof = json.loads(profile_path.read_text(encoding="utf-8"))
        seller = data.setdefault("seller", {})
        for k, v in prof.items():
            if v and (not seller.get(k) or k in ("badge", "address_lines", "phone", "contact", "name", "email", "website")):
                seller[k] = v
    return data


def build_html(data: dict, stamp_path: Path | None) -> str:
    seller = data.get("seller", {})
    buyer = data.get("buyer", {})
    ship = data.get("shipping", {})
    tax = data.get("tax", {})
    items = data.get("items", [])
    sym = data.get("currency_symbol", "$")
    currency = data.get("currency", "USD")

    # Compute financials cleanly
    merch_subtotal = sum(float(it["qty"]) * float(it["unit_price"]) for it in items)
    ship_cost = float(ship.get("cost") or 0.0)
    pre_tax = merch_subtotal + ship_cost
    tax_amt = float(tax.get("amount") or 0.0)
    grand_total = pre_tax + tax_amt

    total_pairs = sum(int(it.get("qty", 1)) for it in items)
    total_pcs = sum(int(it.get("pieces", it.get("qty", 1))) for it in items)
    total_cartons = sum(int(it.get("cartons", 1)) for it in items)
    total_weight = sum(float((it.get("package") or {}).get("weight_kg") or 0.0) for it in items)
    total_cbm = sum(float((it.get("package") or {}).get("cbm") or 0.0) for it in items)

    # Address lines
    addr_lines = seller.get("address_lines")
    if not addr_lines:
        addr_lines = [seller.get("address", "")]
    addr_html = "<br>".join(esc(ln) for ln in addr_lines if ln)

    contact_parts = []
    if seller.get("contact"):
        contact_parts.append(f"<strong>Contact:</strong> {esc(seller['contact'])}")
    if seller.get("phone"):
        contact_parts.append(f"<strong>Tel / WhatsApp:</strong> {esc(seller['phone'])}")
    if seller.get("email"):
        contact_parts.append(f"<strong>Email:</strong> {esc(seller['email'])}")
    contact_html = " &nbsp;·&nbsp; ".join(contact_parts)

    # Item rows
    item_rows_html = []
    pkg_lines_html = []
    for idx, it in enumerate(items, 1):
        img_html = '<span style="color:#94A3B8;font-size:7pt;">No Image</span>'
        if it.get("image") and Path(it["image"]).exists():
            img_html = f'<img src="{b64_uri(Path(it["image"]))}" alt="{esc(it["title"])}">'

        tags = []
        if it.get("material"):
            tags.append(f'<span class="spec-tag">Material: {esc(it["material"])}</span>')
        if it.get("hs_code"):
            tags.append(f'<span class="spec-tag">HS Code: {esc(it["hs_code"])}</span>')

        pkg = it.get("package") or {}
        carton_line = ""
        if pkg.get("dimensions"):
            wt = float(pkg.get("weight_kg") or 0)
            cbm = float(pkg.get("cbm") or 0)
            carton_line = f'Carton {idx}: {esc(pkg["dimensions"])} · {wt:.1f} kg · {cbm:.4f} CBM'
            short_name = it.get("short_label") or it["title"].split()[-2] if len(it["title"].split()) >= 2 else it["title"]
            pkg_lines_html.append(
                f'<div><strong>Package {idx}:</strong> {esc(pkg["dimensions"])} &nbsp;|&nbsp; '
                f'{wt:.1f} kg &nbsp;|&nbsp; {cbm:.4f} CBM ({esc(short_name)})</div>'
            )

        qty = int(it.get("qty", 1))
        unit = it.get("unit", "Set")
        pieces = int(it.get("pieces", qty))
        cartons = int(it.get("cartons", 1))
        unit_price = float(it.get("unit_price", 0))
        line_total = qty * unit_price
        ctn_word = "Carton" if cartons == 1 else "Cartons"

        item_rows_html.append(f"""
      <tr>
        <td class="item-num">{idx:02d}</td>
        <td><div class="photo-box">{img_html}</div></td>
        <td>
          <div class="item-title">{esc(it['title'])}</div>
          <div class="item-specs">
            {esc(it.get('subtitle', ''))}{'<br>' if it.get('subtitle') and tags else ''}
            {''.join(tags)}
          </div>
          {f'<div class="item-carton">{carton_line}</div>' if carton_line else ''}
        </td>
        <td>
          <div class="qty-main">{qty} {esc(unit)}{'s' if qty > 1 and not unit.endswith('s') else ''}</div>
          <div class="qty-sub">{pieces} pcs · {cartons} {ctn_word}</div>
        </td>
        <td class="num-cell">
          <div class="unit-price">{fmt_money(unit_price, sym)}</div>
          <div class="unit-label">per {esc(unit.lower())}</div>
        </td>
        <td class="num-cell">
          <div class="line-total">{fmt_money(line_total, sym)}</div>
        </td>
      </tr>""")

    # Buyer rows
    buyer_rows = []
    if buyer.get("company"):
        buyer_rows.append(f'<div class="card-row"><span class="k">Company</span><span class="v">{esc(buyer["company"])}</span></div>')
    if buyer.get("country"):
        buyer_rows.append(f'<div class="card-row"><span class="k">Destination Country</span><span class="v">{esc(buyer["country"])}</span></div>')
    if buyer.get("address"):
        buyer_rows.append(f'<div class="card-row"><span class="k">Address</span><span class="v">{esc(buyer["address"])}</span></div>')
    if buyer.get("phone"):
        buyer_rows.append(f'<div class="card-row"><span class="k">Contact Phone</span><span class="v">{esc(buyer["phone"])}</span></div>')
    if buyer.get("vehicle_application"):
        buyer_rows.append(f'<div class="card-row"><span class="k">Vehicle Application</span><span class="v">{esc(buyer["vehicle_application"])}</span></div>')

    # Shipping rows
    ship_rows = []
    if ship.get("method"):
        ship_rows.append(f'<div class="card-row"><span class="k">Shipping Method</span><span class="v">{esc(ship["method"])}</span></div>')
    if ship.get("transit_time"):
        ship_rows.append(f'<div class="card-row"><span class="k">Estimated Transit</span><span class="v">{esc(ship["transit_time"])}</span></div>')
    if ship.get("dispatch"):
        ship_rows.append(f'<div class="card-row"><span class="k">Estimated Dispatch</span><span class="v">{esc(ship["dispatch"])}</span></div>')
    if ship.get("eta"):
        ship_rows.append(f'<div class="card-row"><span class="k">Estimated Arrival (ETA)</span><span class="v">{esc(ship["eta"])}</span></div>')

    # Totals rows
    totals_rows = [
        f'<div class="total-row"><span>Merchandise Subtotal ({total_pairs} {items[0]["unit"] if items else "Unit"}{"s" if total_pairs != 1 else ""} / {total_pcs} pcs)</span><span class="amount">{fmt_money(merch_subtotal, sym)}</span></div>'
    ]
    if ship_cost > 0:
        totals_rows.append(
            f'<div class="total-row muted-sub"><span>{esc(ship.get("line_label") or ship.get("method") or "Shipping")}</span><span class="amount">{fmt_money(ship_cost, sym)}</span></div>'
        )
    if tax_amt > 0:
        totals_rows.append('<div class="total-divider"></div>')
        totals_rows.append(f'<div class="total-row"><span>Subtotal (Excl. Tax)</span><span class="amount">{fmt_money(pre_tax, sym)}</span></div>')
        totals_rows.append(f'<div class="total-row muted-sub"><span>{esc(tax.get("label") or "Tax")}</span><span class="amount">{fmt_money(tax_amt, sym)}</span></div>')

    terms_html = "".join(f"<li>{esc(t)}</li>" for t in data.get("terms", []))
    stamp_html = (
        f'<img class="stamp-img" src="{b64_uri(stamp_path)}" alt="Company Official Seal">'
        if (stamp_path and stamp_path.exists())
        else ""
    )

    grand_sub = data.get("grand_total_note") or (
        f"{data.get('incoterms', '')} · Shipping & Tax Included" if (ship_cost > 0 and tax_amt > 0) else data.get("incoterms", "")
    )

    badge = seller.get("badge", "COYA")
    company_name = seller.get("name", "Commercial Supplier")
    next_step = data.get("next_step_text") or (
        "Reply to confirm this quotation together with your full delivery address (street, city/suburb, state, postcode) "
        "and contact phone number. Dispatch begins promptly upon payment confirmation."
    )

    # Single-page A4 when <= 3 items; auto-flow multi-page when > 3 items
    single_page_css = "height: 297mm;" if len(items) <= 3 else "min-height: 297mm;"

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Commercial Quotation — {esc(data.get('quotation_no', ''))}</title>
<style>
  @page {{ size: A4 portrait; margin: 0; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Helvetica Neue", Arial, sans-serif;
    color: #1E293B; background: #FFFFFF; font-size: 9pt; line-height: 1.42;
  }}
  .page {{
    width: 210mm; {single_page_css}
    padding: 11.5mm 14mm 10mm 14mm;
    display: flex; flex-direction: column; position: relative;
  }}
  .top-bar {{
    position: absolute; top: 0; left: 0; right: 0; height: 4mm;
    background: linear-gradient(90deg, #0F2537 0%, #1E3A5F 68%, #2563EB 100%);
  }}
  .header {{
    display: flex; justify-content: space-between; align-items: flex-start;
    padding-top: 1.5mm; padding-bottom: 4.5mm; border-bottom: 1.5px solid #0F2537;
  }}
  .brand-col {{ max-width: 114mm; }}
  .brand-row {{ display: flex; align-items: center; gap: 8px; margin-bottom: 5px; }}
  .brand-badge {{
    background: #0F2537; color: #FFFFFF; font-weight: 800; font-size: 12pt;
    letter-spacing: 1.4px; padding: 3.5px 9px; border-radius: 4px; line-height: 1.1;
  }}
  .company-name {{ font-size: 13pt; font-weight: 700; color: #0F2537; letter-spacing: -0.2px; }}
  .company-sub {{ font-size: 7.8pt; color: #475569; line-height: 1.46; }}
  .company-sub strong {{ color: #1E293B; font-weight: 600; }}
  .doc-col {{ text-align: right; min-width: 66mm; }}
  .doc-title {{ font-size: 16pt; font-weight: 800; color: #0F2537; letter-spacing: 0.7px; line-height: 1.05; margin-bottom: 6px; }}
  .meta-table {{ margin-left: auto; border-collapse: collapse; font-size: 8pt; }}
  .meta-table td {{ padding: 1.2px 0; }}
  .meta-table td.label {{ color: #64748B; padding-right: 9px; text-align: right; }}
  .meta-table td.val {{ color: #0F172A; font-weight: 600; text-align: right; font-variant-numeric: tabular-nums; }}
  .pill-incoterm {{
    display: inline-block; background: #EFF6FF; color: #1D4ED8; border: 1px solid #BFDBFE;
    font-size: 7.2pt; font-weight: 700; padding: 1px 6px; border-radius: 3px; letter-spacing: 0.3px;
  }}
  .info-grid {{ display: grid; grid-template-columns: 1fr 1.16fr; gap: 4.5mm; margin-top: 4.5mm; margin-bottom: 5mm; }}
  .card {{ background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; padding: 8px 11px; }}
  .card-title {{ font-size: 7.2pt; font-weight: 700; text-transform: uppercase; letter-spacing: 0.85px; color: #2563EB; margin-bottom: 4px; }}
  .client-name {{ font-size: 11pt; font-weight: 700; color: #0F172A; margin-bottom: 2.5px; }}
  .card-row {{ font-size: 8.1pt; color: #334155; margin-bottom: 1.8px; display: flex; justify-content: space-between; gap: 8px; }}
  .card-row .k {{ color: #64748B; white-space: nowrap; }}
  .card-row .v {{ color: #0F172A; font-weight: 600; text-align: right; }}
  .card-note {{ margin-top: 4.5px; padding-top: 4px; border-top: 1px dashed #CBD5E1; font-size: 7.4pt; color: #64748B; }}
  .section-label {{ font-size: 7.6pt; font-weight: 700; text-transform: uppercase; letter-spacing: 0.85px; color: #475569; margin-bottom: 2.2mm; }}
  table.items {{ width: 100%; border-collapse: collapse; margin-bottom: 5mm; }}
  table.items thead {{ display: table-header-group; }}
  table.items thead th {{
    background: #0F2537; color: #FFFFFF; font-size: 7.5pt; font-weight: 600;
    text-transform: uppercase; letter-spacing: 0.45px; padding: 6.5px 7px; text-align: left;
  }}
  table.items thead th:first-child {{ border-radius: 5px 0 0 0; text-align: center; width: 7mm; }}
  table.items thead th.col-img {{ width: 28mm; text-align: center; }}
  table.items thead th.col-qty {{ width: 24mm; text-align: center; }}
  table.items thead th.col-price {{ width: 25mm; text-align: right; }}
  table.items thead th.col-total {{ width: 24mm; text-align: right; border-radius: 0 5px 0 0; }}
  table.items tbody td {{ padding: 7.5px 7px; border-bottom: 1px solid #E2E8F0; vertical-align: middle; }}
  table.items tbody tr:nth-child(even) {{ background: #FAFCFF; }}
  .item-num {{ text-align: center; font-weight: 700; color: #64748B; font-variant-numeric: tabular-nums; }}
  .photo-box {{
    width: 25mm; height: 19.5mm; margin: 0 auto; border: 1px solid #E2E8F0; border-radius: 5px;
    background: #FFFFFF; display: flex; align-items: center; justify-content: center; padding: 2px; overflow: hidden;
  }}
  .photo-box img {{ max-width: 100%; max-height: 100%; object-fit: contain; display: block; border-radius: 3px; }}
  .item-title {{ font-size: 9.6pt; font-weight: 700; color: #0F172A; margin-bottom: 2px; }}
  .item-specs {{ font-size: 7.7pt; color: #475569; line-height: 1.4; }}
  .spec-tag {{
    display: inline-block; background: #F1F5F9; color: #334155; border-radius: 3px;
    padding: 0.5px 5px; font-size: 7.1pt; font-weight: 600; margin-right: 4px; margin-top: 2px;
  }}
  .item-carton {{ font-size: 7.3pt; color: #64748B; margin-top: 2.5px; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .qty-main {{ text-align: center; font-weight: 700; color: #0F172A; font-size: 8.8pt; white-space: nowrap; }}
  .qty-sub {{ text-align: center; font-size: 7.3pt; color: #64748B; margin-top: 1.5px; white-space: nowrap; }}
  .num-cell {{ text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .unit-price {{ font-size: 9pt; font-weight: 600; color: #334155; }}
  .unit-label {{ font-size: 7.1pt; color: #94A3B8; }}
  .line-total {{ font-size: 9.5pt; font-weight: 700; color: #0F172A; }}
  .lower-grid {{ display: grid; grid-template-columns: 1.03fr 0.97fr; gap: 5mm; align-items: start; }}
  .pkg-card {{ border: 1px solid #E2E8F0; border-radius: 6px; overflow: hidden; margin-bottom: 4mm; }}
  .pkg-header {{
    background: #F1F5F9; padding: 4.5px 9px; font-size: 7.3pt; font-weight: 700;
    text-transform: uppercase; letter-spacing: 0.65px; color: #0F2537; border-bottom: 1px solid #E2E8F0;
  }}
  .pkg-metrics {{ display: grid; grid-template-columns: repeat(4, 1fr); border-bottom: 1px solid #E2E8F0; background: #FFFFFF; }}
  .metric {{ padding: 5.5px 4px; text-align: center; border-right: 1px solid #F1F5F9; }}
  .metric:last-child {{ border-right: none; }}
  .metric-val {{ font-size: 9pt; font-weight: 700; color: #0F2537; font-variant-numeric: tabular-nums; }}
  .metric-lbl {{ font-size: 6.6pt; color: #64748B; text-transform: uppercase; margin-top: 1px; }}
  .pkg-body {{ padding: 6px 9px; font-size: 7.4pt; color: #475569; line-height: 1.45; background: #FFFFFF; }}
  .pkg-body div + div {{ margin-top: 1.5px; }}
  .pkg-body strong {{ color: #1E293B; }}
  .compliance-line {{ margin-top: 4px !important; padding-top: 4px; border-top: 1px dashed #E2E8F0; color: #334155; font-weight: 500; }}
  .terms-box {{ padding: 7px 9px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px; }}
  .terms-title {{ font-size: 7.3pt; font-weight: 700; text-transform: uppercase; letter-spacing: 0.65px; color: #0F2537; margin-bottom: 3.5px; }}
  .terms-list {{ list-style: none; font-size: 7.4pt; color: #475569; line-height: 1.44; }}
  .terms-list li {{ position: relative; padding-left: 9px; margin-bottom: 2.5px; }}
  .terms-list li:last-child {{ margin-bottom: 0; }}
  .terms-list li::before {{ content: "•"; position: absolute; left: 0; color: #2563EB; font-weight: 700; }}
  .totals-card {{ border: 1px solid #CBD5E1; border-radius: 6px; overflow: hidden; background: #FFFFFF; }}
  .totals-body {{ padding: 8px 11px; }}
  .total-row {{ display: flex; justify-content: space-between; align-items: baseline; padding: 3px 0; font-size: 8.4pt; color: #334155; gap: 8px; }}
  .total-row .amount {{ font-weight: 600; color: #0F172A; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .total-row.muted-sub {{ font-size: 8pt; color: #475569; }}
  .total-divider {{ border-top: 1px solid #E2E8F0; margin: 4.5px 0; }}
  .grand-total-bar {{
    background: #0F2537; color: #FFFFFF; padding: 9px 11px;
    display: flex; justify-content: space-between; align-items: center; gap: 8px;
  }}
  .grand-label {{ font-size: 8.2pt; font-weight: 700; letter-spacing: 0.45px; text-transform: uppercase; }}
  .grand-sub {{ font-size: 6.9pt; color: #CBD5E1; font-weight: 400; margin-top: 1px; }}
  .grand-amount {{ font-size: 14pt; font-weight: 800; letter-spacing: -0.2px; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .next-step-box {{
    margin-top: 4mm; padding: 7px 10px; border-radius: 6px;
    background: #EFF6FF; border: 1px solid #BFDBFE; font-size: 7.4pt; color: #1E3A8A; line-height: 1.44;
  }}
  .next-step-box strong {{ color: #0F2537; display: block; font-size: 7.5pt; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 2px; }}
  .auth-area {{ margin-top: auto; padding-top: 5mm; display: flex; justify-content: space-between; align-items: flex-end; }}
  .buyer-confirm {{ width: 78mm; font-size: 7.6pt; color: #64748B; }}
  .sig-title {{ font-size: 7.2pt; font-weight: 700; text-transform: uppercase; letter-spacing: 0.7px; color: #475569; margin-bottom: 13mm; }}
  .sig-line {{ border-top: 1px solid #94A3B8; padding-top: 4px; font-size: 7.6pt; color: #475569; }}
  .seller-auth {{ width: 82mm; position: relative; text-align: right; }}
  .seller-auth .sig-title {{ margin-bottom: 15mm; }}
  .stamp-img {{
    position: absolute; right: 6mm; top: 2.5mm; width: 24.5mm; height: 24.5mm;
    opacity: 0.88; pointer-events: none; transform: rotate(-6deg);
  }}
  .seller-sign-name {{ font-size: 8.3pt; font-weight: 700; color: #0F2537; }}
  .footer {{
    margin-top: 4.5mm; padding-top: 3mm; border-top: 1px solid #E2E8F0;
    display: flex; justify-content: space-between; font-size: 7.1pt; color: #94A3B8;
  }}
</style>
</head>
<body>
<div class="page">
  <div class="top-bar"></div>
  <div class="header">
    <div class="brand-col">
      <div class="brand-row">
        <div class="brand-badge">{esc(badge)}</div>
        <div class="company-name">{esc(company_name)}</div>
      </div>
      <div class="company-sub">
        {addr_html}{'<br>' if addr_html and contact_html else ''}{contact_html}
      </div>
    </div>
    <div class="doc-col">
      <div class="doc-title">QUOTATION</div>
      <table class="meta-table">
        <tr><td class="label">Quotation No.:</td><td class="val">{esc(data.get('quotation_no', ''))}</td></tr>
        <tr><td class="label">Issue Date:</td><td class="val">{esc(data.get('issue_date', ''))}</td></tr>
        <tr><td class="label">Valid Until:</td><td class="val">{esc(data.get('valid_until', ''))}</td></tr>
        <tr><td class="label">Currency:</td><td class="val">{esc(currency)}</td></tr>
        <tr><td class="label">Trade Terms:</td><td class="val"><span class="pill-incoterm">{esc(data.get('incoterms', ''))}</span></td></tr>
      </table>
    </div>
  </div>

  <div class="info-grid">
    <div class="card">
      <div class="card-title">Prepared For (Client)</div>
      <div class="client-name">{esc(buyer.get('name', ''))}</div>
      {''.join(buyer_rows)}
      {f'<div class="card-note">{esc(buyer["address_note"])}</div>' if buyer.get("address_note") else ''}
    </div>
    <div class="card">
      <div class="card-title">Delivery &amp; Transit Schedule</div>
      {''.join(ship_rows)}
    </div>
  </div>

  <div class="section-label">Quoted Items &amp; Specifications</div>
  <table class="items">
    <thead>
      <tr>
        <th>#</th>
        <th class="col-img">Product Photo</th>
        <th>Item Description &amp; Specifications</th>
        <th class="col-qty">Quantity</th>
        <th class="col-price">Unit Price ({esc(currency)})</th>
        <th class="col-total">Amount ({esc(currency)})</th>
      </tr>
    </thead>
    <tbody>
      {''.join(item_rows_html)}
    </tbody>
  </table>

  <div class="lower-grid">
    <div>
      <div class="pkg-card">
        <div class="pkg-header">Shipment Packaging &amp; Compliance Summary</div>
        <div class="pkg-metrics">
          <div class="metric"><div class="metric-val">{total_cartons}</div><div class="metric-lbl">Cartons</div></div>
          <div class="metric"><div class="metric-val">{total_pcs} pcs</div><div class="metric-lbl">Total Items</div></div>
          <div class="metric"><div class="metric-val">{total_weight:.1f} kg</div><div class="metric-lbl">Gross Wt.</div></div>
          <div class="metric"><div class="metric-val">{total_cbm:.4f}</div><div class="metric-lbl">Total CBM</div></div>
        </div>
        <div class="pkg-body">
          {''.join(pkg_lines_html)}
          {f'<div class="compliance-line">Declaration: {esc(data["compliance_declaration"])}</div>' if data.get("compliance_declaration") else ''}
        </div>
      </div>
      <div class="terms-box">
        <div class="terms-title">Commercial Terms &amp; Notes</div>
        <ul class="terms-list">{terms_html}</ul>
      </div>
    </div>

    <div>
      <div class="totals-card">
        <div class="totals-body">{''.join(totals_rows)}</div>
        <div class="grand-total-bar">
          <div>
            <div class="grand-label">Total Quotation ({esc(currency)})</div>
            <div class="grand-sub">{esc(grand_sub)}</div>
          </div>
          <div class="grand-amount">{fmt_money(grand_total, sym)}</div>
        </div>
      </div>
      <div class="next-step-box">
        <strong>How to Confirm Your Order</strong>
        {esc(next_step)}
      </div>
    </div>
  </div>

  <div class="auth-area">
    <div class="buyer-confirm">
      <div class="sig-title">Client Acceptance (Optional)</div>
      <div class="sig-line">Signature / Name &amp; Date — {esc(buyer.get('name', 'Client'))}</div>
    </div>
    <div class="seller-auth">
      {stamp_html}
      <div class="sig-title">Issued &amp; Authorized By</div>
      <div class="sig-line">
        <span class="seller-sign-name">{esc(company_name)}</span><br>
        Authorized Representative: {esc(seller.get('contact', ''))}
      </div>
    </div>
  </div>

  <div class="footer">
    <span>{esc(company_name)} · Commercial Quotation {esc(data.get('quotation_no', ''))}</span>
    <span>Thank you for your business</span>
  </div>
</div>
</body>
</html>"""


def render_pdf(html_content: str, out_pdf: Path, verify_png: Path | None = None) -> int:
    chrome = find_chrome()
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    tmp_html = out_pdf.with_suffix(".render.tmp.html")
    tmp_html.write_text(html_content, encoding="utf-8")
    try:
        cmd = [
            chrome,
            "--headless=new",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={out_pdf.resolve()}",
            f"file://{tmp_html.resolve()}",
        ]
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode != 0 or not out_pdf.exists():
            raise RuntimeError(f"Chrome PDF rendering failed: {res.stderr}")
    finally:
        if tmp_html.exists():
            tmp_html.unlink()

    page_count = -1
    try:
        import pymupdf

        doc = pymupdf.open(str(out_pdf))
        page_count = len(doc)
        if verify_png:
            verify_png.parent.mkdir(parents=True, exist_ok=True)
            doc[0].get_pixmap(dpi=160).save(str(verify_png))
    except ImportError:
        pass
    return page_count


def main():
    parser = argparse.ArgumentParser(description="Render formal Commercial Quotation PDF from JSON.")
    parser.add_argument("input_json", help="Path to structured quotation JSON")
    parser.add_argument("--out-pdf", required=True, help="Output PDF path")
    parser.add_argument("--profile", default="", help="Company profile JSON (defaults to local_assets/company_profile.json if present)")
    parser.add_argument("--stamp", default="", help="Company transparent PNG seal (defaults to local_assets/company_stamp.png if present)")
    parser.add_argument("--no-stamp", action="store_true", help="Omit company seal even if local default exists")
    parser.add_argument("--verify-png", default="", help="Optional PNG path to render page 1 for visual verification")
    args = parser.parse_args()

    data = json.loads(Path(args.input_json).read_text(encoding="utf-8"))

    profile_p = Path(args.profile) if args.profile else (DEFAULT_LOCAL_PROFILE if DEFAULT_LOCAL_PROFILE.exists() else None)
    data = merge_company_profile(data, profile_p)

    stamp_p = None
    if not args.no_stamp:
        if args.stamp:
            stamp_p = Path(args.stamp)
        elif DEFAULT_LOCAL_STAMP.exists():
            stamp_p = DEFAULT_LOCAL_STAMP

    html_str = build_html(data, stamp_p)
    pages = render_pdf(html_str, Path(args.out_pdf), Path(args.verify_png) if args.verify_png else None)
    size_kb = Path(args.out_pdf).stat().st_size / 1024
    print(f"Generated PDF: {args.out_pdf} ({size_kb:.1f} KB, pages={pages})")
    if args.verify_png:
        print(f"Verification PNG: {args.verify_png}")


if __name__ == "__main__":
    main()
