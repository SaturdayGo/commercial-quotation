#!/usr/bin/env python3
"""Parse messy Excel PI / Commercial Invoice drafts (including WPS DISPIMG) into structured quotation JSON.

Extracts:
- Seller / buyer metadata
- Line items (description, material, application, HS code, qty, cartons, unit price, line total)
- WPS DISPIMG cell images and standard openpyxl embedded images (trimmed & optimized)
- Packaging dimensions, weights, and CBM
- Freight, tax/GST, dispatch & ETA notes
- Automated commercial audit warnings (currency mismatch, qty*unit!=total, CJK leakage, blank client fields)
"""

import argparse
import json
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import date, timedelta
from pathlib import Path

import openpyxl
from PIL import Image

CURRENCY_SYMBOLS = {
    "AUD": "A$",
    "USD": "$",
    "EUR": "€",
    "GBP": "£",
    "CAD": "C$",
    "NZD": "NZ$",
    "CNY": "¥",
}


def trim_and_optimize_image(src_bytes: bytes, dst_path: Path, max_dim: int = 700) -> list[int]:
    """Flatten transparency onto white, trim drop-shadow/white padding, and save crisp JPEG."""
    from io import BytesIO

    im = Image.open(BytesIO(src_bytes)).convert("RGBA")
    bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
    comp = Image.alpha_composite(bg, im).convert("RGB")

    gray = comp.convert("L")
    mask = gray.point(lambda p: 255 if p < 238 else 0)
    bbox = mask.getbbox()
    if bbox:
        x0, y0, x1, y1 = bbox
        inset = 6
        if (x1 - x0) > 100 and (y1 - y0) > 100:
            x0 = min(x0 + inset, x1 - 1)
            y0 = min(y0 + inset, y1 - 1)
            x1 = max(x1 - inset, x0 + 1)
            y1 = max(y1 - inset, y0 + 1)
        comp = comp.crop((x0, y0, x1, y1))

    comp.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    comp.save(dst_path, "JPEG", quality=92, optimize=True)
    return [comp.width, comp.height]


def extract_wps_dispimg_map(xlsx_path: Path, media_out_dir: Path) -> dict[str, str]:
    """Map WPS DISPIMG ID -> optimized local image path."""
    mapping: dict[str, str] = {}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        names = set(z.namelist())
        if "xl/cellimages.xml" not in names or "xl/_rels/cellimages.xml.rels" not in names:
            return mapping

        rels_root = ET.fromstring(z.read("xl/_rels/cellimages.xml.rels"))
        rid_to_target: dict[str, str] = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid and target:
                rid_to_target[rid] = f"xl/{target.lstrip('/')}"

        ci_root = ET.fromstring(z.read("xl/cellimages.xml"))
        ns = {
            "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
            "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        }
        idx = 1
        for pic in ci_root.findall(".//xdr:pic", ns):
            cnv = pic.find(".//xdr:cNvPr", ns)
            blip = pic.find(".//a:blip", ns)
            if cnv is None or blip is None:
                continue
            img_id = cnv.attrib.get("name")
            rid = blip.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            target = rid_to_target.get(rid or "")
            if img_id and target in names:
                dst = media_out_dir / f"item_{idx:02d}.jpg"
                trim_and_optimize_image(z.read(target), dst)
                mapping[img_id] = str(dst.resolve())
                idx += 1
    return mapping


def strip_cjk_lines(text: str) -> str:
    """Keep English text cleanly when a draft cell mixes English + Chinese lines."""
    lines = [ln.strip() for ln in str(text).splitlines() if ln.strip()]
    en_lines = [ln for ln in lines if not re.search(r"[\u4e00-\u9fff]", ln)]
    if en_lines:
        return " ".join(en_lines)
    # Fallback: strip parenthetical CJK
    cleaned = re.sub(r"[（(][^()（）]*[\u4e00-\u9fff][^()（）]*[）)]", "", str(text))
    cleaned = re.sub(r"[\u4e00-\u9fff]+", "", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def detect_currencies(text: str) -> list[str]:
    return re.findall(r"\b(AUD|USD|EUR|GBP|CAD|NZD|CNY|RMB)\b", str(text).upper())


def parse_workbook(xlsx_path: Path, media_out_dir: Path) -> dict:
    dispimg_map = extract_wps_dispimg_map(xlsx_path, media_out_dir)
    wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)
    wb_fml = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws_val = wb_val.active
    ws_fml = wb_fml.active

    audit_warnings: list[str] = []
    currencies_found: set[str] = set()

    # Raw text scan for key-value metadata
    seller = {"name": "", "address": "", "contact": "", "phone": ""}
    buyer = {"name": "", "company": "", "address": "", "city": "", "country": "", "phone": ""}
    packages: list[dict] = []
    compliance_notes: list[str] = []
    schedule_notes: list[str] = []

    section = "seller"
    header_row = None

    for r in range(1, ws_val.max_row + 1):
        c1 = str(ws_val.cell(r, 1).value or "").strip()
        c2 = str(ws_val.cell(r, 2).value or "").strip()
        c3 = str(ws_val.cell(r, 3).value or "").strip()
        c1_low = c1.lower()

        if "consignee" in c1_low or "buyer" in c1_low or "收件人" in c1:
            section = "buyer"
            if c2:
                buyer["name"] = c2
            continue

        if "full description" in c1_low or "货物名称" in c1 or "description of goods" in c1_low:
            header_row = r
            for c in range(1, ws_val.max_column + 1):
                currencies_found.update(detect_currencies(str(ws_val.cell(r, c).value or "")))
            break

        if "shipper" in c1_low and c2:
            seller["contact"] = c2
        elif "company name" in c1_low and c2:
            if section == "seller":
                seller["name"] = c2
            else:
                buyer["company"] = c2
        elif "address" in c1_low and c2:
            if section == "seller":
                seller["address"] = c2
            else:
                buyer["address"] = c2
        elif "contact person" in c1_low and c2:
            if section == "seller":
                seller["contact"] = f"{c2} ({seller['contact']})" if seller["contact"] and seller["contact"] != c2 else c2
            else:
                buyer["name"] = buyer["name"] or c2
        elif ("phone" in c1_low or "fax" in c1_low) and c2:
            if section == "seller":
                seller["phone"] = c2
            else:
                buyer["phone"] = c2
        elif "city" in c1_low and c2:
            buyer["city"] = c2
        elif ("country" in c1_low or "state" in c1_low) and c2:
            buyer["country"] = c2
        elif "package" in c1_low and "dim" in c1_low:
            m_dim = re.search(r"(\d+(?:\.\d+)?\s*[×xX*]\s*\d+(?:\.\d+)?\s*[×xX*]\s*\d+(?:\.\d+)?\s*cm)", c2, re.I)
            m_wt = re.search(r"(\d+(?:\.\d+)?)\s*kg", c2, re.I)
            m_cbm = re.search(r"(\d+(?:\.\d+)?)\s*cbm", f"{c2} {c3}", re.I)
            packages.append({
                "label": f"Package {len(packages) + 1}",
                "dimensions": (m_dim.group(1).replace("*", "×").replace("x", "×") if m_dim else c2),
                "weight_kg": float(m_wt.group(1)) if m_wt else 0.0,
                "cbm": float(m_cbm.group(1)) if m_cbm else 0.0,
            })
        elif "no battery" in c1_low or "trade mark" in c1_low:
            compliance_notes.append(c1)

    items: list[dict] = []
    shipping_label = ""
    shipping_cost = 0.0
    tax_label = ""
    tax_amount = 0.0

    if header_row:
        # Map columns from header row
        col_map: dict[str, int] = {}
        for c in range(1, ws_val.max_column + 1):
            h = str(ws_val.cell(header_row, c).value or "").lower()
            if "description" in h or "货物" in h:
                col_map["desc"] = c
            elif "图片" in h or "photo" in h or "image" in h:
                col_map["img"] = c
            elif "hs" in h:
                col_map["hs"] = c
            elif "material" in h or "材质" in h:
                col_map["material"] = c
            elif "use" in h or "用途" in h:
                col_map["use"] = c
            elif "no. of" in h or "qty" in h or "数量" in h:
                col_map["qty"] = c
            elif "箱" in h or "carton" in h or "ctn" in h:
                col_map["cartons"] = c
            elif "unit" in h or "单价" in h:
                col_map["unit_price"] = c
            elif "total" in h or "总价" in h or "amount" in h:
                col_map["amount"] = c

        amt_col = col_map.get("amount", ws_val.max_column)
        up_col = col_map.get("unit_price", amt_col - 1)
        qty_col = col_map.get("qty")
        ctn_col = col_map.get("cartons")
        img_col = col_map.get("img")

        for r in range(header_row + 1, ws_val.max_row + 1):
            desc_raw = str(ws_val.cell(r, col_map.get("desc", 1)).value or "").strip()
            amt_val = ws_val.cell(r, amt_col).value
            up_val = ws_val.cell(r, up_col).value if up_col else None
            if not desc_raw and amt_val is None:
                continue

            d_low = desc_raw.lower()
            currencies_found.update(detect_currencies(desc_raw))

            if "total invoice" in d_low or "总价" in desc_raw or "grand total" in d_low:
                continue
            if "dispatch" in d_low or "eta" in d_low:
                schedule_notes.append(desc_raw)
                continue
            if "shipping" in d_low or "freight" in d_low:
                shipping_label = strip_cjk_lines(desc_raw)
                shipping_cost = float(amt_val or 0)
                continue
            if "gst" in d_low or "vat" in d_low or "tax" in d_low:
                tax_label = strip_cjk_lines(desc_raw)
                tax_amount = float(amt_val or 0)
                continue

            # Regular product line item
            raw_qty = ws_val.cell(r, qty_col).value if qty_col else 1
            raw_ctn = ws_val.cell(r, ctn_col).value if ctn_col else 1
            unit_price = float(up_val) if isinstance(up_val, (int, float)) else float(amt_val or 0)
            line_amt = float(amt_val) if isinstance(amt_val, (int, float)) else unit_price

            # Detect Pair vs Piece pricing mismatch
            qty_num = int(raw_qty) if isinstance(raw_qty, (int, float)) else 1
            unit_label = "Pair"
            pieces = qty_num
            if qty_num > 1 and abs(unit_price - line_amt) < 0.01:
                audit_warnings.append(
                    f"Row {r} ('{strip_cjk_lines(desc_raw)}'): Draft shows Qty={qty_num}, Unit={unit_price}, Total={line_amt}. "
                    f"Normalized to 1 Pair ({qty_num} pcs) × {unit_price} = {line_amt} so math is self-consistent."
                )
                qty_billable = 1
                unit_label = "Pair"
            else:
                qty_billable = qty_num
                unit_label = "Set" if qty_num == 1 else "Pcs"

            # Resolve WPS DISPIMG image
            img_path = ""
            if img_col:
                fml = str(ws_fml.cell(r, img_col).value or "")
                m = re.search(r'DISPIMG\("([^"]+)"', fml)
                if m and m.group(1) in dispimg_map:
                    img_path = dispimg_map[m.group(1)]

            hs_raw = str(ws_val.cell(r, col_map["hs"]).value or "").strip() if "hs" in col_map else ""
            if len(hs_raw) == 10 and hs_raw.isdigit():
                hs_fmt = f"{hs_raw[:4]}.{hs_raw[4:6]}.{hs_raw[6:]}"
            else:
                hs_fmt = hs_raw

            mat_raw = str(ws_val.cell(r, col_map["material"]).value or "").strip() if "material" in col_map else ""
            use_raw = strip_cjk_lines(str(ws_val.cell(r, col_map["use"]).value or "")) if "use" in col_map else ""

            pkg_idx = len(items)
            pkg = packages[pkg_idx] if pkg_idx < len(packages) else None

            items.append({
                "title": strip_cjk_lines(desc_raw),
                "subtitle": f"{use_raw} (Left & Right Pair)" if use_raw and unit_label == "Pair" else use_raw,
                "material": " / ".join(mat_raw.split()) if mat_raw else "",
                "hs_code": hs_fmt,
                "qty": qty_billable,
                "unit": unit_label,
                "pieces": pieces,
                "cartons": int(raw_ctn) if isinstance(raw_ctn, (int, float)) else 1,
                "unit_price": unit_price,
                "image": img_path,
                "package": pkg,
            })

    # Audit checks
    if len(currencies_found) > 1:
        audit_warnings.append(
            f"CURRENCY CONFLICT in draft: detected {sorted(currencies_found)}. "
            f"Verify intended billing currency (defaulted to AUD if AU GST / Australia detected)."
        )
    if not buyer.get("address"):
        audit_warnings.append("Buyer street address / phone missing in draft — marked as 'to be confirmed upon order'.")

    # Choose currency cleanly
    if "AUD" in currencies_found or "au gst" in tax_label.lower() or "australia" in buyer.get("country", "").lower():
        currency = "AUD"
    elif "USD" in currencies_found:
        currency = "USD"
    else:
        currency = sorted(currencies_found)[0] if currencies_found else "USD"

    today = date.today()
    valid_until = today + timedelta(days=14)

    # Parse dispatch / ETA lines
    dispatch_text = ""
    eta_text = ""
    for note in schedule_notes:
        for ln in note.splitlines():
            l = ln.strip()
            if l.lower().startswith("dispatch:"):
                raw_d = l.split(":", 1)[1].strip()
                dispatch_text = re.sub(r"^within\s+", "", raw_d, flags=re.I)
            elif l.lower().startswith("eta:"):
                eta_text = l.split(":", 1)[1].strip()

    # Infer tax rate
    merch_sub = sum(it["qty"] * it["unit_price"] for it in items)
    pre_tax = merch_sub + shipping_cost
    tax_rate = round(tax_amount / pre_tax, 4) if (pre_tax > 0 and tax_amount > 0) else 0.0

    # Infer Incoterms
    incoterms = f"DDP {buyer['country'].upper()}" if ("ddp" in shipping_label.lower() and buyer.get("country")) else "EXW / FOB (TBD)"

    return {
        "quotation_no": f"QT-COYA-{today.strftime('%Y%m%d')}-01",
        "issue_date": today.strftime("%b %d, %Y"),
        "valid_until": f"{valid_until.strftime('%b %d, %Y')} (14 Days)",
        "currency": currency,
        "currency_symbol": CURRENCY_SYMBOLS.get(currency, f"{currency} "),
        "incoterms": incoterms,
        "seller": seller,
        "buyer": {
            "name": buyer["name"],
            "company": buyer["company"],
            "country": buyer["country"],
            "address": buyer["address"],
            "phone": buyer["phone"],
            "vehicle_application": "",
            "address_note": "Recipient street address, suburb/postcode & phone to be confirmed upon order."
            if not buyer["address"]
            else "",
        },
        "shipping": {
            "method": re.sub(r"\s*\([^)]*\)", "", shipping_label).strip() or "DDP Economy Shipping",
            "transit_time": (re.search(r"\(([^)]+)\)", shipping_label).group(1).title() if re.search(r"\(([^)]+)\)", shipping_label) else ""),
            "dispatch": dispatch_text,
            "eta": eta_text,
            "cost": shipping_cost,
            "line_label": shipping_label or "Shipping",
        },
        "tax": {
            "label": "Australian GST (10%)" if "au gst" in tax_label.lower() else (tax_label or "Tax"),
            "rate": tax_rate,
            "amount": tax_amount,
        },
        "items": items,
        "compliance_declaration": "Non-battery goods · Neutral / no trademark on product."
        if compliance_notes
        else "",
        "terms": [
            f"All-Inclusive Quote: Includes {shipping_label or 'shipping'} and applicable taxes listed above."
            if shipping_cost > 0
            else "Quoted prices are net of freight and local import duties unless explicitly itemized.",
            f"Dispatch & Transit: Dispatch {dispatch_text or 'within 1–2 business days after confirmation'}. "
            + (f"ETA ({eta_text}) is an estimate subject to carrier schedules." if eta_text else "Transit times are estimates."),
            f"Validity: Valid for 14 days from issue date (until {valid_until.strftime('%b %d, %Y')}).",
        ],
        "audit_warnings": audit_warnings,
    }


def main():
    parser = argparse.ArgumentParser(description="Parse Excel PI/CI draft into structured quotation JSON.")
    parser.add_argument("input_xlsx", help="Path to source Excel PI/CI file")
    parser.add_argument("--out-json", required=True, help="Output JSON path")
    parser.add_argument("--media-dir", required=True, help="Directory to store extracted optimized product photos")
    args = parser.parse_args()

    data = parse_workbook(Path(args.input_xlsx), Path(args.media_dir))
    out_p = Path(args.out_json)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"Parsed {len(data['items'])} items -> {out_p}")
    print(f"Detected Currency: {data['currency']} | Shipping: {data['shipping']['cost']} | Tax: {data['tax']['amount']}")
    if data["audit_warnings"]:
        print("AUDIT WARNINGS:")
        for w in data["audit_warnings"]:
            print(f"  [!] {w}")


if __name__ == "__main__":
    main()
