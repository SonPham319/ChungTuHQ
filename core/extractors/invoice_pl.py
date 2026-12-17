"""
Commercial Invoice and Packing List PDF extractors.
"""
import re
from collections import defaultdict
import pdfplumber

from data import get_country_iso


def _clean_address_lines(raw_text):
    """Split block text and strip trailing Contact/Tel/Fax/Attn/Email lines."""
    if not raw_text:
        return []
    lines = []
    for line in str(raw_text).splitlines():
        s = line.strip()
        if not s:
            continue
        sl = s.lower()
        if sl.startswith(('att:', 'attn:', 'tel:', 'fax:', 'mail:', 'email:', 'contact:')):
            continue
        if '@' in s and ' ' not in s:
            continue
        lines.append(s)
    return lines


def parse_invoice_pdf(filepath):
    """
    Parses an Invoice PDF file to extract:
      - importer_name (from INVOICE TO)
      - importer_address (from INVOICE TO)
      - ship_to_address (from SHIP TO ADDRESS)
      - ship_to_country
      - ship_to_iso (2-letter ISO code from SHIP TO ADDRESS)
    """
    info = {
        'importer_name': '',
        'importer_address': '',
        'ship_to_address': '',
        'ship_to_country': '',
        'ship_to_iso': ''
    }

    invoice_to_raw = ''
    ship_to_raw = ''

    with pdfplumber.open(filepath) as pdf:
        page = pdf.pages[0]
        tables = page.extract_tables() or []
        for idx, tbl in enumerate(tables):
            flat = ' '.join(str(c or '') for row in tbl for c in row).upper()
            if 'INVOICE TO' in flat and 'SHIP TO' in flat and idx + 1 < len(tables):
                next_tbl = tables[idx + 1]
                if next_tbl and len(next_tbl[0]) >= 2:
                    invoice_to_raw = next_tbl[0][0] or ''
                    ship_to_raw = next_tbl[0][1] or ''
                    break

        if not invoice_to_raw and len(tables) >= 2 and tables[1] and len(tables[1][0]) >= 2:
            invoice_to_raw = tables[1][0][0] or ''
            ship_to_raw = tables[1][0][1] or ''

    # Parse INVOICE TO
    inv_lines = _clean_address_lines(invoice_to_raw)
    if inv_lines:
        name = inv_lines[0]
        addr_start_idx = 1
        if len(inv_lines) >= 2:
            second = inv_lines[1]
            sec_l = second.lower()
            if (second.startswith('(') or
                (len(second) <= 25 and any(k in sec_l for k in ('ltd', 'limited', 'inc', 'gmbh', 'llc', 'sdn bhd', 'jsc', 'co.')))):
                name = f"{name} {second}"
                addr_start_idx = 2
        info['importer_name'] = name.strip()
        info['importer_address'] = ' '.join(inv_lines[addr_start_idx:]).strip()

    # Parse SHIP TO ADDRESS & ISO code
    ship_lines = _clean_address_lines(ship_to_raw)
    info['ship_to_address'] = ' '.join(ship_lines).strip()
    for line in reversed(ship_lines):
        iso = get_country_iso(line)
        if iso:
            info['ship_to_country'] = line
            info['ship_to_iso'] = iso
            break
        tokens = [t.strip(',. ') for t in re.split(r'[,\s]+', line) if t.strip(',. ')]
        if tokens:
            iso_tok = get_country_iso(tokens[-1])
            if iso_tok:
                info['ship_to_country'] = tokens[-1]
                info['ship_to_iso'] = iso_tok
                break

    return info


def _reconstruct_page_lines(page):
    """Group page characters by vertical y coordinate to handle rotated/tightly-spaced tables."""
    rows = defaultdict(list)
    for c in page.chars:
        rows[round(c['top'] / 6.0) * 6].append(c)
    lines = []
    for y in sorted(rows.keys()):
        chars = sorted(rows[y], key=lambda c: c['x0'])
        lines.append(''.join(c['text'] for c in chars))
    return lines


def parse_packing_list_pdf(filepath):
    """
    Parses a Packing List PDF file to calculate total volume in m3 (mtq):
      volume = sum(cartons_count * L * W * H) / 1_000_000
    Supports both pallet dimensions and carton dimensions.
    """
    info = {
        'total_volume_m3': 0.0,
        'dimensions_detail': []
    }

    all_lines = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            txt = page.extract_text() or ''
            all_lines.extend(txt.splitlines())
            all_lines.extend(_reconstruct_page_lines(page))

    seen_text = '\n'.join(all_lines)

    # 1. Carton DIMs pattern: "1 Cartons @ DIMs: 24cm*18cm*17cm"
    carton_matches = re.findall(
        r'(\d+)\s*Cartons?\s*@\s*DIMs?\s*:\s*(\d+(?:\.\d+)?)\s*(?:cm)?\s*\*\s*(\d+(?:\.\d+)?)\s*(?:cm)?\s*\*\s*(\d+(?:\.\d+)?)\s*(?:cm)?',
        seen_text,
        re.IGNORECASE
    )
    if carton_matches:
        with pdfplumber.open(filepath) as pdf:
            plain_text = '\n'.join((p.extract_text() or '') for p in pdf.pages)
        plain_matches = re.findall(
            r'(\d+)\s*Cartons?\s*@\s*DIMs?\s*:\s*(\d+(?:\.\d+)?)\s*(?:cm)?\s*\*\s*(\d+(?:\.\d+)?)\s*(?:cm)?\s*\*\s*(\d+(?:\.\d+)?)\s*(?:cm)?',
            plain_text,
            re.IGNORECASE
        )
        matches_to_use = plain_matches if plain_matches else carton_matches
        total_cm3 = 0.0
        for cnt_s, l_s, w_s, h_s in matches_to_use:
            cnt, l, w, h = int(cnt_s), float(l_s), float(w_s), float(h_s)
            total_cm3 += cnt * l * w * h
            info['dimensions_detail'].append(f"{cnt}x({l:g}*{w:g}*{h:g}cm)")
        info['total_volume_m3'] = round(total_cm3 / 1_000_000.0, 2)
        return info

    # 2. Pallet dimensions ("Dims (include pallet)" or "Dims (w / pallet)" / "Dims (w/pallet)")
    pallet_header_re = re.compile(r'(?:include\s*pallet|dims?\s*\([^)]*pallet)', re.IGNORECASE)
    pallet_dim_re = re.compile(r'kgs\s*(\d+(?:\.\d+)?)\s*\*\s*(\d+(?:\.\d+)?)\s*\*\s*(\d+(?:\.\d+)?)\s*cm', re.IGNORECASE)
    pallet_vols = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            # Try char-reconstructed lines first (handles rotated/tightly-spaced tables),
            # then fall back to plain extracted lines if no pallet dims were found.
            candidate_line_sets = [_reconstruct_page_lines(page), (page.extract_text() or '').splitlines()]
            for lines in candidate_line_sets:
                if not any(pallet_header_re.search(ln) for ln in lines):
                    continue
                found_on_page = []
                in_pallet_section = False
                for ln in lines:
                    if pallet_header_re.search(ln):
                        in_pallet_section = True
                        continue
                    if in_pallet_section:
                        ln_low = ln.lower()
                        if 'total plt' in ln_low or 'total pallet' in ln_low or 'total carton' in ln_low:
                            break
                        m_pal = pallet_dim_re.search(ln)
                        if m_pal:
                            l, w, h = float(m_pal.group(1)), float(m_pal.group(2)), float(m_pal.group(3))
                            found_on_page.append((l, w, h))
                if found_on_page:
                    for l, w, h in found_on_page:
                        pallet_vols.append(l * w * h)
                        info['dimensions_detail'].append(f"Pallet({l:g}*{w:g}*{h:g}cm)")
                    break

    if pallet_vols:
        info['total_volume_m3'] = round(sum(pallet_vols) / 1_000_000.0, 2)

    return info
