# -*- coding: utf-8 -*-
"""
PI PRICE EXTRACTOR — 05_PIs folder e PI (PDF/Excel) rakhle auto price ber kore
prices_draft.xlsx banay (prices.xlsx er format e). Tarpor run_buy.py chalay.

Kivabe:
  1. PI file gulo 05_PIs/ folder e rakho (PDF ba Excel)
  2. python extract_pi_prices.py
  3. Output/prices_draft.xlsx khule check koro (Code, Price, Payment)
  4. Thik thakle 04_Prices/prices.xlsx hishebe use koro / merge koro

Note: Proti supplier er PI format alada — tai draft ta ekbar check kora MUST.
      Ja extract holo na, Review sheet e list thakbe.
"""
import os, re, sys, glob, subprocess
from openpyxl import Workbook, load_workbook

BASE = os.path.dirname(os.path.abspath(__file__))
D_PI = os.path.join(BASE, "05_PIs")
D_OUT = os.path.join(BASE, "Output")
os.makedirs(D_OUT, exist_ok=True)

STYLE_RE = re.compile(r'\b(NF0)?(A[0-9][A-Z0-9]{3})\b')
CODE_RE = re.compile(r'\(?([A-Z][A-Z0-9]{3})\)')
CODE_PAREN_FIRST = re.compile(r'\(([A-Z][A-Z0-9]{3})\)')
BAD_CODES = {'HEAT', 'MADE', 'TAIW', 'DOLL', 'TERM', 'ONLY', 'BANK', 'FROM', 'WITH', 'THIS', 'THAT', 'WILL', 'MUST', 'F27R', 'REVE'}
def valid_code(c):
    if not c or c in BAD_CODES: return False
    if sum(ch.isalpha() for ch in c) >= 3: return True
    return bool(re.fullmatch(r'[A-Z]\d{2}[A-Z]', c))  # M22T-type code
CODE_BARE = re.compile(r'\b([A-Z][A-Z0-9]{3})[- ]')
NUM_RE = re.compile(r'\d[\d,]*\.\d{2,5}|\d{1,3}(?:,\d{3})+|(?<![\d.])\d{3,}(?![\d.])')
QTY_RE = re.compile(r'\b\d{1,3}(?:,\d{3})+\b|\b\d{3,}\b')

SUPPLIERS = {
    'chun wo ho': 'Chun Wo Ho',
    'paxar': 'Paxar', 'avery': 'Paxar', 'etextint': 'Etextint', 'e.textint': 'Etextint',
    'ykk': 'YKK', 'coats': 'Coats', 'cadica': 'CADICA', 'checkpoint': 'Checkpoint',
    'freudenberg': 'Freudenberg', 'huafeng': 'Huafeng', 'mitsui': 'Mitsui',
    'youngone': 'Youngone', 'universal star': 'Universal Star', 'huge bamboo': 'Huge Bamboo',
    'micro-pak': 'Micro-Pak', 'micropak': 'Micro-Pak', 'bsn': 'BSN', 'prym': 'Prym',
    'wilson': 'Wilson', 'shinih': 'Shinih', 'shin han': 'Shin Han', 'toray': 'Toray',
    'sunny': 'Sunny', 'best pacific': 'Best Pacific', 'hua jin': 'Hua Jin',
    'master accessories': 'MASTER Accessories', 'm&u': 'M&U', 'utx': 'UTX', 'uts': 'UTS',
}

def fitz_layout_text(path):
    """PyMuPDF word position diye line sajay — pdftotext -layout er moto."""
    import fitz
    doc = fitz.open(path)
    pages = []
    for page in doc:
        words = page.get_text("words")
        lines = {}
        for w in words:
            lines.setdefault(round(w[1] / 3), []).append(w)
        out = []
        for key in sorted(lines):
            ws = sorted(lines[key], key=lambda w: w[0])
            out.append(' '.join(w[4] for w in ws))
        pages.append('\n'.join(out))
    return '\n'.join(pages)

def pdf_text(path):
    try:
        t = subprocess.run(['pdftotext', '-layout', path, '-'],
                           capture_output=True, text=True).stdout
        if t.strip(): return t
    except FileNotFoundError:
        pass
    try:
        return fitz_layout_text(path)
    except Exception:
        return ''

def detect_supplier(text, fname):
    low = (text[:3000] + ' ' + fname).lower()
    for k, v in SUPPLIERS.items():
        if k in low: return v
    return ''

def detect_payment(text):
    low = text.lower()
    if 'l/c' in low or 'letter of credit' in low or 'lc at sight' in low or 'l/c at sight' in low:
        return 'LC'
    if 't/t' in low or 'tt' in low or 'advance payment' in low or 'telegraphic' in low:
        return 'TT'
    return 'LC'

def pick_unit_price(nums, text=''):
    """PRICE/1000 thakle unit price = sei dam / 1000."""
    if 'PRICE/1000' in text.upper().replace(' ', ''):
        vals = []
        for n in nums:
            try: vals.append(float(str(n).replace(',', '')))
            except ValueError: pass
        for i, q in enumerate(vals):
            if q < 100: continue
            for j, p in enumerate(vals):
                if i != j and 0.5 <= p < 1000:
                    for k, a in enumerate(vals):
                        if k != i and k != j and abs(a - q * p / 1000.0) / max(a, 1) < 0.03:
                            return round(p / 1000.0, 5)
    return _pick_unit_price_inner(nums)

def _pick_unit_price_inner(nums):
    """(qty, unit_price) jora khuje: qty x price onno songkhyar kachakachi hole setai unit price."""
    vals = []
    for n in nums:
        try: vals.append(float(str(n).replace(',', '')))
        except ValueError: pass
    for i, q in enumerate(vals):
        if q < 10: continue
        for j, p in enumerate(vals):
            if i != j and 0.0009 <= p < 100:
                target = q * p
                for k, a in enumerate(vals):
                    if k != i and k != j and a > 0 and abs(a - target) / a < 0.03:
                        return p
    small = [v for v in vals if 0.0009 <= v < 100]
    return small[-1] if small else None

def extract_lines(text, supplier, fname):
    """Line-by-line: style + code + qty + unit price khuje ber kore."""
    rows, pi_no = [], ''
    # Chun Wo Ho pattern: code 'Customer Ref. : M22T' line e, price onno line e
    crm = re.search(r'Customer Ref\.\s*:\s*([A-Z][A-Z0-9]{3})', text)
    if crm and valid_code(crm.group(1)):
        for line in text.splitlines():
            m = re.search(r'([\d,]+\.\d{2})\s+(YRD|MTR|PCS|KG|YDS)\s+([\d.]+)\s+([\d,]+\.\d{2})', line)
            if m:
                q = float(m.group(1).replace(',', '')); p = float(m.group(3)); a = float(m.group(4).replace(',', ''))
                if abs(q * p - a) < a * 0.02 + 0.05:
                    rows.append({'style': '', 'code': crm.group(1), 'item': 'Customer Ref ' + crm.group(1),
                                 'supplier': supplier, 'price': p, 'payment': detect_payment(text),
                                 'pi': '', 'file': fname})
                    break
    m = re.search(r'(?:Invoice No|Ref\.?|PI\s*(?:No|#)?)\s*[:#]?\s*([A-Z0-9][A-Z0-9\-/]{4,})', text)
    if m: pi_no = m.group(1)
    payment = detect_payment(text)
    cur_style = ''
    lines = text.splitlines()
    for li, line in enumerate(lines):
        # Paxar format: code+desc line, tarporer line e qty ... price ... value
        pm = re.match(r'\s*([A-Z][A-Z0-9]{3,})\b.*', line)
        if pm and (pm.group(1).startswith('F27') or pm.group(1).startswith('F26')):
            pm = re.search(r';F\s+([A-Z0-9]{4})', line)
            # F27XXXXXXX (season+label name): purota item name hishebe rakho,
            # code khali thakbe (Review te ashbe) — style code ke item code banano jabe na
            mfull = re.match(r'\s*(F2[67][A-Z]{4,})', line)
            if mfull:
                pm = mfull
        if pm and li + 1 < len(lines):
            nxt = lines[li + 1]
            nnums = NUM_RE.findall(nxt)
            if len(nnums) >= 3:
                up = pick_unit_price(nnums, text)
                sm2 = STYLE_RE.search(line)
                raw = pm.group(1)
                code4 = '' if raw.startswith('F2') else raw[:4]
                itemname = raw if raw.startswith('F2') else re.sub(r'\s+', ' ', line).strip()[:60]
                if up and (code4 == '' or valid_code(code4)):
                    rows.append({'style': sm2.group(2) if sm2 else cur_style,
                                 'code': code4, 'item': itemname,
                                 'supplier': supplier, 'price': up, 'payment': payment,
                                 'pi': pi_no, 'file': fname})
    for line in text.splitlines():
        sm = STYLE_RE.search(line)
        if sm: cur_style = sm.group(2)
        cm = CODE_PAREN_FIRST.search(line)
        if not cm:
            for cand in re.findall(r'([A-Z][A-Z0-9]{3})', line):
                if cand in ('DEBO', 'TEXT', 'CORP', 'LOGO'): continue
                if re.match(r'[A-Z]{3}\d', cand): continue  # NFF2-type ref no skip
                cm = type('M', (), {'group': lambda self, i=1, c=cand: c})()
                break
        if not cm: cm = CODE_BARE.search(line)
        nums = NUM_RE.findall(line)
        if cm and len(nums) >= 2 and valid_code(cm.group(1)):
            unit_price = pick_unit_price(nums, text)
            if unit_price:
                desc = re.sub(r'\s+', ' ', line).strip()[:60]
                rows.append({
                    'style': cur_style, 'code': cm.group(1), 'item': desc,
                    'supplier': supplier, 'price': unit_price,
                    'payment': payment, 'pi': pi_no, 'file': fname})
    return rows

def extract_excel(path):
    rows = []
    try:
        wb = load_workbook(path, data_only=True)
    except Exception:
        return rows
    for sh in wb.sheetnames:
        for row in wb[sh].iter_rows(values_only=True):
            cells = [str(v) for v in row if v is not None]
            joined = ' '.join(cells)
            cm = CODE_RE.search(joined)
            nums = [v for v in row if isinstance(v, (int, float))]
            if cm and len(nums) >= 2:
                small = [n for n in nums if 0.0009 <= n < 100]
                if small:
                    sm = STYLE_RE.search(joined)
                    rows.append({'style': sm.group(2) if sm else '', 'code': cm.group(1),
                                 'item': joined[:60], 'supplier': '', 'price': small[0],
                                 'payment': 'LC', 'pi': '', 'file': os.path.basename(path)})
    return rows

def main():
    files = glob.glob(os.path.join(D_PI, "*.pdf")) + glob.glob(os.path.join(D_PI, "*.xls*"))
    if not files:
        sys.exit("05_PIs folder e kono PI file nai — PI gulo rekhe abar run koro")
    all_rows, review = [], []
    for path in sorted(files):
        fname = os.path.basename(path)
        if path.lower().endswith('.pdf'):
            text = pdf_text(path)
            if not text.strip():
                review.append([fname, '', 'PDF porte parini (image PDF hote pare) — manually price boshao'])
                continue
            supplier = detect_supplier(text, fname)
            rows = extract_lines(text, supplier, fname)
        else:
            supplier = ''
            rows = extract_excel(path)
        if rows:
            print(f"  {fname}: {len(rows)} price line")
            all_rows.extend(rows)
        else:
            review.append([fname, '', 'Kono price line extract hoy ni — format alada, manually check koro'])
    # dedupe: same style+code+price ekbar
    # per file, per price ekta kore row rakho (prothom code tai asol item code)
    seen, uniq = set(), []
    for r in all_rows:
        k = (r['file'], round(r['price'], 5))
        if k not in seen:
            seen.add(k); uniq.append(r)
    wb = Workbook(); ws = wb.active; ws.title = "PricesDraft"
    ws.append(["Style", "Code", "Item (PI line)", "Supplier", "Unit Price", "Payment", "Category", "Unit", "Consumption", "PI No", "Source File"])
    for r in uniq:
        ws.append([r['style'], r['code'], r['item'], r['supplier'], r['price'], r['payment'], '', 'Pcs', '', r['pi'], r['file']])
    ws_r = wb.create_sheet("Review")
    ws_r.append(["File", "Code", "Problem"])
    for r in review: ws_r.append(r)
    out = os.path.join(D_OUT, "prices_draft.xlsx")
    wb.save(out)
    print(f"\nDONE: {len(uniq)} ta price line ber holo -> Output/prices_draft.xlsx")
    print("EKHON: draft ta khule Code/Price check koro, tarpor 04_Prices/prices.xlsx te merge koro.")

if __name__ == "__main__":
    main()
