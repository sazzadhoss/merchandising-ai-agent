#!/usr/bin/env python3
"""Build Nov'26 Buy CAD Booking Consumption forms (.xlsm) from TP BOM + Nov buy file.
Layout replicates the Oct'26 CAD forms (HR_F27 / EC4_F27 templates)."""
import json, re, copy
from datetime import datetime
from collections import defaultdict, OrderedDict
import openpyxl
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = '/home/hatch/workspace/booking-project/order-files/nov26-buy'
TP_TXT = BASE + '/TNF_NOV_BUY_21_Styles.txt'
BUY = BASE + '/TNF_F27_NOV_Buy_File.xlsx'
OUTDIR = BASE + '/cad-nov26-done'
HR_TPL = BASE + '/cad-oct/HR_F27.xlsm'
EC_TPL = BASE + '/cad-oct/EC4_F27.xlsm'
DATE = datetime(2026, 11, 13)

WIDTH_MAP = {'MZWJ':'58"', 'LRBQ':'60"', 'LGNW':'60"', 'M6ZI':'51"', 'MQ9N':'55"', 'TYO3':'90cm',
             'M0M1':'39"', 'KUSK':'56"', 'MM9W':'53"', 'N7MA':'60"', 'M8TI':'60"', 'LGNT':'60"',
             'N7ME':'60"', 'N7MD':'60"', 'MHJR':'57"', 'MBYQ':'57"', 'N7KJ':'59"', 'MUBQ':'55"',
             'M9IH':'56"', 'KTEK':'58"', 'LXET':'58"', 'M28S':'58"', 'TGP2':'58"'}

# placement overrides where the TP column text is polluted (verified from the TP text)
PLACE_OVERRIDES = {('A8PHF','MRAI'): 'SHELL B', ('A8PHF','MHJR'): 'BAFFLE', ('A8PHY','MHJR'): 'BAFFLE'}

COLOUR_JUNK = ['JK3','21L','173','RHI','GJ6','NMF','GM7','2MB','KX7','WUO','CNT','098','09I','09C','CPW','4H0','98H','A49','2GN','BJJ','0PD','0KA','LK5','64M','N7J','8K2',
 'TNF','BLACK','WHITE','GREY','GRAY','GREEN','BLUE','BROWN','TAUPE','KHAKI','STONE','EARTH','ORANGE','RED','STEEL','NAVY','SUMMIT','MARBLE','CONCRETE','SMOKEY','UTILITY','ANTHRACITE','GRANITE','FROST','INDIGO','SHADY','BAY','LEAF','DARK','CHESTNUT','SUMAC','CLAY','REFLECTIVE','CAMO','PRINT','DIGITAL','ELEVATION','NORSE','NEW','SMALL','COLOUR','COLOR']
COMP_FIX = {'M9IH': '100% Recycled Polyester'}

tp_lines = open(TP_TXT, 'r', errors='replace').readlines()
parsed = json.load(open(BASE + '/tp_bom_parsed.json'))

# ---------- buy file aggregation ----------
wb_buy = openpyxl.load_workbook(BUY, data_only=True)
ws_buy = wb_buy['BUY FILE']
# cols: 14 STYLE#, 15 STYLE COLOR, 18 LONGTEXT, 19 SIZE1, 20 SIZE2, 21 TOTAL QTY
agg = {}   # style -> {'qty': int, 'colours': [code,...], 'longtext': {code: name}, 'sizes': {code: {length: {size: qty}}}}
for r in range(2, ws_buy.max_row + 1):
    st = ws_buy.cell(r, 14).value
    if not st: continue
    st = st.replace('NF0', '')
    sc = ws_buy.cell(r, 15).value
    code = sc.replace('NF0' + st, '')
    lt = (ws_buy.cell(r, 18).value or '').strip()
    s1 = str(ws_buy.cell(r, 19).value)
    s2 = ws_buy.cell(r, 20).value or ''
    q = ws_buy.cell(r, 21).value or 0
    d = agg.setdefault(st, {'qty': 0, 'colours': [], 'longtext': {}, 'sizes': defaultdict(lambda: defaultdict(dict))})
    d['qty'] += q
    if code not in d['colours']:
        d['colours'].append(code)
        d['longtext'][code] = lt
    else:
        # keep the longtext of the largest-qty region (EMEA usually); keep first if tie
        pass
    cur = d['sizes'][code][s2].get(s1, 0)
    d['sizes'][code][s2][s1] = cur + q

SIZE_ORDER_LETTER = ['00S','00M','00L','0XL','XS','S','M','L','XL','XXL']
def size_sort_key(s):
    if s in SIZE_ORDER_LETTER: return (0, SIZE_ORDER_LETTER.index(s))
    try: return (1, float(s))
    except ValueError: return (2, s)

def lxet_placement(line_no):
    """Placement text for an LXET entry from the TP text (code line col 88+)."""
    for j in range(line_no, min(line_no + 3, len(tp_lines))):
        t = tp_lines[j]
        if len(t) > 88:
            seg = re.sub(r'\s+', ' ', t[88:].strip())
            seg = re.sub(r'(White - 100|TNF Black|TNF White).*', '', seg).strip()
            if seg and seg not in ('-',):
                return seg
    return ''

def short_place(pl):
    """First two comma parts of a placement, title-cased, CF kept uppercase."""
    parts = [p.strip() for p in pl.split(',') if p.strip()]
    out = []
    for p in parts[:2]:
        t = p.title()
        t = t.replace('Cf ', 'CF ').replace('Cf', 'CF')
        out.append(t)
    return ', '.join(out)

def clean_zplace(z):
    if not z: return ''
    z = re.sub(r'\b\d+\.?\d*\s*(ea|yd|m)\b', '', z)
    z = re.sub(r'\$\d.*$', '', z)
    # strip colour codes / colour words (replace, do not truncate - (Nx) groups may follow them)
    for tok in COLOUR_JUNK:
        z = re.sub(r'\b' + re.escape(tok) + r'\b', ' ', z, flags=re.I)
    z = re.sub(r'\b\d\b', ' ', z)  # stray single digits, e.g. 'pockets 0 (2x)'
    z = re.sub(r'\s+', ' ', z).strip(' ,')
    return z

def zipper_rows(style):
    """Return list of (code, description, count_str) for the style."""
    ents = [e for e in parsed[style]['entries'] if e['cat'] == 'Zipper' and e['set'] == 'A']
    rows = []
    for e in ents:
        code = e['code']
        qty = e['qty']
        zp = clean_zplace(e.get('zplace', ''))
        # split (Nx) placements
        splits = re.findall(r'(.+?)\s*\((\d+)x\)', zp)
        if splits and sum(int(n) for _, n in splits) == round(qty):
            for desc, n in splits:
                desc = desc.strip(' ,')
                rows.append((code, desc, int(n)))
        elif 'rwr' in zp.lower() and 'hand pocket' in zp.lower() and round(qty) == 3:
            # A8PUY KMWP/MBFT: placement lists two pocket types, total 3 -> 1 RWR leg + 2 hand
            rows.append((code, 'RWR Leg Pocket', 1))
            rows.append((code, 'Hand pockets', 2))
        else:
            # single description
            desc = zp
            if not desc:
                desc = {'LX79': 'CF', 'L3FD': 'Hand Pocket', 'KOMP': 'Fly', 'MA9Z': 'CF', 'MTL9': 'CF'}.get(code, '')
            if not desc:
                desc = e.get('place', '') or 'Zipper'
            n = int(round(qty))
            rows.append((code, desc, n))
    # description -> "X Zipper" form (Oct style)
    out = []
    for code, desc, n in rows:
        d = desc.strip()
        d = re.sub(r'\s+zipper$', '', d, flags=re.I)
        d = d[0].upper() + d[1:] if d else d
        # keyword normalisation (Oct wording)
        low = d.lower()
        if 'fly' in low: d = 'FLY'
        elif 'hand' in low: d = 'Hand pocket'
        elif 'cargo' in low: d = 'Cargo leg pockets'
        elif 'back' in low: d = 'Back pockets'
        elif 'lwl' in low: d = 'LWL convertible'
        elif 'rwl' in low and 'stow' in low: d = 'RWL stow pocket'
        elif 'rwl' in low: d = 'RWL convertible'
        elif 'rwr' in low: d = 'RWR Leg Pocket'
        elif 'cf' in low and 'extension' in low: d = 'CF Zip Extension'
        elif 'cf' in low: d = 'CF'
        elif 'chest' in low: d = 'Chest'
        elif 'leg' in low: d = 'Leg pocket'
        elif 'pocket' in low or 'pkt' in low: d = 'Pocket'
        out.append((code, d + ' Zipper' if 'Zipper' not in d else d, n))
    return out

def fabric_items(style):
    """Return list of dicts {desc, width, qty} for the consumption table (single block)."""
    ents = [e for e in parsed[style]['entries']
            if e['cat'] in ('Woven','Knit','Interlining','Batting','Scrim','Padding','Polyfill','Down','Feather','Fleece','Mesh','Taffeta','Ripstop','Faille','Twill','Canvas','Poplin','Jersey','Tricot','Velour','Corduroy','Denim','Flannel','Chambray','Oxford','Seersucker','Gauze','Muslin','Satin','Crepe','Georgette','Chiffon','Organza','Voile','Lawn','Batiste','Broadcloth','Gabardine','Serge','Quilted','Quilting','Insulation','Nonwoven','Fusible')
            and e['unit'] in ('yd','m') and e['set'] == 'A']
    if any(e['qty'] > 0 for e in ents):
        ents = [e for e in ents if e['qty'] > 0]
    # combine same-code fabrics (except TYO3 which stays split)
    groups = OrderedDict()
    for e in ents:
        key = e['code'] if e['code'] != 'TYO3' else ('TYO3', len([k for k in groups if k[0] == 'TYO3']) if isinstance(groups, OrderedDict) else 0)
        if e['code'] == 'TYO3':
            # first TYO3 -> plain, second -> BLOCK
            n_tyo = sum(1 for k in groups if isinstance(k, tuple) and k[0] == 'TYO3')
            key = ('TYO3', n_tyo)
        groups.setdefault(key, []).append(e)
    items = []
    for key, es in groups.items():
        code = es[0]['code']
        qty = round(sum(e['qty'] for e in es), 3)
        width = WIDTH_MAP.get(code) or es[0]['width'] or ''  # map first (parsed width can be a stray "6\"")
        comp = COMP_FIX.get(code, es[0]['comp'])
        comp = re.sub(r',?\s*100% Polypropylene, 100% Polypropylene', '100% Polypropylene', comp)
        if code == 'TYO3':
            desc = 'INTERLINING-TYO3 (BLOCK)' if key[1] == 1 else 'INTERLINING-TYO3'
        elif code == 'M0M1':
            desc = 'INTERLINING-M0M1'
        elif code == 'KTEK':
            desc = 'Scrim-KTEK'
        elif code == 'M28S':
            desc = 'Padding 40gsm-M28S'
        elif code == 'TGP2':
            desc = 'Needle Punch-TGP2'
        elif code == 'LXET':
            if len(es) == 1:
                pl = short_place(lxet_placement(es[0]['line'])) or short_place(es[0].get('place', ''))
                desc = 'Padding-LXET' + (f' ({pl})' if pl else '')
            else:
                pls = [short_place(lxet_placement(e['line'])) for e in es]
                # build per-entry items instead of combining
                for e, pl in zip(es, pls):
                    items.append({'desc': 'Padding-LXET' + (f' ({pl})' if pl else ''),
                                  'width': WIDTH_MAP.get('LXET',''), 'qty': round(e['qty'],3)})
                continue
            items.append({'desc': desc, 'width': width, 'qty': qty})
            continue
        else:
            # fabric: placement(s)
            pls = []
            for e in es:
                p = PLACE_OVERRIDES.get((style, e['code']), e.get('fplace') or '')
                p = p.replace('*','').strip()
                m = re.search(r'(SHELL|LINING|INTERLINING)\s+([A-Z])', p)
                if m: pls.append(m.group(1).title() + ' ' + m.group(2))
                elif 'BAFFLE' in p.upper(): pls.append('Baffle')
                else:
                    p2 = (e.get('place') or '').replace('*','').strip()
                    m2 = re.search(r'(SHELL|LINING|INTERLINING)\s+([A-Z])', p2)
                    if m2: pls.append(m2.group(1).title() + ' ' + m2.group(2))
                    elif 'BAFFLE' in p2.upper(): pls.append('Baffle')
                    elif 'POCKET' in p2.upper(): pls.append('Pocketing')
            if not pls:
                pls = ['Lining'] if 'LINING' in (es[0].get('place','') or '').upper() else ['']
            # dedupe preserving order
            seen = []
            for p in pls:
                if p not in seen: seen.append(p)
            if len(seen) > 1:
                pl_txt = ', '.join(seen[:-1]) + ' & ' + seen[-1]
            else:
                pl_txt = seen[0]
            desc = f"{pl_txt} : ({code}) -{comp} Fabric" if pl_txt else f"({code}) -{comp} Fabric"
            desc = desc.replace(' : ', ' : ')
        items.append({'desc': desc, 'width': width, 'qty': qty})
    return items

# ---------- style helpers (copy from template) ----------
def copy_style(src_cell, dst_cell):
    if src_cell is None: return
    if src_cell.font: dst_cell.font = copy.copy(src_cell.font)
    if src_cell.border: dst_cell.border = copy.copy(src_cell.border)
    if src_cell.fill: dst_cell.fill = copy.copy(src_cell.fill)
    if src_cell.alignment: dst_cell.alignment = copy.copy(src_cell.alignment)
    if src_cell.number_format: dst_cell.number_format = src_cell.number_format
    if src_cell.protection: dst_cell.protection = copy.copy(src_cell.protection)

SILHOUETTE = {'A7X6D':'PANTS','A89HR':'Jacket','A8E1H':'PANTS','A8EC3':'PANTS','A8EC4':'PANTS',
              'A8EC5':'PANTS','A8EC6':'PANTS','A8EC9':'PANTS','A8PGC':'Hooded Jacket','A8PGU':'PANTS',
              'A8PHF':'Hooded Jacket','A8PHK':'Jacket','A8PHU':'PANTS','A8PHY':'Hooded Jacket','A8PUY':'PANTS'}

STYLES = ['A7X6D','A89HR','A8E1H','A8EC3','A8EC4','A8EC5','A8EC6','A8EC9','A8PGC','A8PGU','A8PHF','A8PHK','A8PHU','A8PHY','A8PUY']

def build(style):
    is_pants = SILHOUETTE[style] == 'PANTS'
    tpl = openpyxl.load_workbook(EC_TPL if is_pants else HR_TPL)
    tws = tpl.active
    data = agg[style]
    colours = data['colours']
    n_col = len(colours)
    items = fabric_items(style)
    zips = zipper_rows(style)
    # lengths present
    lengths = []
    for code in colours:
        for ln in data['sizes'][code]:
            if ln and ln not in lengths: lengths.append(ln)
    if is_pants:
        blocks = []
        for ln in ['LNG','REG','SHT']:
            if ln in lengths: blocks.append(ln)
        if not blocks: blocks = [None]  # blank SIZE2 (e.g. A8PHU) -> single block, like jackets
    else:
        blocks = [None]
    # size table rows
    size_rows = []  # (label, {size: qty})
    if is_pants and blocks != [None]:
        for code in colours:
            for ln in ['LNG','REG','SHT']:
                if ln in data['sizes'][code]:
                    tot = sum(data['sizes'][code][ln].values())
                    label = f"NF0{style}{code}" + ('-(LNG)' if ln=='LNG' else '(REG)' if ln=='REG' else '-(SHT)')
                    size_rows.append((label, data['sizes'][code][ln]))
    else:
        for code in colours:
            tot = sum(sum(v.values()) for v in data['sizes'][code].values())
            if tot == 0: continue
            merged = {}
            for ln, d in data['sizes'][code].items():
                for s, q in d.items(): merged[s] = merged.get(s, 0) + q
            size_rows.append((f"NF0{style}{code}", merged))
    all_sizes = sorted({s for _, d in size_rows for s in d}, key=size_sort_key)
    n_size = len(all_sizes)
    gt_col = 5 + n_size  # E=5, GT after last size col
    gt_letter = get_column_letter(gt_col)
    last_size_letter = get_column_letter(4 + n_size)

    # ---- row positions ----
    r = 28
    cons_rows = []  # (header_row, first_item_row, last_item_row, block_label)
    for bi, blk in enumerate(blocks):
        hdr = r
        first = r + 1
        last = r + len(items)
        cons_rows.append((hdr, first, last, blk))
        r = last + 1
        if bi < len(blocks) - 1:
            r += 2  # blank rows between blocks
    cons_end = r - 1
    gap = 6 if not is_pants else 1
    size_hdr = cons_end + gap + 1
    size_first = size_hdr + 1
    size_last = size_first + len(size_rows) - 1
    gt_row = size_last + 1
    z_first = gt_row + 2
    z_last = z_first + len(zips) - 1 if zips else z_first - 1
    sig_start = (z_last + 2) if zips else (gt_row + 2)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'NF0' + style
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.5; ws.page_margins.right = 0.5
    ws.page_margins.top = 0.5; ws.page_margins.bottom = 0.5
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    # column widths from template
    for col, dim in tws.column_dimensions.items():
        ws.column_dimensions[col].width = dim.width
    for c in range(12, 12 + max(0, n_size - 6) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 11
    ws.column_dimensions[gt_letter].width = 15.57
    # NET columns must each fit a 0.000 value (template HR has G=6.14 -> ### for 2nd colour)
    for cc in range(6, 6 + n_col):
        ws.column_dimensions[get_column_letter(cc)].width = 13.5
    # Oct templates print at 48% -> one page; wider forms (more size columns) scale down
    tot_w = sum((ws.column_dimensions[get_column_letter(c)].width or 8.43)
                for c in range(2, gt_col + 1))
    ws.page_setup.scale = max(25, min(48, int(48 * 166 / tot_w)))
    # row heights
    for rr in (2, 4, 7, 28):
        if tws.row_dimensions[rr].height:
            ws.row_dimensions[rr].height = tws.row_dimensions[rr].height

    def st(cell, tpl_coord, value=None):
        c = ws[cell]
        copy_style(tws[tpl_coord], c)
        if value is not None: c.value = value
        return c

    # ---------- header ----------
    st('B2', 'B2', 'DEBONAIR GROUP'); ws.merge_cells('B2:J2')
    st('B3', 'B3', 'Gorat, Sarkar Market Road, Ashulia, Dhaka'); ws.merge_cells('B3:J3')
    st('B4', 'B4', 'Booking Consumption Form'); ws.merge_cells('B4:J4')
    for row, label, val in [(7, 'Buyer', 'The North Face'),
                            (9, 'Style', 'NF0' + style),
                            (11, 'Date', DATE),
                            (13, 'Order Quantity (Pcs)', f'={gt_letter}{gt_row}'),
                            (15, 'Item', SILHOUETTE[style]),
                            (17, 'Color', ','.join(colours)),
                            (19, 'Order Sheet received Date', '=F11')]:
        st(f'D{row}', f'D{row}', label)
        st(f'E{row}', f'E{row}', ':')
        st(f'F{row}', f'F{row}', val)
        ws.merge_cells(f'F{row}:J{row}')
    st('C22', 'C22', 'Shrinkage-% as per Sample')
    st('E22', 'E22', 'L: %')
    st('G22', 'G22', 'W: %')
    st('C24', 'C24', 'Fab-Width (Cuttable): ')
    st('E24', 'E24', 'Wash:')
    st('G24', 'G24', 'N/A')
    st('C26', 'C26', 'Color')
    if n_col == 1:
        lt = data['longtext'][colours[0]]
        st('D26', 'D26', f"{colours[0]}-{lt.title()} " if lt else colours[0])
        ws.merge_cells('D26:D27')
        ws.merge_cells('E26:J27')
    # ---------- consumption table ----------
    net_first_col = 6  # F
    net_last_col = 6 + n_col - 1
    for hdr, first, last, blk in cons_rows:
        if n_col > 1:
            # NET Per Pcs label row above header
            for cc in range(net_first_col, net_last_col + 1):
                st(f'{get_column_letter(cc)}{hdr-1}', 'F27', 'NET Per Pcs' if cc == net_first_col else None)
            ws.merge_cells(f'F{hdr-1}:{get_column_letter(net_last_col)}{hdr-1}')
        if is_pants and blk:
            lbl = {'LNG': 'LONG', 'REG': 'REGULAR', 'SHT': 'SHORT'}[blk]
            c = ws[f'B{hdr}']
            copy_style(tws['B28'], c); c.value = lbl
            ws.merge_cells(f'B{hdr}:B{last}')
        st(f'C{hdr}', 'C28', 'Item No.')
        st(f'D{hdr}', 'D28', 'ITEM')
        st(f'E{hdr}', 'E28', ' Width Inchs')
        if n_col == 1:
            st(f'F{hdr}', 'F28', 'NET Per Pcs')
            st(f'G{hdr}', 'G28', 'Including  %')
            ws.merge_cells(f'G{hdr}:I{hdr}')
        else:
            for i, code in enumerate(colours):
                st(f'{get_column_letter(net_first_col+i)}{hdr}', 'F28', f'Color: {code}')
        st(f'J{hdr}', 'J28', 'TOTAL')
        for ii, it in enumerate(items):
            rr = first + ii
            st(f'C{rr}', 'C29', ii + 1)
            st(f'D{rr}', 'D29', it['desc'])
            st(f'E{rr}', 'E29', it['width'])
            if it['qty'] > 0:
                for ci, code in enumerate(colours):
                    # blank if this colour has no qty in this length block
                    if is_pants and blk:
                        tot = sum(data['sizes'][code].get(blk, {}).values())
                        if tot == 0: continue
                    c = st(f'{get_column_letter(net_first_col+ci)}{rr}', 'F29', it['qty'])
                    c.number_format = '0.000'
            st(f'J{rr}', 'J29', None)
    # ---------- size table ----------
    if is_pants:
        st(f'B{size_hdr}', 'B48', 'Style')
    st(f'C{size_hdr}', 'C43', 'Color Code')
    for si, s in enumerate(all_sizes):
        col = get_column_letter(5 + si)
        c = st(f'{col}{size_hdr}', 'E43', s)
    st(f'{gt_letter}{size_hdr}', 'K43', 'Grand Total')
    for ri, (label, d) in enumerate(size_rows):
        rr = size_first + ri
        st(f'C{rr}', 'C44', label)
        for si, s in enumerate(all_sizes):
            col = get_column_letter(5 + si)
            v = d.get(s)
            if v:
                st(f'{col}{rr}', 'E44', v)
            else:
                st(f'{col}{rr}', 'E44', 0 if sum(d.values()) > 0 else None)
        st(f'{gt_letter}{rr}', 'K44', f'=SUM(E{rr}:{last_size_letter}{rr})')
    st(f'C{gt_row}', 'C45', 'G. Total')
    for si, s in enumerate(all_sizes):
        col = get_column_letter(5 + si)
        st(f'{col}{gt_row}', 'E45', f'=SUM({col}{size_first}:{col}{size_last})')
    st(f'{gt_letter}{gt_row}', 'K45', f'=SUM({gt_letter}{size_first}:{gt_letter}{size_last})')
    # ---------- zippers ----------
    if zips:
        for zi, (code, desc, n) in enumerate(zips):
            rr = z_first + zi
            st(f'C{rr}', 'C47', f'Zipper ({code})')
            st(f'D{rr}', 'D47', f'{desc} (Please check & confirm zipper measurment for bulk)')
            st(f'{gt_letter}{rr}', 'K47', f'1X{n}')
    # ---------- signature block (copy from template) ----------
    tpl_sig_start = 50 if not is_pants else 67
    tpl_note_row = 67 if not is_pants else 84
    off = sig_start - tpl_sig_start
    for rr in range(tpl_sig_start, tpl_note_row + 1):
        for cc in range(2, 12):
            sc = tws.cell(rr, cc)
            if sc.value is not None or sc.font or sc.border.left.style or sc.border.right.style or sc.border.top.style or sc.border.bottom.style or sc.fill.patternType:
                dc = ws.cell(rr + off, cc)
                copy_style(sc, dc)
                dc.value = sc.value
    for mr in tws.merged_cells.ranges:
        if mr.min_row >= tpl_sig_start and mr.max_row <= tpl_note_row:
            ws.merge_cells(start_row=mr.min_row + off, start_column=mr.min_col,
                           end_row=mr.max_row + off, end_column=mr.max_col)
    # also copy header merges for B2:J2 etc. (already merged above); copy C26/D26 merges handled above
    fname = f"F27 NF0{style}-Nov'26_Buy-Bulk Booking Consumption.xlsm"
    fpath = f'{OUTDIR}/{fname}'
    wb.save(fpath)
    # Excel rejects a .xlsm whose workbook content-type is the plain xlsx type:
    # rewrite it to the macroEnabled type (same as the Oct templates, which also
    # carry no vbaProject part). Without this, Excel says "file format or file
    # extension is not valid".
    _fix_xlsm_content_type(fpath)
    return {'style': style, 'file': fname, 'qty': data['qty'], 'colours': colours,
            'items': len(items), 'zips': len(zips), 'size_rows': len(size_rows), 'gt_row': gt_row,
            'sig_start': sig_start, 'blocks': [b for _, _, _, b in cons_rows]}

def _fix_xlsm_content_type(fpath):
    import zipfile, shutil
    old = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
    new = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
    zin = zipfile.ZipFile(fpath)
    ct = zin.read('[Content_Types].xml').decode()
    if old not in ct:
        zin.close(); return
    tmp = fpath + '.tmp'
    zout = zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == '[Content_Types].xml':
            data = ct.replace(old, new).encode()
        zout.writestr(item, data)
    zout.close(); zin.close()
    shutil.move(tmp, fpath)

results = []
for s in STYLES:
    results.append(build(s))
    print('built', s, results[-1]['qty'], 'pcs, colours', results[-1]['colours'], 'items', results[-1]['items'], 'zips', results[-1]['zips'])
json.dump(results, open(BASE + '/cad_nov26_build_results.json', 'w'), indent=1)
print('DONE')
