import re, json
path = '/home/hatch/workspace/booking-project/order-files/nov26-buy/TNF_NOV_BUY_21_Styles.txt'
with open(path, 'r', errors='replace') as f:
    lines = f.readlines()

STYLES = [('A8E1H',7,1077),('A8EC9',1078,2076),('A8EC3',2077,3258),('A8EC4',3259,4342),('A8EC6',4343,5414),('A8EC5',5415,6577),('A8HZX',6578,7583),('A8KT1',7584,8644),('A8MG0',9647,10662),('A8MHU',10663,11919),('A8MYU',11920,13406),('A8PGC',13407,15238),('A8PGU',15239,17386),('A8PHF',17387,19015),('A8PHK',19016,20354),('A8PHU',20355,21526),('A8PHY',21527,22919),('A8PUY',22920,24951),('A7X6D',24952,26036),('A89HR',26037,27241)]
NOV15 = ['A7X6D','A89HR','A8E1H','A8EC3','A8EC4','A8EC5','A8EC6','A8EC9','A8PGC','A8PGU','A8PHF','A8PHK','A8PHU','A8PHY','A8PUY']
FABRIC_CATS = {'Woven','Knit','Interlining','Batting','Scrim','Padding','Polyfill','Down','Feather','Fleece','Mesh','Taffeta','Ripstop','Faille','Twill','Canvas','Poplin','Jersey','Tricot','Velour','Corduroy','Denim','Flannel','Chambray','Oxford','Seersucker','Gauze','Muslin','Satin','Crepe','Georgette','Chiffon','Organza','Voile','Lawn','Batiste','Broadcloth','Gabardine','Serge','Quilted','Quilting','Insulation','Nonwoven','Fusible'}
FIBERS = ['Polyester','Nylon','Elastane','Cotton','Viscose','Polypropylene','Polyurethane','Spandex','Acrylic','Wool','Silk','Rayon','Modal','Lyocell','Polyamide','Olefin','Aramid','Carbon','Glass','Hemp','Linen','Jute','Ramie','Sisal','Kapok','Cashmere','Mohair','Alpaca','Angora','Camel','Yak','Bamboo','Tencel','Sorona','Down','Feather','Thermolite','Poly']
CODE_RE = re.compile(r'^([A-Z][A-Z0-9]{3})(?:\s{10,}|$)')
PLACE_KW = ['SHELL','LINING','INTERLINING','WAISTBAND','POCKET','HOOD','BODY','SLEEVE','FRONT','BACK','CHIN GUARD','HEM','COLLAR','CUFF','YOKE','PLACKET','FACING','RIB','BATTING','SCRIM','PADDING','INNER','OUTER','UNDER','FLY','LEG','CARGO','CENTER','CHEST','CONVERTIBLE','STOW','BOTTOM','TOP','SIDE','NECK','SHOULDER','ARM','WRIST','ANKLE']

def extract_width(i, bom_start, b):
    for j in range(max(bom_start, i-5), min(i+7, b)):
        m = re.search(r'(\d+(?:\.\d+)?)\s*(?:in|cm)\b', lines[j])
        if m: return m.group(0)
        m = re.search(r'(\d+(?:\.\d+)?)\s*"', lines[j])
        if m: return m.group(1) + '"'
    for j in range(max(bom_start, i-5), min(i+7, b)):
        if 'cuttable' in lines[j]:
            for k in (j-1, j-2, j-3, j-4, j):
                if k >= bom_start:
                    pre = lines[k].split('$')[0]
                    nums = re.findall(r'(\d+(?:\.\d+)?)', pre)
                    if nums: return nums[0] + ' in'
            break
    return ''

def extract_zip_place(i, bom_start, b):
    # placement column: lines i+1..i+6, text from col 88 onward, joined; strip colour names
    parts = []
    for j in range(max(bom_start, i-1), min(i+7, b)):
        t = lines[j]
        if len(t) > 88:
            seg = t[88:].strip()
            # drop colour-name tokens and dashes
            seg = re.sub(r'(TNF Black|New Taupe|Anthracite|Granite|Bay Leaf|Dark Chestnut|Dark Sumac|TNF Camo|Marble Grey|Smokey Blue|Summit Navy|Concrete|Utility Brown|Frost Grey|Indigo Stone|Shady Blue|Clay Taupe|Stone Slab|TNF Black-Grey|Reflective)\s*(-\s*[A-Z0-9]{2,4})?', '', seg)
            seg = seg.replace('-', ' ').strip()
            if seg: parts.append(seg)
    txt = re.sub(r'\s+', ' ', ' '.join(parts)).strip()
    # remove leading ZIPPER n / qty tokens
    txt = re.sub(r'^(ZIPPER\s*\d*\s*|Zipper\s*)', '', txt, flags=re.I)
    txt = re.sub(r'\b\d+\.?\d*\s*(ea|yd|m)\b', '', txt)
    txt = re.sub(r'\$\d.*$', '', txt)
    return re.sub(r'\s+', ' ', txt).strip(' ,')

def parse_style(name, a, b):
    bom_start = None
    for i in range(a-1, b):
        if 'BILL OF MATERIALS' in lines[i]:
            bom_start = i; break
    if bom_start is None: return {'style': name, 'entries': []}
    entries = []; cur_set = 'A'
    i = bom_start
    while i < b:
        ln = lines[i]
        m = re.search(r'\(SET ([A-Z]):', ln)
        if m: cur_set = m.group(1)
        if '$' in ln:
            after = ln.split('$', 1)[1]
            nums = re.findall(r'(\d+(?:\.\d+)?)\s*(yd|m|ea|pair|set|pcs?)?', after)
            if len(nums) >= 2:
                qty, unit = nums[-1]
                code = None
                for j in list(range(i+1, min(i+13, b))) + list(range(i-1, max(bom_start, i-6), -1)):
                    cm = CODE_RE.match(lines[j])
                    if cm:
                        code = cm.group(1); break
                cat = ''
                if i-1 >= bom_start:
                    left = re.split(r'\s{2,}', lines[i-1].strip())[0]
                    cat = left.split(' ')[0].strip('/*')
                width = extract_width(i, bom_start, b)
                place = ''
                for j in range(max(bom_start, i-3), min(i+7, b)):
                    t = lines[j]
                    for kw in PLACE_KW:
                        if kw.lower() in t.lower():
                            idx = t.lower().find(kw.lower())
                            place = re.sub(r'\s+', ' ', t[max(0,idx):idx+len(kw)+16].strip())
                            break
                    if place: break
                place = place.replace('ERLINING', 'INTERLINING')
                wlines = [lines[j] for j in range(max(bom_start, i-5), min(i+7, b))]
                pidx = i - max(bom_start, i-5)  # price line index inside wlines
                fwd = ' '.join(wlines[pidx:])
                pcts = re.findall(r'(\d+(?:\.\d+)?)\s*%', fwd)
                fibs = re.findall(r'\b(Polyester|Nylon|Elastane|Cotton|Viscose|Polypropylene|Polyurethane|Spandex|Acrylic|Wool|Silk|Rayon|Modal|Lyocell|Polyamide|Down|Feather)\b', fwd, re.I)
                comp = ', '.join(f'{p}% {f}' for p, f in zip(pcts, fibs))
                zplace = extract_zip_place(i, bom_start, b) if cat == 'Zipper' else ''
                fplace = ''
                if cat in FABRIC_CATS and i-1 >= bom_start:
                    seg = lines[i-1][88:].strip() if len(lines[i-1]) > 88 else ''
                    seg = re.sub(r'\s+', ' ', seg)
                    seg = re.sub(r'^(SHELL|LINING|INTERLINING)\s+([A-Z])(\*\*|\s).*', r'\1 \2', seg)
                    if re.match(r'^(SHELL|LINING|INTERLINING)\s+[A-Z]$', seg):
                        fplace = seg
                    elif seg.startswith('POCKET'):
                        fplace = 'POCKETING'
                    elif 'POLYFILL' in seg or 'INSULATION' in seg:
                        fplace = seg.split(' ')[0]
                entries.append({'line': i+1, 'set': cur_set, 'cat': cat, 'code': code, 'qty': float(qty), 'unit': unit, 'width': width, 'place': place, 'zplace': zplace, 'fplace': fplace, 'comp': comp})
        i += 1
    return {'style': name, 'entries': entries}

out = {}
for name, a, b in STYLES:
    if name in NOV15:
        out[name] = parse_style(name, a, b)
json.dump(out, open('/home/hatch/workspace/booking-project/order-files/nov26-buy/tp_bom_parsed.json','w'), indent=1)
for name in NOV15:
    d = out[name]
    fab = [e for e in d['entries'] if e['cat'] in FABRIC_CATS and e['unit'] in ('yd','m') and e['set'] == 'A']
    if any(e['qty'] > 0 for e in fab):
        fab = [e for e in fab if e['qty'] > 0]
    zips = [e for e in d['entries'] if e['cat'] == 'Zipper' and e['set'] == 'A']
    print('='*95)
    print(name, '| fabric:', len(fab), '| zippers:', len(zips))
    for e in fab:
        print(f"  FAB {e['code']} [{e['cat']}] {e['qty']} {e['unit']} w={e['width']} | {e['place']} | {e['comp']}")
    for e in zips:
        print(f"  ZIP {e['code']} {e['qty']} {e['unit']} | zplace={e['zplace']!r}")
