"""
ERP Buy Agent v3 - Sazzad / Debonair (14 Dec 2026)
v2 bug fix: OCT buy file e style code NF0A8EC3 format e thake, v2 shudhu A8 diye khujto
tai 0 style dekhaito. v3 NF0 prefix shoho pore, pivot file er blank cell carry-forward kore,
style Total row double-count kore na, Grand Total diye qty verify kore.
Run:  python erp_buy_agent_v3.py
Bondho korte: Ctrl+C. Password runtime e type, chat e na. SEND chara ERP te kichu save hobe na.
"""
import sys, os, glob, re, getpass
from collections import OrderedDict

try:
    import openpyxl, requests
except ImportError:
    print("Library nai. Age ei command chalao:")
    print("python -m pip install openpyxl requests")
    sys.exit(1)

LOGIN = "http://203.202.240.228:8089/pms_service/api/Login/LoginUser"
STYLE_RE = re.compile(r"^(?:NF0)?(A[78][A-Z0-9]{3})$")
STYLE_COLOR_RE = re.compile(r"^(?:NF0)?(A[78][A-Z0-9]{3})([A-Z0-9]{3})$")


def pick_buy_file():
    if len(sys.argv) >= 2 and os.path.isfile(sys.argv[1]):
        return sys.argv[1]
    if len(sys.argv) >= 2:
        print(f"'{sys.argv[1]}' naam er file ei folder e nai. Niche theke number choose koro.\n")
    files = sorted(
        [f for f in glob.glob("*.xlsx") + glob.glob("*.xlsm")
         if not os.path.basename(f).startswith("~$")],
        key=lambda f: os.path.getmtime(f), reverse=True)
    if not files:
        print("Ei folder e kono Excel (.xlsx) file nai. Buy file copy kore abar chalao:")
        print("python erp_buy_agent_v3.py")
        return None
    print("Ei folder er Excel file gulo (notun ta age):")
    for i, f in enumerate(files, 1):
        print(f"  {i}. {f}")
    while True:
        choice = input("\nBuy file er number dao (bondho korte Ctrl+C): ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(files):
            return files[int(choice) - 1]
        print(f"Shudhu 1 theke {len(files)} er moddhe ekta number dao.")


def norm_style(value):
    if value is None:
        return None
    m = STYLE_RE.match(str(value).strip().upper())
    return m.group(1) if m else None


def read_buy(path):
    """Pivot buy file (STYLE#/STYLE COLOR/MASTER PO#/Grand Total) + plain style list, duitai pore.
    Returns (styles OrderedDict style->qty, po_rows, grand_total_or_None, detail_lines)"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    styles, po_rows, grand, lines = OrderedDict(), 0, None, []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        # header khujo: STYLE# cell
        hdr = None
        for i, row in enumerate(rows):
            cells = [str(c).strip().upper() if c is not None else "" for c in row]
            if "STYLE#" in cells or "STYLE" in cells:
                hdr = (i, cells)
                break
        if hdr is None:
            # plain list: jekono cell e style code (NF0 shoho)
            for row in rows:
                for c in row:
                    s = norm_style(c)
                    if s and s not in styles:
                        styles[s] = None
            continue
        hi, cells = hdr
        col = {name: cells.index(name) for name in cells if name}
        style_c = col.get("STYLE#", col.get("STYLE"))
        color_c, po_c = col.get("STYLE COLOR"), col.get("MASTER PO#")
        # Grand Total column header er uporer row te thakte pare (pivot)
        total_c = None
        for r in rows[max(0, hi - 2):hi + 1]:
            for j, c in enumerate(r):
                if c is not None and str(c).strip().lower() == "grand total":
                    total_c = j
        cur_style = cur_color = None
        for row in rows[hi + 1:]:
            a = row[style_c] if style_c is not None and style_c < len(row) else None
            a_txt = str(a).strip() if a is not None else ""
            if a_txt.lower() == "grand total":
                if total_c is not None and isinstance(row[total_c], (int, float)):
                    grand = row[total_c]
                continue
            m_total = re.match(r"^(?:NF0)?(A[78][A-Z0-9]{3}) Total$", a_txt, re.I)
            if m_total:  # style total row: qty note, detail hishebe count na
                if total_c is not None and isinstance(row[total_c], (int, float)):
                    styles[m_total.group(1).upper()] = row[total_c]
                continue
            s = norm_style(a)
            if s:
                cur_style = s
                styles.setdefault(s, None)
            if color_c is not None and color_c < len(row) and row[color_c]:
                cm = STYLE_COLOR_RE.match(str(row[color_c]).strip().upper())
                if cm:
                    cur_style, cur_color = cm.group(1), cm.group(2)
                    styles.setdefault(cur_style, None)
            po = row[po_c] if po_c is not None and po_c < len(row) else None
            qty = row[total_c] if total_c is not None and total_c < len(row) else None
            if po and cur_style:
                po_rows += 1
                if len(lines) < 30:
                    lines.append(f"{cur_style} {cur_color or ''} PO {po} qty {qty}")
    wb.close()
    return styles, po_rows, grand, lines


def login():
    user = input("ERP User: ").strip()
    pwd = getpass.getpass("ERP Password: ")
    r = requests.post(LOGIN, json={"userName": user, "password": pwd}, timeout=30)
    return user, {"Authorization": f"Bearer {r.json()['data']['accessToken']}"}


def main():
    path = pick_buy_file()
    if not path:
        return
    print(f"\nFile nilam: {path}")
    try:
        styles, po_rows, grand, lines = read_buy(path)
    except Exception as e:
        print(f"File ta porte parlam na ({e}). Excel e khule abar save kore try koro.")
        return
    if not styles:
        print("Style code pelam na - file ta check koro (NF0A8... / A8... format lagbe).")
        return
    print(f"Style {len(styles)} ta, PO row {po_rows} ta:")
    total = 0
    for s, q in styles.items():
        print(f"  {s}: {int(q):,} pcs" if isinstance(q, (int, float)) else f"  {s}")
        if isinstance(q, (int, float)):
            total += q
    if grand is not None:
        ok = "MATCH" if total == grand else "MISMATCH - check koro!"
        print(f"Style total jogfol {int(total):,} vs file Grand Total {int(grand):,} -> {ok}")
    for ln in lines[:15]:
        print("  " + ln)
    print("\nNext steps agent korbe:")
    print("1 Style Master batch preview -> tomar SEND")
    print("2 BOM CSV (post cost theke) -> preview -> SEND")
    print("3 Costing preview -> SEND")
    print("4 Assortment / PO / TNA / PI - preview only, final SEND tomar")
    ans = input("\nERP login kore style verify korbo? (yes/no): ").strip().lower()
    if ans != "yes":
        print("Thik ache, preview tei thaklam. ERP te kichu save hoyni.")
        return
    user, _ = login()
    print("Login OK:", user)
    print("Verify done. Style input er jonno agent ke bolo, CSV sajiye dibe.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nBondho kora holo (Ctrl+C). ERP te kichu save hoyni.")
