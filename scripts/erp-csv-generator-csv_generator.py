"""
Buy file + Post Cost theke Style/BOM CSV auto fill-up.

Usage:
  python csv_generator.py postcost.xlsx
      -> protek style sheet theke bom_<STYLE>.csv banabe
  python csv_generator.py postcost.xlsx buy.xlsx
      -> style_input.csv-o banabe (buy file-e style/qty/FOB/PO column thakle)

Post cost sheet format (Nov/Dec buy): B=Item, F=Actual Con, G=Wastage,
I=Unit, L=Unit Price, N=Supplier, P=Payment. Order qty header theke nebe.
Excel porar jonno openpyxl lagbe:  pip install openpyxl
"""
import csv
import re
import sys

try:
    import openpyxl
except ImportError:
    print("openpyxl nai. Chalao: pip install openpyxl")
    sys.exit(1)

BOM_COLUMNS = ["label", "mainCate", "subcateID", "construction",
               "dimention", "gmtQty", "ordUnit", "unitConParam",
               "conUnit", "consumtion", "wastage", "price", "supplier",
               "paymode", "remarks"]
STYLE_COLUMNS = ["styleNo", "contactNumber", "season", "gmtDept",
                 "gmtType", "totalOrderQty", "fobPrice",
                 "initialOrderRcvd", "confirmOrderRcvd", "bpcd",
                 "specialOperations", "confirmStatus", "poNo", "poQty",
                 "shipMode", "poBpcd", "fobDate", "xFactoryDate", "uPrice"]


def num(value):
    try:
        return float(str(value).replace(",", "").replace("%", ""))
    except Exception:
        return None


def paymode(text):
    t = str(text or "").upper()
    if "LC" in t or "L/C" in t:
        return "LC"
    if "TT" in t or "T/T" in t or "ADVANCE" in t or "PREPAY" in t:
        return "TT"
    return "LC"


def bom_from_postcost(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    made = []
    for name in wb.sheetnames:
        ws = wb[name]
        order_qty = None
        for r in range(1, 16):
            for c in range(1, 8):
                v = ws.cell(r, c).value
                if v and "order qty" in str(v).lower():
                    order_qty = num(ws.cell(r, c + 1).value) or order_qty
        rows = []
        for r in range(1, ws.max_row + 1):
            label = ws.cell(r, 2).value
            cons = num(ws.cell(r, 6).value)
            price = num(ws.cell(r, 12).value)
            if not label or cons is None or price is None:
                continue
            if str(label).strip().lower() in ("item", "total", "subtotal"):
                continue
            rows.append({
                "label": str(label).strip(),
                "mainCate": "",
                "subcateID": "",
                "construction": str(label).strip(),
                "dimention": "",
                "gmtQty": int(order_qty) if order_qty else "",
                "ordUnit": str(ws.cell(r, 9).value or "PCS").strip(),
                "unitConParam": 1,
                "conUnit": "PCS",
                "consumtion": cons,
                "wastage": num(ws.cell(r, 7).value) or 0,
                "price": price,
                "supplier": str(ws.cell(r, 14).value or "").strip(),
                "paymode": paymode(ws.cell(r, 16).value),
                "remarks": "",
            })
        if rows:
            fname = f"bom_{re.sub(r'[^A-Za-z0-9]+', '_', name)}.csv"
            with open(fname, "w", newline="", encoding="utf-8-sig") as fh:
                writer = csv.DictWriter(fh, fieldnames=BOM_COLUMNS)
                writer.writeheader()
                writer.writerows(rows)
            made.append((fname, len(rows)))
            print(f"{fname}: {len(rows)} item row")
    return made


def style_from_buy(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    header = {}
    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(1, c).value or "").lower()
        for key, words in [("style", ("style",)), ("qty", ("qty", "quantity")),
                           ("fob", ("fob", "price")), ("po", ("po",))]:
            if any(w in v for w in words) and key not in header:
                header[key] = c
    if "style" not in header:
        print("Buy file-e style column paoa jay nai - header check koro.")
        return
    rows = []
    for r in range(2, ws.max_row + 1):
        style = ws.cell(r, header["style"]).value
        if not style:
            continue
        rows.append({
            "styleNo": str(style).strip(),
            "contactNumber": "", "season": "F27", "gmtDept": "",
            "gmtType": "",
            "totalOrderQty": num(ws.cell(r, header.get("qty", 0)).value)
            if "qty" in header else "",
            "fobPrice": num(ws.cell(r, header.get("fob", 0)).value)
            if "fob" in header else "",
            "initialOrderRcvd": "", "confirmOrderRcvd": "", "bpcd": "",
            "specialOperations": "", "confirmStatus": "CONF",
            "poNo": ws.cell(r, header["po"]).value if "po" in header else "",
            "poQty": "", "shipMode": "Sea", "poBpcd": "", "fobDate": "",
            "xFactoryDate": "", "uPrice": "",
        })
    with open("style_input.csv", "w", newline="",
              encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=STYLE_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)
    print(f"style_input.csv: {len(rows)} style row "
          "(contact/dept/type/date fill kore nio)")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return
    bom_from_postcost(sys.argv[1])
    if len(sys.argv) > 2:
        style_from_buy(sys.argv[2])
    print("Done. CSV gulo erp_auto_input.py menu 2/3 diye ERP-te dao.")


if __name__ == "__main__":
    main()
