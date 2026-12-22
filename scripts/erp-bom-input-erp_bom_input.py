"""
ERP Estimate BOM INPUT (preview first, SEND to save) - DG Infosys ERP.

Reads a bom_input_*.json file (prepared by Pepper from post cost),
shows every BOM row with computed Req Qty and Value, and saves a
row to the ERP only when you type SEND for it (or SEND ALL).

Req Qty = Gmt Qty x Consumption x (1 + Wastage%) / Unit Conversion
Value   = Req Qty x Price        (DOZ consumption unit: Req Qty / 12)

Login password is typed by you at run time, never saved.

Usage:
  python erp_bom_input.py bom_input_F27_A8EC3_Dec_Buy.json
"""
import getpass
import json
import sys
import urllib.error
import urllib.request

LOGIN_URL = "http://203.202.240.228:8089/pms_service/api/Login/LoginUser"
BASE = "http://203.202.240.228:8070/api/EstimateBOM"
SAVE_URL = BASE + "/SaveEstimateBOM"


def post_json(url, payload, token=None):
    headers = {"Content-Type": "application/json"}
    if token:
        headers["Authorization"] = "Bearer " + token
    req = urllib.request.Request(
        url, data=json.dumps(payload).encode("utf-8"),
        headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            return resp.status, resp.read().decode("utf-8", errors="ignore")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", errors="ignore")


def get_rows(url, token):
    req = urllib.request.Request(
        url, headers={"Authorization": "Bearer " + token}, method="GET")
    with urllib.request.urlopen(req, timeout=60) as resp:
        reply = json.loads(resp.read().decode("utf-8"))
    if isinstance(reply, list):
        return reply
    data = reply.get("data") if isinstance(reply, dict) else None
    return data if isinstance(data, list) else []


def compute(row):
    req = (row["gmtQty"] * row["consumtion"]
           * (1 + row["wastage"] / 100) / row.get("unitConParam", 1))
    if row.get("conUnit", "PCS") == "DOZ":
        req = req / 12
    value = req * row["price"]
    return round(req, 5), round(value, 5)


def main():
    if len(sys.argv) < 2:
        print("Usage: python erp_bom_input.py bom_input_<style>.json")
        return
    with open(sys.argv[1], encoding="utf-8") as fh:
        inp = json.load(fh)
    rows = inp["rows"]
    print(f"ERP Estimate BOM INPUT - {inp['styleNo']} "
          f"(StyleID {inp['styleID']}, Version {inp.get('version', 1)}, "
          f"Order Qty {inp['ordQty']})")
    print("Preview first. Nothing is saved unless you type SEND.\n")

    total = 0
    for i, row in enumerate(rows, 1):
        req, value = compute(row)
        row["_reqQty"], row["_value"] = req, value
        total += value
        print(f"{i:>3}. {row.get('label', '')}")
        print(f"     Cons {row['consumtion']}  Wst {row['wastage']}%  "
              f"Price {row['price']}  Req Qty {req}  Value {value}  "
              f"Supplier {row['supplier']}  PayMode {row['paymode']}")
    print(f"\nTotal Value: {round(total, 2)} {inp.get('currencyType', 'USD')} "
          f"({len(rows)} rows)")

    user = input("\nERP user ID (your regular login): ").strip()
    password = getpass.getpass("ERP password (typed by you now, never saved): ")
    _, text = post_json(LOGIN_URL, {"userName": user, "password": password})
    login = json.loads(text)
    data = login.get("data") or {}
    token = data.get("accessToken")
    if not token:
        print("Login failed:", login.get("message"))
        return
    print(f"Login OK - {data.get('userFullName')} ({data.get('companyName')}).")

    # Existing rows check
    existing = get_rows(
        f"{BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={inp['styleID']}&VersionID={inp.get('version', 1)}", token)
    print(f"Existing BOM rows in ERP for this style/version: {len(existing)}")

    answer = input("\nType SEND ALL to save all rows, "
                   "SEND <number> for one row, Enter to stop: ").strip()
    if answer == "SEND ALL":
        todo = list(enumerate(rows, 1))
    elif answer.startswith("SEND "):
        n = int(answer.split()[1])
        todo = [(n, rows[n - 1])]
    else:
        print("Dry-run only - nothing saved.")
        return

    for i, row in todo:
        payload = {
            "styleID": inp["styleID"],
            "version": inp.get("version", 1),
            "currencyType": inp.get("currencyType", "USD"),
            "ordQty": inp["ordQty"],
            "mainCate": row["mainCate"],
            "subcateID": row["subcateID"],
            "construction": row["construction"],
            "dimention": row["dimention"],
            "gmtQty": row["gmtQty"],
            "ordUnit": row["ordUnit"],
            "conUnit": row.get("conUnit", "PCS"),
            "consumtion": row["consumtion"],
            "wastage": row["wastage"],
            "price": row["price"],
            "value": row["_value"],
            "requiredQty": row["_reqQty"],
            "supplier": row["supplier"],
            "paymode": row["paymode"],
            "remarks": row.get("remarks", ""),
            "userName": user,
            "serialNo": row.get("serialNo") or 0,
        }
        status, text = post_json(SAVE_URL, payload, token)
        print(f"Row {i} {row.get('label', '')}: HTTP {status} {text[:200]}")

    after = get_rows(
        f"{BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={inp['styleID']}&VersionID={inp.get('version', 1)}", token)
    print(f"\nBOM rows in ERP now: {len(after)} "
          f"(was {len(existing)})")


if __name__ == "__main__":
    main()
