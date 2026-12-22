"""
ERP AUTO INPUT - all-in-one tool (DG Infosys ERP).

Sazzad nije nije chalate parbe:
  1. Notun Style input (prompt diye)
  2. Style input CSV file theke
  3. BOM input CSV file theke
  4. Style verify / list check

Protek save er age preview dekhabe. SEND na likhle kichu save hobe na.
Password tumi nije type korba, kokhono save hobe na.

Chalao:  python erp_auto_input.py
"""
import csv
import getpass
import json
import os
import urllib.error
import urllib.parse
import urllib.request

LOGIN_URL = "http://203.202.240.228:8089/pms_service/api/Login/LoginUser"
API = "http://203.202.240.228:8070/api"
STYLE_BASE = API + "/StyleMasterManager"
BOM_BASE = API + "/EstimateBOM"

# TNF common defaults (Nov'26 mapping theke)
DEFAULTS = {
    "orderType": 1,      # Bulk
    "buyer": 224,        # VF ASIA
    "store": 1,          # -
    "season": 4539,      # F27
    "factorySeason": 10, # Spring Summer
    "brand": 2409,       # The North Face
    "styleType": 7,      # Single
    "currency": 4,       # USD
    "fobType": "FOB",
    "tnaType": 1,        # Based on Style
    "factory": 40,       # Debonair Limited
    "confirmStatus": "CONF",
}

LOOKUPS = {
    "gmtDept": ("GetGarmentsDepartment", "nGmt_Dept_ID",
                "cGmt_Dept_Description"),
    "gmtType": ("GetGarmentsTypes", "nGmtCode", "cGmetDis"),
    "season": ("GetSeason", "nSeason_ID", "cSeason_Name"),
    "shipMode": ("GetShipMode", "sm_id", "sm_desc"),
    "specialOperation": ("GetSpecialOperation", "nID", "cCode"),
}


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
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            reply = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return []
    if isinstance(reply, list):
        return reply
    data = reply.get("data") if isinstance(reply, dict) else None
    return data if isinstance(data, list) else []


def login():
    user = input("ERP user ID: ").strip()
    password = getpass.getpass("ERP password (never saved): ")
    _, text = post_json(LOGIN_URL, {"userName": user, "password": password})
    data = (json.loads(text).get("data") or {})
    token = data.get("accessToken")
    if not token:
        print("Login failed.")
        return None, None
    print(f"Login OK - {data.get('userFullName')} ({data.get('companyName')}).\n")
    return user, token


def ask(label, default=""):
    suffix = f" [{default}]" if default != "" else ""
    val = input(f"{label}{suffix}: ").strip()
    return val if val else str(default)


def ask_date(label, default=""):
    """YYYY-MM-DD niye ISO banay."""
    val = ask(label + " (YYYY-MM-DD)", default)
    return val + "T00:00:00" if val and "T" not in val else val


def resolve(token, key, value, cache):
    """ID ba naam -> ID. Naam hole master list theke khujbe."""
    if str(value).strip().isdigit():
        return int(value)
    endpoint, id_field, name_field = LOOKUPS[key]
    if endpoint not in cache:
        cache[endpoint] = get_rows(f"{STYLE_BASE}/{endpoint}", token)
    rows = cache[endpoint]
    exact = [r for r in rows
             if str(r.get(name_field, "")).strip().upper()
             == str(value).strip().upper()]
    part = [r for r in rows
            if str(value).strip().upper() in str(r.get(name_field, "")).upper()]
    matches = exact or part
    if not matches:
        print(f"  !! {key}: '{value}' paoa jay nai")
        return 0
    if len(matches) > 1:
        print(f"  {key}: {len(matches)} match:")
        for i, r in enumerate(matches[:15], 1):
            print(f"    {i}. {r.get(id_field)} = {r.get(name_field)}")
        pick = input("  Number pick koro: ").strip()
        return matches[int(pick) - 1].get(id_field)
    print(f"  {key}: {matches[0].get(id_field)} ({matches[0].get(name_field)})")
    return matches[0].get(id_field)


def style_exists(token, user, style_no):
    qs = urllib.parse.urlencode({"userName": user, "styleNo": style_no})
    rows = get_rows(f"{STYLE_BASE}/GetStyleInfo?{qs}", token)
    return rows[0] if rows else None


def save_style(token, user, inp, cache):
    ids = {}
    for key in ("gmtDept", "gmtType", "season"):
        ids[key] = resolve(token, key, inp[key], cache)
    style_child = []
    for po in inp.get("poRows", []):
        ship_id = resolve(token, "shipMode", po["shipMode"], cache)
        style_child.append({
            "styleNo": inp["styleNo"].strip(),
            "seasonID": str(ids["season"]),
            "poLot": po.get("lot", 1),
            "poNo": po["poNo"],
            "poQty": po["qty"],
            "shipModeId": ship_id,
            "poBPCD": po["bpcd"],
            "fobDate": po["fobDate"],
            "xFactoryDate": po["xFactoryDate"],
            "uPrice": po["uPrice"],
            "cm": po.get("cm", 0),
        })
    sp_child = []
    for code in inp.get("specialOperations", []):
        if not str(code).strip():
            continue
        sp_id = resolve(token, "specialOperation", code, cache)
        sp_child.append({"styleID": DEFAULTS["styleType"], "spID": sp_id,
                         "userName": user})
    payload = {
        "ordTypeID": DEFAULTS["orderType"],
        "buyerID": DEFAULTS["buyer"],
        "storeID": DEFAULTS["store"],
        "seasonID": ids["season"],
        "factorySeasonID": DEFAULTS["factorySeason"],
        "brandID": DEFAULTS["brand"],
        "gmtDeptID": ids["gmtDept"],
        "gmtTypeID": ids["gmtType"],
        "styleTypeID": DEFAULTS["styleType"],
        "contactNumber": inp["contactNumber"].strip(),
        "styleNo": inp["styleNo"].strip(),
        "totOrdQty": inp["totalOrderQty"],
        "currencyID": DEFAULTS["currency"],
        "fobID": DEFAULTS["fobType"],
        "fobPrice": inp["fobPrice"],
        "orgRcvd": inp["initialOrderRcvd"],
        "bpcd": inp["bpcd"],
        "conRcvd": inp["confirmOrderRcvd"],
        "tnaid": DEFAULTS["tnaType"],
        "factoryID": DEFAULTS["factory"],
        "confirmStatus": inp.get("confirmStatus", "CONF"),
        "userName": user,
        "styleChild": style_child,
        "styleSpecialOPChild": sp_child,
    }
    print("\n=== PAYLOAD PREVIEW ===")
    print(json.dumps(payload, indent=2, ensure_ascii=False))
    existing = style_exists(token, user, inp["styleNo"])
    if existing:
        print(f"\n!! Style already ERP-te ache (ID {existing.get('nStyleID')}, "
              f"status {existing.get('confirmStatus')}). SEND dile update hobe.")
    if not style_child:
        print("\n!! PO row nai - style list-e show korbe na.")
    answer = input("\nSEND likhle save hobe, Enter dile stop: ").strip()
    if answer != "SEND":
        print("Save hoy nai.")
        return
    status, text = post_json(f"{STYLE_BASE}/SaveStyleMaster", payload, token)
    print(f"POST SaveStyleMaster: HTTP {status} {text[:300]}")
    after = style_exists(token, user, inp["styleNo"])
    if after:
        print(f"Read-back: Style ID {after.get('nStyleID')}, "
              f"Qty {after.get('nTotOrdQty')}, FOB {after.get('nfob')}, "
              f"Status {after.get('confirmStatus')}")


def style_prompt(token, user, cache):
    print("\n--- Notun Style input ---")
    inp = {}
    inp["styleNo"] = ask("Style No (jemon F27_A8EC3_Dec_Buy)")
    inp["contactNumber"] = ask("Contact No / Master LC No", "VF/DEB/2026/0043")
    inp["season"] = ask("Season (naam ba ID)", DEFAULTS["season"])
    inp["gmtDept"] = ask("Garments Dept (naam ba ID, jemon MENS / 70)")
    inp["gmtType"] = ask("Garments Type (naam ba ID, jemon LONG PANT / 210)")
    inp["totalOrderQty"] = int(ask("Total Order Qty (pcs)"))
    inp["fobPrice"] = float(ask("FOB Price ($)"))
    inp["initialOrderRcvd"] = ask_date("Initial Order RCVD")
    inp["confirmOrderRcvd"] = ask_date("Confirm Order RCVD",
                                       inp["initialOrderRcvd"][:10])
    inp["bpcd"] = ask_date("BPCD")
    sp = ask("Special Operation (EMB/WSH/PNT, na thakle Enter)", "")
    inp["specialOperations"] = [s.strip() for s in sp.split(",") if s.strip()]
    inp["confirmStatus"] = ask("Confirm Status (CONF/DEV)", "CONF")
    inp["poRows"] = []
    print("\nPO row jog koro (PO na thakle style list-e show korbe na):")
    lot = 1
    while True:
        po_no = ask(f"PO {lot} number (sesh hole Enter)", "")
        if not po_no:
            break
        inp["poRows"].append({
            "lot": lot,
            "poNo": po_no,
            "qty": int(ask("  PO Qty")),
            "shipMode": ask("  Ship Mode", "Sea"),
            "bpcd": ask_date("  PO BPCD", inp["bpcd"][:10]),
            "fobDate": ask_date("  FOB Date / Ship Date"),
            "xFactoryDate": ask_date("  X-Factory Date / CRD"),
            "uPrice": float(ask("  U.Price", inp["fobPrice"])),
            "cm": 0,
        })
        lot += 1
    save_style(token, user, inp, cache)


def style_csv(token, user, cache):
    print("\n--- Style input CSV theke ---")
    print("CSV column: styleNo,contactNumber,season,gmtDept,gmtType,"
          "totalOrderQty,fobPrice,initialOrderRcvd,confirmOrderRcvd,bpcd,"
          "specialOperations,confirmStatus,poNo,poQty,shipMode,poBpcd,"
          "fobDate,xFactoryDate,uPrice")
    print("Ek style er ekadhik PO thakle ek-i styleNo diye alada row.")
    fname = ask("CSV file er naam", "style_input_template.csv")
    if not os.path.exists(fname):
        print("File paoa jay nai:", fname)
        return
    styles = {}
    with open(fname, encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            sn = (row.get("styleNo") or "").strip()
            if not sn:
                continue
            if sn not in styles:
                styles[sn] = {
                    "styleNo": sn,
                    "contactNumber": row["contactNumber"],
                    "season": row.get("season") or DEFAULTS["season"],
                    "gmtDept": row["gmtDept"],
                    "gmtType": row["gmtType"],
                    "totalOrderQty": int(float(row["totalOrderQty"])),
                    "fobPrice": float(row["fobPrice"]),
                    "initialOrderRcvd": row["initialOrderRcvd"] + "T00:00:00",
                    "confirmOrderRcvd": row["confirmOrderRcvd"] + "T00:00:00",
                    "bpcd": row["bpcd"] + "T00:00:00",
                    "specialOperations": [
                        s.strip() for s in
                        (row.get("specialOperations") or "").split(";")
                        if s.strip()],
                    "confirmStatus": row.get("confirmStatus") or "CONF",
                    "poRows": [],
                }
            if (row.get("poNo") or "").strip():
                styles[sn]["poRows"].append({
                    "lot": len(styles[sn]["poRows"]) + 1,
                    "poNo": row["poNo"].strip(),
                    "qty": int(float(row["poQty"])),
                    "shipMode": row.get("shipMode") or "Sea",
                    "bpcd": row["poBpcd"] + "T00:00:00",
                    "fobDate": row["fobDate"] + "T00:00:00",
                    "xFactoryDate": row["xFactoryDate"] + "T00:00:00",
                    "uPrice": float(row["uPrice"]),
                    "cm": 0,
                })
    print(f"{len(styles)} style paoa geche.")
    for inp in styles.values():
        print(f"\n===== {inp['styleNo']} =====")
        save_style(token, user, inp, cache)


def bom_csv(token, user):
    print("\n--- BOM input CSV theke ---")
    style_no = ask("Style No")
    existing = style_exists(token, user, style_no)
    if not existing:
        print("Style ERP-te paoa jay nai. Age Style Master input dao.")
        return
    style_id = existing.get("nStyleID")
    ord_qty = existing.get("nTotOrdQty")
    print(f"Style ID {style_id}, Order Qty {ord_qty}, "
          f"Status {existing.get('confirmStatus')}")
    version = int(ask("BOM Version", 1))
    print("CSV column: label,mainCate,subcateID,construction,dimention,"
          "gmtQty,ordUnit,unitConParam,conUnit,consumtion,wastage,price,"
          "supplier,paymode,remarks")
    fname = ask("CSV file er naam", "bom_input_template.csv")
    if not os.path.exists(fname):
        print("File paoa jay nai:", fname)
        return
    rows = []
    with open(fname, encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            if not (row.get("label") or "").strip():
                continue
            rows.append(row)
    total = 0
    print(f"\n{len(rows)} BOM row:")
    for i, row in enumerate(rows, 1):
        gmt = float(row["gmtQty"]) if row.get("gmtQty") else float(ord_qty)
        cons = float(row["consumtion"])
        wst = float(row["wastage"])
        price = float(row["price"])
        conv = float(row.get("unitConParam") or 1)
        req = gmt * cons * (1 + wst / 100) / conv
        if (row.get("conUnit") or "PCS") == "DOZ":
            req = req / 12
        value = req * price
        row["_gmt"], row["_req"], row["_value"] = gmt, round(req, 5), round(value, 5)
        total += value
        print(f"{i:>3}. {row['label']} | Cons {cons} Wst {wst}% "
              f"Price {price} Req {round(req, 2)} Value {round(value, 2)} "
              f"{row['supplier']} PayMode {row['paymode']}")
    print(f"Total Value: {round(total, 2)} USD")
    existing_rows = get_rows(
        f"{BOM_BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={style_id}&VersionID={version}", token)
    print(f"Existing BOM rows: {len(existing_rows)}")
    answer = input("\nSEND ALL likhle sob row save, Enter dile stop: ").strip()
    if answer != "SEND ALL":
        print("Save hoy nai.")
        return
    for i, row in enumerate(rows, 1):
        payload = {
            "styleID": style_id,
            "version": version,
            "currencyType": "USD",
            "ordQty": ord_qty,
            "mainCate": int(float(row["mainCate"])),
            "subcateID": int(float(row["subcateID"])),
            "construction": int(float(row["construction"])),
            "dimention": int(float(row["dimention"])),
            "gmtQty": row["_gmt"],
            "ordUnit": int(float(row["ordUnit"])),
            "conUnit": row.get("conUnit") or "PCS",
            "consumtion": float(row["consumtion"]),
            "wastage": float(row["wastage"]),
            "price": float(row["price"]),
            "value": row["_value"],
            "requiredQty": row["_req"],
            "supplier": row["supplier"],
            "paymode": int(float(row["paymode"])),
            "remarks": row.get("remarks") or "",
            "userName": user,
            "serialNo": 0,
        }
        status, text = post_json(f"{BOM_BASE}/SaveEstimateBOM", payload, token)
        print(f"Row {i} {row['label']}: HTTP {status} {text[:150]}")
    after = get_rows(
        f"{BOM_BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={style_id}&VersionID={version}", token)
    print(f"\nBOM rows ekhn: {len(after)} (age chilo {len(existing_rows)})")


def verify(token, user):
    print("\n--- Style verify / list check ---")
    style_no = ask("Style No")
    h = style_exists(token, user, style_no)
    if not h:
        print("Style ERP-te nai.")
        return
    print(f"Style ID {h.get('nStyleID')}, Qty {h.get('nTotOrdQty')}, "
          f"FOB {h.get('nfob')}, Status {h.get('confirmStatus')}, "
          f"BPCD {str(h.get('dBPCd'))[:10]}")
    qs = urllib.parse.urlencode({"userName": user})
    rows = get_rows(f"{STYLE_BASE}/GetStyleMasterAllStyleView?{qs}", token)
    hits = [r for r in rows if style_no.upper() in json.dumps(r).upper()]
    print(f"VIEW EDIT list-e ache: {'HA' if hits else 'NA (PO row ache kina dekho)'}")
    pos = get_rows(f"{STYLE_BASE}/GetStylePoInfo?styleId={h.get('nStyleID')}",
                   token)
    print(f"PO row: {len(pos)}")
    for po in pos:
        print(f"  PO {po.get('cPoNum')} Qty {po.get('nOrdQty')} "
              f"X-Fty {str(po.get('dXfty'))[:10]} FOB {po.get('nfob')}")


def copy_previous(token, user, cache):
    """Repeated style: previous buy theke Style Master + Estimate BOM copy."""
    print("\n--- Repeated style copy (previous buy theke) ---")
    prev_no = ask("Previous style No (jemon F27_A8EC3_NOV_BUY)")
    prev = style_exists(token, user, prev_no)
    if not prev:
        print("Previous style ERP-te paoa jay nai.")
        return
    print(f"Previous: ID {prev.get('nStyleID')}, Qty {prev.get('nTotOrdQty')}, "
          f"FOB {prev.get('nfob')}, Dept {prev.get('nDept')}, "
          f"Type {prev.get('cGmtType')}, Season {prev.get('nSeason')}")
    new_no = ask("Notun style No (jemon F27_A8EC3_Dec_Buy)")
    if style_exists(token, user, new_no):
        print("!! Notun style already ERP-te ache. SEND dile update hobe.")
    qty = int(ask("Notun Total Order Qty (pcs)"))
    fob = float(ask("FOB Price ($)", prev.get('nfob')))
    contact = ask("Contact No / Master LC No", prev.get('cDispStyleNo') or "")
    org = ask_date("Initial Order RCVD")
    con = ask_date("Confirm Order RCVD", org[:10])
    bpcd = ask_date("BPCD", str(prev.get('dBPCd'))[:10])
    inp = {
        "styleNo": new_no,
        "contactNumber": contact,
        "season": prev.get('nSeason'),
        "gmtDept": prev.get('nDept'),
        "gmtType": prev.get('cGmtType'),
        "totalOrderQty": qty,
        "fobPrice": fob,
        "initialOrderRcvd": org,
        "confirmOrderRcvd": con,
        "bpcd": bpcd,
        "specialOperations": [],
        "confirmStatus": "CONF",
        "poRows": [],
    }
    print("\nPO row jog koro (PO na thakle list-e show korbe na):")
    lot = 1
    while True:
        po_no = ask(f"PO {lot} number (sesh hole Enter)", "")
        if not po_no:
            break
        inp["poRows"].append({
            "lot": lot, "poNo": po_no,
            "qty": int(ask("  PO Qty")),
            "shipMode": ask("  Ship Mode", "Sea"),
            "bpcd": ask_date("  PO BPCD", bpcd[:10]),
            "fobDate": ask_date("  FOB Date / Ship Date"),
            "xFactoryDate": ask_date("  X-Factory Date / CRD"),
            "uPrice": float(ask("  U.Price", fob)),
            "cm": 0,
        })
        lot += 1
    save_style(token, user, inp, cache)

    new = style_exists(token, user, new_no)
    if not new:
        print("Notun style save hoy nai, BOM copy bondho.")
        return
    answer = ask("\nPrevious BOM copy korba? (y/n)", "y")
    if answer.lower() != "y":
        return
    prev_version = int(ask("Previous BOM Version", 1))
    new_version = int(ask("Notun BOM Version", 1))
    prev_rows = get_rows(
        f"{BOM_BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={prev.get('nStyleID')}&VersionID={prev_version}", token)
    if not prev_rows:
        print("Previous style-e BOM row nai.")
        return
    existing = get_rows(
        f"{BOM_BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={new.get('nStyleID')}&VersionID={new_version}", token)
    print(f"\nPrevious BOM {len(prev_rows)} row -> {new_no} "
          f"(existing {len(existing)} row). Gmt Qty hobe {qty}.")
    total = 0
    prepared = []
    for i, r in enumerate(prev_rows, 1):
        cons = float(r.get('nCom') or 0)
        wst = float(r.get('nWst') or 0)
        price = float(r.get('nUprice') or 0)
        conv = float(r.get('unitConParam') or 1)
        req = qty * cons * (1 + wst / 100) / conv
        if str(r.get('ctype') or 'PCS').strip() == 'DOZ':
            req = req / 12
        value = req * price
        total += value
        label = f"{r.get('cMainCategory')} - {r.get('cArticle')}"
        print(f"{i:>3}. {label} | Cons {cons} Wst {wst}% Price {price} "
              f"Req {round(req, 2)} Value {round(value, 2)} "
              f"{r.get('suplierName')} {r.get('payment_Mode')}")
        prepared.append((r, round(req, 5), round(value, 5)))
    print(f"Total Value: {round(total, 2)} USD")
    answer = input("\nSEND ALL likhle sob BOM row copy hobe, Enter dile stop: ").strip()
    if answer != "SEND ALL":
        print("BOM copy hoy nai.")
        return
    for i, (r, req, value) in enumerate(prepared, 1):
        payload = {
            "styleID": new.get('nStyleID'),
            "version": new_version,
            "currencyType": "USD",
            "ordQty": qty,
            "mainCate": r.get('mainCatCode'),
            "subcateID": r.get('nItemcode'),
            "construction": r.get('constructionID'),
            "dimention": r.get('dimensionID'),
            "gmtQty": qty,
            "ordUnit": r.get('nUnitID'),
            "conUnit": str(r.get('ctype') or 'PCS').strip(),
            "consumtion": float(r.get('nCom') or 0),
            "wastage": float(r.get('nWst') or 0),
            "price": float(r.get('nUprice') or 0),
            "value": value,
            "requiredQty": req,
            "supplier": r.get('suplierName') or "",
            "paymode": r.get('pM_NO'),
            "remarks": r.get('remarks') or "",
            "userName": user,
            "serialNo": 0,
        }
        status, text = post_json(f"{BOM_BASE}/SaveEstimateBOM", payload, token)
        print(f"Row {i}: HTTP {status} {text[:120]}")
    after = get_rows(
        f"{BOM_BASE}/GetStylebyVersionWiseEstimateBOM"
        f"?StyleID={new.get('nStyleID')}&VersionID={new_version}", token)
    print(f"\nBOM rows ekhn: {len(after)} (age chilo {len(existing)})")


def estimate_costing(token, user, cache):
    """Estimate Costing input / previous buy theke copy."""
    print("\n--- Estimate Costing ---")
    style_no = ask("Style No")
    h = style_exists(token, user, style_no)
    if not h:
        print("Style ERP-te nai. Age Style Master input dao.")
        return
    style_id = h.get('nStyleID')
    qty = float(h.get('nTotOrdQty') or 0)
    print(f"Style ID {style_id}, Qty {qty}, FOB {h.get('nfob')}, "
          f"Status {h.get('confirmStatus')}")
    version = int(ask("Version", 1))
    base = API + "/EstimateCosting"
    mc_rows = get_rows(
        f"{base}/GetValueByMasterCategory?StyleID={style_id}&Version={version}",
        token)
    row_material = sum(float(r.get('totalValue') or 0) for r in mc_rows)
    print("\nBOM Master Category value:")
    for r in mc_rows:
        print(f"  {r.get('cMasterCategory')}: {r.get('totalValue')}")
    print(f"  Row Material Total: {round(row_material, 2)}")
    if row_material <= 0:
        print("!! BOM value 0 - age Estimate BOM input dao.")

    prev = {}
    copy_no = ask("\nPrevious style theke Others Costing copy? "
                  "Style No dao, na hole Enter", "")
    if copy_no:
        ph = style_exists(token, user, copy_no)
        if ph:
            rows = get_rows(
                f"{base}/GetEstimateCostingByStyleIDVersion"
                f"?StyleID={ph.get('nStyleID')}&Version={version}", token)
            if rows:
                prev = rows[0]
                print(f"Previous costing paoa geche: SMV {prev.get('nESMV')}, "
                      f"Test {prev.get('test')}, InHouse {prev.get('inHouseTest')}, "
                      f"Overhead {prev.get('overhead_Percent')}%, "
                      f"Commission {prev.get('comission_Percent')}%")
            else:
                print("Previous style-e costing nai.")
        else:
            print("Previous style paoa jay nai.")

    fob_pc = float(ask("FOB $/Pcs", h.get('nfob') or 0))
    smv = float(ask("SMV", prev.get('nESMV') or 0))
    third_test = float(ask("Third Party Test ($/Doz)", prev.get('test') or 0))
    freight = float(ask("Freight ($/Doz)", prev.get('other') or 0))
    inhouse = float(ask("In-House Test ($/Doz)", prev.get('inHouseTest') or 0))
    air = float(ask("Air Freight ($/Doz)", prev.get('air_freight_cost') or 0))
    courier = float(ask("Courier ($/Doz)", prev.get('courier_cost') or 0))
    carry = float(ask("Hand Carry ($/Doz)", prev.get('others_carry') or 0))
    manuf_dz = float(ask("Manufacturing ($/Doz)", prev.get('manuf_Dz') or 0))
    overhead_pct = float(ask("Overhead / Tax & WWF %",
                             prev.get('overhead_Percent') or 1.03))
    commission_pct = float(ask("Buying Commission %",
                               prev.get('comission_Percent') or 0))
    if qty < 20000:
        bc_default = 2.27
    elif qty < 50000:
        bc_default = 2.02
    else:
        bc_default = 1.77
    bc_pct = float(ask("Bank & Commercial %", bc_default))
    remarks = ask("Remarks", prev.get('remarks') or "")

    doz = qty / 12
    others_dz = third_test + freight + inhouse + air + courier + carry
    subtotal_ttl = row_material + others_dz * doz
    subtotal_pc = subtotal_ttl / qty if qty else 0
    subtotal_dz = subtotal_pc * 12
    fob_ttl = fob_pc * qty
    manuf_pc = manuf_dz / 12
    manuf_ttl = manuf_dz * doz
    overhead_pc = fob_pc * overhead_pct / 100
    commission_pc = fob_pc * commission_pct / 100
    bc_pc = fob_pc * bc_pct / 100
    total_pc = subtotal_pc + manuf_pc + overhead_pc + commission_pc + bc_pc
    total_ttl = total_pc * qty
    profit_pc = fob_pc - total_pc
    profit_ttl = profit_pc * qty

    def pct(pc):
        return round(pc / fob_pc * 100, 5) if fob_pc else 0

    print("\n=== COSTING PREVIEW ===")
    print(f"Row Material      : {round(row_material, 2)} "
          f"({round(row_material / qty, 5) if qty else 0}/pc)")
    print(f"Others ($/Doz)    : Test {third_test} Freight {freight} "
          f"InHouse {inhouse} Air {air} Courier {courier} Carry {carry}")
    print(f"Sub Total         : {round(subtotal_ttl, 2)} "
          f"({round(subtotal_pc, 5)}/pc, {pct(subtotal_pc)}%)")
    print(f"Manufacturing     : {round(manuf_ttl, 2)} ({round(manuf_pc, 5)}/pc)")
    print(f"Overhead {overhead_pct}%    : {round(overhead_pc * qty, 2)} "
          f"({round(overhead_pc, 5)}/pc)")
    print(f"Commission {commission_pct}%  : {round(commission_pc * qty, 2)} "
          f"({round(commission_pc, 5)}/pc)")
    print(f"Bank&Com {bc_pct}%    : {round(bc_pc * qty, 2)} ({round(bc_pc, 5)}/pc)")
    print(f"Total Cost        : {round(total_ttl, 2)} "
          f"({round(total_pc, 5)}/pc, {pct(total_pc)}%)")
    print(f"FOB               : {round(fob_ttl, 2)} ({fob_pc}/pc)")
    print(f"Profit Margin     : {round(profit_ttl, 2)} "
          f"({round(profit_pc, 5)}/pc, {pct(profit_pc)}%)")
    print(f"SMV               : {smv}")

    answer = input("\nSEND likhle save hobe, Enter dile stop: ").strip()
    if answer != "SEND":
        print("Save hoy nai.")
        return
    payload = {
        "styleID": style_id,
        "rowMaterial": round(row_material, 5),
        "thirdpartytest": third_test,
        "freight": freight,
        "inhousetest": inhouse,
        "air_freight_cost": air,
        "courier_cost": courier,
        "others_carry": carry,
        "subtotalPercent": pct(subtotal_pc),
        "subtotalPc": round(subtotal_pc, 5),
        "subtotalDz": round(subtotal_dz, 5),
        "subtotalTtl": round(subtotal_ttl, 5),
        "foBpercent": 100,
        "fobPcs": fob_pc,
        "fobDz": round(fob_pc * 12, 5),
        "fobTtl": round(fob_ttl, 5),
        "manufPercent": pct(manuf_pc),
        "manufPc": round(manuf_pc, 5),
        "manufDz": manuf_dz,
        "manufTtl": round(manuf_ttl, 5),
        "overheadPercent": overhead_pct,
        "overheadPc": round(overhead_pc, 5),
        "overheadDz": round(overhead_pc * 12, 5),
        "overheadTtl": round(overhead_pc * qty, 5),
        "comission_percent": commission_pct,
        "comissionPcs": round(commission_pc, 5),
        "comissionDz": round(commission_pc * 12, 5),
        "comissionTtl": round(commission_pc * qty, 5),
        "profitMarginPc": round(profit_pc, 5),
        "profit_percent": pct(profit_pc),
        "profitMarginDz": round(profit_pc * 12, 5),
        "profitMarginTtl": round(profit_ttl, 5),
        "totalCostPercent": pct(total_pc),
        "totalCostPcs": round(total_pc, 5),
        "totalCostDz": round(total_pc * 12, 5),
        "totalCostTtl": round(total_ttl, 5),
        "rowMaterialDz": round(row_material / doz, 5) if doz else 0,
        "remarks": remarks,
        "version": version,
        "bcPer": bc_pct,
        "bcDz": round(bc_pc * 12, 5),
        "bcPcs": round(bc_pc, 5),
        "bcTtl": round(bc_pc * qty, 5),
        "smv": smv,
        "userName": user,
        "StyleIDMCateChild": [
            {"mainCateID": r.get('nMasterCategory_ID'),
             "mainCateValue": r.get('totalValue')} for r in mc_rows],
    }
    status, text = post_json(f"{base}/SaveEstimateCosting", payload, token)
    print(f"POST SaveEstimateCosting: HTTP {status} {text[:300]}")
    rows = get_rows(
        f"{base}/GetEstimateCostingByStyleIDVersion"
        f"?StyleID={style_id}&Version={version}", token)
    if rows:
        r = rows[0]
        print(f"Read-back: Total Cost {r.get('totalCost_Ttl')} "
              f"({r.get('totalCost_Pc')}/pc), Profit {r.get('profitMargin_Ttl')} "
              f"({r.get('profitMargin_Percent')}%), FOB {r.get('fob_Pc')}")


def find_style_id(token, user, style_no):
    import urllib.parse
    qs = urllib.parse.urlencode({"userName": user, "styleNo": style_no})
    rows = get_rows(f"{API}/StyleMasterManager/GetStyleInfo?{qs}", token)
    if isinstance(rows, dict):
        rows = [rows]
    for r in rows or []:
        if r.get("nStyleID"):
            return r["nStyleID"], r
    return None, None


def assortment_input(token, user, cache):
    print("\n--- Assortment input (colour + size) ---")
    style_no = ask("Style No")
    style_id, hdr = find_style_id(token, user, style_no)
    if not style_id:
        print("Style ERP-te nai. Age Style Master input dao.")
        return
    lot = ask("PO Lot (cOrderNu)", "1")
    print("Colour code jana thakle dao (Nov EC3: 21L=53883, JK3=36110).")
    colours = []
    while True:
        code = ask("Colour code (shesh hole khali Enter)")
        if not code:
            break
        name = ask("Colour name")
        colours.append((int(code), name))
    sizes_text = ask("Size list comma diye (jemon 28 LNG,30 LNG,...)")
    sizes = [s.strip().upper() for s in sizes_text.split(",") if s.strip()]
    print(f"\n=== PREVIEW {style_no} lot {lot} ===")
    for code, name in colours:
        print(f"Colour: {name} ({code})")
    print(f"Sizes ({len(sizes)}): {', '.join(sizes)}")
    if input("Save korte SEND likho: ").strip() != "SEND":
        print("Save hoy nai.")
        return
    for code, name in colours:
        payload = {"nStyleID": style_id, "cLot": lot, "cFabcol": code,
                   "cshd": 12824, "cEntUser": user, "allpo": 0}
        status, text = post_json(
            f"{API}/Assortment/SaveAssortColor", payload, token)
        print(f"Colour {name}: HTTP {status} {text[:160]}")
    for i, size in enumerate(sizes, start=1):
        payload = {"styleid": str(style_id), "lt": lot, "sl": str(i),
                   "siz": size, "allpo": 0}
        status, text = post_json(
            f"{API}/Assortment/SaveAssortSize", payload, token)
        print(f"Size {size}: HTTP {status} {text[:120]}")
    rows = get_rows(
        f"{API}/Assortment/GetAssortSize?StyleId={style_id}&POID={lot}",
        token)
    print(f"Read-back sizes: {len(rows)}")
    print("Pack qty breakdown file theke Pepper prepare kore dibe.")


def bom_generate(token, user, cache):
    print("\n--- BOM Data Generate ---")
    print("Rule: PO generate-e freight cost bad.")
    style_no = ask("Style No")
    style_id, hdr = find_style_id(token, user, style_no)
    if not style_id:
        print("Style ERP-te nai.")
        return
    rows = get_rows(f"{API}/BOM/GetDataGenerate?StyleID={style_id}", token)
    print("Generated data:", json.dumps(rows)[:800])
    ver = get_rows(
        f"{API}/BOM/GetDataGenerateVersion?StyleID={style_id}", token)
    print("Current version:", ver)
    print("Generate/save Pepper breakdown + post cost diye prepare korbe,")
    print("preview dekhe SEND dile save hobe.")


def po_approval_status(token, user, cache):
    print("\n--- PO Approval status ---")
    for title, endpoint in [
            ("FOR APPROVAL", "GetForApproval"),
            ("CONFIRM TO APPROVE", "GetConfirmTApproval")]:
        rows = get_rows(
            f"{API}/BOMPOApproval/{endpoint}?UserName={user}", token)
        rows = [r for r in rows
                if "NOV_BUY" in str(r.get("cStyleNo") or "")
                or "Dec_Buy" in str(r.get("cStyleNo") or "")]
        total = sum(float(r.get("nAmot") or 0) for r in rows)
        print(f"\n{title}: {len(rows)} PO, Total ${total:,.2f}")
        for r in rows:
            print(f"PO {r.get('nPoNum')} | {r.get('cStyleNo')} | "
                  f"{r.get('cSupName')} | ${float(r.get('nAmot') or 0):,.2f} | "
                  f"{r.get('shipMode')} | {str(r.get('dDelevey') or '')[:10]}")


def pi_entry(token, user, cache):
    print("\n--- Proforma Invoice entry prepare ---")
    pi_no = ask("PI No")
    supplier = ask("Supplier name")
    pi_date = ask_date("PI Date")
    ship_date = ask_date("Shipment Date")
    po_no = ask("ERP PO No (link korar jonno)")
    print(f"\n=== PI PREVIEW ===")
    print(f"PI {pi_no} | {supplier} | PI Date {pi_date} | "
          f"Shipment {ship_date} | PO {po_no}")
    print("PI file share korle Pepper qty/price match kore save payload")
    print("prepare kore dibe, preview + SEND diye save hobe.")


def main():
    print("ERP AUTO INPUT - Style Master + BOM (preview first, SEND to save)\n")
    user, token = login()
    if not token:
        return
    cache = {}
    while True:
        print("\nMenu:")
        print("  1. Notun Style input (prompt diye)")
        print("  2. Style input CSV file theke")
        print("  3. BOM input CSV file theke")
        print("  4. Style verify / list check")
        print("  5. Repeated style copy (previous buy theke Style + BOM)")
        print("  6. Estimate Costing input / copy")
        print("  7. Assortment input (colour + size)")
        print("  8. BOM Data Generate check")
        print("  9. PO Approval status")
        print("  10. Proforma Invoice entry prepare")
        print("  11. Exit")
        choice = input("Number dao: ").strip()
        if choice == "1":
            style_prompt(token, user, cache)
        elif choice == "2":
            style_csv(token, user, cache)
        elif choice == "3":
            bom_csv(token, user)
        elif choice == "4":
            verify(token, user)
        elif choice == "5":
            copy_previous(token, user, cache)
        elif choice == "6":
            estimate_costing(token, user, cache)
        elif choice == "7":
            assortment_input(token, user, cache)
        elif choice == "8":
            bom_generate(token, user, cache)
        elif choice == "9":
            po_approval_status(token, user, cache)
        elif choice == "10":
            pi_entry(token, user, cache)
        elif choice == "11":
            print("Allah hafez!")
            break
        else:
            print("1-11 er moddhe number dao.")


if __name__ == "__main__":
    main()
