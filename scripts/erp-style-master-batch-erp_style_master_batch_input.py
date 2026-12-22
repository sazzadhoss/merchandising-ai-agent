"""
ERP Style Master BATCH INPUT (dry-run per style) - DG Infosys ERP.

Reads every style_input_*.json in the current folder (prepared by
Pepper from the buy file), logs in once, and for each style:
  1. resolves dropdown names to IDs from the ERP master lists,
  2. prints the exact SAVE payload for checking,
  3. sends it ONLY if you type SEND for that style.

Type SKIP or press Enter to skip a style. Final save is always yours.
Login password is typed by you at run time, never saved.
"""
import getpass
import glob
import json
import sys
import urllib.error
import urllib.request

LOGIN_URL = "http://203.202.240.228:8089/pms_service/api/Login/LoginUser"
BASE = "http://203.202.240.228:8070/api/StyleMasterManager"
SAVE_URL = BASE + "/SaveStyleMaster"

LOOKUPS = {
    "orderType": ("GetOrderType", "ordt_id", "ordt_desc"),
    "buyer": ("GetBuyer", "nBuyer_ID", "cBuyer_Name"),
    "store": ("GetStore", "nStore_ID", "cStore_Name"),
    "season": ("GetSeason", "nSeason_ID", "cSeason_Name"),
    "factorySeason": ("GetFactorySeason", "nSeason_ID", "cSeason_Name"),
    "brand": ("GetBrand", "nBrand_ID", "cBrand_Name"),
    "gmtDept": ("GetGarmentsDepartment", "nGmt_Dept_ID", "cGmt_Dept_Description"),
    "gmtType": ("GetGarmentsTypes", "nGmtCode", "cGmetDis"),
    "styleType": ("GetStyleTypes", "nStyleTypeID", "cStyleType"),
    "currency": ("GetCurrency", "cCurID", "cCurdes"),
    "fobType": ("GetFOBTypes", "fob_id", "fob_name"),
    "tnaType": ("GetTnATypes", "btna_id", "btna_desc"),
    "factory": ("GetFactoryName", "nCompanyID", "cCmpName"),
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
    with urllib.request.urlopen(req, timeout=60) as resp:
        reply = json.loads(resp.read().decode("utf-8"))
    if isinstance(reply, list):
        return reply
    return reply.get("data") or []


def resolve(token, key, value, cache):
    if isinstance(value, (int, float)):
        return int(value), f"(ID given: {int(value)})"
    endpoint, id_field, name_field = LOOKUPS[key]
    if endpoint not in cache:
        cache[endpoint] = get_rows(f"{BASE}/{endpoint}", token)
    rows = cache[endpoint]
    exact = [r for r in rows
             if str(r.get(name_field, "")).strip().upper()
             == str(value).strip().upper()]
    part = [r for r in rows
            if str(value).strip().upper() in str(r.get(name_field, "")).upper()]
    matches = exact or part
    if not matches:
        print(f"  !! {key}: no match for '{value}' in {endpoint}")
        return 0, "(NOT FOUND)"
    if len(matches) > 1:
        print(f"  {key}: {len(matches)} matches for '{value}':")
        for i, r in enumerate(matches[:15], 1):
            print(f"    {i}. {r.get(id_field)} = {r.get(name_field)}")
        pick = input(f"  Pick number for {key}: ").strip()
        chosen = matches[int(pick) - 1]
    else:
        chosen = matches[0]
    return chosen.get(id_field), f"({chosen.get(name_field)})"


def build_payload(token, user, inp, cache):
    ids = {}
    for key in ("orderType", "buyer", "store", "season", "factorySeason",
                "brand", "gmtDept", "gmtType", "styleType", "currency",
                "fobType", "tnaType", "factory"):
        ids[key], note = resolve(token, key, inp[key], cache)
        print(f"  {key}: {ids[key]} {note}")
    fob_name = inp["fobType"] if isinstance(inp["fobType"], str) else ids["fobType"]

    style_child = []
    for po in inp.get("poRows", []):
        ship_id, note = resolve(token, "shipMode", po["shipMode"], cache)
        print(f"  PO {po['poNo']} shipMode: {ship_id} {note}")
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
        sp_id, note = resolve(token, "specialOperation", code, cache)
        print(f"  specialOperation {code}: {sp_id} {note}")
        sp_child.append({"styleID": ids["styleType"], "spID": sp_id,
                         "userName": user})

    return {
        "ordTypeID": ids["orderType"],
        "buyerID": ids["buyer"],
        "storeID": ids["store"],
        "seasonID": ids["season"],
        "factorySeasonID": ids["factorySeason"],
        "brandID": ids["brand"],
        "gmtDeptID": ids["gmtDept"],
        "gmtTypeID": ids["gmtType"],
        "styleTypeID": ids["styleType"],
        "contactNumber": inp["contactNumber"].strip(),
        "styleNo": inp["styleNo"].strip(),
        "totOrdQty": inp["totalOrderQty"],
        "currencyID": ids["currency"],
        "fobID": fob_name,
        "fobPrice": inp["fobPrice"],
        "orgRcvd": inp["initialOrderRcvd"],
        "bpcd": inp["bpcd"],
        "conRcvd": inp["confirmOrderRcvd"],
        "tnaid": ids["tnaType"],
        "factoryID": ids["factory"],
        "confirmStatus": inp.get("confirmStatus", "DEV"),
        "userName": user,
        "styleChild": style_child,
        "styleSpecialOPChild": sp_child,
    }


def main():
    files = sorted(glob.glob("style_input_*.json"))
    # skip dry-run test files
    files = [f for f in files if "test" not in f.lower()]
    if not files:
        print("No style_input_*.json files in this folder.")
        return
    print(f"Found {len(files)} style input file(s):")
    for f in files:
        print(" -", f)
    print("\nEach style: payload preview first, SEND only if you type SEND.\n")

    user = input("ERP user ID (your regular login): ").strip()
    password = getpass.getpass("ERP password (typed by you now, never saved): ")
    _, text = post_json(LOGIN_URL, {"userName": user, "password": password})
    login = json.loads(text)
    data = login.get("data") or {}
    token = data.get("accessToken")
    if not token:
        print("Login failed:", login.get("message"))
        return
    print(f"Login OK - {data.get('userFullName')} ({data.get('companyName')}).")

    cache = {}
    results = []
    for fname in files:
        with open(fname, encoding="utf-8") as fh:
            inp = json.load(fh)
        print(f"\n===== {inp.get('styleNo')}  ({fname}) =====")
        payload = build_payload(token, user, inp, cache)
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        answer = input(f"\nType SEND to create {inp.get('styleNo')} in ERP, "
                       "Enter/SKIP to skip: ").strip()
        if answer != "SEND":
            print("Skipped - nothing sent.")
            results.append((inp.get("styleNo"), "SKIPPED"))
            continue
        status, text = post_json(SAVE_URL, payload, token)
        print(f"POST SaveStyleMaster: HTTP {status}")
        print(text[:1000])
        results.append((inp.get("styleNo"), f"HTTP {status}"))

    print("\n===== SUMMARY =====")
    for style, result in results:
        print(f"  {style}: {result}")


if __name__ == "__main__":
    main()
