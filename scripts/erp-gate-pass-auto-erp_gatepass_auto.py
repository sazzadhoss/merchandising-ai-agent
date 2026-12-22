"""
Merchant Gate Pass AUTO input Excel theke.
Age GatePass_Template.xlsx fill up koro, tarpor:
Chalao:  python erp_gatepass_auto.py GatePass_Template.xlsx
"""
import getpass, json, sys, urllib.request

LOGIN_URL = "http://203.202.240.228:8089/pms_service/api/Login/LoginUser"
API = "http://203.202.240.228:8070/api"

def call(method, url, token, payload=None):
    headers = {"Authorization": "Bearer " + token}
    data = None
    if payload is not None:
        headers["Content-Type"] = "application/json"
        data = json.dumps(payload).encode()
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            body = resp.read().decode()
            try:
                return resp.status, json.loads(body)
            except Exception:
                return resp.status, body[:500]
    except Exception as exc:
        return str(exc), ""

def find(rows, name_key, keyword):
    for r in rows:
        if keyword.upper() in str(r.get(name_key, "")).upper():
            return r
    return None

def main():
    try:
        import openpyxl
    except ImportError:
        print("Age chalao: pip install openpyxl"); return
    path = sys.argv[1] if len(sys.argv) > 1 else "GatePass_Template.xlsx"
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    headers = [str(h) for h in rows[0]]
    data = [dict(zip(headers, r)) for r in rows[1:] if any(r)]
    print(f"{len(data)} gate pass row pelam")

    user = input("ERP user ID: ").strip()
    password = getpass.getpass("ERP password (dekhabe na): ")
    req = urllib.request.Request(
        LOGIN_URL, data=json.dumps({"userName": user, "password": password}).encode(),
        headers={"Content-Type": "application/json"}, method="POST")
    login = json.loads(urllib.request.urlopen(req, timeout=60).read())
    token = (login.get("data") or {}).get("accessToken") or ""
    if not token:
        print("Login failed"); return
    print("Login OK")

    _, buyers = call("GET", f"{API}/MarchantGatePass/GetBuyer", token)
    buyer = find(buyers, "cBuyer_Name", "VF ASIA")
    _, items = call("GET", f"{API}/MarchantGatePass/GetItemType", token)
    _, dests = call("GET", f"{API}/MarchantGatePass/GetDeliveryTo", token)
    _, units = call("GET", f"{API}/GeneralGatePass/GetUnit", token)
    _, depts = call("GET", f"{API}/GeneralGatePass/GetDepartment?comID=40", token)
    dept = find(depts, "cDeptname", "MARKETING")
    if not dept:
        print("Dept list:", [d.get("cDeptname") for d in depts])
    print("Department:", dept)
    dept_id = dept.get("nUserDept") if dept else None
    section_id = None
    for q in [f"deptID={dept_id}", f"nUserDept={dept_id}", f"comID=40&deptID={dept_id}"]:
        _, secs = call("GET", f"{API}/GeneralGatePass/GetSection?{q}", token)
        if secs:
            print("Section list:", secs[:3])
            sec = find(secs, "cSection_Description", "MERCHANDISING") or secs[0]
            section_id = sec.get("nSectionID")
            print("Section:", sec)
            break

    for i, d in enumerate(data, 1):
        item = find(items, "gp_description", str(d.get("itemTypeKeyword") or "Sample"))
        dest = find(dests, "gpd_company", str(d.get("deliveryToKeyword") or ""))
        unit = find(units, "cUnitDes", str(d.get("unitKeyword") or "PCS"))
        if not dest:
            print(f"Row {i}: Delivery To pai nai, skip"); continue
        payload = {
            "comID": 40, "deptID": dept_id, "sectionID": section_id,
            "buyer": buyer.get("cBuyer_Name") if buyer else "VF ASIA",
            "style": d.get("style") or "DEVELOPMENT-VF ASIA", "description": d.get("description"),
            "qty": int(d.get("qty") or 0),
            "unit": unit.get("nUnitID") if unit else None,
            "purpose": item.get("gp_description") if item else "Sample",
            "gmttype": "", "attention": d.get("attention") or "",
            "attmobileno": str(d.get("attMobile") or ""),
            "orderby": d.get("orderBy") or "",
            "ordcontactno": str(d.get("ordMobile") or ""),
            "carriedby": d.get("carriedBy") or "",
            "carriedbycontactno": str(d.get("carriedMobile") or ""),
            "returnsts": 1, "returnDate": None,
            "remarks": d.get("remarks") or "",
            "deliverytoID": dest.get("gpd_id"),
            "deliveryto": dest.get("gpd_company"),
            "address": dest.get("gpd_address"),
            "userName": user,
        }
        print(f"\nRow {i}: {payload['style']} -> {payload['deliveryto']} qty {payload['qty']}")
        if input("SEND likhle ADD hobe: ").strip() != "SEND":
            print("Skip"); continue
        status, reply = call("POST", f"{API}/MarchantGatePass/SaveMarchantGatePass", token, payload)
        print("Save:", status, reply)
    if input("\nCOMPLETE likhle sob complete hobe: ").strip() == "COMPLETE":
        status, reply = call("PUT", f"{API}/MarchantGatePass/CompleteMarchantGatePassGatePass",
                             token, [{"completedby": user}])
        print("Complete:", status, reply)

if __name__ == "__main__":
    main()
