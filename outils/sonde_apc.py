"""Sonde temporaire : vérifie l'API publique de l'Alberta Purchasing Connection."""
import json, requests
s = requests.Session(); s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
j = s.get("https://purchasing.alberta.ca/api/opportunity/public/2024/03637", timeout=30).json()
print("TOP KEYS", list(j.keys()))
o = j["opportunity"]; print("OPP KEYS", [k for k in o.keys()])
for k in ("awards", "status", "statusCode", "awardedSuppliers", "interestedSuppliers"):
    if k in o: print(k, "=>", json.dumps(o[k], ensure_ascii=False)[:1500])
for k, v in j.items():
    if k != "opportunity": print("TOP", k, "=>", json.dumps(v, ensure_ascii=False)[:1500])
def post(tag, b):
    r = s.post("https://purchasing.alberta.ca/api/opportunity/search", json=b, timeout=30)
    print("====", tag, r.status_code); print(r.text[:1200])
    return r
for sel in ([{"value": "AWARD", "selected": True}], [{"code": "AWARD", "selected": True}], [{"value": "AWARD"}]):
    r = post(f"statuses={sel}", {"query": "janitorial", "filter": {"statuses": sel}, "limit": 3, "offset": 0})
    if r.ok: break
r = post("filter vide", {"query": "janitorial", "filter": {}, "limit": 3, "offset": 0})
