"""Sonde temporaire : vérifie l'API publique de l'Alberta Purchasing Connection."""
import json, requests
s = requests.Session(); s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
def show(tag, r):
    print("====", tag, r.status_code, r.headers.get("content-type"))
    t = r.text
    try:
        j = r.json(); t = json.dumps(j, ensure_ascii=False)[:3000]
    except Exception:
        t = t[:600]
    print(t)
show("GET 2026/01135", s.get("https://purchasing.alberta.ca/api/opportunity/public/2026/01135", timeout=30))
show("GET 2024/03637", s.get("https://purchasing.alberta.ca/api/opportunity/public/2024/03637", timeout=30))
bodies = [
  {"query": "janitorial", "statuses": ["AWARD"], "page_size": 5, "cursor": "0"},
  {"query": "janitorial", "filter": {"statuses": ["AWARD"]}, "limit": 5, "offset": 0},
  {"query": "janitorial", "queryMode": "standard", "filter": {"solicitationNumber": "", "categories": [], "statuses": ["AWARD"]}, "limit": 5, "offset": 0, "sortOptions": [{"field": "PostDateTime", "direction": "desc"}]},
]
for i, b in enumerate(bodies):
    show(f"POST search #{i}", s.post("https://purchasing.alberta.ca/api/opportunity/search", json=b, timeout=30))
