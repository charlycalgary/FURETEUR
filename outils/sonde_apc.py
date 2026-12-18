import json, requests
s = requests.Session(); s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
U = "https://purchasing.alberta.ca/api/opportunity/search"
def post(tag, f, extra=None):
    b = {"query": "janitorial", "filter": f, "limit": 3, "offset": 0}
    b.update(extra or {})
    r = s.post(U, json=b, timeout=30)
    print("====", tag, r.status_code); print(r.text[:1500]); return r
base = {"statuses": [{"value": "AWARD", "selected": True}]}
tries = [
 ("str custom", {**base, "postDateRange": "$$custom", "closeDateRange": "$$custom", "deliveryRegion": ""}),
 ("str vide", {**base, "postDateRange": "", "closeDateRange": "", "deliveryRegion": ""}),
 ("obj", {**base, "postDateRange": {"start": None, "end": None}, "closeDateRange": {"start": None, "end": None}, "deliveryRegion": {"value": "", "selected": False}}),
 ("obj2", {**base, "postDateRange": {"value": "$$custom", "selected": True}, "closeDateRange": {"value": "$$custom", "selected": True}, "deliveryRegion": {"value": "", "selected": True}}),
]
for tag, f in tries:
    r = post(tag, f)
    if r.ok: break
