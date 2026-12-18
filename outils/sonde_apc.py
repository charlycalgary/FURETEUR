import json, requests, re, html
s = requests.Session(); s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
j = s.get("https://purchasing.alberta.ca/api/opportunity/public/2023/05495", timeout=30).json()
o = j["opportunity"]
for k in ("title","solicitationNumber","solicitationTypeCode","postingTypeCode","regionOfDelivery","estimatedValue","actualValue","postDateTime","closeDateTime","deliveryStartDate","deliveryEndDate","statusCode","awardComments","estimatedTradeAgreement","actualTradeAgreement","submissionDetails","additionalRequirements"):
    print(k, "=>", o.get(k))
print("DESC =>", re.sub(r"\s+"," ",html.unescape(re.sub("<[^>]+>"," ",o.get("projectDescription") or "")))[:3000])
print("CONTACT =>", json.dumps(o.get("contactInformation"), ensure_ascii=False))
print("DOCS =>", [d.get("filename") for d in (o.get("documents") or [])], [d.get("filename") for d in (o.get("addendaDocuments") or [])])
print("AWARDS =>", json.dumps(j.get("awards"), ensure_ascii=False)[:1500])
print("BIDDERS =>", [ (b.get("alternativeSupplierDisplayName"), (b.get("address") or {}).get("city"), [a.get("amount") for a in (b.get("bidAmounts") or [])]) for b in j.get("bidders") or []])
print("BIDAMOUNTOPTIONS =>", json.dumps(j.get("bidAmountOptions"), ensure_ascii=False)[:800])
print("ORG =>", json.dumps(j.get("contractingEntityContactInformation"), ensure_ascii=False)[:500])
for st in ("OPEN","CLOSED","EVALUATION","SELECTION","AWARD","CANCELLED"):
    b = {"query": "Civida", "limit": 50, "offset": 0, "filter": {"statuses": [{"value": st, "selected": True}], "postDateRange": "$$custom", "closeDateRange": "$$custom", "deliveryRegion": ""}}
    r = s.post("https://purchasing.alberta.ca/api/opportunity/search", json=b, timeout=30)
    vals = r.json().get("values") or [] if r.ok else []
    for v in vals:
        print("CIVIDA", st, v.get("referenceNumber"), "|", v.get("title"), "|", v.get("postDateTime"), "|", v.get("closeDateTime"))
    import time; time.sleep(1)
for q in ("call centre", "answering service", "contact centre"):
  for st in ("OPEN","EVALUATION","SELECTION"):
    b = {"query": q, "limit": 50, "offset": 0, "filter": {"statuses": [{"value": st, "selected": True}], "postDateRange": "$$custom", "closeDateRange": "$$custom", "deliveryRegion": ""}}
    r = s.post("https://purchasing.alberta.ca/api/opportunity/search", json=b, timeout=30)
    for v in (r.json().get("values") or [] if r.ok else []):
        print("CC", st, v.get("referenceNumber"), "|", v.get("title"), "|", v.get("closeDateTime"))
    time.sleep(1)
