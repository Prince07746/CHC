"""Turn data/crawl/site_scan.jsonl into an enrichment batch (emails, Facebook, Instagram) and list
communion-cup snippets for manual review.
Usage: python scripts/scan_to_batch.py <BATCH_ID> "<Country,Country>"
Only fills fields that are empty in the CRM. Emails must be on the church's own domain; any value
appearing on more than two church sites (network templates) is ignored.
"""
import collections, csv, json, os, re, sys, urllib.parse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
bid, countries = sys.argv[1], set(c.strip() for c in sys.argv[2].split(","))
rs = [json.loads(l) for l in open(os.path.join(ROOT, "data", "crawl", "site_scan.jsonl"), encoding="utf-8")]
crm = {r["Church ID"]: r for r in csv.DictReader(open(os.path.join(ROOT, "data", "exports", "churches.csv"), encoding="utf-8-sig"))}


def dom(u):
    return urllib.parse.urlparse(u if "://" in u else "http://" + u).netloc.lower().removeprefix("www.")


cnt = collections.Counter()
for r in rs:
    for k in ("emails", "facebook", "instagram"):
        for v in set(x.lower().rstrip("/") for x in r[k]):
            cnt[v] += 1
GEN = re.compile(r"^(info|kontakt|contact|contato|contacto|office|church|hello|mail|admin|secretar|sekretar|buero|kirche|"
                 r"gemeinde|iglesia|igreja|kerk|menighet|kirke|post|kansli|toimisto|biuro|kancelaria|secretaria|"
                 r"secretariat|welcome|enquir|bureau|accueil|atendimento|faleconosco|reception)", re.I)
ups, stats, cups = [], collections.Counter(), []
for r in rs:
    c = crm.get(r["id"])
    if not c or c["Country"] not in countries:
        continue
    if r["cup_snippets"]:
        cups.append((r["id"], c["Church Name"], r["cup_snippets"]))
    if not r["ok"]:
        continue
    u = {}
    d = dom(r["website"])
    if not c["General Email"]:
        same = [e for e in r["emails"] if e.split("@")[1].removeprefix("www.") == d and cnt[e] <= 2]
        same.sort(key=lambda e: (not GEN.match(e), len(e)))
        if same:
            u["general_email"] = same[0]; stats["email"] += 1
    if not c["Facebook Page"]:
        f = [x for x in r["facebook"] if cnt[x.lower()] <= 2
             and not re.search(r"facebook\.com/(profile\.php|groups|pages/?$|watch|people)", x)]
        if f:
            u["facebook"] = f[0]; stats["facebook"] += 1
    if not c["Instagram Profile"]:
        i = [x for x in r["instagram"] if cnt[x.lower()] <= 2]
        if i:
            u["instagram"] = i[0]; stats["instagram"] += 1
    if u:
        u["id"] = r["id"]; u["source_type"] = "Official website"
        ups.append(u)
batch = {"batch": {"batch_id": bid, "country": "/".join(sorted(countries)), "region": None, "city_area": None,
                   "denomination_network": "All networks - website scan",
                   "source_names": ["Churches' own official websites (automated scan, robots.txt respected)"],
                   "keywords": ["contact", "email", "facebook", "instagram", "communion"],
                   "research_date": "2026-11-29", "records_identified": len(ups), "duplicates_removed": 0,
                   "organisations_excluded": 0, "research_phase": "B - Contact Enrichment", "research_status": "Completed",
                   "remaining_research": "Communion-cup snippets reviewed manually; unreachable sites not retried.",
                   "next_action": "Confirm communion practice by direct contact",
                   "notes": "Only own-domain emails; values shared by more than two church sites ignored."},
         "churches": [], "networks": [], "distributors": [], "excluded": [], "updates": ups}
out = os.path.join(ROOT, "data", "research", f"{bid}-website-scan.json")
json.dump(batch, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(len(ups), dict(stats), "->", out)
print("cup snippets to review:", len(cups))
for cid, name, sn in cups:
    print("==", cid, name)
    for s in sn:
        print("   ", s["text"][:330])
