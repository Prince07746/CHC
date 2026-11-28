"""Polite scan of each church's OWN website (from the CRM) for:
 - generic contact emails and Facebook/Instagram links published on the site
 - pages that mention communion, with text snippets around individual / pre-filled cup wording
Respects robots.txt, 1 homepage + up to 4 relevant internal pages per site. Results -> data/crawl/site_scan.jsonl
Usage: python scripts/site_scan.py [country names comma-separated]  (default: all)
"""
import csv, json, os, re, sys, threading, queue, time
import urllib.request, urllib.parse, urllib.robotparser
from html import unescape

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "data", "crawl", "site_scan.jsonl")
UA = "Mozilla/5.0 (compatible; church-directory-research/1.0)"
TIMEOUT = 12
MAXB = 1_500_000

COMMUNION = r"communion|lord'?s supper|holy supper|breaking of bread|abendmahl|herrenmahl|sainte[ -]c[eè]ne|santa cena|cena del se[nñ]or|santa ceia|ceia do senhor|avondmaal|nattvard|nadver|ehtoollinen|ehtoollis|wieczerz|komuni|cina domnului|cina domneasc|frangerea p[aâ]inii|[uú]rvacsor|ve[cč]e[rř]e p[aá]n|ve[cč]era p[aá]nov|santa comunh|santa ceia"
CUP = (r"individual (communion )?cups?|communion cups?|pre-?filled|prefilled|self-contained (communion )?cups?|"
       r"einzelkelch|einzelbecher|einzelne[n]? (kelche|becher)|kleine[n]? becher|"
       r"gobelets? individuels?|coupes? individuelles?|petits? gobelets?|"
       r"copas? individuales?|copitas?|vasitos?|copinhos?|c[aá]lices? individuais|"
       r"bekertjes|kelkjes|"
       r"sm[aå] b[aä]gare|individuelle? b[aæ]gre|sm[aå] beger|enkeltbeger|"
       r"yksittäis\w* malja|pikarit|"
       r"kubecz\w+|kieliszk\w+|"
       r"p[aă]h[aă]rele|pahare individuale|"
       r"kis poharak|poh[aá]rk\w+|kal[ií][sš]k\w+|"
       r"common cup|gemeinschaftskelch|one cup|single cup|calice comune")
RE_COMM = re.compile(COMMUNION, re.I)
RE_CUP = re.compile(CUP, re.I)
RE_EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
RE_HREF = re.compile(r"""href\s*=\s*["']([^"'#]+)["'][^>]*>(.*?)</a""", re.I | re.S)
LINK_HINT = re.compile(r"kontakt|contact|about|ueber|uber-uns|wir|chi-siamo|qui-sommes|quienes|sobre|over-ons|om-oss|om-os|meist|o-nas|despre|rolunk|"
                       + COMMUNION.replace("'?", "").replace(" ", "[-_ ]?").replace("[ -]", "[-_ ]?"), re.I)
SKIP_EMAIL = re.compile(r"\.(png|jpe?g|gif|webp|svg)$|example\.|sentry|wixpress|domain\.com|email\.com|yourdomain|@2x", re.I)


def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "en,*;q=0.5"})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
        ctype = r.headers.get("Content-Type", "")
        if "html" not in ctype and ctype:
            return r.geturl(), ""
        raw = r.read(MAXB)
        cs = r.headers.get_content_charset() or "utf-8"
        return r.geturl(), raw.decode(cs, errors="ignore")


def fetch_raw(url):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
        return r.geturl(), r.read(200_000).decode("utf-8", errors="ignore")


def text_of(html):
    html = re.sub(r"(?is)<(script|style|noscript)[^>]*>.*?</\1>", " ", html)
    t = re.sub(r"(?s)<[^>]+>", " ", html)
    return re.sub(r"\s+", " ", unescape(t))


def snippets(text, rx, width=160, limit=4):
    out = []
    for m in rx.finditer(text):
        s = text[max(0, m.start() - width): m.end() + width].strip()
        if not any(s[:60] in o for o in out):
            out.append(s)
        if len(out) >= limit:
            break
    return out


def scan(cid, site):
    res = {"id": cid, "website": site, "ok": False, "emails": [], "facebook": [], "instagram": [],
           "communion_pages": [], "cup_snippets": [], "error": None}
    if not re.match(r"https?://", site):
        site = "http://" + site
    host = urllib.parse.urlparse(site).netloc.lower()
    if any(h in host for h in ("facebook.com", "instagram.com", "youtube.com", "linktr.ee")):
        res["error"] = "social-only"
        return res
    try:
        # read robots.txt with our own User-Agent (urllib's default UA is often refused, which
        # RobotFileParser would wrongly treat as "disallow everything")
        rp = urllib.robotparser.RobotFileParser()
        try:
            _, rtxt = fetch_raw(f"{urllib.parse.urlparse(site).scheme}://{host}/robots.txt")
            rp.parse(rtxt.splitlines())
        except Exception:
            rp = None
        if rp and not rp.can_fetch(UA, site):
            res["error"] = "robots"
            return res
        final, html = fetch(site)
        res["ok"] = True
        base_host = urllib.parse.urlparse(final).netloc.lower().removeprefix("www.")
        pages = [(final, html)]
        cand = []
        for href, label in RE_HREF.findall(html):
            u = urllib.parse.urljoin(final, unescape(href.strip()))
            pu = urllib.parse.urlparse(u)
            if pu.netloc.lower().removeprefix("www.") != base_host or pu.scheme not in ("http", "https"):
                continue
            if re.search(r"\.(pdf|jpe?g|png|zip|mp3|mp4)$", pu.path, re.I):
                continue
            if LINK_HINT.search(pu.path) or LINK_HINT.search(text_of(label)):
                if u not in cand and u != final:
                    cand.append(u)
        for u in cand[:4]:
            if rp and not rp.can_fetch(UA, u):
                continue
            try:
                pages.append(fetch(u))
            except Exception:
                pass
            time.sleep(0.5)
        emails, fb, ig = set(), set(), set()
        for url, h in pages:
            for e in RE_EMAIL.findall(unescape(h)):
                e = e.strip(".").lower()
                if not SKIP_EMAIL.search(e):
                    emails.add(e)
            for m in re.findall(r"https?://(?:www\.|m\.)?facebook\.com/[A-Za-z0-9_.\-/%]+", h):
                if not re.search(r"sharer|/tr\b|plugins|dialog|share\.php|/events?/|/photos?/|/posts?/", m):
                    fb.add(m.rstrip("/"))
            for m in re.findall(r"https?://(?:www\.)?instagram\.com/[A-Za-z0-9_.]+", h):
                if not re.search(r"instagram\.com/(p|explore|reel|accounts)$", m):
                    ig.add(m.rstrip("/"))
            t = text_of(h)
            if RE_COMM.search(t):
                res["communion_pages"].append(url)
                for s in snippets(t, RE_CUP):
                    res["cup_snippets"].append({"url": url, "text": s})
        res["emails"] = sorted(emails)[:10]
        res["facebook"] = sorted(fb)[:3]
        res["instagram"] = sorted(ig)[:3]
    except Exception as ex:
        res["error"] = type(ex).__name__ + ": " + str(ex)[:120]
    return res


def main():
    only = set(a.strip() for a in sys.argv[1].split(",")) if len(sys.argv) > 1 else None
    rows = list(csv.DictReader(open(os.path.join(ROOT, "data", "exports", "churches.csv"), encoding="utf-8-sig")))
    done = set()
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    if os.path.exists(OUT):
        for line in open(OUT, encoding="utf-8"):
            try:
                done.add(json.loads(line)["id"])
            except Exception:
                pass
    todo = [(r["Church ID"], r["Official Website"].strip()) for r in rows
            if r["Official Website"].strip() and r["Church ID"] not in done and (not only or r["Country"] in only)]
    print(f"to scan: {len(todo)} (already done {len(done)})", flush=True)
    q = queue.Queue()
    for t in todo:
        q.put(t)
    lock = threading.Lock()
    out = open(OUT, "a", encoding="utf-8")
    n = [0]

    def worker():
        while True:
            try:
                cid, site = q.get_nowait()
            except queue.Empty:
                return
            r = scan(cid, site)
            with lock:
                out.write(json.dumps(r, ensure_ascii=False) + "\n")
                out.flush()
                n[0] += 1
                if n[0] % 200 == 0:
                    print(f"{n[0]}/{len(todo)}", flush=True)

    ths = [threading.Thread(target=worker, daemon=True) for _ in range(16)]
    for t in ths:
        t.start()
    for t in ths:
        t.join()
    out.close()
    print("done", n[0])


if __name__ == "__main__":
    main()
