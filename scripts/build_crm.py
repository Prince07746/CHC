"""
The Holy Supper - International Church CRM builder.

Source of truth: research batch files in data/research/*.json (format: data/RESEARCH_SCHEMA.md).
Each run:
  1. loads every batch, applies mandatory exclusions, de-duplicates, assigns permanent IDs
     (kept in data/id_registry.json so IDs never change between runs);
  2. reads the existing workbook (if any) and keeps everything the owner typed in it:
     non-formula cells of the three database sheets (user value wins over research value),
     Global Assumptions, and the whole Sales Pipeline;
  3. writes the 8-sheet workbook + a timestamped copy in output/versions/;
  4. writes data/exclusions_log.csv and data/source_log.csv (kept outside the commercial CRM).

Usage:  python scripts/build_crm.py
"""
import collections
import csv
import glob
import json
import os
import re
import shutil
import sys
import unicodedata
from datetime import date, datetime

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
RESEARCH = os.path.join(DATA, "research")
OUT_DIR = os.path.join(ROOT, "output")
OUT_FILE = os.path.join(OUT_DIR, "The Holy Supper – International Church CRM.xlsx")
REGISTRY = os.path.join(DATA, "id_registry.json")
SNAPSHOT = os.path.join(DATA, "last_generated.json")  # what the builder last wrote, to detect owner edits
GEN = {"Church Database": {}, "Church Networks": {}, "Distributors": {}}


def snapval(v):
    if isinstance(v, (list, tuple)):
        v = "; ".join(str(i) for i in v if i not in (None, ""))
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return None if v in (None, "") else str(v)
MAX_ROWS = 50001  # validation / formatting reach (50,000 records)
PIPELINE_ROWS = 100

# ---------------------------------------------------------------- style
BLACK, ANTHRACITE, GREEN, GOLD = "111111", "2B2B2B", "1F4D3A", "C9A227"
GREY_L, GREEN_L, GOLD_L, RED_L, YEL_L = "F2F2F2", "DCE9E2", "F6EBC8", "F8D7D7", "FFF6D6"
F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)
HEAD_FILL = PatternFill("solid", fgColor=GREEN)
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(bottom=THIN)
INPUT_FONT = F(color="0000FF")

# ---------------------------------------------------------------- markets
COUNTRIES = {
    "IT": "Italy", "GB": "United Kingdom", "IE": "Ireland", "DE": "Germany", "FR": "France", "ES": "Spain",
    "PT": "Portugal", "NL": "Netherlands", "BE": "Belgium", "LU": "Luxembourg", "CH": "Switzerland",
    "AT": "Austria", "DK": "Denmark", "SE": "Sweden", "NO": "Norway", "FI": "Finland", "IS": "Iceland",
    "PL": "Poland", "CZ": "Czech Republic", "SK": "Slovakia", "HU": "Hungary", "RO": "Romania",
    "BG": "Bulgaria", "GR": "Greece", "HR": "Croatia", "SI": "Slovenia", "RS": "Serbia", "AL": "Albania",
    "BA": "Bosnia and Herzegovina", "ME": "Montenegro", "MK": "North Macedonia", "XK": "Kosovo",
    "EE": "Estonia", "LV": "Latvia", "LT": "Lithuania", "MD": "Moldova", "UA": "Ukraine", "MT": "Malta",
    "CY": "Cyprus", "BR": "Brazil", "AR": "Argentina", "CO": "Colombia", "MX": "Mexico", "UY": "Uruguay",
    "AU": "Australia",
}
NAME_TO_ISO = {v.lower(): k for k, v in COUNTRIES.items()}
NAME_TO_ISO.update({"italia": "IT", "uk": "GB", "england": "GB", "scotland": "GB", "wales": "GB",
                    "brasil": "BR", "méxico": "MX", "deutschland": "DE", "españa": "ES",
                    # Crown dependencies are counted with the United Kingdom
                    "gg": "GB", "je": "GB", "im": "GB", "guernsey": "GB", "jersey": "GB", "isle of man": "GB"})

IT_REGIONS = {"lombardy": "Lombardia", "piedmont": "Piemonte", "aosta valley": "Valle d'Aosta",
              "tuscany": "Toscana", "sicily": "Sicilia", "sardinia": "Sardegna", "apulia": "Puglia",
              "latium": "Lazio", "trentino-south tyrol": "Trentino-Alto Adige",
              "friuli venezia giulia": "Friuli-Venezia Giulia", "emilia romagna": "Emilia-Romagna"}

STYLES = ["Contemporary", "Moderately Contemporary", "Traditional", "Requires Verification"]
USAGE = ["Confirmed Pre-filled Communion Cup User", "Confirmed Individual Cup User",
         "Potentially Compatible", "Requires Verification", "Incompatible"]
STAGES = ["Not Contacted", "Contacted", "Awaiting Response", "Interested", "Sample Requested", "Sample Sent",
          "Quotation Sent", "Negotiation", "Customer", "Not Interested", "Lost"]
PRIORITIES = ["Very High Priority", "High Priority", "Medium Priority", "Low Priority",
              "Very Low Priority", "Requires Research"]
RS_STATUS = ["Not Started", "In Progress", "Partially Completed", "Completed", "Requires Verification"]
FREQS = [("Weekly", 52), ("Bi-weekly", 26), ("Monthly", 12), ("Quarterly", 4), ("Occasional", 0)]
DATA_STATUS = ["Verified Data", "Estimated Data", "Scenario Assumption", "Unknown Data"]
CONFIDENCE = ["High", "Medium", "Low"]
PHASES = ["A - Mass Discovery", "B - Contact Enrichment", "C - Commercial Qualification"]

# ---------------------------------------------------------------- exclusions (brief §6-7)
IT_EXCL = [r"\badi\b", r"assemblee di dio", r"chiesa apostolica", r"apostolic church", r"riconciliazione",
           r"avventist", r"adventist", r"battist", r"baptist", r"fratelli", r"brethren",
           r"parola della grazia", r"\bpdg\b", r"missione paradiso", r"cattolic", r"catholic",
           r"ortodoss", r"orthodox", r"valdes", r"waldens", r"luteran", r"lutheran",
           r"testimoni di geova", r"jehovah", r"mormon", r"latter.day"]
INTL_EXCL = [r"advent", r"adwent", r"cat[oó]lic", r"catholic", r"katholi", r"katoli", r"orthodox", r"ortodox",
             r"prawos[lł]awn", r"jehovah", r"jehova", r"zeugen jehovas", r"mormon", r"latter.day"]


# Named exceptions: models listed in the brief or bodies that are not the excluded Italian ones
ALLOW = [r"lagoinha", r"international baptist convention", r"assembleia de deus", r"assemblies of god (uk|great britain)"]


def excluded_reason(rec, iso):
    hay = " ".join(str(rec.get(k) or "") for k in ("church_name", "denomination", "network_name")).lower()
    hay = re.sub(r"\b(not|non|no)[ -](adi|affiliated[^,;)]*)", " ", hay)
    if any(re.search(a, hay) for a in ALLOW):
        hay = re.sub(r"batist\w*|baptist\w*|assembleia de deus", " ", hay)
    for pat in (IT_EXCL if iso == "IT" else INTL_EXCL):
        if re.search(pat, hay):
            return f"Mandatory exclusion rule matched: '{pat}'"
    if (rec.get("communion_cup_usage") or "") == "Incompatible":
        return "Documented incompatibility"
    return None


# ---------------------------------------------------------------- helpers
STOP = {"chiesa", "church", "cristiana", "christian", "evangelica", "evangelical", "comunita", "community",
        "di", "del", "della", "dei", "the", "of", "la", "il", "le", "igreja", "iglesia", "de", "da", "do"}


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def norm(s):
    s = strip_accents(str(s or "")).lower()
    if re.search(r"[Ͱ-ϿЀ-ԯ֐-ۿ]", s):
        # Greek / Cyrillic / Hebrew / Arabic names: keep those letters, or every such name
        # would collapse to an empty key and be merged as a duplicate
        s = re.sub(r"[^\w ]|_", " ", s)
    else:
        # Latin script: unchanged rule (keeps existing permanent IDs stable)
        s = re.sub(r"[^a-z0-9 ]", " ", s)
    return " ".join(w for w in s.split() if w not in STOP)


def norm_url(u):
    if not u:
        return ""
    u = str(u).lower().strip()
    u = re.sub(r"^https?://", "", u)
    u = re.sub(r"^www\.", "", u)
    return u.rstrip("/")


def norm_phone(p):
    return re.sub(r"\D", "", str(p or ""))


def iso_of(v):
    v = str(v or "").strip()
    if v.upper() in COUNTRIES:
        return v.upper()
    return NAME_TO_ISO.get(v.lower())


def freq_norm(v):
    s = strip_accents(str(v or "")).lower()
    if not s:
        return None
    if any(k in s for k in ("bi-week", "biweek", "two week", "every other", "quindic", "2 settiman")):
        return "Bi-weekly"
    if any(k in s for k in ("week", "settiman", "ogni domenica", "every sunday", "semanal", "toda")):
        return "Weekly"
    if any(k in s for k in ("month", "mens", "mese", "mensal", "first sunday", "prima domenica")):
        return "Monthly"
    if any(k in s for k in ("quarter", "trimest")):
        return "Quarterly"
    return None


def num(v):
    if v in (None, ""):
        return None
    try:
        return int(float(str(v).replace(",", "").replace(".", "") if re.fullmatch(r"\d{1,3}([.,]\d{3})+", str(v)) else v))
    except (TypeError, ValueError):
        return None


def pick(v, allowed, default):
    return v if v in allowed else default


def clean(v):
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


# ---------------------------------------------------------------- registry
def load_registry():
    if os.path.exists(REGISTRY):
        with open(REGISTRY, encoding="utf-8") as f:
            return json.load(f)
    return {"churches": {}, "networks": {}, "distributors": {}, "counters": {}}


def next_id(reg, prefix):
    reg["counters"][prefix] = reg["counters"].get(prefix, 0) + 1
    return f"{prefix}-{reg['counters'][prefix]:06d}"


# ---------------------------------------------------------------- merge research
def load_batches():
    batches = []
    for p in sorted(glob.glob(os.path.join(RESEARCH, "*.json"))):
        try:
            with open(p, encoding="utf-8") as f:
                b = json.load(f)
            b["_file"] = os.path.basename(p)
            batches.append(b)
        except Exception as e:  # keep going, report
            print(f"WARNING: cannot read {p}: {e}")
    return batches


def merge(batches, reg):
    networks, churches, dists = {}, {}, {}
    excluded_log, progress, pending_updates = [], [], []
    today = date.today().isoformat()

    def net_id_for(name, denom=None, iso=None):
        k = norm(name)
        if not k:
            return None
        if k not in reg["networks"]:
            reg["networks"][k] = next_id(reg, "NW")
        nid = reg["networks"][k]
        if nid not in networks:
            networks[nid] = {"network_name": name, "denomination": denom, "hq_country": iso}
        return nid

    def fill(dst, src):
        for k, v in src.items():
            if clean(v) is not None and clean(dst.get(k)) is None:
                dst[k] = v

    for b in batches:
        meta = b.get("batch") or {}
        bdate = meta.get("research_date") or today
        added = dupes = excl = 0

        for n in b.get("networks") or []:
            name = clean(n.get("network_name"))
            if not name:
                continue
            iso = iso_of(n.get("hq_country"))
            reason = excluded_reason({"church_name": name, "denomination": n.get("denomination")}, iso or "IT")
            if reason:
                excluded_log.append([meta.get("batch_id"), "Network", name, n.get("hq_city"), reason])
                continue
            nid = net_id_for(name, n.get("denomination"), iso)
            rec = dict(n)
            rec["hq_country"] = iso
            rec["_date"] = bdate
            fill(networks[nid], rec)

        seen_idx = {}  # secondary keys -> church id
        for cid, c in churches.items():
            for key in c["_keys"]:
                seen_idx[key] = cid

        # A website or phone shared by several differently-named records in the same batch
        # (e.g. a network's central site listing many assemblies) is not a duplicate signal.
        shared = collections.Counter()
        for c in b.get("churches") or []:
            cty = norm(clean(c.get("city")) or "")
            if c.get("website"):
                shared[f"w|{norm_url(c['website'])}|{cty}"] += 1
            p = norm_phone(c.get("phone"))
            if len(p) >= 8:
                shared[f"p|{p}|{cty}"] += 1
            shared[f"n|{norm(clean(c.get('church_name')) or '')}|{iso_of(c.get('country'))}|{cty}"] += 1

        for c in b.get("churches") or []:
            name = clean(c.get("church_name"))
            iso = iso_of(c.get("country"))
            if not name or not iso:
                continue
            if iso == "US":
                continue
            reason = excluded_reason(c, iso)
            if reason:
                excl += 1
                excluded_log.append([meta.get("batch_id"), "Church", name, c.get("city"), reason])
                continue
            city = clean(c.get("city")) or ""
            keys = [f"n|{norm(name)}|{iso}|{norm(city)}"]
            # Several same-named churches in one city within a batch (e.g. "Iglesia Evangélica
            # Filadelfia" in Madrid) are different congregations: tell them apart by street.
            plain_key = keys[0]
            if shared[keys[0]] > 1 and c.get("street_address"):
                keys[0] += f"|{norm(clean(c.get('street_address')))}"
            if c.get("website"):
                keys.append(f"w|{norm_url(c['website'])}|{norm(city)}")
            ph = norm_phone(c.get("phone"))
            if len(ph) >= 8:
                keys.append(f"p|{ph}|{norm(city)}")
            keys = [keys[0]] + [k for k in keys[1:] if shared[k] <= 1]
            hit =next((seen_idx[k] for k in keys if k in seen_idx), None)
            rec = dict(c)
            rec["country"] = iso
            if iso == "IT" and rec.get("region"):
                rec["region"] = IT_REGIONS.get(str(rec["region"]).lower(), rec["region"])
            rec["_date"] = bdate
            if hit:
                dupes += 1
                fill(churches[hit], rec)
                churches[hit]["_keys"] = list(set(churches[hit]["_keys"] + keys))
            else:
                primary = keys[0]
                cid = None
                if primary != plain_key:
                    # keep the permanent ID a record had before same-name records were split by street
                    old = reg["churches"].get(plain_key)
                    if old and old not in churches:
                        cid = old
                        reg["churches"][primary] = cid
                cid = cid or reg["churches"].get(primary)
                if cid in churches:
                    cid = None
                if not cid:
                    cid = next_id(reg, f"{iso}-CH")
                    reg["churches"][primary] = cid
                rec["_keys"] = keys
                churches[cid] = rec
                added += 1
            for k in keys:
                seen_idx[k] = hit or cid
            if rec.get("network_name"):
                tgt = churches[hit or cid]
                tgt["_nid"] = net_id_for(rec["network_name"], rec.get("denomination"), iso)

        for d in b.get("distributors") or []:
            name = clean(d.get("company_name"))
            iso = iso_of(d.get("country"))
            if not name or not iso:
                continue
            k = f"{norm(name)}|{iso}"
            did = reg["distributors"].get(k)
            if not did:
                did = next_id(reg, f"{iso}-DS")
                reg["distributors"][k] = did
            rec = dict(d)
            rec["country"] = iso
            rec["_date"] = bdate
            if did in dists:
                dupes += 1
                fill(dists[did], rec)
            else:
                dists[did] = rec
                added += 1

        for e in b.get("excluded") or []:
            excl += 1
            excluded_log.append([meta.get("batch_id"), "Researcher exclusion", e.get("name"), e.get("city"),
                                 e.get("reason")])

        progress.append({
            "id": meta.get("batch_id") or b["_file"],
            "country": COUNTRIES.get(iso_of(meta.get("country")) or "", meta.get("country")),
            "region": meta.get("region"), "city": meta.get("city_area"),
            "network": meta.get("denomination_network"),
            "sources": "; ".join(meta.get("source_names") or []) if isinstance(meta.get("source_names"), list) else meta.get("source_names"),
            "keywords": "; ".join(meta.get("keywords") or []) if isinstance(meta.get("keywords"), list) else meta.get("keywords"),
            "start": meta.get("research_date") or today, "update": meta.get("research_date") or today,
            "identified": meta.get("records_identified") or (len(b.get("churches") or []) + len(b.get("distributors") or [])),
            "added": added, "dupes": dupes + (meta.get("duplicates_removed") or 0),
            "excluded": max(excl, meta.get("organisations_excluded") or 0),
            "phase": meta.get("research_phase") or PHASES[0],
            "status": pick(meta.get("research_status"), RS_STATUS, "In Progress"),
            "remaining": meta.get("remaining_research"), "next": meta.get("next_action"), "notes": meta.get("notes"),
        })
        for u in b.get("updates") or []:
            u = dict(u)
            u["_batch"] = meta.get("batch_id")
            u["_date"] = bdate
            u["_phase"] = meta.get("research_phase")
            pending_updates.append(u)

    # ---- enrichment updates (Phase B/C): override existing records by ID with non-null values
    PROTECTED = {"id", "remove", "remove_reason", "_batch", "_date", "_phase", "country"}
    for u in pending_updates:
        uid = u.get("id")
        target = churches.get(uid) or dists.get(uid) or networks.get(uid)
        if target is None:
            print(f"WARNING: update for unknown ID {uid} (batch {u['_batch']}) ignored")
            continue
        if u.get("remove"):
            name = target.get("church_name") or target.get("company_name") or target.get("network_name")
            excluded_log.append([u["_batch"], "Removed on verification", name, target.get("city"),
                                 u.get("remove_reason") or "Removed after verification"])
            for pool in (churches, dists, networks):
                pool.pop(uid, None)
            continue
        for k in u.get("clear") or []:  # explicitly blank a wrong value, e.g. {"id": ..., "clear": ["instagram"]}
            if k not in PROTECTED:
                target[k] = None
        for k, v in u.items():
            if k in PROTECTED or k == "clear" or clean(v) is None:
                continue
            target[k] = v
        if uid in churches:
            iso = target["country"]
            reason = excluded_reason(target, iso)
            if reason:
                excluded_log.append([u["_batch"], "Church", target.get("church_name"), target.get("city"), reason])
                churches.pop(uid)
                continue
            if u.get("network_name"):
                target["_nid"] = net_id_for(u["network_name"], target.get("denomination"), iso)
            target["_date"] = u["_date"]
            if u.get("_phase") in PHASES:
                target["_phase"] = u["_phase"]
    return churches, networks, dists, excluded_log, progress


# ---------------------------------------------------------------- python mirror of scoring (only for ordering Priority Leads)
def church_score_py(c):
    style = c.get("ecclesiastical_style") or "Requires Verification"
    use = c.get("communion_cup_usage") or "Requires Verification"
    if use == "Incompatible":
        compat = "Not Compatible"
    elif use in USAGE[:2] or style == "Contemporary":
        compat = "High"
    else:
        compat = {"Moderately Contemporary": "Medium", "Traditional": "Low"}.get(style, "Requires Verification")
    if compat == "Requires Verification" and use == "Requires Verification":
        return None
    s = {"High": 25, "Medium": 15, "Low": 5, "Not Compatible": 0}.get(compat, 10)
    s += {USAGE[0]: 25, USAGE[1]: 18, USAGE[2]: 10, USAGE[3]: 8}.get(use, 0)
    att = num(c.get("verified_attendance")) or num(c.get("estimated_attendance"))
    s += 6 if not att else 15 if att >= 1000 else 12 if att >= 300 else 8 if att >= 100 else 4
    s += {"Weekly": 15, "Bi-weekly": 12, "Monthly": 9, "Quarterly": 4, "Occasional": 2}.get(c.get("_freq"), 6)
    s += 10 if (num(c.get("number_of_campuses")) or 0) >= 2 else 6 if c.get("_nid") else 0
    s += (5 if c.get("general_email") or c.get("office_email") else 0) + (3 if c.get("phone") else 0) + (2 if c.get("website") else 0)
    return s


# ---------------------------------------------------------------- read owner edits from existing workbook
def read_existing():
    out = {"Church Database": {}, "Church Networks": {}, "Distributors": {}, "assumptions": {}, "pipeline": []}
    if not os.path.exists(OUT_FILE):
        return out
    try:
        wb = load_workbook(OUT_FILE)
    except Exception as e:
        print(f"WARNING: existing workbook unreadable, owner edits not merged: {e}")
        return out
    snap = {}
    if os.path.exists(SNAPSHOT):
        with open(SNAPSHOT, encoding="utf-8") as f:
            snap = json.load(f)
    for sh in ("Church Database", "Church Networks", "Distributors"):
        if sh not in wb.sheetnames:
            continue
        ws = wb[sh]
        heads = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            gen = snap.get(sh, {}).get(row[0])
            edits = {}
            for h, v in zip(heads, row):
                if v in (None, "") or (isinstance(v, str) and v.startswith("=")):
                    continue
                if gen is None:  # no snapshot of what the builder wrote: only trust sales status
                    if h == "Contact Status" and v != "Not Contacted":
                        edits[h] = v
                elif snapval(v) != gen.get(h):  # owner changed it in Excel
                    edits[h] = v
            if edits:
                out[sh][row[0]] = edits
    if "Dashboard" in wb.sheetnames:
        ws = wb["Dashboard"]
        for r in range(4, 9):
            if ws.cell(r, 5).value:
                out["assumptions"][ws.cell(r, 5).value] = ws.cell(r, 6).value
    if "Sales Pipeline" in wb.sheetnames:
        ws = wb["Sales Pipeline"]
        heads = [c.value for c in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            vals = {h: v for h, v in zip(heads, row)
                    if v not in (None, "") and not (isinstance(v, str) and v.startswith("="))}
            if vals:
                out["pipeline"].append(vals)
    return out


# ---------------------------------------------------------------- sheet writing helpers
def header(ws, cols, widths=None):
    for i, h in enumerate(cols, 1):
        c = ws.cell(1, i, h)
        c.font = F(bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, max(12, min(34, len(h) + 4)))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "C2"


def add_table(ws, name, ncols, nrows):
    ref = f"A1:{get_column_letter(ncols)}{max(2, nrows + 1)}"
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(t)


def put(ws, r, c, v, fmt=None, font=None, text=False):
    cell = ws.cell(r, c)
    if isinstance(v, (list, tuple)):
        v = "; ".join(str(i) for i in v if i not in (None, ""))
    elif isinstance(v, dict):
        v = json.dumps(v, ensure_ascii=False)
    if v is not None and v != "":
        cell.value = v
    if text:
        cell.number_format = "@"
    elif fmt:
        cell.number_format = fmt
    cell.font = font or F()
    return cell


def dv(ws, items, rng):
    v = DataValidation(type="list", formula1='"' + ",".join(items) + '"', allow_blank=True)
    v.add(rng)
    ws.add_data_validation(v)


def priority_cf(ws, col, last):
    rng = f"{col}2:{col}{last}"
    for txt, fill, font in (("Very High Priority", GOLD, "000000"), ("High Priority", GREEN, "FFFFFF"),
                            ("Medium Priority", GREEN_L, "000000"), ("Requires Research", GREY_L, "666666")):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'],
                                                      fill=PatternFill("solid", fgColor=fill),
                                                      font=Font(name="Arial", color=font, bold=True)))


def score_band(cell):
    return (f'IF({cell}="","Requires Research",IF({cell}>=80,"Very High Priority",IF({cell}>=60,"High Priority",'
            f'IF({cell}>=40,"Medium Priority",IF({cell}>=20,"Low Priority","Very Low Priority")))))')


# ---------------------------------------------------------------- build
CH_COLS = ["Church ID", "Church Name", "Denomination", "Network ID", "Network Name", "Country", "Region / State",
           "City", "Street Address", "Postal Code", "Official Website", "General Email",
           "Office / Administration Email", "Phone Number", "Public Leadership Contact", "Facebook Page",
           "Instagram Profile", "Number of Campuses", "Verified Average Attendance", "Estimated Average Attendance",
           "Attendance Data Status", "Communion Frequency", "Communion Frequency Data Status", "Communion Cup Usage",
           "Current Supplier", "Product Compatibility", "Estimated Annual Cup Demand", "Estimated Annual Sales Value",
           "Lead Score", "Lead Priority", "Contact Status", "Source Type", "Data Confidence",
           "Last Verification Date", "Notes", "Ecclesiastical Style", "Research Phase", "Communion Usage Evidence"]
NW_COLS = ["Network ID", "Network Name", "Denomination", "Headquarters Country", "Headquarters City",
           "Countries of Operation", "Verified Number of Churches", "Number of Churches Identified",
           "Verified Total Attendance", "Estimated Total Attendance", "Official Website", "General Email",
           "Administration Email", "Phone Number", "Public Leadership Contact", "Centralised Purchasing Potential",
           "Communion Cup Compatibility", "Estimated Annual Cup Demand", "Estimated Annual Sales Value",
           "Lead Score", "Lead Priority", "Contact Status", "Data Confidence", "Last Verification Date", "Notes"]
DS_COLS = ["Distributor ID", "Company Name", "Country", "Region", "City", "Business Type", "Markets Served",
           "Official Website", "General Email", "Sales Email", "Phone Number", "Existing Communion Cup Products",
           "Existing Brands Distributed", "Wholesale Activity", "Retail Activity", "E-commerce Activity",
           "Import Capability", "Distribution Potential", "Lead Score", "Lead Priority", "Contact Status",
           "Data Confidence", "Last Verification Date", "Notes"]
PL_COLS = ["Lead ID", "Organisation Name", "Organisation Type", "Country", "City", "Email", "Phone",
           "Estimated Annual Cup Demand", "Estimated Annual Sales Value", "Lead Score", "Lead Priority",
           "Reason for Priority", "Contact Status", "Recommended Next Action"]
CA_COLS = ["Country", "Research Status", "Churches Identified", "Networks Identified", "Distributors Identified",
           "Churches with Email", "Churches with Phone", "Confirmed Pre-filled Communion Cup Users",
           "Confirmed Individual Cup Users", "High Priority Leads", "Verified Attendance", "Estimated Attendance",
           "Estimated Annual Cup Demand", "Estimated Annual Sales Potential", "Expected Conversion Rate",
           "Potential Customers", "Scenario Annual Sales", "Market Priority", "Data Completeness",
           "Last Research Date", "Notes"]
SP_COLS = ["Opportunity ID", "Lead ID", "Organisation Name", "Organisation Type", "Country", "Contact Person",
           "Email", "Phone", "First Contact Date", "Contact Method", "Last Contact Date", "Response Status",
           "Sales Stage", "Sample Requested", "Sample Sent Date", "Sample Feedback", "Quotation Sent Date",
           "Expected Annual Quantity", "Proposed Unit Price", "Expected Annual Revenue", "Closing Probability",
           "Weighted Annual Revenue", "Next Follow-up Date", "Next Action", "Final Outcome", "Notes"]
RP_COLS = ["Research Batch ID", "Country", "Region", "City / Area", "Denomination / Network",
           "Directory or Source Name", "Search Keywords", "Research Start Date", "Last Update Date",
           "Records Identified", "Records Added", "Duplicates Removed", "Organisations Excluded", "Research Phase",
           "Research Status", "Remaining Research", "Next Research Action", "Notes"]

CD, CN, DS, RP, SP = "'Church Database'", "'Church Networks'", "Distributors", "'Research Progress'", "'Sales Pipeline'"


def col(cols, name):
    return get_column_letter(cols.index(name) + 1)


def build():
    reg = load_registry()
    batches = load_batches()
    churches, networks, dists, excluded_log, progress = merge(batches, reg)
    prev = read_existing()

    wb = Workbook()
    ws_d = wb.active
    ws_d.title = "Dashboard"
    ws_c = wb.create_sheet("Church Database")
    ws_n = wb.create_sheet("Church Networks")
    ws_s = wb.create_sheet("Distributors")
    ws_p = wb.create_sheet("Priority Leads")
    ws_a = wb.create_sheet("Country Analysis")
    ws_sp = wb.create_sheet("Sales Pipeline")
    ws_r = wb.create_sheet("Research Progress")
    for ws, color in ((ws_d, GOLD), (ws_c, GREEN), (ws_n, GREEN), (ws_s, GREEN), (ws_p, GOLD),
                      (ws_a, ANTHRACITE), (ws_sp, GOLD), (ws_r, ANTHRACITE)):
        ws.sheet_properties.tabColor = color
        ws.sheet_view.showGridLines = False

    # ---- named assumptions (on Dashboard, built below)
    for nm, ref in (("UnitPrice", "$F$5"), ("DefaultAttendance", "$F$6"), ("DefaultFrequency", "$F$7"),
                    ("ConversionRate", "$F$8"), ("FreqTable", "$E$13:$F$17")):
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"Dashboard!{ref}")

    # ================================================================ CHURCH DATABASE
    header(ws_c, CH_COLS, {"Church Name": 34, "Notes": 40, "Communion Usage Evidence": 40, "Official Website": 30,
                           "General Email": 28, "Office / Administration Email": 28, "Network Name": 24})
    L = {h: col(CH_COLS, h) for h in CH_COLS}
    order = sorted(churches.items(), key=lambda kv: kv[0])
    for c in churches.values():
        c["_freq"] = freq_norm(c.get("communion_frequency"))
    for i, (cid, c) in enumerate(order):
        r = i + 2
        old = prev["Church Database"].get(cid, {})
        style = pick(c.get("ecclesiastical_style"), STYLES, "Requires Verification")
        vals = {
            "Church ID": cid, "Church Name": c.get("church_name"), "Denomination": c.get("denomination"),
            "Network ID": c.get("_nid"), "Country": COUNTRIES[c["country"]], "Region / State": c.get("region"),
            "City": c.get("city"), "Street Address": c.get("street_address"), "Postal Code": c.get("postal_code"),
            "Official Website": c.get("website"), "General Email": c.get("general_email"),
            "Office / Administration Email": c.get("office_email"), "Phone Number": c.get("phone"),
            "Public Leadership Contact": c.get("leadership_contact"), "Facebook Page": c.get("facebook"),
            "Instagram Profile": c.get("instagram"), "Number of Campuses": num(c.get("number_of_campuses")),
            "Verified Average Attendance": num(c.get("verified_attendance")),
            "Estimated Average Attendance": num(c.get("estimated_attendance")),
            "Communion Frequency": c["_freq"],
            "Communion Frequency Data Status": "Verified Data" if c["_freq"] else "Unknown Data",
            "Communion Cup Usage": pick(c.get("communion_cup_usage"), USAGE, "Requires Verification"),
            "Current Supplier": c.get("current_supplier"), "Contact Status": "Not Contacted",
            "Source Type": c.get("source_type"), "Data Confidence": pick(c.get("data_confidence"), CONFIDENCE, "Low"),
            "Last Verification Date": datetime.strptime(c["_date"], "%Y-%m-%d") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(c.get("_date"))) else None,
            "Notes": c.get("notes"), "Ecclesiastical Style": style, "Research Phase": c.get("_phase") or PHASES[0],
            "Communion Usage Evidence": c.get("communion_usage_evidence"),
        }
        GEN["Church Database"][cid] = {k: snapval(v) for k, v in vals.items()}
        for k, v in old.items():  # owner edits win
            if k in vals:
                vals[k] = v
        x = lambda h: f"{L[h]}{r}"
        formulas = {
            "Network Name": f'=IF({x("Network ID")}="","",IFERROR(INDEX({CN}!$B:$B,MATCH({x("Network ID")},{CN}!$A:$A,0)),""))',
            "Attendance Data Status": f'=IF({x("Verified Average Attendance")}<>"","Verified Data",IF({x("Estimated Average Attendance")}<>"","Estimated Data","Unknown Data"))',
            "Product Compatibility": (f'=IF({x("Communion Cup Usage")}="Incompatible","Not Compatible",'
                                      f'IF(OR({x("Communion Cup Usage")}="{USAGE[0]}",{x("Communion Cup Usage")}="{USAGE[1]}",{x("Ecclesiastical Style")}="Contemporary"),"High",'
                                      f'IF({x("Ecclesiastical Style")}="Moderately Contemporary","Medium",IF({x("Ecclesiastical Style")}="Traditional","Low","Requires Verification"))))'),
            "Estimated Annual Cup Demand": (f'=IFERROR(IF(AND(OR({x("Verified Average Attendance")}<>"",{x("Estimated Average Attendance")}<>""),VLOOKUP({x("Communion Frequency")},FreqTable,2,FALSE)>0),'
                                            f'IF({x("Verified Average Attendance")}<>"",{x("Verified Average Attendance")},{x("Estimated Average Attendance")})*VLOOKUP({x("Communion Frequency")},FreqTable,2,FALSE),""),"")'),
            "Estimated Annual Sales Value": f'=IF({x("Estimated Annual Cup Demand")}="","",{x("Estimated Annual Cup Demand")}*UnitPrice)',
        }
        att = f'IF({x("Verified Average Attendance")}<>"",{x("Verified Average Attendance")},{x("Estimated Average Attendance")})'
        u, z = x("Communion Cup Usage"), x("Product Compatibility")
        formulas["Lead Score"] = (
            f'=IF(AND(OR({z}="Requires Verification",{z}=""),OR({u}="Requires Verification",{u}="")),"",'
            f'IF({z}="High",25,IF({z}="Medium",15,IF({z}="Low",5,IF({z}="Not Compatible",0,10))))'
            f'+IF({u}="{USAGE[0]}",25,IF({u}="{USAGE[1]}",18,IF({u}="{USAGE[2]}",10,IF({u}="Incompatible",0,8))))'
            f'+IF({att}="",6,IF({att}>=1000,15,IF({att}>=300,12,IF({att}>=100,8,4))))'
            f'+IFERROR(INDEX({{15,12,9,4,2}},MATCH({x("Communion Frequency")},{{"Weekly","Bi-weekly","Monthly","Quarterly","Occasional"}},0)),6)'
            f'+IF(N({x("Number of Campuses")})>=2,10,IF({x("Network ID")}<>"",6,0))'
            f'+IF(OR({x("General Email")}<>"",{x("Office / Administration Email")}<>""),5,0)+IF({x("Phone Number")}<>"",3,0)+IF({x("Official Website")}<>"",2,0))')
        formulas["Lead Priority"] = "=" + score_band(x("Lead Score"))
        for h in CH_COLS:
            ci = CH_COLS.index(h) + 1
            if h in formulas:
                fmt = {"Estimated Annual Cup Demand": "#,##0", "Estimated Annual Sales Value": "€#,##0.00",
                       "Lead Score": "0"}.get(h)
                put(ws_c, r, ci, formulas[h], fmt)
            else:
                put(ws_c, r, ci, vals.get(h), fmt="yyyy-mm-dd" if h == "Last Verification Date" else
                    ("#,##0" if h in ("Verified Average Attendance", "Estimated Average Attendance") else None),
                    text=h in ("Phone Number", "Postal Code"))
    nC = max(1, len(order))
    lastC = nC + 1
    add_table(ws_c, "tblChurches", len(CH_COLS), nC)
    for h, items in (("Communion Cup Usage", USAGE), ("Ecclesiastical Style", STYLES), ("Contact Status", STAGES),
                     ("Data Confidence", CONFIDENCE), ("Research Phase", PHASES),
                     ("Communion Frequency", [f for f, _ in FREQS]), ("Communion Frequency Data Status", DATA_STATUS)):
        dv(ws_c, items, f"{L[h]}2:{L[h]}{MAX_ROWS}")
    # duplicate check (same normalised name + city) and incomplete contacts
    ws_c.conditional_formatting.add(f"B2:B{lastC}", FormulaRule(
        formula=[f'AND($B2<>"",COUNTIFS($B:$B,$B2,$H:$H,$H2)>1)'], fill=PatternFill("solid", fgColor=RED_L)))
    for h in ("General Email", "Phone Number", "Official Website"):
        ws_c.conditional_formatting.add(f"{L[h]}2:{L[h]}{lastC}", FormulaRule(
            formula=[f'AND($B2<>"",{L[h]}2="")'], fill=PatternFill("solid", fgColor=YEL_L)))
    priority_cf(ws_c, L["Lead Priority"], lastC)
    ws_c.cell(1, CH_COLS.index("Church Name") + 1).comment = Comment(
        "Red = possible duplicate (same name and city). Yellow = missing contact field. "
        "Blue text = researched/editable data; black = formula.", "CRM")

    # ================================================================ NETWORKS
    header(ws_n, NW_COLS, {"Network Name": 32, "Notes": 40, "Official Website": 30})
    N = {h: col(NW_COLS, h) for h in NW_COLS}
    norder = sorted(networks.items())
    for i, (nid, n) in enumerate(norder):
        r = i + 2
        old = prev["Church Networks"].get(nid, {})
        vals = {"Network ID": nid, "Network Name": n.get("network_name"), "Denomination": n.get("denomination"),
                "Headquarters Country": COUNTRIES.get(n.get("hq_country") or "", n.get("hq_country")),
                "Headquarters City": n.get("hq_city"), "Countries of Operation": n.get("countries_of_operation"),
                "Verified Number of Churches": num(n.get("verified_number_of_churches")),
                "Official Website": n.get("website"), "General Email": n.get("general_email"),
                "Administration Email": n.get("admin_email"), "Phone Number": n.get("phone"),
                "Public Leadership Contact": n.get("leadership_contact"),
                "Centralised Purchasing Potential": pick(n.get("centralised_purchasing"), ["Documented", "Unknown", "Not Centralised"], "Unknown"),
                "Contact Status": "Not Contacted", "Data Confidence": pick(n.get("data_confidence"), CONFIDENCE, "Medium"),
                "Last Verification Date": datetime.strptime(n["_date"], "%Y-%m-%d") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(n.get("_date"))) else None,
                "Notes": n.get("notes")}
        GEN["Church Networks"][nid] = {k: snapval(v) for k, v in vals.items()}
        for k, v in old.items():
            if k in vals:
                vals[k] = v
        x = lambda h: f"{N[h]}{r}"
        cnt = x("Number of Churches Identified")
        size = f'MAX(N({x("Verified Number of Churches")}),N({cnt}))'
        attn = f'MAX(N({x("Verified Total Attendance")}),N({x("Estimated Total Attendance")}))'
        q = x("Communion Cup Compatibility")
        formulas = {
            "Number of Churches Identified": f"=COUNTIF({CD}!$D:$D,{x('Network ID')})",
            "Estimated Total Attendance": f'=IF(SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$S:$S)+SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$T:$T)=0,"",SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$S:$S)+SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$T:$T))',
            "Communion Cup Compatibility": (f'=IF({cnt}=0,"Requires Verification",IF(COUNTIFS({CD}!$D:$D,{x("Network ID")},{CD}!$Z:$Z,"High")/{cnt}>=0.5,"High",'
                                            f'IF(COUNTIFS({CD}!$D:$D,{x("Network ID")},{CD}!$Z:$Z,"Medium")/{cnt}>=0.5,"Medium",'
                                            f'IF(COUNTIFS({CD}!$D:$D,{x("Network ID")},{CD}!$Z:$Z,"Low")/{cnt}>=0.5,"Low","Requires Verification"))))'),
            "Estimated Annual Cup Demand": f'=IF(SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$AA:$AA)=0,"",SUMIF({CD}!$D:$D,{x("Network ID")},{CD}!$AA:$AA))',
            "Estimated Annual Sales Value": f'=IF({x("Estimated Annual Cup Demand")}="","",{x("Estimated Annual Cup Demand")}*UnitPrice)',
            "Lead Score": (f'=IF(AND({q}="Requires Verification",{size}<2),"",'
                           f'IF({q}="High",25,IF({q}="Medium",15,IF({q}="Low",5,10)))'
                           f'+IF({size}>=20,25,IF({size}>=10,20,IF({size}>=5,14,IF({size}>=2,8,4))))'
                           f'+IF({attn}=0,6,IF({attn}>=5000,15,IF({attn}>=1000,12,IF({attn}>=300,8,4))))'
                           f'+IF({x("Centralised Purchasing Potential")}="Documented",25,IF({x("Centralised Purchasing Potential")}="Unknown",8,0))'
                           f'+IF(OR({x("General Email")}<>"",{x("Administration Email")}<>""),5,0)+IF({x("Phone Number")}<>"",3,0)+IF({x("Official Website")}<>"",2,0))'),
        }
        formulas["Lead Priority"] = "=" + score_band(x("Lead Score"))
        for h in NW_COLS:
            ci = NW_COLS.index(h) + 1
            if h in formulas:
                put(ws_n, r, ci, formulas[h], {"Estimated Annual Cup Demand": "#,##0", "Estimated Total Attendance": "#,##0",
                                               "Estimated Annual Sales Value": "€#,##0.00", "Lead Score": "0"}.get(h))
            else:
                put(ws_n, r, ci, vals.get(h), "yyyy-mm-dd" if h == "Last Verification Date" else None,
                    text=h == "Phone Number")
    nN = max(1, len(norder))
    add_table(ws_n, "tblNetworks", len(NW_COLS), nN)
    dv(ws_n, ["Documented", "Unknown", "Not Centralised"], f"{N['Centralised Purchasing Potential']}2:{N['Centralised Purchasing Potential']}{MAX_ROWS}")
    dv(ws_n, STAGES, f"{N['Contact Status']}2:{N['Contact Status']}{MAX_ROWS}")
    dv(ws_n, CONFIDENCE, f"{N['Data Confidence']}2:{N['Data Confidence']}{MAX_ROWS}")
    priority_cf(ws_n, N["Lead Priority"], nN + 1)
    ws_n.cell(1, NW_COLS.index("Estimated Annual Cup Demand") + 1).comment = Comment(
        "Sum of the affiliated churches' demand already in Church Database. Informational only: "
        "NOT added to totals, to avoid double counting.", "CRM")

    # ================================================================ DISTRIBUTORS
    header(ws_s, DS_COLS, {"Company Name": 32, "Notes": 40, "Official Website": 30})
    D = {h: col(DS_COLS, h) for h in DS_COLS}
    dorder = sorted(dists.items())
    yn = ["Yes", "No", "Unknown"]
    for i, (did, d) in enumerate(dorder):
        r = i + 2
        old = prev["Distributors"].get(did, {})
        vals = {"Distributor ID": did, "Company Name": d.get("company_name"), "Country": COUNTRIES[d["country"]],
                "Region": d.get("region"), "City": d.get("city"), "Business Type": d.get("business_type"),
                "Markets Served": d.get("markets_served"), "Official Website": d.get("website"),
                "General Email": d.get("general_email"), "Sales Email": d.get("sales_email"),
                "Phone Number": d.get("phone"), "Existing Communion Cup Products": d.get("existing_communion_products"),
                "Existing Brands Distributed": d.get("brands_distributed"),
                "Wholesale Activity": pick(d.get("wholesale"), yn, "Unknown"), "Retail Activity": pick(d.get("retail"), yn, "Unknown"),
                "E-commerce Activity": pick(d.get("ecommerce"), yn, "Unknown"), "Import Capability": pick(d.get("import_capability"), yn, "Unknown"),
                "Contact Status": "Not Contacted", "Data Confidence": pick(d.get("data_confidence"), CONFIDENCE, "Medium"),
                "Last Verification Date": datetime.strptime(d["_date"], "%Y-%m-%d") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(d.get("_date"))) else None,
                "Notes": d.get("notes")}
        GEN["Distributors"][did] = {k: snapval(v) for k, v in vals.items()}
        for k, v in old.items():
            if k in vals:
                vals[k] = v
        x = lambda h: f"{D[h]}{r}"
        prod = x("Existing Communion Cup Products")
        formulas = {
            "Lead Score": (f'=IF(AND({prod}="",{x("Wholesale Activity")}="Unknown",{x("Retail Activity")}="Unknown",{x("E-commerce Activity")}="Unknown",{x("Import Capability")}="Unknown"),"",'
                           f'IF(AND({prod}<>"",{prod}<>"No",{prod}<>"None"),30,0)+IF({x("Wholesale Activity")}="Yes",20,0)+IF({x("Import Capability")}="Yes",15,0)'
                           f'+IF({x("E-commerce Activity")}="Yes",10,0)+IF({x("Retail Activity")}="Yes",10,0)'
                           f'+IF(OR({x("General Email")}<>"",{x("Sales Email")}<>""),8,0)+IF({x("Phone Number")}<>"",4,0)+IF({x("Official Website")}<>"",3,0))'),
        }
        formulas["Distribution Potential"] = f'=IF({x("Lead Score")}="","Requires Research",IF({x("Lead Score")}>=60,"High",IF({x("Lead Score")}>=40,"Medium","Low")))'
        formulas["Lead Priority"] = "=" + score_band(x("Lead Score"))
        for h in DS_COLS:
            ci = DS_COLS.index(h) + 1
            if h in formulas:
                put(ws_s, r, ci, formulas[h], "0" if h == "Lead Score" else None)
            else:
                put(ws_s, r, ci, vals.get(h), "yyyy-mm-dd" if h == "Last Verification Date" else None,
                    text=h == "Phone Number")
    nD = max(1, len(dorder))
    add_table(ws_s, "tblDistributors", len(DS_COLS), nD)
    for h in ("Wholesale Activity", "Retail Activity", "E-commerce Activity", "Import Capability"):
        dv(ws_s, yn, f"{D[h]}2:{D[h]}{MAX_ROWS}")
    dv(ws_s, ["Wholesaler", "Retailer", "E-commerce", "Importer", "Potential Partner"], f"{D['Business Type']}2:{D['Business Type']}{MAX_ROWS}")
    dv(ws_s, STAGES, f"{D['Contact Status']}2:{D['Contact Status']}{MAX_ROWS}")
    dv(ws_s, CONFIDENCE, f"{D['Data Confidence']}2:{D['Data Confidence']}{MAX_ROWS}")
    priority_cf(ws_s, D["Lead Priority"], nD + 1)

    # ================================================================ PRIORITY LEADS
    header(ws_p, PL_COLS, {"Organisation Name": 34, "Reason for Priority": 40, "Recommended Next Action": 40})
    leads = []
    for cid, c in churches.items():
        s = church_score_py(c)
        if s is not None and (s >= 40 or c.get("communion_cup_usage") in USAGE[:2]):
            leads.append((s + (100 if c.get("communion_cup_usage") == USAGE[0] else 0), cid, "Church"))
    for nid, n in networks.items():
        k = sum(1 for c in churches.values() if c.get("_nid") == nid)
        if k >= 3:
            leads.append((40 + k, nid, "Church Network"))
    for did, d in dists.items():
        if d.get("existing_communion_products") or d.get("wholesale") == "Yes":
            leads.append((60, did, "Distributor"))
    leads.sort(key=lambda t: -t[0])
    leads = leads[:3000]
    src = {"Church": (CD, CH_COLS, {"name": "Church Name", "country": "Country", "city": "City",
                                    "email": "General Email", "phone": "Phone Number",
                                    "demand": "Estimated Annual Cup Demand", "value": "Estimated Annual Sales Value",
                                    "score": "Lead Score", "prio": "Lead Priority", "status": "Contact Status"}),
           "Church Network": (CN, NW_COLS, {"name": "Network Name", "country": "Headquarters Country",
                                            "city": "Headquarters City", "email": "General Email", "phone": "Phone Number",
                                            "demand": "Estimated Annual Cup Demand", "value": "Estimated Annual Sales Value",
                                            "score": "Lead Score", "prio": "Lead Priority", "status": "Contact Status"}),
           "Distributor": (DS, DS_COLS, {"name": "Company Name", "country": "Country", "city": "City",
                                         "email": "General Email", "phone": "Phone Number", "demand": None, "value": None,
                                         "score": "Lead Score", "prio": "Lead Priority", "status": "Contact Status"})}
    for i, (_, lid, typ) in enumerate(leads):
        r = i + 2
        sh, cols, m = src[typ]
        mt = f"MATCH($A{r},{sh}!$A:$A,0)"

        def lk(field):
            if not m[field]:
                return '=""'
            cl = col(cols, m[field])
            return f'=IFERROR(INDEX({sh}!${cl}:${cl},{mt})&"","")' if field not in ("demand", "value", "score") else \
                f'=IFERROR(IF(INDEX({sh}!${cl}:${cl},{mt})="","",INDEX({sh}!${cl}:${cl},{mt})),"")'
        put(ws_p, r, 1, lid)
        put(ws_p, r, 2, lk("name"))
        put(ws_p, r, 3, typ)
        put(ws_p, r, 4, lk("country"))
        put(ws_p, r, 5, lk("city"))
        put(ws_p, r, 6, lk("email"))
        put(ws_p, r, 7, lk("phone"))
        put(ws_p, r, 8, lk("demand"), "#,##0")
        put(ws_p, r, 9, lk("value"), "€#,##0.00")
        put(ws_p, r, 10, lk("score"), "0")
        put(ws_p, r, 11, lk("prio"))
        if typ == "Church":
            g = lambda h: f"INDEX({CD}!${col(CH_COLS, h)}:${col(CH_COLS, h)},{mt})"
            reason = (f'=IFERROR(IF({g("Communion Cup Usage")}="{USAGE[0]}","Already uses pre-filled communion cups",'
                      f'IF({g("Communion Cup Usage")}="{USAGE[1]}","Uses individual cups - easy switch to pre-filled",'
                      f'IF(N({g("Number of Campuses")})>=2,"Multi-site church - larger volumes",'
                      f'IF({g("Ecclesiastical Style")}="Contemporary","Contemporary church profile with public contacts","Score-based ranking")))),"")')
        elif typ == "Church Network":
            reason = f'=IFERROR("Network with "&INDEX({CN}!$H:$H,{mt})&" affiliated churches identified - possible group supply","")'
        else:
            reason = f'=IFERROR(IF(INDEX({DS}!$L:$L,{mt})<>"","Already sells communion cup products","Wholesale / distribution activity"),"")'
        put(ws_p, r, 12, reason)
        put(ws_p, r, 13, lk("status"))
        put(ws_p, r, 14, (f'=IF(M{r}="Not Contacted","Send introduction email and offer free samples",'
                          f'IF(OR(M{r}="Contacted",M{r}="Awaiting Response"),"Follow up by phone",'
                          f'IF(OR(M{r}="Interested",M{r}="Sample Requested"),"Send samples",'
                          f'IF(M{r}="Sample Sent","Collect feedback and send quotation",'
                          f'IF(OR(M{r}="Quotation Sent",M{r}="Negotiation"),"Negotiate terms",'
                          f'IF(M{r}="Customer","Plan reorder and referrals","No action"))))))'))
    add_table(ws_p, "tblPriorityLeads", len(PL_COLS), max(1, len(leads)))
    priority_cf(ws_p, "K", max(2, len(leads) + 1))
    ws_p.cell(1, 1).comment = Comment(
        "Rows are pulled live from the three database sheets by ID. Leads included: churches scoring 40+ or "
        "confirmed cup users, networks with 3+ churches identified, distributors with communion products or wholesale. "
        "Order is refreshed every time the CRM is rebuilt; use the filters to re-sort in between.", "CRM")

    # ================================================================ COUNTRY ANALYSIS
    header(ws_a, CA_COLS, {"Country": 22, "Notes": 40})
    ws_a.freeze_panes = "B2"
    A = {h: col(CA_COLS, h) for h in CA_COLS}
    clist = list(COUNTRIES.values())
    for i, cname in enumerate(clist):
        r = i + 2
        x = lambda h: f"{A[h]}{r}"
        a = f"$A{r}"
        put(ws_a, r, 1, cname, font=F(bold=True))
        f = {
            "Research Status": f'=IF(COUNTIF({RP}!$B:$B,{a})=0,"Not Started",IF(COUNTIFS({RP}!$B:$B,{a},{RP}!$O:$O,"Completed")=COUNTIF({RP}!$B:$B,{a}),"Completed","In Progress"))',
            "Churches Identified": f"=COUNTIF({CD}!$F:$F,{a})",
            "Networks Identified": f"=COUNTIF({CN}!$D:$D,{a})",
            "Distributors Identified": f"=COUNTIF({DS}!$C:$C,{a})",
            "Churches with Email": f'=COUNTIFS({CD}!$F:$F,{a},{CD}!$L:$L,"?*")+COUNTIFS({CD}!$F:$F,{a},{CD}!$L:$L,"",{CD}!$M:$M,"?*")',
            "Churches with Phone": f'=COUNTIFS({CD}!$F:$F,{a},{CD}!$N:$N,"?*")',
            "Confirmed Pre-filled Communion Cup Users": f'=COUNTIFS({CD}!$F:$F,{a},{CD}!$X:$X,"{USAGE[0]}")',
            "Confirmed Individual Cup Users": f'=COUNTIFS({CD}!$F:$F,{a},{CD}!$X:$X,"{USAGE[1]}")',
            "High Priority Leads": (f'=COUNTIFS({CD}!$F:$F,{a},{CD}!$AD:$AD,"Very High Priority")+COUNTIFS({CD}!$F:$F,{a},{CD}!$AD:$AD,"High Priority")'
                                    f'+COUNTIFS({DS}!$C:$C,{a},{DS}!$T:$T,"Very High Priority")+COUNTIFS({DS}!$C:$C,{a},{DS}!$T:$T,"High Priority")'),
            "Verified Attendance": f"=SUMIF({CD}!$F:$F,{a},{CD}!$S:$S)",
            "Estimated Attendance": f"=SUMIF({CD}!$F:$F,{a},{CD}!$T:$T)",
            "Estimated Annual Cup Demand": f"=SUMIF({CD}!$F:$F,{a},{CD}!$AA:$AA)",
            "Estimated Annual Sales Potential": f"=SUMIF({CD}!$F:$F,{a},{CD}!$AB:$AB)",
            "Expected Conversion Rate": "=ConversionRate",
            "Potential Customers": f"=ROUND({x('Churches Identified')}*{x('Expected Conversion Rate')},0)",
            "Scenario Annual Sales": f"={x('Potential Customers')}*DefaultAttendance*DefaultFrequency*UnitPrice",
            "Market Priority": f'=IF({x("Churches Identified")}=0,"Not Assessed",IF(OR({x("Churches Identified")}>=500,{x("High Priority Leads")}>=50),"High",IF({x("Churches Identified")}>=100,"Medium","Low")))',
            "Data Completeness": f'=IF({x("Churches Identified")}=0,"",({x("Churches with Email")}+{x("Churches with Phone")})/(2*{x("Churches Identified")}))',
            "Last Research Date": f'=IF(COUNTIF({RP}!$B:$B,{a})=0,"",_xlfn.MAXIFS({RP}!$I:$I,{RP}!$B:$B,{a}))',
        }
        fm = {"Verified Attendance": "#,##0", "Estimated Attendance": "#,##0", "Estimated Annual Cup Demand": "#,##0",
              "Estimated Annual Sales Potential": "€#,##0", "Expected Conversion Rate": "0.0%",
              "Scenario Annual Sales": "€#,##0", "Data Completeness": "0%", "Last Research Date": "yyyy-mm-dd"}
        for h, v in f.items():
            put(ws_a, r, CA_COLS.index(h) + 1, v, fm.get(h))
    put(ws_a, 2, CA_COLS.index("Notes") + 1, None)
    add_table(ws_a, "tblCountries", len(CA_COLS), len(clist))
    ws_a.cell(1, CA_COLS.index("Churches Identified") + 1).comment = Comment(
        "Churches found by this research so far - NOT the total number of churches in the country.", "CRM")
    ws_a.cell(1, CA_COLS.index("Scenario Annual Sales") + 1).comment = Comment(
        "Scenario Assumption: Potential Customers x Default Attendance x Default Communion Frequency x Unit Price "
        "(Dashboard > Global Assumptions). Theoretical, not a forecast.", "CRM")

    # ================================================================ SALES PIPELINE
    header(ws_sp, SP_COLS, {"Organisation Name": 32, "Notes": 40, "Next Action": 30, "Sample Feedback": 30})
    P = {h: col(SP_COLS, h) for h in SP_COLS}
    rows = max(PIPELINE_ROWS, len(prev["pipeline"]) + 20)
    for i in range(rows):
        r = i + 2
        old = prev["pipeline"][i] if i < len(prev["pipeline"]) else {}
        b = f"$B{r}"
        look = lambda c_ch, c_nw, c_ds: (
            f'=IF({b}="","",IFERROR(INDEX({CD}!${c_ch}:${c_ch},MATCH({b},{CD}!$A:$A,0))&"",'
            f'IFERROR(INDEX({CN}!${c_nw}:${c_nw},MATCH({b},{CN}!$A:$A,0))&"",'
            f'IFERROR(INDEX({DS}!${c_ds}:${c_ds},MATCH({b},{DS}!$A:$A,0))&"","Unknown ID"))))')
        f = {"Opportunity ID": f'=IF({b}="","","OPP-"&TEXT(ROW()-1,"00000"))',
             "Organisation Name": look("B", "B", "B"),
             "Organisation Type": f'=IF({b}="","",IF(ISNUMBER(SEARCH("-CH-",{b})),"Church",IF(LEFT({b},3)="NW-","Church Network",IF(ISNUMBER(SEARCH("-DS-",{b})),"Distributor","Other"))))',
             "Country": look("F", "D", "C"),
             "Email": look("L", "L", "I"),
             "Phone": look("N", "N", "K"),
             "Expected Annual Revenue": f'=IF(OR(R{r}="",S{r}=""),"",R{r}*S{r})',
             "Weighted Annual Revenue": f'=IF(OR(T{r}="",U{r}=""),"",T{r}*U{r})'}
        fm = {"First Contact Date": "yyyy-mm-dd", "Last Contact Date": "yyyy-mm-dd", "Sample Sent Date": "yyyy-mm-dd",
              "Quotation Sent Date": "yyyy-mm-dd", "Next Follow-up Date": "yyyy-mm-dd",
              "Expected Annual Quantity": "#,##0", "Proposed Unit Price": "€0.000", "Expected Annual Revenue": "€#,##0.00",
              "Closing Probability": "0%", "Weighted Annual Revenue": "€#,##0.00"}
        for h in SP_COLS:
            ci = SP_COLS.index(h) + 1
            if h in f:
                put(ws_sp, r, ci, f[h], fm.get(h))
            else:
                put(ws_sp, r, ci, old.get(h), fm.get(h), font=INPUT_FONT)
    add_table(ws_sp, "tblPipeline", len(SP_COLS), rows)
    dv(ws_sp, STAGES, f"M2:M{MAX_ROWS}")
    dv(ws_sp, ["Email", "Phone", "WhatsApp", "In person", "Social media", "Event", "Other"], f"J2:J{MAX_ROWS}")
    dv(ws_sp, ["No Response", "Positive", "Neutral", "Negative"], f"L2:L{MAX_ROWS}")
    dv(ws_sp, ["Yes", "No"], f"N2:N{MAX_ROWS}")
    dv(ws_sp, ["Won", "Lost", "On Hold", "Open"], f"Y2:Y{MAX_ROWS}")
    ws_sp.cell(1, 2).comment = Comment(
        "Type a Lead ID (e.g. IT-CH-000001, NW-000001, IT-DS-000001): name, type, country, email and phone fill in "
        "automatically. Blue columns are yours to fill. No activity has been recorded on your behalf.", "CRM")

    # ================================================================ RESEARCH PROGRESS
    header(ws_r, RP_COLS, {"Directory or Source Name": 40, "Search Keywords": 40, "Remaining Research": 50,
                           "Next Research Action": 40, "Notes": 40})
    for i, p in enumerate(progress):
        r = i + 2
        vals = [p["id"], p["country"], p["region"], p["city"], p["network"], p["sources"], p["keywords"],
                datetime.strptime(p["start"], "%Y-%m-%d") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(p["start"])) else p["start"],
                datetime.strptime(p["update"], "%Y-%m-%d") if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(p["update"])) else p["update"],
                p["identified"], p["added"], p["dupes"], p["excluded"], p["phase"], p["status"], p["remaining"],
                p["next"], p["notes"]]
        for ci, v in enumerate(vals, 1):
            put(ws_r, r, ci, v, "yyyy-mm-dd" if ci in (8, 9) else None)
            ws_r.cell(r, ci).alignment = Alignment(wrap_text=ci in (6, 7, 16, 17, 18), vertical="top")
    add_table(ws_r, "tblResearch", len(RP_COLS), max(1, len(progress)))
    dv(ws_r, RS_STATUS, f"O2:O{MAX_ROWS}")
    dv(ws_r, PHASES, f"N2:N{MAX_ROWS}")

    # ================================================================ DASHBOARD
    d = ws_d
    for c_, w in zip("ABCDEFGH", (2, 40, 18, 3, 34, 14, 22, 3)):
        d.column_dimensions[c_].width = w
    d["B1"] = "THE HOLY SUPPER"
    d["B1"].font = F(size=20, bold=True, color=GREEN)
    d["B2"] = "International Church CRM  ·  Market Research & Lead Generation"
    d["B2"].font = F(size=11, color=GOLD, bold=True)
    d["E2"] = f"Last rebuilt: {datetime.now():%Y-%m-%d %H:%M}"
    d["E2"].font = F(size=9, color="666666")
    for c_, t in (("B3", "KEY INDICATORS"), ("E3", "GLOBAL ASSUMPTIONS (editable)")):
        d[c_] = t
        d[c_].font = F(bold=True, color="FFFFFF")
        d[c_].fill = PatternFill("solid", fgColor=ANTHRACITE)
    d["C3"].fill = d["F3"].fill = d["G3"].fill = PatternFill("solid", fgColor=ANTHRACITE)
    kpis = [
        ("Total Churches", f"=COUNTA({CD}!$A:$A)-1", "#,##0"),
        ("Total Countries", f'=COUNTIF(\'Country Analysis\'!$C:$C,">0")', "0"),
        ("Total Church Networks", f"=COUNTA({CN}!$A:$A)-1", "#,##0"),
        ("Total Distributors", f"=COUNTA({DS}!$A:$A)-1", "#,##0"),
        ("Churches with Email", f'=COUNTIF({CD}!$L:$L,"?*")-1+COUNTIFS({CD}!$L:$L,"",{CD}!$M:$M,"?*")', "#,##0"),
        ("Churches with Phone", f'=COUNTIF({CD}!$N:$N,"?*")-1', "#,##0"),
        ("Confirmed Pre-filled Communion Cup Users", f'=COUNTIF({CD}!$X:$X,"{USAGE[0]}")', "#,##0"),
        ("Confirmed Individual Cup Users", f'=COUNTIF({CD}!$X:$X,"{USAGE[1]}")', "#,##0"),
        ("Potentially Compatible Churches", f'=COUNTIF({CD}!$X:$X,"{USAGE[2]}")+COUNTIF({CD}!$Z:$Z,"High")-COUNTIFS({CD}!$X:$X,"{USAGE[2]}",{CD}!$Z:$Z,"High")', "#,##0"),
        ("High Priority Leads", (f'=COUNTIF({CD}!$AD:$AD,"Very High Priority")+COUNTIF({CD}!$AD:$AD,"High Priority")'
                                 f'+COUNTIF({CN}!$U:$U,"Very High Priority")+COUNTIF({CN}!$U:$U,"High Priority")'
                                 f'+COUNTIF({DS}!$T:$T,"Very High Priority")+COUNTIF({DS}!$T:$T,"High Priority")'), "#,##0"),
        ("Contacted Organisations", (f'=(COUNTA({CD}!$AE:$AE)-1-COUNTIF({CD}!$AE:$AE,"Not Contacted"))'
                                     f'+(COUNTA({CN}!$V:$V)-1-COUNTIF({CN}!$V:$V,"Not Contacted"))'
                                     f'+(COUNTA({DS}!$U:$U)-1-COUNTIF({DS}!$U:$U,"Not Contacted"))'), "#,##0"),
        ("Interested Organisations", "=" + "+".join(f'COUNTIF({s}!${c_}:${c_},"{st}")' for s, c_ in ((CD, "AE"), (CN, "V"), (DS, "U"))
                                                     for st in ("Interested", "Sample Requested", "Sample Sent", "Quotation Sent", "Negotiation")), "#,##0"),
        ("Active Customers", "=" + "+".join(f'COUNTIF({s}!${c_}:${c_},"Customer")' for s, c_ in ((CD, "AE"), (CN, "V"), (DS, "U"))), "#,##0"),
        ("Estimated Annual Cup Demand", f"=SUM({CD}!$AA:$AA)", "#,##0"),
        ("Estimated Annual Sales Potential", f"=SUM({CD}!$AB:$AB)", "€#,##0"),
    ]
    for i, (lab, fml, fmt) in enumerate(kpis):
        r = 4 + i
        d.cell(r, 2, lab).font = F()
        c = d.cell(r, 3, fml)
        c.font = F(bold=True, size=11, color=GREEN)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        for cc in (2, 3):
            d.cell(r, cc).border = BORDER
    d.cell(17, 2).comment = Comment("Verified Data only: sum over churches with documented attendance AND communion "
                                    "frequency. Churches with unknown data are not estimated individually.", "CRM")
    pa = prev["assumptions"]
    assum = [("Reference Unit Price (€ per cup)", pa.get("Reference Unit Price (€ per cup)", 0.219), "€0.000", "Owner reference price"),
             ("Default Attendance Scenario (people)", pa.get("Default Attendance Scenario (people)", 80), "#,##0", "Scenario Assumption"),
             ("Default Communion Frequency (per year)", pa.get("Default Communion Frequency (per year)", 12), "0", "Scenario Assumption"),
             ("Expected Conversion Rate", pa.get("Expected Conversion Rate", 0.05), "0.0%", "Scenario Assumption")]
    d["E4"], d["F4"], d["G4"] = "Assumption", "Value", "Data type"
    for c_ in ("E4", "F4", "G4"):
        d[c_].font = F(bold=True, size=9, color="666666")
    for i, (lab, v, fmt, typ) in enumerate(assum):
        r = 5 + i
        d.cell(r, 5, lab).font = F()
        c = d.cell(r, 6, v)
        c.font = INPUT_FONT
        c.number_format = fmt
        c.fill = PatternFill("solid", fgColor=GOLD_L)
        d.cell(r, 7, typ).font = F(size=9, italic=True, color="666666")
    d["E10"] = "Blue on gold = editable inputs. Scenario figures (Country Analysis > Scenario Annual Sales) are hypothetical; Dashboard KPIs use verified data only."
    d["E10"].font = F(size=8, italic=True, color="666666")
    d["E10"].alignment = Alignment(wrap_text=True, vertical="top")
    d.merge_cells("E10:G11")
    d["E12"], d["F12"] = "Communion frequency", "Times / year"
    d["E12"].font = d["F12"].font = F(bold=True, size=9, color="666666")
    for i, (fq, n_) in enumerate(FREQS):
        d.cell(13 + i, 5, fq).font = F()
        c = d.cell(13 + i, 6, n_)
        c.font = INPUT_FONT

    # helper tables for charts (columns K onward, hidden-ish)
    HC = 11  # column K
    d.cell(3, HC, "CHART DATA (auto)").font = F(bold=True, size=8, color="999999")

    def helper(title, labels, formula_fn, col0, fmt="#,##0"):
        d.cell(4, col0, title).font = F(bold=True, size=8, color="999999")
        for i, lab in enumerate(labels):
            d.cell(5 + i, col0, lab).font = F(size=8, color="999999")
            c = d.cell(5 + i, col0 + 1, formula_fn(lab))
            c.font = F(size=8, color="999999")
            c.number_format = fmt
        return Reference(d, min_col=col0, min_row=5, max_row=4 + max(1, len(labels))), \
            Reference(d, min_col=col0 + 1, min_row=4, max_row=4 + max(1, len(labels)))

    from collections import Counter
    cc = Counter(COUNTRIES[c["country"]] for c in churches.values())
    reg_c = Counter(f"{c.get('region')}" for c in churches.values() if c.get("region"))
    den_c = Counter(c.get("denomination") for c in churches.values() if c.get("denomination"))
    countries_l = [k for k, _ in cc.most_common(20)] or ["Italy"]
    regions_l = [k for k, _ in reg_c.most_common(20)] or ["(none yet)"]
    denoms_l = [k for k, _ in den_c.most_common(12)] or ["(none yet)"]
    charts = [
        ("Churches by Country", helper("Country", countries_l, lambda v: f'=COUNTIF({CD}!$F:$F,"{v}")', HC), "bar"),
        ("Churches by Region", helper("Region", regions_l, lambda v: f'=COUNTIF({CD}!$G:$G,"{v}")', HC + 2), "bar"),
        ("Churches by Denomination", helper("Denomination", denoms_l, lambda v: f'=COUNTIF({CD}!$C:$C,"{v}")', HC + 4), "bar"),
        ("Churches by Ecclesiastical Style", helper("Style", STYLES, lambda v: f'=COUNTIF({CD}!$AJ:$AJ,"{v}")', HC + 6), "pie"),
        ("Communion Cup Usage", helper("Usage", USAGE, lambda v: f'=COUNTIF({CD}!$X:$X,"{v}")', HC + 8), "bar"),
        ("Lead Priority Distribution", helper("Priority", PRIORITIES, lambda v: f'=COUNTIF({CD}!$AD:$AD,"{v}")', HC + 10), "bar"),
        ("Data Completeness", helper("Field", ["Email", "Phone", "Website", "Address", "Instagram", "Facebook"],
                                     lambda v: "=IF($C$4=0,0,(COUNTIF({0}!${1}:${1},\"?*\")-1)/$C$4)".format(
                                         CD, {"Email": "L", "Phone": "N", "Website": "K", "Address": "I",
                                              "Instagram": "Q", "Facebook": "P"}[v]), HC + 12, "0%"), "bar"),
        ("Research Progress", helper("Status", RS_STATUS, lambda v: f'=COUNTIF({RP}!$O:$O,"{v}")', HC + 14), "pie"),
        ("Sales Pipeline Status", helper("Stage", STAGES, lambda v: f'=COUNTIF({SP}!$M:$M,"{v}")', HC + 16), "bar"),
    ]
    palette = [GREEN, GOLD, ANTHRACITE, "6B8F7E", "A8A8A8", "E3C76B"]
    for idx, (title, (cats, data), kind) in enumerate(charts):
        if kind == "pie":
            ch = DoughnutChart()
            ch.holeSize = 55
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            from openpyxl.chart.series import DataPoint
            for pi in range(cats.max_row - cats.min_row + 1):
                pt = DataPoint(idx=pi)
                pt.graphicalProperties.solidFill = palette[pi % len(palette)]
                ch.series[0].dPt.append(pt)
        else:
            ch = BarChart()
            ch.type = "bar"
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            ch.series[0].graphicalProperties.solidFill = GREEN if idx % 2 == 0 else GOLD
            ch.series[0].graphicalProperties.line.noFill = True
            ch.x_axis.delete = False
            ch.y_axis.delete = False
            ch.y_axis.majorGridlines = None
            ch.x_axis.scaling.orientation = "maxMin"
            ch.y_axis.crosses = "max"  # keep value axis at the bottom when categories are reversed
            ch.y_axis.scaling.min = 0
            ch.gapWidth = 60
        ch.title = title
        ch.roundedCorners = False
        ch.legend = None if kind == "bar" else ch.legend
        if ch.legend is not None:
            ch.legend.position = "r"
            ch.legend.overlay = False
        ch.width, ch.height = 11.3, 7.5
        row = 21 + (idx // 2) * 16
        anchor = ("B" if idx % 2 == 0 else "E") + str(row)
        d.add_chart(ch, anchor)

    # ---------------------------------------------------------------- page setup
    wb.calculation.fullCalcOnLoad = True
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 90
    os.makedirs(OUT_DIR, exist_ok=True)
    os.makedirs(os.path.join(OUT_DIR, "versions"), exist_ok=True)
    version_file = os.path.join(OUT_DIR, "versions", f"CRM_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    main_saved = True
    try:
        wb.save(OUT_FILE)
        shutil.copy(OUT_FILE, version_file)
    except PermissionError:
        # the CRM is open in Excel: never touch it; save this build as a dated copy instead
        main_saved = False
        wb.save(version_file)
        print(f"WARNING: the CRM is open in Excel, so it was not overwritten. This build was saved as {version_file}. "
              f"Close Excel and run the build again to update the main file.")

    with open(REGISTRY, "w", encoding="utf-8") as f:
        json.dump(reg, f, ensure_ascii=False, indent=1)
    if main_saved:  # the snapshot must always describe what is in the main file (owner-edit detection)
        with open(SNAPSHOT, "w", encoding="utf-8") as f:
            json.dump(GEN, f, ensure_ascii=False)
    # export of current records, used to brief enrichment research
    os.makedirs(os.path.join(DATA, "exports"), exist_ok=True)
    with open(os.path.join(DATA, "exports", "churches.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        keys = ["Church ID", "Church Name", "Network ID", "Country", "Region / State", "City", "Street Address",
                "Official Website", "General Email", "Phone Number", "Facebook Page", "Instagram Profile",
                "Ecclesiastical Style", "Communion Cup Usage", "Notes"]
        w.writerow(keys)
        for cid in sorted(GEN["Church Database"]):
            g = GEN["Church Database"][cid]
            w.writerow([g.get(k) or "" for k in keys])
    with open(os.path.join(DATA, "exclusions_log.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Batch", "Kind", "Name", "City", "Reason"])
        w.writerows(excluded_log)
    with open(os.path.join(DATA, "source_log.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Batch", "Country", "Sources consulted", "Research date"])
        for p in progress:
            w.writerow([p["id"], p["country"], p["sources"], p["update"]])

    summary = {"churches": len(churches), "networks": len(networks), "distributors": len(dists),
               "excluded": len(excluded_log), "batches": len(progress),
               "with_email": sum(1 for c in churches.values() if c.get("general_email") or c.get("office_email")),
               "with_phone": sum(1 for c in churches.values() if c.get("phone")),
               "confirmed_users": sum(1 for c in churches.values() if c.get("communion_cup_usage") in USAGE[:2]),
               "priority_leads": len(leads), "file": OUT_FILE}
    print(json.dumps(summary, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    build()
