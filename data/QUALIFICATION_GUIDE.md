# Lead qualification guide (phase C – Commercial Qualification)

Goal: turn each high-priority church into a sales-ready lead by reading **its own website** (home, about/chi siamo/sobre/über uns, services/cultos, contact, communion/Santa Cena/Abendmahl/Ceia pages, events, ministries, "visit us") and confirming the facts below. Read C:\CHC\CHC\data\RESEARCH_SCHEMA.md (the `updates` format) and C:\CHC\CHC\data\EUROPE_RESEARCH_BRIEF.md (rules) first.

## For each church, add one entry to `updates` (by Church ID). Fill only what you actually saw:
| Field | What to set |
|---|---|
| ecclesiastical_style | "Contemporary" (worship band, modern branding, informal, young adults, conferences), "Moderately Contemporary" (mix), or "Traditional" (liturgy, hymnals, robes) |
| communion_frequency | "Weekly", "Bi-weekly", "Monthly", "Quarterly" or "Occasional", **only if stated** (e.g. "Santa Cena el primer domingo de cada mes" = Monthly) |
| communion_cup_usage | "Confirmed Pre-filled Communion Cup User" / "Confirmed Individual Cup User" only with evidence (text or photo description). "Incompatible" only if they clearly use a single common cup or intinction. Otherwise, if the style is Contemporary or Moderately Contemporary, set "Potentially Compatible". Leave it unset if you couldn't read the site. |
| communion_usage_evidence | short description of what you saw, e.g. "Communion page: 'we take communion together on the first Sunday'", "Photo of trays of small individual cups", or "Service page mentions pre-packaged communion cups". No URLs. |
| verified_attendance | a number, only if the site states it (e.g. "over 2,000 people every Sunday" = 2000) |
| number_of_campuses | if the site lists campuses or sites |
| leadership_contact | lead pastor(s) name and role, as published |
| general_email / phone / facebook / instagram | only if missing in the input CSV, or if the site shows a different official one (then use the site's) |
| source_type | "Official website"; data_confidence "High" when read on the church's own site |

- **Do NOT set `notes`.** It would overwrite the existing notes. Put communion details in communion_usage_evidence.
- A closed church or dead site: set data_confidence "Low" and communion_usage_evidence "Website unreachable" (don't remove the record).
- If the site shows the church is excluded under brief §7 (Adventist, Catholic, Orthodox, traditional Baptist or Brethren, liturgical historic Protestant), use `"remove": true` with a reason.

## Rules
- Never invent data, never contact anyone, never get around bot checks, logins, API tokens or certificate checks.
- WebFetch has no limit and is pre-approved. WebSearch: at most 10 per agent, only to find a missing site.
- No shell variables, loops or curl. For scripted fetching, write a Python script and run it with `python script.py`.
- Save the output early and after every ~10 churches.
- Batch fields: research_phase "C - Commercial Qualification", research_date today, research_status, remaining_research (IDs not done), next_action.
