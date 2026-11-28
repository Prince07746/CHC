# Europe research guide (for research agents)

Client: **The Holy Supper**, which sells pre-filled communion cups. We are building a CRM of modern evangelical, Pentecostal, charismatic and contemporary churches, networks and distributors. The target for Europe (excluding Italy) is 3,000–5,000 churches across the whole effort, so **volume from official church finders matters most**.

## Output
- One JSON file per country: `C:\CHC\CHC\data\research\<ISO2>-B<nnn>-<slug>.json` (the batch number is given in your task).
- Format: `C:\CHC\CHC\data\RESEARCH_SCHEMA.md` (read it). Use the `churches`, `networks`, `distributors` and `excluded` sections. Country is ISO2 (GB, DE, FR, ES, PT, NL, CH, AT, BE, LU, IE, PL, RO, HU, CZ, SK, SE, NO, DK, FI, GR, BG …).
- batch fields: research_phase "A - Mass Discovery", research_date "2026-11-28", source_names (names of sources, never URLs), keywords, records_identified, research_status, remaining_research (networks or regions not yet covered), next_action.
- One record = one local church or campus. Fill `network_name` with the network's official name and add one `networks` record per network (hq, countries_of_operation, verified_number_of_churches if the network states it, website, email, phone).
- Phones in international format (+44 …, +49 …). Notes in English. **No source URLs anywhere** (a church's own website and social links are fine).
- For large directories, write a Python script in your own scratch folder to parse what you fetched and generate the JSON. Python 3.13 is available (`python`). Make sure the output is valid JSON. Save early and keep saving as you go.

## Rules
- **Never invent data.** Use `null` for anything you didn't see on a real page. Never build emails or URLs from patterns.
- Never contact anyone.
- **No US churches.**
- Search in the local language (e.g. Gemeinde, Freikirche, église évangélique, iglesia evangélica, igreja, kerk, kościół, biserica penticostală).
- `ecclesiastical_style`: "Contemporary" for Hillsong, C3, ICF, Vineyard, Equippers and similar networks, or where a site shows a worship band or modern branding. Otherwise use "Requires Verification".
- `communion_cup_usage`: "Requires Verification" unless a page or photo shows individual or pre-filled cups. Then use "Confirmed Individual Cup User" or "Confirmed Pre-filled Communion Cup User" and describe the evidence (no URL) in `communion_usage_evidence`. **Give this evidence top priority** wherever you see it.
- Network finders usually give name, address, city, phone, email and website. Copy them exactly.

## Exclusions abroad (brief §7)
Exclude, and log under `excluded` with a reason:
- Adventist churches
- traditional Baptist churches
- traditional Brethren assemblies
- Catholic and Orthodox churches
- historic Protestant churches with traditional liturgy (Lutheran or Reformed state churches, Anglican or Church of England parishes, Methodist circuits)
- churches whose way of celebrating communion is clearly incompatible with the product
- closed or inactive churches
- Jehovah's Witnesses and LDS (Mormon)

**Do NOT exclude** abroad any of the following. The Italian exclusions (ADI, Apostolica, Brethren, etc.) do not apply outside Italy:
- Assemblies of God (any country)
- Assembleias de Deus
- Australian Christian Churches
- Apostolic churches
- Church of God
- Pentecostal churches belonging to historic denominations
- Baptist-origin churches with a clearly contemporary style (keep them, and say so in notes)

## Tools
- **No shell commands with variables, for-loops, `$(...)` or curl.** They force a manual approval prompt for the user. Use WebFetch for pages. For loops and parsing, write a Python script to a file with the Write tool, then run `python "<path>\script.py"` as a single plain command. The script may use urllib.
- WebFetch has no limit and is pre-approved: use it for official church finders, sitemaps, JSON or map feeds and church websites.
- WebSearch is capped for the whole session and shared by all agents: **use at most 15 searches each**.
- copray.ch, evangelici.net, DuckDuckGo, Bing and Brave block automated access, so don't use them.
- Facebook and Instagram can't be fetched.
- Many church finders load their data from a JSON or map API: look in the page source for it.
