# Research record format (for batch files in data/research/)

Each batch is one JSON file: `{"batch": {...}, "churches": [...], "networks": [...], "distributors": [...], "excluded": [...]}`.
Use `null` for anything not seen on a real page. Never guess emails, phones, websites, addresses, attendance or pastor names.

## batch
batch_id, country, region, city_area, denomination_network, source_names (list of source *names/types*, e.g. "Elim Italia official church locator", "Google search"),
keywords (list), research_date (YYYY-MM-DD), records_identified, duplicates_removed, organisations_excluded, research_phase ("A - Mass Discovery"),
research_status ("In Progress" | "Partially Completed" | "Completed" | "Requires Verification"), remaining_research, next_action, notes

## churches (one local community or campus per item)
church_name, denomination, network_name, country (ISO2, e.g. "IT"), region, city, street_address, postal_code,
website, general_email, office_email, phone (international format, e.g. "+39 06 1234567"), leadership_contact (public name/role),
facebook, instagram, number_of_campuses, verified_attendance (number only if stated publicly), communion_frequency (e.g. "Weekly", "Monthly", only if stated),
communion_cup_usage ("Confirmed Pre-filled Communion Cup User" | "Confirmed Individual Cup User" | "Potentially Compatible" | "Requires Verification" | "Incompatible"),
communion_usage_evidence (short description, no URLs), ecclesiastical_style ("Contemporary" | "Moderately Contemporary" | "Traditional" | "Requires Verification"),
source_type (e.g. "Network directory", "Official website", "Google search snippet", "Facebook page"), data_confidence ("High" | "Medium" | "Low"), notes

## networks
network_name, denomination, hq_country (ISO2), hq_city, countries_of_operation, verified_number_of_churches, website, general_email, phone,
leadership_contact, centralised_purchasing ("Documented" | "Unknown"), data_confidence, notes

## distributors
company_name, country, region, city, business_type ("Wholesaler" | "Retailer" | "E-commerce" | "Importer" | "Potential Partner"), markets_served,
website, general_email, sales_email, phone, existing_communion_products, brands_distributed, wholesale (Yes/No/Unknown), retail, ecommerce, import_capability,
data_confidence, notes

## updates (enrichment / qualification of records already in the CRM)
List of objects. `id` = existing Church ID (e.g. "IT-CH-000123") or Network/Distributor ID. Add ONLY fields you verified,
using the same field names as `churches` (website, general_email, phone, instagram, facebook, leadership_contact,
ecclesiastical_style, communion_cup_usage, communion_usage_evidence, communion_frequency, verified_attendance,
number_of_campuses, network_name, source_type, data_confidence, notes ...). Non-null fields overwrite the old value.
To drop a record: `{"id": "...", "remove": true, "remove_reason": "Closed / ADI-affiliated / duplicate of IT-CH-000045 ..."}`.
Set batch.research_phase to "B - Contact Enrichment" or "C - Commercial Qualification".

## excluded
name, city, reason
