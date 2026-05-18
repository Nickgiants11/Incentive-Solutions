import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SRC = "/root/.claude/uploads/54cbd472-ec0a-46cc-a618-7c46100b191e/7479bc21-Hotels_Incentive_.xlsx"
OUT = "/home/user/Incentive-Solutions/output/Hotels_Incentive_Enriched.xlsx"

# Enrichment data, keyed by Business ID from the user's file.
# Each entry = (company_linkedin, company_size, primary, secondary, hotel_notes)
# Each contact tuple = (name, title, email, email_status, linkedin, pitch_fit_note)
# HR contacts intentionally excluded per user instruction.

BLANK_CONTACT = (None, None, None, None, None, None)

enrichment = {
    # Garden of the Gods Resort
    "0x871350145c3ae3b7:0x914de270e268047c": (
        "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club",
        "51-200",
        ("Stacey Dawkins", "Director of Sales and Marketing",
         "stacey.dawkins@gardenofthegodsresort.com", "Verified",
         "https://www.linkedin.com/in/stacey-dawkins-9a32a011/",
         "DOSM — client gifts, event giveaways, loyalty, branded collateral"),
        ("Clayton Meininger", "General Manager",
         "clayton.meininger@gardenofthegodsresort.com", "Pattern-guess",
         "https://www.linkedin.com/in/clayton-meininger-93134513/",
         "GM — uniforms, guest amenities, final budget authority"),
        "Also useful: Tom Walker (Dir Sales & Catering, twalker@), Shanna Hughes (Sr Catering Sales, shughes@) for events.",
    ),

    # Ascend Spa & Wellness at Hotel Polaris (same property staff as Hotel Polaris)
    "0x87134d482fe89615:0x6faa28a95c7a8b71": (
        "https://www.linkedin.com/company/hotelpolarisco",
        "201-500",
        ("Christi Gazaway", "Director of Catering",
         "christi.gazaway@thehotelpolaris.com", "Verified",
         "https://www.linkedin.com/in/christi-gazaway-6606bbb0/",
         "Director of Catering — conference giveaways, meeting kits, event signage"),
        ("Melissa Gonyea", "Senior Sales Manager",
         "melissa.gonyea@thehotelpolaris.com", "Verified",
         "https://www.linkedin.com/in/melissagonyea/",
         "Senior Sales — client gifts, group bookings"),
        "Spa is part of Hotel Polaris — same contacts apply. No on-property GM on LinkedIn; reach via EA Bailey Ashida (bailey.ashida@).",
    ),

    # INNhale Resort and Spa — no LinkedIn data
    # (Business ID will need to be looked up at runtime — leaving blank)

    # The Wilde Resort & Spa — managed by Lodging Dynamics, no on-site DOSM/HR
    # Business ID to be matched by name

    # CIVANA Wellness Resort and Spa
    # Business ID to be matched by name

    # Sanctuary Camelback Mountain Resort & Spa
    # Business ID to be matched by name

    # Hampton Inn Lebanon / Comfort Inn / B&Bs — no usable LinkedIn data
}

# Since I don't have business IDs for all 15 ahead of time, build a name-based fallback table.
# Match on exact Name first, then on substring.
enrichment_by_name = {
    "Garden of the Gods Resort": enrichment["0x871350145c3ae3b7:0x914de270e268047c"],
    "Ascend Spa & Wellness at Hotel Polaris": enrichment["0x87134d482fe89615:0x6faa28a95c7a8b71"],

    "INNhale Resort and Spa": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "No LinkedIn company page indexed. Try info@innhale.co or 719-466-4253.",
    ),

    "The Wilde Resort & Spa": (
        "https://www.linkedin.com/company/lodging-dynamics",
        "1001-5000 (parent: Lodging Dynamics)",
        ("John Fisher", "Corporate Director of Sales & National Accounts (Lodging Dynamics)",
         "john.fisher@lodgingdynamics.com", "Pattern-guess",
         "https://www.linkedin.com/in/john-fisher-a9b41658/",
         "Lodging Dynamics CORP national accounts — multi-property uniform/amenity deal"),
        ("Candice Miller", "VP Operations (Lodging Dynamics)",
         "candice@thewilderesort.com", "Verified",
         "https://www.linkedin.com/in/candice-miller-951b1378/",
         "VP Ops at parent — uniforms, operational supplies portfolio-wide"),
        "Property managed by Lodging Dynamics (Provo, UT). No on-site DOSM in LinkedIn DB. Best route = parent-company corporate sales.",
    ),

    "CIVANA Wellness Resort and Spa": (
        "https://www.linkedin.com/company/civana-wellness",
        "201-500",
        ("Claudine M. Jelier", "Sales Director",
         "claudine.jelier@civanacarefree.com", "Verified",
         "https://www.linkedin.com/in/claudine-m-jelier-b08093a/",
         "Sales Director — client gifts, group sales, event giveaways"),
        ("Michael Riccio", "Director of Events",
         "michael.riccio@civanacarefree.com", "Verified",
         "https://www.linkedin.com/in/michael-riccio-949253140/",
         "Director of Events — meeting kits, conference signage, retreat giveaways"),
        "Also: Matthew Mabee (Sr Event Manager, matthewm@), Lynsey Cox (Sr Sales Manager, lynsey.cox@).",
    ),

    "Sanctuary Camelback Mountain Resort & Spa": (
        "https://www.linkedin.com/company/sanctuary-camelback-mountain",
        "201-500",
        ("Debra Reasy", "Director of Sales",
         "dreasy@sanctuaryaz.com", "Pattern-guess",
         "https://www.linkedin.com/in/debra-reasy-3538269/",
         "DOS since 2009 — client gifts, event giveaways, loyalty"),
        ("Clarice Fuentes", "National Sales Manager",
         "cfuentes@sanctuaryaz.com", "Pattern-guess",
         "https://www.linkedin.com/in/clarice-fuentes-67bb129/",
         "National Sales — group/national accounts, client gifts"),
        "Pylon's email provider returned None Found for this domain — emails are pattern-guesses. Also: Jessica McQueary (Catering Sales) for events.",
    ),

    "Hampton Inn Lebanon": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "Franchise. No property-level contact in LinkedIn DB. Call 270-699-4000 for on-site GM.",
    ),

    "Comfort Inn & Suites Springfield": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "Franchise. Call 859-336-7550 for on-site GM.",
    ),

    "Wildflower Ranch Inn Bed and Breakfast": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "Small B&B — no LinkedIn. Use website contact form.",
    ),

    "Lebanon Suites": (
        "https://www.linkedin.com/company/lebanon-suites",
        "11-50",
        BLANK_CONTACT, BLANK_CONTACT,
        "Company indexed but no LinkedIn-listed staff. Try info@lebanonsuites.com or 270-692-6663.",
    ),

    "Hollyhill Motel": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "No website. Phone-only: 270-692-2175.",
    ),

    "Spirit on Main": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "Domain resolved to unrelated business. Likely no LinkedIn for property.",
    ),

    "Rosewood Motel": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "No LinkedIn-listed staff. Try info@rosewoodgolfcourse.com or 270-692-0506.",
    ),

    "The Marion Depot Inn": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "No LinkedIn data. Use website contact form.",
    ),

    "Maple Hill Manor Bed & Breakfast": (
        None, None, BLANK_CONTACT, BLANK_CONTACT,
        "No LinkedIn-listed staff. Try info@maplehillmanor.com or 859-336-3075.",
    ),
}

# Load source file
src_wb = openpyxl.load_workbook(SRC)
src_ws = src_wb.active
rows = list(src_ws.iter_rows(values_only=True))
src_headers = list(rows[0])

# Build output workbook
out_wb = openpyxl.Workbook()
out_ws = out_wb.active
out_ws.title = "Hotels Enriched"

new_columns = [
    "Company LinkedIn",
    "Company Size",
    "Primary Contact",
    "Primary Title",
    "Primary Email",
    "Primary Email Status",
    "Primary LinkedIn",
    "Primary Pitch-Fit",
    "Secondary Contact",
    "Secondary Title",
    "Secondary Email",
    "Secondary Email Status",
    "Secondary LinkedIn",
    "Enrichment Notes",
]
out_headers = src_headers + new_columns
out_ws.append(out_headers)

# Header styling
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
for col_idx in range(1, len(out_headers) + 1):
    c = out_ws.cell(row=1, column=col_idx)
    c.fill = header_fill
    c.font = header_font
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

enriched_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

enriched_count = 0
for row in rows[1:]:
    name = row[0]
    enr = enrichment_by_name.get(name)

    if enr:
        company_li, company_size, primary, secondary, notes = enr
        extra = [
            company_li,
            company_size,
            primary[0], primary[1], primary[2], primary[3], primary[4], primary[5],
            secondary[0], secondary[1], secondary[2], secondary[3], secondary[4],
            notes,
        ]
        enriched_count += 1
    else:
        extra = [None] * len(new_columns)

    out_ws.append(list(row) + extra)
    # Tint enriched rows
    if enr and (enr[2][0] or enr[3][0] or enr[0]):  # has any actionable data
        new_row_idx = out_ws.max_row
        for c in range(1, len(out_headers) + 1):
            out_ws.cell(row=new_row_idx, column=c).fill = enriched_fill

# Column widths
src_widths = [32, 38, 14, 32, 7, 9, 28, 12, 12, 18, 30, 26]
new_widths = [40, 14, 22, 28, 32, 16, 40, 42, 22, 32, 32, 16, 40, 60]
all_widths = src_widths + new_widths
for i, w in enumerate(all_widths, start=1):
    out_ws.column_dimensions[get_column_letter(i)].width = w

# Wrap text in data rows
for row in out_ws.iter_rows(min_row=2):
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)

out_ws.freeze_panes = "A2"

# README sheet
ws2 = out_wb.create_sheet("README")
readme = [
    ["Hotels Incentive — Enriched List"],
    [],
    ["Coverage", f"Original 2,010 hotels preserved.  Contact data merged in for {enriched_count} hotels we ran through Pylon (the 15-hotel test batch)."],
    ["The other ~1,995 hotels have blank enrichment columns — they have NOT been processed yet."],
    [],
    ["Personas targeted (HR excluded per request)"],
    ["1. Director of Sales & Marketing (DOSM) / Director of Sales — TOP target.  Owns client gifts, event giveaways, loyalty program, branded collateral."],
    ["2. General Manager — final budget authority for uniforms + guest amenities at small/mid properties."],
    ["3. Director of Catering / Director of Events — owns conference giveaways, meeting kits, event signage."],
    ["4. Director of Marketing — loyalty gifts, co-branded packages."],
    ["5. Director of Operations / Hotel Manager — uniforms + operational branded items."],
    [],
    ["Email confidence values"],
    ["Verified", "Returned by Pylon's email-finder waterfall (most reliable)."],
    ["Pattern-guess", "Inferred from the confirmed first.last@ or finitial+last@ pattern at the property.  Validate via an email validator (NeverBounce, ZeroBounce) before bulk sending."],
    [],
    ["What got dropped this round"],
    ["HR contacts removed per user request: Toni Schone (Hotel Polaris) and Julia Terrell (Sanctuary Camelback)."],
    [],
    ["Next steps for the remaining ~1,995 hotels"],
    ["Pre-filter the list to skip pure motels/B&Bs and Hilton/IHG/Choice franchises (low LinkedIn coverage)."],
    ["Run enrichment with these title keywords on each remaining hotel:"],
    ["  ['Director of Sales and Marketing', 'Director of Sales', 'Director of Marketing', 'General Manager', 'Director of Catering', 'Director of Events', 'Director of Operations']"],
    ["Request Email enrichment.  Validate emails before sending."],
]
for r in readme:
    ws2.append(r)
ws2.column_dimensions["A"].width = 40
ws2.column_dimensions["B"].width = 110
for row in ws2.iter_rows():
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
ws2["A1"].font = Font(bold=True, size=16)
ws2["A6"].font = Font(bold=True, size=12)
ws2["A13"].font = Font(bold=True, size=12)
ws2["A17"].font = Font(bold=True, size=12)
ws2["A20"].font = Font(bold=True, size=12)

out_wb.save(OUT)
print(f"Wrote {len(rows) - 1} hotel rows to {OUT}")
print(f"  Enriched: {enriched_count}")
print(f"  Blank (not yet processed): {len(rows) - 1 - enriched_count}")
