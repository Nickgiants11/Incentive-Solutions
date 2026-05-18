import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Hotel Contacts - Promo Merch"

headers = [
    "Pitch-Fit Rank",
    "Hotel",
    "Address",
    "Website",
    "Company LinkedIn",
    "Company Size",
    "Contact Name",
    "Job Title",
    "Work Email",
    "Email Status",
    "Person LinkedIn",
    "Persona Fit (Promo Merch)",
    "Notes",
]
ws.append(headers)

# Style header row
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
for col_idx in range(1, len(headers) + 1):
    c = ws.cell(row=1, column=col_idx)
    c.fill = header_fill
    c.font = header_font
    c.alignment = Alignment(horizontal="center", vertical="center")

# Data rows.  Pitch-Fit Rank: 1=top, 2=strong, 3=secondary, 4=influencer/skip
rows = [
    # ===== Garden of the Gods Resort & Club =====
    (1, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Clayton Meininger", "General Manager", "clayton.meininger@gardenofthegodsresort.com", "Pattern-guess",
     "https://www.linkedin.com/in/clayton-meininger-93134513/",
     "GM — Final decision-maker on uniforms, guest amenities, all-property branded items",
     "Pylon returned no verified email; pattern matches site (first.last@)."),

    (1, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Stacey Dawkins", "Director of Sales and Marketing", "stacey.dawkins@gardenofthegodsresort.com", "Verified (prior batch)",
     "https://www.linkedin.com/in/stacey-dawkins-9a32a011/",
     "DOSM — Sales + Marketing combined; client gifts, event giveaways, loyalty, branded collateral",
     "TOP TARGET. From prior enrichment."),

    (2, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Tom Walker", "Director of Sales and Catering", "twalker@gardenofthegodsresort.com", "Pattern-guess",
     "https://www.linkedin.com/in/tom-walker-49505811/",
     "Sales + Catering — event signage, meeting-room giveaways, conference kits",
     "Pattern from confirmed firstinitial+last@ at this domain."),

    (3, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Shanna Hughes", "Senior Catering Sales Manager", "shughes@gardenofthegodsresort.com", "Pattern-guess",
     "https://www.linkedin.com/in/shanna-hughes-6ab55716b/",
     "Catering — meeting/event giveaways, signage",
     "Pattern guess."),

    (3, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Terance Rich", "Banquet Manager", "trich@gardenofthegodsresort.com", "Pattern-guess",
     "https://www.linkedin.com/in/terance-rich-57b780295/",
     "Banquets — event signage, branded materials",
     "Pattern guess."),

    (3, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Drew Warwick", "Associate Director of Sales", "dwarwick@gardenofthegodsresort.com", "Verified (prior batch)",
     "https://www.linkedin.com/in/drewwarwick/",
     "Sales — gifts, giveaways",
     "From prior enrichment."),

    (3, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Lisa M Wright", "Sales Manager", "lwright@gardenofthegodsresort.com", "Verified (prior batch)",
     "https://www.linkedin.com/in/lisa-wright308/",
     "Sales IC — secondary",
     "From prior enrichment."),

    (4, "Garden of the Gods Resort and Club", "3320 Mesa Rd, Colorado Springs, CO 80904", "gardenofthegodsresort.com",
     "https://www.linkedin.com/company/garden-of-the-gods-resort-and-club", "51-200",
     "Jesse Murillo", "Food And Beverage Operations Manager", "jmurillo@gardenofthegodsresort.com", "Pattern-guess",
     "https://www.linkedin.com/in/jmurillo412/",
     "F&B Ops — drinkware, uniforms (secondary)",
     "Pattern guess."),

    # ===== Hotel Polaris =====
    (1, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Toni Schone, SHRM-SCP", "Director of People Services", "toni.schone@thehotelpolaris.com", "Verified",
     "https://www.linkedin.com/in/toni-schone-shrm-scp-a76709307/",
     "HR Director — uniforms, staff recognition, onboarding kits, milestone gifts",
     "TOP TARGET for uniforms + staff-recognition pitch."),

    (1, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Christi Gazaway", "Director of Catering", "christi.gazaway@thehotelpolaris.com", "Verified",
     "https://www.linkedin.com/in/christi-gazaway-6606bbb0/",
     "Catering Director — conference giveaways, meeting kits, event signage",
     "TOP TARGET for events pitch."),

    (2, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Melissa Gonyea", "Senior Sales Manager", "melissa.gonyea@thehotelpolaris.com", "Verified",
     "https://www.linkedin.com/in/melissagonyea/",
     "Sales — client gifts, group sales giveaways",
     None),

    (2, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Alexander Stanojevic", "National Sales Manager", "alexander.stanojevic@thehotelpolaris.com", "Pattern-guess",
     "https://www.linkedin.com/in/alexander-stanojevic-497782101/",
     "Sales — national/group accounts; client gifts",
     "Pattern from confirmed first.last@."),

    (3, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Tiffany Pisaneschi", "Business Travel and Luxury Leisure Sales Manager", "tiffany.pisaneschi@thehotelpolaris.com", "Verified",
     "https://www.linkedin.com/in/tiffanypisaneschi/",
     "Sales (BT/luxury) — corporate gifts",
     None),

    (4, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Dilyana White", "Reservations Sales Manager", "dilyana.white@thehotelpolaris.com", "Verified",
     "https://www.linkedin.com/in/dilyana-white-1403001b7/",
     "Reservations — low fit",
     None),

    (4, "Hotel Polaris", "8989 Northgate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     "Bailey Ashida", "Executive Assistant to the General Manager", "bailey.ashida@thehotelpolaris.com", "Verified (prior batch)",
     "https://www.linkedin.com/in/bailey-ashida/",
     "EA to GM — gateway to GM (no public GM on LinkedIn)",
     "From prior enrichment. Use to route to GM."),

    # ===== CIVANA Wellness Resort & Spa =====
    (1, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Claudine M. Jelier", "Sales Director", "claudine.jelier@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/claudine-m-jelier-b08093a/",
     "Sales Director — TOP target for client gifts, group sales, event giveaways",
     "TOP TARGET."),

    (1, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Michael Riccio", "Director of Events", "michael.riccio@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/michael-riccio-949253140/",
     "Events Director — meeting/conference kits, signage, retreat giveaways",
     "TOP TARGET for events pitch."),

    (2, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Lynsey Cox", "Senior Sales Manager", "lynsey.cox@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/lynsey-cox-8021635a/",
     "Sales — client gifts, group sales",
     None),

    (2, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Matthew Mabee", "Senior Event Manager", "matthewm@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/matthew-mabee-a7855458/",
     "Events — meeting kits, signage",
     None),

    (3, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Tyler Marrs", "Sales Manager", "tyler.marrs@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/tyler-marrs-5b149a64/",
     "Sales IC",
     None),

    (3, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Emily Ferguson", "Junior Sales Manager", "emily.ferguson@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/emily-ferguson-a6625228a/",
     "Sales IC (junior)",
     None),

    (4, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Luz Chihuahua", "Housekeeping Manager", "luz.chihuahua@civanacarefree.com", "Verified",
     "https://www.linkedin.com/in/luz-chihuahua-39b0a8335/",
     "Housekeeping uniforms — influencer not decider",
     None),

    (4, "CIVANA Wellness Resort & Spa", "37220 N Mule Train Rd, Carefree, AZ 85377", "civanacarefree.com",
     "https://www.linkedin.com/company/civana-wellness", "201-500",
     "Kristen M.", "Retail Operations Manager", None, "None Found",
     "https://www.linkedin.com/in/kristen-m-449ba7b5/",
     "Retail Ops — drinkware, gift shop branded items (secondary)",
     "Pattern: first.last@ — try kristen.[lastname]@civanacarefree.com (last name not exposed)."),

    # ===== Sanctuary Camelback Mountain =====
    (1, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Debra Reasy", "Director of Sales", "dreasy@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/debra-reasy-3538269/",
     "DOS since 2009 — TOP target for client gifts, event giveaways, loyalty",
     "TOP TARGET. Email pattern guess; provider returned None Found."),

    (1, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Julia Terrell, PHR", "Human Resources Director", "jterrell@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/julia-terrell-phr-a962a787/",
     "HR Director — TOP target for uniforms, staff recognition, onboarding kits",
     "Pattern guess; also try julia.terrell@sanctuaryaz.com."),

    (2, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Clarice Fuentes", "National Sales Manager", "cfuentes@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/clarice-fuentes-67bb129/",
     "Sales — national/group accounts; client gifts",
     "Pattern guess."),

    (3, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Jessica McQueary", "Catering Sales Manager", "jmcqueary@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/jessica-mcqueary-56b327b1/",
     "Catering — meeting kits, signage",
     "Pattern guess."),

    (3, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Victoria Michael", "Catering Sales Manager", "vmichael@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/victoria-michael-54279712/",
     "Catering — meeting kits, signage",
     "Pattern guess."),

    (4, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Mireya Zavala", "Housekeeping Manager", "mzavala@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/mireya-zavala-562185247/",
     "Housekeeping uniforms — influencer",
     "Pattern guess."),

    (4, "Sanctuary Camelback Mountain", "5700 E McDonald Dr, Paradise Valley, AZ 85253", "sanctuaryaz.com",
     "https://www.linkedin.com/company/sanctuary-camelback-mountain", "201-500",
     "Hailey Beach", "Private Dining Sales Manager", "hbeach@sanctuaryaz.com", "Pattern-guess",
     "https://www.linkedin.com/in/hailey-beach-782a1a126/",
     "Private dining — secondary",
     "Pattern guess."),

    # ===== The Wilde Resort & Spa (managed by Lodging Dynamics) =====
    (3, "The Wilde Resort & Spa (Lodging Dynamics)", "2250 W State Rte 89A, Sedona, AZ 86336", "thewilderesort.com",
     "https://www.linkedin.com/company/lodging-dynamics", "1001-5000",
     "John Fisher", "Corporate Director of Sales & National Accounts", None, "None Found",
     "https://www.linkedin.com/in/john-fisher-a9b41658/",
     "Lodging Dynamics CORPORATE — national accounts buyer for parent company",
     "Property is operated by Lodging Dynamics (Provo, UT). No on-site DOSM/HR found. Best route: corporate national-accounts. Try john.fisher@lodgingdynamics.com."),

    (3, "The Wilde Resort & Spa (Lodging Dynamics)", "2250 W State Rte 89A, Sedona, AZ 86336", "thewilderesort.com",
     "https://www.linkedin.com/company/lodging-dynamics", "1001-5000",
     "Cera Healy", "Corporate Director of Sales & National Accounts", None, "None Found",
     "https://www.linkedin.com/in/cera-healy-a19144a1/",
     "Lodging Dynamics CORPORATE — national accounts (parent company)",
     "Try cera.healy@lodgingdynamics.com."),

    (3, "The Wilde Resort & Spa (Lodging Dynamics)", "2250 W State Rte 89A, Sedona, AZ 86336", "thewilderesort.com",
     "https://www.linkedin.com/company/lodging-dynamics", "1001-5000",
     "Candice Miller", "VP Operations", "candice@thewilderesort.com", "Verified (prior batch)",
     "https://www.linkedin.com/in/candice-miller-951b1378/",
     "Lodging Dynamics VP Ops — uniforms, operational supplies for entire portfolio",
     "From prior enrichment. Strong target for multi-property uniform deal."),

    # ===== Lebanon Suites =====
    (4, "Lebanon Suites", "255 W Main St, Lebanon, KY 40033", "lebanonsuites.com",
     "https://www.linkedin.com/company/lebanon-suites", "11-50",
     None, None, "info@lebanonsuites.com", "Generic",
     None,
     "Small property — no LinkedIn-listed leadership. Call 270-692-6663 to ask for GM.",
     "Company resolved but 0 staff in LinkedIn DB."),

    # ===== Properties with no usable data (preserved for transparency) =====
    (4, "Ascend Spa & Wellness (Hotel Polaris)", "8989 N Gate Blvd, Colorado Springs, CO 80921", "thehotelpolaris.com",
     "https://www.linkedin.com/company/hotelpolarisco", "201-500",
     None, None, None, "—",
     None,
     "Spa within Hotel Polaris — covered by Hotel Polaris contacts above.", None),

    (4, "INNhale Resort and Spa", "461 Manitou Ave, Manitou Springs, CO 80829", "innhale.co",
     None, None,
     None, None, "info@innhale.co", "Generic",
     None,
     "No LinkedIn company page. Try info@innhale.co or 719-466-4253.", None),

    (4, "Hampton Inn Lebanon", "1125 N Loretto Rd, Lebanon, KY 40033", "hilton.com (franchise)",
     None, None,
     None, None, None, "—",
     None,
     "Franchise property. Call 270-699-4000 for on-site GM.", None),

    (4, "Comfort Inn & Suites Springfield", "324 Lincoln Dr, Springfield, KY 40069", "choicehotels.com (franchise)",
     None, None,
     None, None, None, "—",
     None,
     "Franchise property. Call 859-336-7550 for on-site GM.", None),

    (4, "Wildflower Ranch Inn B&B", "3200 Lebanon Rd, Springfield, KY 40069", "wildflowerranchinn.com",
     None, None,
     None, None, None, "—",
     None,
     "Small B&B — no LinkedIn. Try website contact form.", None),

    (4, "Hollyhill Motel", "459 W Main St, Lebanon, KY 40033", "(no website)",
     None, None,
     None, None, None, "—",
     None,
     "Phone-only: 270-692-2175.", None),

    (4, "Spirit on Main", "101 W Main St, Lebanon, KY 40033", "spiritonmain.com",
     None, None,
     None, None, None, "—",
     None,
     "Domain unrelated to property — likely no LinkedIn.", None),

    (4, "Rosewood Motel", "520 Fairway Dr, Lebanon, KY 40033", "rosewoodgolfcourse.com",
     None, None,
     None, None, "info@rosewoodgolfcourse.com", "Generic",
     None,
     "No LinkedIn staff. Try info@ or 270-692-0506.", None),

    (4, "The Marion Depot Inn", "104 Veterans Dr, Lebanon, KY 40033", "mariondepot.com",
     None, None,
     None, None, None, "—",
     None,
     "No LinkedIn data. Try website contact form.", None),

    (4, "Maple Hill Manor B&B", "2941 Perryville Rd, Springfield, KY 40069", "maplehillmanor.com",
     None, None,
     None, None, "info@maplehillmanor.com", "Generic",
     None,
     "No LinkedIn staff. Try info@ or 859-336-3075.", None),
]

# Color rows by pitch-fit rank
rank_fills = {
    1: PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),  # green - top
    2: PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),  # yellow - strong
    3: PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),  # light yellow - secondary
    4: PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),  # gray - low/skip
}

for row_data in rows:
    ws.append(row_data)
    row_idx = ws.max_row
    rank = row_data[0]
    if rank in rank_fills:
        for col_idx in range(1, len(headers) + 1):
            ws.cell(row=row_idx, column=col_idx).fill = rank_fills[rank]

# Column widths
widths = [6, 32, 38, 28, 50, 12, 26, 36, 38, 22, 50, 56, 60]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

# Wrap text in long columns
for row in ws.iter_rows(min_row=2):
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)

# Freeze header
ws.freeze_panes = "A2"

# Add a legend sheet
ws2 = wb.create_sheet("Legend & Pitch Strategy")
legend = [
    ["Pitch-Fit Rank Legend"],
    ["1 = TOP TARGET", "DOSM, GM, HR Director, Director of Events/Catering — direct budget authority for promo merch categories"],
    ["2 = STRONG", "Senior Sales Manager, National Sales Manager — can influence buying, often the email-responder"],
    ["3 = SECONDARY", "Sales ICs, Catering Sales Manager, F&B Ops — useful follow-up contacts"],
    ["4 = LOW/INFLUENCER", "Housekeeping, Reservations, Spa Ops, retired/unrelated — informational only"],
    [],
    ["Promo-Merch Category → Persona Mapping"],
    ["Custom branded staff uniforms (polos, jackets, aprons, housekeeping, front desk)", "HR Director > Director of Operations > GM"],
    ["Name badges, lanyards, badge holders", "HR Director > GM"],
    ["Guest welcome kits, in-room notepads/pens/keycards, toiletries, tote bags, drinkware, robes, slippers", "GM > Director of Operations > Director of Marketing"],
    ["Staff recognition gifts, milestone awards, onboarding kits", "HR Director (always)"],
    ["Conference/meeting room giveaways, event signage, banners, conference kits", "Director of Catering/Events > DOSM"],
    ["Trade show booth materials, branded backpacks/notebooks for industry events", "DOSM > Director of Marketing"],
    ["Corporate client appreciation gifts, holiday gifting programs", "DOSM > Director of Sales"],
    ["Loyalty program gifts for repeat guests", "Director of Marketing > DOSM"],
    ["Co-branded partnership packages", "Director of Marketing > DOSM"],
    [],
    ["Suggested Opener by Persona"],
    ["DOSM / Director of Sales", "Lead with client-gift & event-giveaway angle. Reference upcoming season (Q4 group bookings, holiday gifting)."],
    ["HR Director / People Services", "Lead with uniforms + staff recognition. Reference onboarding kit cost savings."],
    ["GM", "Catch-all — lead with the highest-value bucket for property size (luxury resort = guest amenities; mid-scale = uniforms)."],
    ["Director of Catering/Events", "Lead with conference giveaways and signage. Reference upcoming event volume."],
    [],
    ["Notes on email confidence"],
    ["Verified", "Returned directly by Pylon's email-finder waterfall."],
    ["Verified (prior batch)", "Returned by the previous Pylon run (same provider, just from the earlier search)."],
    ["Pattern-guess", "Inferred from the confirmed domain pattern at this property. Treat as best-guess; validate by sending or via your email validator before bulk-sending."],
    ["None Found", "Provider could not verify any email. Use pattern-guess from another contact at the same domain if available."],
    ["Generic", "No personal contact found — use the property's generic inbox as a last resort."],
]
for r in legend:
    ws2.append(r)
ws2.column_dimensions["A"].width = 80
ws2.column_dimensions["B"].width = 90
for row in ws2.iter_rows():
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
ws2["A1"].font = Font(bold=True, size=14)
ws2["A7"].font = Font(bold=True, size=14)
ws2["A18"].font = Font(bold=True, size=14)
ws2["A24"].font = Font(bold=True, size=14)

wb.save("/home/user/Incentive-Solutions/output/Hotel_Contacts_PromoMerch_Batch2.xlsx")
print(f"Wrote {len(rows)} rows.")
