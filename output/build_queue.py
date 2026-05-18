"""Build the enrichment queue: list of (business_id, name, domain) tuples for hotels that haven't been enriched yet."""
import openpyxl
import json
import re
from urllib.parse import urlparse

SRC = "/root/.claude/uploads/54cbd472-ec0a-46cc-a618-7c46100b191e/7479bc21-Hotels_Incentive_.xlsx"
QUEUE_FILE = "/home/user/Incentive-Solutions/output/enrichment_queue.json"

# Hotels already enriched in the 15-hotel test batch (Batch 1 + Batch 2)
ALREADY_ENRICHED = {
    "0x871350145c3ae3b7:0x914de270e268047c",  # Garden of the Gods Resort
    "0x87134d482fe89615:0x6faa28a95c7a8b71",  # Ascend Spa @ Hotel Polaris
    "0x87135176da3a09af:0xb79a7bc04d85e7c9",  # INNhale Resort and Spa
    "0x872da1703e2de6dd:0x816916f876048da0",  # The Wilde Resort & Spa
    "0x872b7ed6ea1187ef:0x907ddf77f793b3bc",  # CIVANA Wellness Resort and Spa
    "0x872b0c9b9149176b:0xa6e791736d4d43c0",  # Sanctuary Camelback Mountain
    "0x88683f89e7955b63:0x221f701d43bed6f5",  # Hampton Inn Lebanon
    "0x8868394e964cc169:0x938747ae94ab21a4",  # Comfort Inn & Suites Springfield
    "0x886838c40fad98d7:0xd7aff2517d956c59",  # Wildflower Ranch Inn B&B
    "0x88683f94699d64ed:0x48a12ed762f9da13",  # Lebanon Suites
    "0x88683f92c3f86a4b:0xf6fda6d4fba963b9",  # Hollyhill Motel
    "0x88683f960a9cff81:0xeb284ca4c5ff3b0c",  # Spirit on Main
    "0x88683f7067e574ef:0xa332e4b962e66bb5",  # Rosewood Motel
    "0x88683fbe8859b2ab:0x1ae92a69a3198c5a",  # The Marion Depot Inn
    "0x88683bd250200ee1:0x53d40375e3d82027",  # Maple Hill Manor B&B
}

def extract_domain(url):
    """Pull a clean domain from a URL. Returns None if not a usable hotel domain."""
    if not url:
        return None
    url = str(url).strip()
    if not url or url.lower() == 'none':
        return None
    # Skip Google Maps and other non-hotel URLs
    bad_domains = ['google.com', 'maps.google', 'goo.gl', 'facebook.com', 'instagram.com',
                   'tripadvisor', 'yelp.com', 'booking.com', 'expedia.com', 'hotels.com',
                   'choicehotels.com', 'hilton.com', 'marriott.com', 'hyatt.com',
                   'ihg.com', 'wyndhamhotels.com', 'bestwestern.com', 'radisson.com',
                   'choicehotels', 'wyndham', 'hyatt.com', 'kayak.com', 'priceline.com',
                   'orbitz.com', 'travelocity.com', 'yelp.', 'tripadvisor.']
    if not url.startswith('http'):
        url = 'http://' + url
    try:
        parsed = urlparse(url)
        host = parsed.netloc.lower()
        if not host:
            return None
        if host.startswith('www.'):
            host = host[4:]
        for bad in bad_domains:
            if bad in host:
                return None
        # Must have a TLD
        if '.' not in host:
            return None
        return host
    except Exception:
        return None

wb = openpyxl.load_workbook(SRC, read_only=True)
ws = wb.active
rows = list(ws.iter_rows(values_only=True))

queue = []
skipped_franchise = 0
skipped_no_domain = 0
already_done = 0

for row in rows[1:]:
    name, address, phone, website, rating, review_count, categories, lat, lng, tz, loc, business_id = row
    if business_id in ALREADY_ENRICHED:
        already_done += 1
        continue
    domain = extract_domain(website)
    if not domain:
        skipped_no_domain += 1
        queue.append({
            "business_id": business_id,
            "name": name,
            "domain": None,
            "website": website,
            "status": "skip_no_domain",
            "reason": "No usable domain — major-chain URL, no website, or third-party listing site",
        })
        continue
    queue.append({
        "business_id": business_id,
        "name": name,
        "domain": domain,
        "website": website,
        "status": "pending",
    })

with open(QUEUE_FILE, 'w') as f:
    json.dump(queue, f, indent=2)

print(f"Total rows: {len(rows) - 1}")
print(f"Already enriched: {already_done}")
print(f"In queue: {len(queue)}")
pending = [q for q in queue if q['status'] == 'pending']
skipped = [q for q in queue if q['status'] != 'pending']
print(f"  Pending (have usable domain): {len(pending)}")
print(f"  Skipped (no usable domain / franchise / Google Maps URL): {len(skipped)}")
print()
print("Sample pending domains:")
for q in pending[:10]:
    print(f"  {q['business_id'][:40]}...  {q['name'][:40]:40s} -> {q['domain']}")
