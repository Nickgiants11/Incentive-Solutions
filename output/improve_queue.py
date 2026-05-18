"""Mark chain-corporate domains as skip + dedupe so each domain is queried only once."""
import json

CHAIN_CORPORATE = {
    'caesars.com', 'extendedstayamerica.com', 'wyndhamhotels.com',
    'hilton.com', 'marriott.com', 'hyatt.com', 'ihg.com',
    'choicehotels.com', 'bestwestern.com', 'radisson.com',
    'redroof.com', 'lq.com', 'redlion.com', 'driveinhotels.com',
    'super8.com', 'daysinn.com', 'motel6.com', 'g6hospitality.com',
    'americinn.com', 'baymontinns.com', 'comfortinn.com',
    'qualityinn.com', 'sleepinn.com', 'redroofinn.com',
    'omnihotels.com', 'four seasons.com', 'fourseasons.com',
    'kimpton.com', 'doubletree.com', 'embassysuites.com',
    'hamptoninnsuites.com', 'hamptoninn.com',
    'hyatt.com', 'hyattregency.com', 'parkhyatt.com',
    'tru.hilton.com', 'hilton.com', 'home2suites.com',
    'mgmresorts.com',  # parent
    'fs.usda.gov',
}

# Also exclude already-processed in Batch 1
BATCH_1_DONE = {
    'fairbanksinn.net', 'extendedstayamerica.com', 'mgmnationalharbor.mgmresorts.com',
    'livech.com', 'caesars.com', 'hollywoodcasinoperryville.com',
    'zanegreyrv.com', 'paragoncasinoresort.com', 'adamah.org',
}

with open('output/enrichment_queue.json') as f:
    queue = json.load(f)

seen_domains = set(BATCH_1_DONE)
dedupe_count = 0
chain_skip_count = 0
for entry in queue:
    if entry['status'] != 'pending':
        continue
    domain = entry['domain']
    if domain in CHAIN_CORPORATE:
        entry['status'] = 'skip_chain_corp'
        entry['reason'] = f'Domain {domain} is chain corporate parent - resolves to useless HQ contacts'
        chain_skip_count += 1
    elif domain in seen_domains:
        entry['status'] = 'skip_dup_domain'
        entry['reason'] = f'Domain {domain} already queried in another hotel row'
        dedupe_count += 1
    else:
        seen_domains.add(domain)

with open('output/enrichment_queue.json', 'w') as f:
    json.dump(queue, f, indent=2)

pending = sum(1 for x in queue if x['status'] == 'pending')
done = sum(1 for x in queue if x['status'] == 'done')
skipped = sum(1 for x in queue if x['status'].startswith('skip'))
print(f'Queue updated:')
print(f'  Pending (will be queried): {pending}')
print(f'  Skipped chain corporate: {chain_skip_count}')
print(f'  Skipped duplicate domain: {dedupe_count}')
print(f'  Total skipped: {skipped}')
print(f'  Total in queue: {len(queue)}')
