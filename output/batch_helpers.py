"""Helpers for batch-based Pylon enrichment runs.

Usage:
  python3 output/batch_helpers.py next 15      # print next 15 domains to fire
  python3 output/batch_helpers.py record FILE  # record fired tasks from JSON file
                                                 (file format: [{"business_id": "...", "domain": "...", "task_id": "..."}, ...])
"""
import json, sys, os

QUEUE_FILE = 'output/enrichment_queue.json'
FIRED_FILE = 'output/fired_tasks.json'

def load_fired():
    if not os.path.exists(FIRED_FILE):
        return []
    with open(FIRED_FILE) as f:
        return json.load(f)

def save_fired(fired):
    with open(FIRED_FILE, 'w') as f:
        json.dump(fired, f, indent=2)

def get_next(n=15):
    queue = json.load(open(QUEUE_FILE))
    fired_domains = {t['domain'] for t in load_fired()}
    out = []
    for entry in queue:
        if entry['status'] != 'pending':
            continue
        if entry['domain'] in fired_domains:
            continue
        out.append(entry)
        if len(out) >= n:
            break
    return out

def record(path):
    """Read a JSON list of {business_id, domain, task_id, outcome, contact_count?} and merge into fired_tasks.json."""
    with open(path) as f:
        new_tasks = json.load(f)
    fired = load_fired()
    fired.extend(new_tasks)
    save_fired(fired)
    print(f'Recorded {len(new_tasks)} new tasks. Total fired: {len(fired)}')

if __name__ == '__main__':
    cmd = sys.argv[1] if len(sys.argv) > 1 else 'next'
    if cmd == 'next':
        n = int(sys.argv[2]) if len(sys.argv) > 2 else 15
        for e in get_next(n):
            print(f'{e["business_id"]}|{e["domain"]}|{e["name"]}')
    elif cmd == 'record':
        record(sys.argv[2])
    elif cmd == 'stats':
        fired = load_fired()
        queue = json.load(open(QUEUE_FILE))
        pending = sum(1 for x in queue if x['status'] == 'pending')
        fired_domains = {t['domain'] for t in fired}
        remaining = pending - len(fired_domains)
        good = sum(1 for t in fired if t.get('outcome') == 'good')
        print(f'Fired: {len(fired)}  |  Remaining pending: {remaining}  |  Good hits: {good}')
