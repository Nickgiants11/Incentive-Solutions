# Hotel Enrichment Project — Session Handoff

## What's been done

89 Pylon search calls fired across 7 batches. **25 hotels have property-level contacts** (Director of Sales, GM, Marketing Manager, etc.) waiting in Pylon's task system.

| State | Count |
|---|---|
| Total in source file | 2,010 hotels |
| Already enriched (15-hotel test batch from previous session) | 15 |
| Skipped: no usable domain (Google Maps URL, no website, etc.) | 1,033 |
| Skipped: chain-corporate domains (hilton.com, caesars.com, etc.) | 81 |
| Skipped: government / website-builder / duplicate domains | ~136 |
| **Productive queue remaining** | **671** |
| **Fired this session** | **89** |
| **Good hits (property-level contacts)** | **25** |
| Hit rate | ~28% |

## Resume instructions

State is in `output/fired_tasks.json` (task IDs + outcomes) and `output/enrichment_queue.json` (work queue with status flags). To continue in a fresh session:

```bash
# See where you are
python3 output/batch_helpers.py stats

# Get next 15 domains to fire
python3 output/batch_helpers.py next 15

# After firing a batch, record the results
# (write a JSON list like the /tmp/batch_N.json examples in this session)
python3 output/batch_helpers.py record /tmp/batch_N.json
```

Each batch of ~15 calls takes 1-2 minutes of tool time but contributes meaningful context size. **Expect ~80-100 calls per session.** At 27% hit rate, the remaining 671 calls should yield ~180 more hotels with usable contacts.

## To collect final email-enrichment results

All task IDs persist server-side. When ready to compile the final spreadsheet, poll each task via `get-task-context`:

```python
import json
fired = json.load(open('output/fired_tasks.json'))
good = [t for t in fired if t['outcome'] == 'good']
# For each good task, call mcp__ffd78529-..-find_task with taskId=t['task_id']
# Email values that were 'in-progress' at search time will be 'complete' by now.
```

## Findings that should shape strategy

1. **Pylon resolves chain-corporate domains to the parent**, not the property. `caesars.com` → Caesars Entertainment HQ. `mgmnationalharbor.mgmresorts.com` → MGM Resorts International (Vegas). Filtered out 81 of these already.

2. **~10-20% of property searches return wrong-company false positives**: `bayviewhotelguam.com` → Core Tech IT in Milwaukee. `eagle-suites.com` → Titan General Contractors. `classicmotelgeorgetownde.weebly.com` → Weebly (the website builder). Manual review needed before contact outreach.

3. **Hit-rate distribution by hotel type** (from 89 calls):
   - Tribal casinos: ~80% hit, average 6-8 useful contacts
   - Large/branded resorts: ~60% hit
   - B&Bs, motels, small inns: ~10% hit (most have no LinkedIn footprint)
   - Campgrounds, RV parks, mobile-home villages: ~5% hit

4. **If you want better ROI per credit**, re-rank the remaining 671 queue by hotel category. Filter to `Resort hotel` and `Casino hotel` categories first — those have the highest hit rate and largest contact lists. Save B&Bs/motels for last (or skip entirely).

## Top good hits so far (sample)

Casinos with strong sales/marketing teams:
- Paragon Casino Resort (LA) — 7 contacts
- Talking Stick Resort (AZ) — 9 contacts
- We-Ko-Pa Casino Resort (AZ) — 6 contacts
- Seminole Brighton Bay (FL) — 6 contacts
- Prairie Meadows (IA) — 7 contacts
- Meskwaki Bingo Casino (IA) — 6 contacts
- Grand Casino Mille Lacs (MN) — 7 contacts
- Soaring Eagle Casino (MI) — 3 contacts
- Pearl River Resort (MS) — 5 contacts
- Encore Boston Harbor (MA) — 8 contacts
- Mohegan Sun (CT) — 20 contacts

Hotel collections / management cos:
- GrandStay Hotels (MN) — 4 GMs
- stayAPT Suites (chain-level) — 20 GMs
- HayMax Hotels (CO/ID) — Sales Manager
- Delamar Hotel Collection (CT/MI) — 16 contacts
- Adamah / Pearlstone Retreat (NY/CT) — 5 contacts

Single-property hits:
- Verde Valley Extended Stay (AZ), The Bellmoor Inn & Spa (DE), Copper Well Retreat (AR), Royal Kona Resort (HI), Montecito Sequoia Lodge (CA), Pacific Islands Club Guam, Hotel Nikko Guam, Royal Orchid Guam, NEOC (ME)
