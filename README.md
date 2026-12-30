# Politiscope — Influence Map

Firmament-style constellation map of Australian political influence: who donates to whom, which
lobbyist firms represent which clients, which foreign principals drive FITS registrations, and how
those chains tether to parties and MPs.

`index.html` is self-contained (data inlined) — opens from `file://`, a local server, or GitHub
Pages. It is **generated** by `scripts/build_map.py`; never hand-edit it.

## The graph

- 12,344 nodes · 15,779 edges (rebuilt 2026-12-30 from Dec-2026 register snapshots)
- Node types: mp · party · donor · lobbyist_firm · individual_lobbyist · client · fits_registrant · foreign_principal · country
- Provenance on every edge; cross-register merges (ABN-first, then normalised name) are logged in
  `data/merge-log.json` — 271 joins

## Sources (all public registers)

| Source | As at | File |
|---|---|---|
| AGD Lobbyist Register | 2026-12-23 | `data/raw/lobbyist-register-2026-12-23.xlsx` |
| AGD FITS (foreign officials) | 2026-12-18 | `data/raw/fits-registrants-2026-12-18.xlsx` |
| AEC Donations Made (annual bulk, FY98→now) | retrieved 2026-12-30 | `data/raw/aec-annual/Donations Made.csv` |
| AEC MLP disclosure returns (summary only) | retrieved 2026-12-30 | `data/raw/aec-annual/MemberOfParliamentReturns.csv` |
| AEC HOR receipt-level extract — all 57 rows that exist in the bulk data | retrieved 2026-12-30 | `data/raw/aec-hor-receipts-subset.csv` |

Note: transparency.ag.gov.au was down 24 Dec 2026 → ~4 Jan 2027 (AGD cyber-security update);
snapshots were taken from AGD publication pages instead. `scripts/fetch_data.sh` records the exact URLs.

## Rebuild

```bash
./scripts/fetch_data.sh                    # optional: refresh snapshots
/usr/bin/python3 scripts/build_graph.py    # → data/influence-graph.json + merge-log.json
/usr/bin/python3 scripts/build_map.py      # → index.html
```

Requires python3 + openpyxl only (no pandas).

## Known limits / next steps

- **Politician layer is thin.** The AEC bulk extract carries only 57 receipt-level MP rows
  (Member of HOR); Senate/ACT donation detail is not in this source, so 22 of the 30 named MPs
  have no donor edges yet. Deepening needs state registers or parliamentary disclosure data.
- **Party name variants are not auto-merged** ("ALP - ACT Branch" vs "ACT Labor" — 624 labels
  contain a dash variant). Curation pass planned; party nodes are deliberately excluded from
  auto-merge to avoid conflating distinct registered entities.
- **Firm→politician contact edges don't exist in either register** (no per-meeting logs). Plan:
  infer from FITS activity windows × portfolio tenure, with Firmament-style provenance labels
  (inferred vs verified) — v2.
- Quiz + phone-number identity layer is a separate workstream (Drop Bear bot); design notes pending.