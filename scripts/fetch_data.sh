#!/usr/bin/env bash
# Fetch every source used by the POLITISCOPE influence graph.
# Verified working 30 Dec 2026.
#
# Notes:
# - ag.gov.au publication pages are JS shells behind Akamai (plain curl gets a ~2 KB
#   stub with no links). The direct /sites/default/files/ URLs below serve the real
#   files to plain curl — that's how they were captured.
# - transparency.ag.gov.au (live FITS portal) was down 24 Dec 2026 – 4 Jan 2027
#   (AGD cyber-security update, HTTP 503). The Excel export below is the canonical
#   AGD publications-page snapshot taken while it was down.
set -euo pipefail
RAW="$(cd "$(dirname "$0")/.." && pwd)/data/raw"
mkdir -p "$RAW/aec-annual"

# 1. FITS — Foreign Influence Transparency Scheme: registrants with activities.
#    Snapshot as at 18 Dec 2026 (756 rows incl. headers).
curl -fsSL -o "$RAW/fits-registrants-2026-12-18.xlsx" \
  "https://www.ag.gov.au/sites/default/files/2026-12/export-fits-registrants-with-activities-as-at-20261218.XLSX"

# 2. Lobbyist Register — full export as at 23 Dec 2026
#    (sheets: Organisations / Lobbyists / Clients / Deregistered Organisations).
curl -fsSL -o "$RAW/lobbyist-register-2026-12-23.xlsx" \
  "https://www.ag.gov.au/sites/default/files/2026-12/Downloadable-Lobbyist-Register-23-Dec-2026.xlsx"

# 3. AEC — annual disclosure bulk download (ZIP of CSVs).
#    Used by the builder: Donations Made.csv, MemberOfParliamentReturns.csv,
#    and the "Member of HOR Return" rows of Detailed Receipts.csv.
curl -fsSL -o "$RAW/aec-all-annual-data.zip" \
  "https://transparency.aec.gov.au/Download/AllAnnualData"
unzip -o "$RAW/aec-all-annual-data.zip" -d "$RAW/aec-annual"

echo
echo "Done. Raw snapshots in: $RAW"
echo "Reminder: the AEC disclosure threshold drops from \$17,300 to \$5,000 on 1 Jan 2027."
echo "Re-fetch after that date — donor coverage gets significantly denser."