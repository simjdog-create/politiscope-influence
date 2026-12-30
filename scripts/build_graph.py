#!/usr/bin/env python3
"""Build the POLITISCOPE influence graph from Australian public registers.

Inputs (all under data/raw/, see docs/data-sources.md for provenance):
  lobbyist-register-2026-12-23.xlsx   Lobbyist Register: Organisations / Lobbyists / Clients
  fits-registrants-2026-12-18.xlsx    FITS: registrants + foreign principals + activities
  aec-annual/MemberOfParliamentReturns.csv  Named MPs + annual donation totals
  aec-hor-receipts-subset.csv         Detailed Receipts rows where the recipient is an HOR member
  aec-annual/Donations Made.csv       AEC donor-side disclosures (bulk annual file)

Outputs:
  data/influence-graph.json   deterministic node/edge graph consumed by viz/template.html
  data/merge-log.json         every cross-register merge with the join key that caused it

Run:  /usr/bin/python3 scripts/build_graph.py
"""
from __future__ import annotations

import csv
import json
import re
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"
OUT_GRAPH = ROOT / "data" / "influence-graph.json"
OUT_MERGES = ROOT / "data" / "merge-log.json"

# donated_to pairs below this total are folded into meta.tail_hidden at build time,
# unless the donor also appears in a government register or the recipient is an MP
# (named-politician tethers are always kept).
DONOR_EDGE_MIN_TOTAL = 5000.0

SOURCE_FITS = "fits"
SOURCE_LOBBYIST = "lobbyist-register"
SOURCE_AEC_DONATIONS = "aec-donations-made"
SOURCE_AEC_HOR = "aec-hor-receipts"
SOURCE_AEC_MLP = "aec-mlp-returns"

# ------------------------------------------------------------------ normalise --


def norm_name(s) -> str:
    if s is None:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    s = s.replace("\u2019", "'").lower()
    s = re.sub(r"[^a-z0-9&']+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def norm_abn(s) -> str:
    digits = re.sub(r"\D", "", str(s or ""))
    return digits if len(digits) == 11 else ""


ORG_HINT = re.compile(
    r"\b(pty|ltd|limited|inc\b|incorporated|group|holdings|holding|partners|consult|"
    r"advisory|associates|company|corp\b|corporation|industry|association|institute|"
    r"chamber|foundation|trust|fund|bank|energy|minerals|resources|services|"
    r"solutions|technologies|technology|enterprises|affairs|planning|media|"
    r"properties|property|producers|league|council|federation)\b", re.I)

MERGEABLE_TYPES = {"lobbyist_firm", "client", "fits_registrant", "donor"}
NON_MERGEABLE_NOTE = ("mp/party/country/foreign_principal/individual_lobbyist nodes "
                      "never auto-merge; merges only happen on ABN or org-name matches "
                      "among lobbyist_firm/client/fits_registrant/donor")

TYPE_PRIORITY = {  # lower wins when two nodes merge
    "mp": 0, "party": 1, "country": 2, "foreign_principal": 3,
    "lobbyist_firm": 4, "client": 5, "fits_registrant": 6, "donor": 7,
    "individual_lobbyist": 8,
}


def looks_org(label: str) -> bool:
    n = str(label or "").strip()
    if not n:
        return False
    if ORG_HINT.search(n):
        return True
    words = [w for w in n.split() if w]
    return len(words) >= 4


TITLE_RE = re.compile(
    r"^(the hon(?:ourable)?|hon|dr|mr|mrs|ms|prof|rev|sen)\.?\s+", re.I)
SUFFIX_RE = re.compile(r"\s*,?\s*(mp|mpla|aalr|am|oam|hm|ao)\b\.?", re.I)


def clean_person_name(s: str) -> str:
    """'Hon Andrew Hastie MP' -> 'Andrew Hastie'."""
    n = str(s or "").strip()
    n = re.sub(r"^senator\s+", "", n, flags=re.I)
    prev = None
    while prev != n:
        prev = n
        n = TITLE_RE.sub("", n).strip()
        n = SUFFIX_RE.sub("", n).strip()
    return n


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    s = str(v).strip()
    if not s:
        return None
    fmts = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y",
            "%d %b %Y", "%d %B %Y")
    for cand in (s, s[:19], s[:10]):
        for f in fmts:
            try:
                return datetime.strptime(cand, f).date().isoformat()
            except ValueError:
                pass
    m = re.match(r"(\d{4}-\d{2}-\d{2})", s)
    return m.group(1) if m else None


def parse_money(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s or s.lower() in {"nil", "n/a", "-"}:
        return None
    s = re.sub(r"[^0-9.\-]", "", s)
    try:
        f = float(s)
        return f if f >= 0 else None
    except ValueError:
        return None


def family_of(label: str) -> str:
    n = norm_name(label)
    if "liberal national" in n:
        return "LNP"
    for key, fam in (("labor", "Labor"), ("labour", "Labor"), ("liberal", "Liberal"),
                     ("national", "Nationals"), ("greens", "Greens")):
        if key in n:
            return fam
    return ""


# --------------------------------------------------------------- graph builder --


class GraphBuilder:
    def __init__(self):
        self.nodes = {}                       # id -> node dict
        self.edges = []                       # raw edges; remapped + deduped in finalise()
        self.abn_index = defaultdict(list)    # abn -> [node ids]
        self.name_index = defaultdict(list)   # norm label -> [mergeable node ids]
        self._exact = {}                      # (type, norm label, abn) -> id
        self.merge_log = []

    def add_node(self, ntype: str, label: str, *, abn: str = "", **attrs):
        label = str(label or "").strip()
        if not label:
            return None
        exact_key = (ntype, norm_name(label), norm_abn(abn) or "")
        if exact_key in self._exact:
            nid = self._exact[exact_key]
            node = self.nodes[nid]
            for k, v in attrs.items():  # enrich existing node, never clobber
                if v not in (None, "", []) and not node["attrs"].get(k):
                    node["attrs"][k] = v
            return nid
        slug = re.sub(r"[^a-z0-9]+", "-", norm_name(label)).strip("-") or "x"
        base = f"{ntype}:{slug}"
        nid, k = base, 1
        while nid in self.nodes:
            k += 1
            nid = f"{base}#{k}"
        node = {
            "id": nid,
            "type": ntype,
            "label": label,
            "roles": [ntype],
            "badges": [],
            "attrs": {k2: v for k2, v in attrs.items() if v not in (None, "", [])},
            "sources": [],
            "merged_from": [],
        }
        abn_n = norm_abn(abn)
        if abn_n:
            node["attrs"]["abn"] = abn_n
        self.nodes[nid] = node
        self._exact[exact_key] = nid
        if abn_n:
            self.abn_index[abn_n].append(nid)
        if ntype in MERGEABLE_TYPES and looks_org(label):
            self.name_index[norm_name(label)].append(nid)
        return nid

    def add_edge(self, src, tgt, rel: str, provenance: str = "register", **attrs):
        if not src or not tgt or src == tgt:
            return
        attrs = {k2: v for k2, v in attrs.items() if v not in (None, "", [], set())}
        self.edges.append({"source": src, "target": tgt, "rel": rel,
                           "provenance": provenance, "attrs": attrs})

    def mark_source(self, nid, source: str):
        node = self.nodes.get(nid)
        if node and source not in node["sources"]:
            node["sources"].append(source)

    # -- cross-register merges ---------------------------------------------------
    def resolve_merges(self):
        alias = {}

        def _pick(ids):
            return min(ids, key=lambda i: (TYPE_PRIORITY.get(self.nodes[i]["type"], 9), i))

        for abn, ids in sorted(self.abn_index.items()):
            live = [i for i in dict.fromkeys(ids) if i in self.nodes and alias.get(i, i) == i]
            if len(live) < 2:
                continue
            primary = _pick(live)
            for other in live:
                if other != primary:
                    alias[other] = primary
                    self._record_merge(primary, other, f"abn:{abn}")

        groups = defaultdict(list)
        for nl, ids in sorted(self.name_index.items()):
            live = [i for i in dict.fromkeys(ids) if alias.get(i, i) == i]
            if len(live) > 1:
                groups[nl] = live
        for nl, ids in sorted(groups.items()):
            primary = _pick(ids)
            for other in ids:
                if other != primary:
                    alias[other] = primary
                    self._record_merge(primary, other, f"name:{nl}")
        return alias

    def _record_merge(self, primary, other, key: str):
        pn, on = self.nodes[primary], self.nodes[other]
        for r in on["roles"]:
            if r not in pn["roles"]:
                pn["roles"].append(r)
        for b in on["badges"]:
            if b not in pn["badges"]:
                pn["badges"].append(b)
        for k, v in on["attrs"].items():
            if v not in (None, "", []) and not pn["attrs"].get(k):
                pn["attrs"][k] = v
        for s in on["sources"]:
            if s not in pn["sources"]:
                pn["sources"].append(s)
        if other not in pn["merged_from"]:
            pn["merged_from"].append(other)
        self.merge_log.append({"primary": primary, "absorbed": other, "join_key": key})

    # -- finalise -----------------------------------------------------------------
    def finalise(self, meta_extra: dict):
        alias = self.resolve_merges()

        def _root(x):  # transitive: A->B (abn round) then B->C (name round) must land on C
            seen = set()
            while x in alias and x not in seen:
                seen.add(x)
                x = alias[x]
            return x

        remapped, seen = [], {}
        for e in self.edges:
            s = _root(e["source"])
            t = _root(e["target"])
            if s == t or s not in self.nodes or t not in self.nodes:
                continue
            key = (s, t, e["rel"])
            if key in seen:
                _merge_edge_attrs(seen[key], e)
            else:
                e2 = dict(e)
                e2["source"], e2["target"] = s, t
                seen[key] = e2
                remapped.append(e2)

        # donor-edge threshold
        kept = []
        for e in remapped:
            if e["rel"] == "donated_to":
                src_node = self.nodes[e["source"]]
                tgt_node = self.nodes[e["target"]]
                registered = any(s in (SOURCE_LOBBYIST, SOURCE_FITS)
                                 for s in src_node["sources"])
                total = float(e["attrs"].get("total", 0) or 0)
                if not (total >= DONOR_EDGE_MIN_TOTAL or registered
                        or tgt_node["type"] == "mp"):
                    continue
            kept.append(e)

        donated_all = [e for e in remapped if e["rel"] == "donated_to"]
        kept_donated = [e for e in kept if e["rel"] == "donated_to"]
        hidden_pairs = len(donated_all) - len(kept_donated)
        hidden_value = (sum(float(e["attrs"].get("total", 0) or 0) for e in donated_all)
                        - sum(float(e["attrs"].get("total", 0) or 0) for e in kept_donated))

        deg = Counter()
        for e in kept:
            deg[e["source"]] += 1
            deg[e["target"]] += 1

        nodes_out = []
        for nid in sorted(self.nodes):
            n = self.nodes[nid]
            if _root(nid) != nid:
                continue  # absorbed node — represented by its primary
            out = {
                "id": n["id"], "type": n["type"], "label": n["label"],
                "roles": sorted(set(n["roles"])),
                "badges": sorted(set(n["badges"])),
                "sources": sorted(n["sources"]),
                "attrs": {k: v for k, v in sorted(n["attrs"].items())
                          if v not in (None, "", [])},
                "degree": deg.get(nid, 0),
            }
            if n["merged_from"]:
                out["merged_from"] = sorted(n["merged_from"])
            if re.search(r"\bunion\b", norm_name(n["label"])) and n["type"] in (
                    "client", "donor", "lobbyist_firm", "fits_registrant"):
                out["badges"] = sorted(set(out["badges"] + ["union"]))
            nodes_out.append(out)

        kept.sort(key=lambda e: (e["source"], e["target"], e["rel"]))
        meta = {
            "schema_version": "0.1",
            "generated": date.today().isoformat(),
            "counts": {
                "nodes": len(nodes_out),
                "edges": len(kept),
                "nodes_by_type": dict(sorted(Counter(n["type"] for n in nodes_out).items())),
                "edges_by_rel": dict(sorted(Counter(e["rel"] for e in kept).items())),
            },
            "tail_hidden": {"donor_pairs_below_threshold": hidden_pairs,
                            "value_hidden_aud": round(hidden_value, 2)},
            "thresholds": {"donor_edge_min_total_aud": DONOR_EDGE_MIN_TOTAL},
            "notes": NON_MERGEABLE_NOTE,
        }
        meta.update(meta_extra)
        return {"meta": meta, "nodes": nodes_out, "edges": kept}


def _merge_edge_attrs(dst: dict, src: dict):
    """Merge a duplicate edge's attrs into the first-seen edge (in place)."""
    da, sa = dst["attrs"], src["attrs"]
    rel = dst["rel"]
    if rel == "donated_to":
        firsts = [x for x in (da.get("first"), sa.get("first")) if x]
        lasts = [x for x in (da.get("last"), sa.get("last")) if x]
        dst["attrs"] = {
            "total": round(float(da.get("total", 0) or 0) + float(sa.get("total", 0) or 0), 2),
            "count": int(da.get("count", 0) or 0) + int(sa.get("count", 0) or 0),
            "first": min(firsts) if firsts else None,
            "last": max(lasts) if lasts else None,
            "fys": sorted(set(da.get("fys", []) + sa.get("fys", []))),
        }
    elif rel == "acts_for":
        types = sorted(set(da.get("activity_types", []) + sa.get("activity_types", [])))
        starts = [x for x in (da.get("act_start"), sa.get("act_start")) if x]
        ends = [x for x in (da.get("act_end"), sa.get("act_end")) if x]
        dst["attrs"] = {
            "activity_types": types,
            "act_start": min(starts) if starts else None,
            "act_end": max(ends) if ends else None,
            "has_parliamentary": bool(da.get("has_parliamentary")) or bool(sa.get("has_parliamentary")),
        }
    else:
        for k, v in sa.items():
            if v not in (None, "", [], set()) and da.get(k) in (None, "", [], set()):
                da[k] = v


# ------------------------------------------------------------- source loaders --


def _header_index(rows, tokens):
    """Find the header row containing any token; return (colmap, header_row_index)."""
    for i, row in enumerate(rows[:15]):
        cells = [norm_name(c) for c in row if c]
        if any(t in c for c in cells for t in tokens):
            hdr = [str(c).strip() if c else "" for c in row]
            return {h.lower(): j for j, h in enumerate(hdr) if h}, i
    raise ValueError("header row not found")


def _cell(row, cm, *names):
    """Exact header match first, then substring (apostrophe-insensitive)."""
    flat = {h.replace("'", ""): v for h, v in ((k, j) for k, j in cm.items())}
    for nm in names:
        nmk = nm.replace("'", "").lower()
        for hk, j in cm.items():
            if hk == nmk and j < len(row):
                return row[j]
        for hk, j in cm.items():
            if nmk in hk.replace("'", "") and j < len(row):
                return row[j]
    return None


def load_lobbyist_register(gb: GraphBuilder) -> dict:
    path = RAW / "lobbyist-register-2026-12-23.xlsx"
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    stats = {"organisations": 0, "lobbyists": 0, "clients": 0,
             "client_orphans": 0, "lobbyist_parent_unmatched": 0}

    # -- Organisations -----------------------------------------------------------
    rows = list(wb["Organisations"].iter_rows(values_only=True))
    cm, _ = _header_index(rows, ["legal name", "trading name"])
    for row in rows:
        legal = _cell(row, cm, "legal name")
        if not legal or str(legal).strip().lower() == "legal name":
            continue
        abn = norm_abn(_cell(row, cm, "abn"))
        nid = gb.add_node("lobbyist_firm", legal, abn=abn,
                          trading_name=_cell(row, cm, "trading name"),
                          registered_on=parse_date(_cell(row, cm, "registered on")),
                          last_updated=parse_date(_cell(row, cm, "last updated")))
        if nid:
            gb.mark_source(nid, SOURCE_LOBBYIST)
            stats["organisations"] += 1

    # -- Lobbyists -----------------------------------------------------------------
    rows = list(wb["Lobbyists"].iter_rows(values_only=True))
    cm, _ = _header_index(rows, ["lobbyist's name", "lobbyists name", "job title"])
    for row in rows:
        name = _cell(row, cm, "lobbyist's name")
        if not name or str(name).strip().lower() == "lobbyist's name":
            continue
        former_gov = str(_cell(row, cm, "former govt") or "").strip().lower() == "yes"
        prev_pos = _cell(row, cm, "previous position")
        cessation = parse_date(_cell(row, cm, "cessation date"))
        job_title = _cell(row, cm, "job title")
        parent_abn = norm_abn(_cell(row, cm, "organisation's abn", "abn"))
        parent_label = _cell(row, cm, "parent organisation")

        nid = gb.add_node("individual_lobbyist", name, job_title=job_title,
                          former_gov=former_gov, previous_position=prev_pos,
                          cessation_date=cessation)
        if not nid:
            continue
        if former_gov:
            gb.nodes[nid]["badges"].append("ex-govt")
        gb.mark_source(nid, SOURCE_LOBBYIST)
        stats["lobbyists"] += 1

        firm_id = _resolve_org(gb, parent_abn, parent_label)
        if firm_id:
            gb.add_edge(nid, firm_id, "employs", job_title=job_title,
                        former_gov=former_gov or None, previous_position=prev_pos,
                        cessation_date=cessation)
        else:
            stats["lobbyist_parent_unmatched"] += 1

    # -- Clients ---------------------------------------------------------------------
    rows = list(wb["Clients"].iter_rows(values_only=True))
    cm, _ = _header_index(rows, ["client's name", "clients name"])
    for row in rows:
        cname = _cell(row, cm, "client's name")
        if not cname or str(cname).strip().lower() == "client's name":
            continue
        cname = str(cname).strip()
        abn = norm_abn(_cell(row, cm, "abn"))
        parent_abn = norm_abn(_cell(row, cm, "organisation's abn", "parent organisation's abn"))
        parent_label = _cell(row, cm, "parent organisation")

        nid = gb.add_node("client", cname, abn=abn)
        if not nid:
            continue
        gb.mark_source(nid, SOURCE_LOBBYIST)
        stats["clients"] += 1

        firm_id = _resolve_org(gb, parent_abn, parent_label)
        if firm_id:
            gb.add_edge(firm_id, nid, "represents")
        else:
            stats["client_orphans"] += 1

    wb.close()
    return stats


def _resolve_org(gb: GraphBuilder, abn, label):
    """Resolve a parent-organisation reference (Lobbyists/Clients sheets) to a firm node."""
    if abn and abn in gb.abn_index:
        ids = [i for i in gb.abn_index[abn] if i in gb.nodes]
        firms = [i for i in ids if gb.nodes[i]["type"] == "lobbyist_firm"]
        return (firms or ids or [None])[0]
    if label:
        nl = norm_name(label)
        if nl in gb.name_index:
            ids = [i for i in gb.name_index[nl] if i in gb.nodes]
            firms = [i for i in ids if gb.nodes[i]["type"] == "lobbyist_firm"]
            if firms:
                return firms[0]
        if looks_org(label):
            return gb.add_node("lobbyist_firm", str(label).strip())
    return None


def _g(row, i):
    return row[i] if i < len(row) else None


def load_fits(gb: GraphBuilder) -> dict:
    path = RAW / "fits-registrants-2026-12-18.xlsx"
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb["Registrants"].iter_rows(values_only=True))
    # Verified layout (30 Dec 2026): row0 group header, row1 field names, data from row2.
    hdr = [str(c).strip() if c else "" for c in rows[1]]
    assert hdr[0] == "Name" and hdr[3] == "ABN" and hdr[6] == "Name", \
        f"FITS layout changed — update column indices: {hdr}"

    stats = {"rows": 0, "registrants": set(), "principals": set(), "countries": set()}
    for r in rows[2:]:
        if not r or not any(r):
            continue
        stats["rows"] += 1
        reg_name, aka, reg_type = _g(r, 0), _g(r, 1), _g(r, 2)
        abn = norm_abn(_g(r, 3))
        fp_name, fp_desc, fp_type = _g(r, 6), _g(r, 7), _g(r, 8)
        fp_start, fp_end = parse_date(_g(r, 9)), parse_date(_g(r, 10))
        countries_raw = str(_g(r, 11) or "")
        act_start, act_end = parse_date(_g(r, 14)), parse_date(_g(r, 15))
        act_type = _g(r, 16)

        reg_id = gb.add_node("fits_registrant", reg_name, abn=abn, aka=aka, reg_type=reg_type)
        if reg_id:
            gb.mark_source(reg_id, SOURCE_FITS)
            stats["registrants"].add(reg_id)

        fp_id = None
        if fp_name and str(fp_name).strip():
            fp_label = re.sub(r"\s*\([^)]*\)\s*$", "", str(fp_name).strip()) or str(fp_name).strip()
            fp_id = gb.add_node("foreign_principal", fp_label,
                                desc=str(fp_desc or "")[:180], fp_type=fp_type,
                                foreign_company_number=_g(r, 4),
                                fp_start=fp_start, fp_end=fp_end)
            if fp_id:
                gb.mark_source(fp_id, SOURCE_FITS)
                stats["principals"].add(fp_id)

        if reg_id and fp_id:
            gb.add_edge(reg_id, fp_id, "acts_for",
                        activity_types=[act_type] if act_type else [],
                        act_start=act_start, act_end=act_end,
                        has_parliamentary=bool(act_type
                                               and "parliamentary" in str(act_type).lower()))

        for c in re.split(r"[;,]", countries_raw):  # NOT 'and' — keeps "Bosnia and Herzegovina" intact
            c = c.strip()
            if not c:
                continue
            cid = gb.add_node("country", c.title())
            if cid:
                gb.mark_source(cid, SOURCE_FITS)
                stats["countries"].add(cid)
                if fp_id:
                    gb.add_edge(fp_id, cid, "principal_in", jurisdiction=True)

    wb.close()
    return {"rows": stats["rows"], "registrants": len(stats["registrants"]),
            "principals": len(stats["principals"]), "countries": len(stats["countries"])}


def load_aec_mlp(gb: GraphBuilder) -> dict:
    """MemberOfParliamentReturns.csv — canonical named-MP list with annual totals."""
    path = RAW / "aec-annual" / "MemberOfParliamentReturns.csv"
    per_mp = {}
    rows_seen = 0
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
        for row in csv.DictReader(fh):
            name = (row.get("Name") or "").strip()
            if not name:
                continue
            rows_seen += 1
            person = clean_person_name(name)
            nk = norm_name(person)
            rt = (row.get("Return Type") or "")
            chamber = "SEN" if "senate" in rt.lower() else "HOR"
            total = parse_money(row.get("Total Donations Received")) or 0.0
            donors = int(parse_money(row.get("Number of Donors")) or 0)
            fy = (row.get("Financial Year") or "").strip()
            rec = per_mp.setdefault(nk, {"label": person, "chamber": chamber, "returns": []})
            rec["returns"].append({"fy": fy, "total": round(total, 2), "donors": donors})

    stats = {"rows": rows_seen, "mps": len(per_mp)}
    for nk in sorted(per_mp):
        rec = per_mp[nk]
        nid = gb.add_node("mp", rec["label"], chamber=rec["chamber"])
        node = gb.nodes[nid]
        node["attrs"]["annual_returns"] = sorted(rec["returns"], key=lambda r: r.get("fy") or "")
        node["attrs"]["total_donations_received"] = round(
            sum(r["total"] for r in rec["returns"]), 2)
        gb.mark_source(nid, SOURCE_AEC_MLP)
    return stats


def load_aec_hor(gb: GraphBuilder) -> dict:
    """Detailed Receipts rows where the recipient is an HOR member —
    the named-politician money tethers (donor -> MP)."""
    path = RAW / "aec-hor-receipts-subset.csv"
    agg = {}
    donor_best = defaultdict(Counter)
    mp_names = {}
    rows_seen = 0
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
        for row in csv.DictReader(fh):
            mp_raw = (row.get("Recipient Name") or "").strip()
            from_raw = (row.get("Received From") or "").strip()
            if not mp_raw or not from_raw:
                continue
            rows_seen += 1
            val = parse_money(row.get("Value")) or 0.0
            fy = (row.get("Financial Year") or "").strip()
            person = clean_person_name(mp_raw)
            np_, nf = norm_name(person), norm_name(from_raw)
            mp_names.setdefault(np_, person)
            donor_best[nf].update([from_raw])
            a = agg.setdefault((np_, nf), {"total": 0.0, "count": 0, "fys": set()})
            a["total"] += val
            a["count"] += 1
            if fy:
                a["fys"].add(fy)

    mp_index = {norm_name(n["label"]): nid for nid, n in gb.nodes.items()
                if n["type"] == "mp"}
    stats = {"rows": rows_seen, "mps": len(mp_names)}
    for (np_, nf), a in agg.items():
        if np_ in mp_index:
            mp_id = mp_index[np_]
        else:
            label = mp_names.get(np_, np_.title())
            mp_id = gb.add_node("mp", label, chamber="HOR")
            mp_index[np_] = mp_id
        donor_label = donor_best[nf].most_common(1)[0][0]
        d_id = gb.add_node("donor", donor_label)
        if not d_id or not mp_id:
            continue
        gb.mark_source(d_id, SOURCE_AEC_HOR)
        gb.add_edge(d_id, mp_id, "donated_to", total=round(a["total"], 2),
                    count=a["count"], fys=sorted(a["fys"]))
    return stats


def load_aec_donations(gb: GraphBuilder) -> dict:
    path = RAW / "aec-annual" / "Donations Made.csv"
    agg = {}
    donor_best = defaultdict(Counter)
    recip_display = {}
    rows_seen = skipped_value = 0
    fys_all = set()
    with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
        for row in csv.DictReader(fh):
            dn = (row.get("Donor Name") or "").strip()
            rn = (row.get("Donation Made To") or "").strip()
            if not dn or not rn:
                continue
            rows_seen += 1
            val = parse_money(row.get("Value"))
            if val is None:
                skipped_value += 1
            fy = (row.get("Financial Year") or "").strip()
            dt = parse_date(row.get("Date"))
            key = (norm_name(dn), norm_name(rn))
            a = agg.setdefault(key, {"total": 0.0, "count": 0, "first": None,
                                     "last": None, "fys": set()})
            donor_best[key[0]].update([dn])
            recip_display.setdefault(key[1], rn)
            if val is not None:
                a["total"] += val
            a["count"] += 1
            if fy:
                fys_all.add(fy)
            if dt:
                if a["first"] is None or dt < a["first"]:
                    a["first"] = dt
                if a["last"] is None or dt > a["last"]:
                    a["last"] = dt

    stats = {"rows": rows_seen, "skipped_values": skipped_value,
             "unique_pairs": len(agg), "fys": sorted(fys_all)}
    # route individual-politician recipients to their real MP node (MLP/HOR load first)
    mp_by_key = {}
    for n in gb.nodes.values():
        if n["type"] == "mp":
            for k in {norm_name(n["label"]), norm_name(clean_person_name(n["label"]))}:
                if k:
                    mp_by_key.setdefault(k, n["id"])
    person_pat = re.compile(r"\b(MP|Senator|MHR)\b|\b(Hon|Mr|Ms|Mrs|Dr)\b")
    rerouted = 0
    for (nd, nr), a in agg.items():
        donor_label = donor_best[nd].most_common(1)[0][0]
        recip_label = recip_display[nr]
        d_id = gb.add_node("donor", donor_label)
        r_id = None
        if person_pat.search(recip_label):
            for k in {norm_name(recip_label), norm_name(clean_person_name(recip_label))}:
                if k and k in mp_by_key:
                    r_id = mp_by_key[k]
                    break
            if r_id:
                rerouted += 1
        if not r_id:
            r_id = gb.add_node("party", recip_label, family=family_of(recip_label))
        if not d_id or not r_id:
            continue
        gb.mark_source(d_id, SOURCE_AEC_DONATIONS)
        gb.mark_source(r_id, SOURCE_AEC_DONATIONS)
        gb.add_edge(d_id, r_id, "donated_to", total=round(a["total"], 2),
                    count=a["count"], first=a["first"], last=a["last"],
                    fys=sorted(a["fys"]))
    stats["mp_reroutes"] = rerouted
    return stats


# ------------------------------------------------------------------------ main --


def main():
    gb = GraphBuilder()

    lr_stats = load_lobbyist_register(gb)
    fits_stats = load_fits(gb)
    mlp_stats = load_aec_mlp(gb)     # before HOR so canonical MP nodes exist
    hor_stats = load_aec_hor(gb)
    don_stats = load_aec_donations(gb)

    meta_extra = {
        "sources": [
            {"id": SOURCE_LOBBYIST, "file": "data/raw/lobbyist-register-2026-12-23.xlsx",
             "snapshot": "2026-12-23", "stats": lr_stats},
            {"id": SOURCE_FITS, "file": "data/raw/fits-registrants-2026-12-18.xlsx",
             "snapshot": "2026-12-18", "stats": fits_stats},
            {"id": SOURCE_AEC_MLP, "file": "data/raw/aec-annual/MemberOfParliamentReturns.csv",
             "retrieved": "2026-12-30", "stats": mlp_stats},
            {"id": SOURCE_AEC_HOR, "file": "data/raw/aec-hor-receipts-subset.csv",
             "retrieved": "2026-12-30", "stats": hor_stats},
            {"id": SOURCE_AEC_DONATIONS, "file": "data/raw/aec-annual/Donations Made.csv",
             "retrieved": "2026-12-30", "stats": don_stats},
        ],
    }
    graph = gb.finalise(meta_extra)

    OUT_GRAPH.write_text(json.dumps(graph, indent=1, sort_keys=True, ensure_ascii=False) + "\n",
                         encoding="utf-8")
    merges_out = {
        "merges": sorted(gb.merge_log, key=lambda m: (m["primary"], m["absorbed"])),
        "stats": {"total_merges": len(gb.merge_log),
                  "abn_joins": sum(1 for m in gb.merge_log if m["join_key"].startswith("abn:")),
                  "name_joins": sum(1 for m in gb.merge_log if m["join_key"].startswith("name:"))},
    }
    OUT_MERGES.write_text(json.dumps(merges_out, indent=1, sort_keys=True) + "\n",
                          encoding="utf-8")

    c = graph["meta"]["counts"]
    print(f"nodes: {c['nodes']:,}   edges: {c['edges']:,}")
    print("by type:", json.dumps(c["nodes_by_type"]))
    print("by rel :", json.dumps(c["edges_by_rel"]))
    print("merges :", json.dumps(merges_out["stats"]))
    print("tail   :", json.dumps(graph["meta"]["tail_hidden"]))
    print(f"wrote {OUT_GRAPH} ({OUT_GRAPH.stat().st_size:,} bytes)")
    print(f"wrote {OUT_MERGES}")


if __name__ == "__main__":
    main()