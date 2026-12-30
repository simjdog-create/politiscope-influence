#!/usr/bin/env python3
"""Render viz/template.html + data/influence-graph.json -> index.html (self-contained).

The output is a single portable HTML file: graph JSON embedded inline, no external
assets, works from file:// or any static host (GitHub Pages serves it as the site root).

Run:  /usr/bin/python3 scripts/build_map.py
"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main():
    tpl = (ROOT / "viz" / "template.html").read_text(encoding="utf-8")
    data = json.loads((ROOT / "data" / "influence-graph.json").read_text(encoding="utf-8"))
    # Validate the round-trip the browser will do, then embed.
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    assert json.loads(payload)["meta"]["counts"] == data["meta"]["counts"]
    html = tpl.replace("__GRAPH_JSON__", payload.replace("</", "<\\/"))
    out = ROOT / "index.html"
    out.write_text(html, encoding="utf-8")
    c = data["meta"]["counts"]
    print(f"wrote {out} ({len(html):,} bytes) — {c['nodes']:,} nodes, {c['edges']:,} edges")


if __name__ == "__main__":
    main()