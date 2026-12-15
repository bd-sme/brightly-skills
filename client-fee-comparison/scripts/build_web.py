#!/usr/bin/env python3
"""Build the standalone web UI (index.html) from the template + data files.

Usage: python build_web.py [output_path]

Produces a single self-contained HTML file (fee data embedded) suitable for
GitHub Pages or any static host. Rerun after updating the data files.
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main():
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "web" / "index.html"
    platforms = json.loads((ROOT / "data" / "platform_fees.json").read_text())
    curated = json.loads((ROOT / "data" / "investment_fees.json").read_text())
    sys.path.insert(0, str(ROOT / "scripts"))
    from mstar_location import find_mstar_file
    mstar_path = find_mstar_file()
    mstar = json.loads(mstar_path.read_text(encoding="utf-8")) if mstar_path else {"holdings": {}, "_as_at": "n/a"}

    html = (ROOT / "scripts" / "web_template.html").read_text()
    html = html.replace("__PLATFORMS__", json.dumps(platforms["products"], separators=(",", ":")))
    html = html.replace("__CURATED__", json.dumps(curated["holdings"], separators=(",", ":")))
    html = html.replace("__MSTAR__", json.dumps(mstar["holdings"], separators=(",", ":")))
    html = html.replace("__PLATFORM_ASAT__", "2025, indicative")
    html = html.replace("__MSTAR_ASAT__", mstar.get("_as_at", "n/a"))

    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html)
    print(f"Wrote {out} ({out.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    main()
