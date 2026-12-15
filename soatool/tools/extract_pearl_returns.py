#!/usr/bin/env python3
"""
Harvest each Pearl model's 5-Year Model Return and MDA management fee from the Pearl
Factsheets into pearl_returns.json, keyed by client-facing "Platform|Model". The SOA's
recommended-performance figure is the factsheet's gross 5-year return MINUS the MDA
management fee (factsheet returns are stated before management fees), displayed
"gross% - fee%".

2026-12-14: the 30 Nov 2026 sheets add Pearl Plus High Conviction and Pearl Plus Growth Ethical. "Growth Ethical" is
its own key (it used to fall through to "Growth" and would have overwritten Pearl Plus|Growth), the fact sheet date in
the file name ("[30 Nov 2026] ...") is kept as "as_at", and the output is written next to soatool.py, where soatool
reads it (it was written into tools/).
"""
import os, re, json, glob, sys
from pypdf import PdfReader

FS = ("C:/Users/<you>/brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/"
      "Templates/Pearl Factsheets")
OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "pearl_returns.json")
MODELS = ["High Conviction", "High Growth", "Growth Ethical", "Growth", "Balanced", "Moderate", "Conservative"]
MONTHS = {m[:3].lower(): i for i, m in enumerate(["January", "February", "March", "April", "May", "June", "July", "August",
                                                  "September", "October", "November", "December"], start=1)}


def as_at(name):
    """'[30 Nov 2026] Pearl ...' or '[31 July 2026] Pearl ...' -> '2026-11-30' (None if the name has no date)."""
    m = re.match(r"\[(\d{1,2}) ([A-Za-z]+) (\d{4})\]", name)
    if not m or m.group(2)[:3].lower() not in MONTHS:
        return None
    return f"{m.group(3)}-{MONTHS[m.group(2)[:3].lower()]:02d}-{int(m.group(1)):02d}"

def platform_from_name(n):
    """Lower-case file name -> platform. Current names ("Pearl Lite ...", "Pearl X ...") and the old
    "Pearl X (SAA)" / "Pearl X (DAA)" names (before 14 Dec 2026) are both read."""
    if "pearl plus" in n:                     return "Pearl Plus"
    if "pearl lite" in n or "(saa)" in n:     return "Pearl Lite"
    if "pearl x" in n:                        return "Pearl X"
    return None

def main():
    lib = {}
    fs = sys.argv[1] if len(sys.argv) > 1 else FS
    for f in sorted(glob.glob(os.path.join(fs, "*Factsheet*.pdf"))):
        nl = os.path.basename(f).lower()
        if "esg" in nl:   # skip ESG variants for now (not in the master matrix)
            continue
        plat = platform_from_name(nl)
        model = next((m for m in MODELS if m.lower() in nl), None)
        if not plat or not model:
            continue
        try:
            txt = re.sub(r"\s+", " ", " ".join((p.extract_text() or "") for p in PdfReader(f).pages))
        except Exception as e:
            print("skip", os.path.basename(f), e); continue
        ret = re.search(r"5\s*Years?\s+(\d+\.\d+)%", txt)
        fee = re.search(r"Mgt Fee\s+(\d+\.\d+)%", txt)
        if not ret:
            print("no 5yr return in", os.path.basename(f)); continue
        key = f"{plat}|{model}"
        if key in lib:
            sys.exit(f"two fact sheets for {key}: move the older one to Archive/ first")
        lib[key] = {"return_5yr": float(ret.group(1)),
                    "mgt_fee": float(fee.group(1)) if fee else None,
                    "as_at": as_at(os.path.basename(f))}
        print(f"{key:26} 5yr={lib[key]['return_5yr']}%  mgt={lib[key]['mgt_fee']}%")
    lib = dict(sorted(lib.items()))
    with open(OUT, "w", encoding="utf-8") as fh:
        json.dump(lib, fh, indent=2)
        fh.write("\n")
    print(f"\nWROTE {OUT} ({len(lib)} models)")

if __name__ == "__main__":
    main()
