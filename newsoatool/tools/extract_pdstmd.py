#!/usr/bin/env python3
"""
Harvest each platform x model PDS and TMD reference table from the 12 finalised
templates into a library keyed by "Platform|Model", so soatool can inject the correct
pair at {{ModelPDSTable}} / {{ModelTMDTable}}.

Hyperlinks are FLATTENED to plain text: the tables carry r:id hyperlink refs that would
dangle if spliced into another document, but the URL is the visible display text, so
unwrapping keeps the URL readable (just not clickable) and makes each table self-contained.
"""
import os, re, json, zipfile
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def q(t): return f"{{{W}}}{t}"
SRC = os.path.join(os.path.dirname(__file__), "..", "source_templates")
OUT_JSON = os.path.join(os.path.dirname(__file__), "pdstmd_library.json")

MODELS = ["High Conviction", "High Growth", "Growth", "Balanced"]  # longest-first match

def parse_platform_model(fn):
    plat = ("Pearl Lite" if "Lite" in fn else "Pearl Plus" if "Plus" in fn
            else "Pearl X" if "Pearl X" in fn else None)
    model = next((m for m in MODELS if m in fn), None)
    return plat, model

def flatten_hyperlinks(tbl):
    """Replace each <w:hyperlink> with its child runs (unwrap), removing r:id refs."""
    for hl in list(tbl.iter(q("hyperlink"))):
        parent = hl.getparent()
        idx = list(parent).index(hl)
        for j, child in enumerate(list(hl)):
            parent.insert(idx + j, child)
        parent.remove(hl)
    return tbl

def normalise_titles(tbl, plat):
    """Name the product only as Pearl Lite / Pearl X / Pearl Plus (Brightday, 2026-11-06).
    The source templates' titles say e.g. "PEARL X (DAA) High Growth ..." or "Pearl X
    (SAA) Balanced ..." (DASH / fact-sheet labels), and one Pearl Lite template's PDS title
    named Pearl X (DAA). Rebuild each title from the template's own platform; the text is
    split across runs, so it goes into the first run and the rest are emptied."""
    rx = re.compile(r"^\s*pearl\s+(?:x|lite|plus)\s*(?:\((?:SAA|DAA)\))?\s*(.*Super Investments.*)$",
                    re.I | re.S)
    for p in tbl.iter(q("p")):
        ts = list(p.iter(q("t")))
        m = rx.match("".join(x.text or "" for x in ts))
        if not m:
            continue
        ts[0].text = f"{plat} {m.group(1).strip()}"
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for x in ts[1:]:
            x.text = ""
    return tbl

def find_tables(root):
    pds = tmd = None
    for tbl in root.iter(q("tbl")):
        txt = "".join(x.text or "" for x in tbl.iter(q("t")))
        if "Super Investments" not in txt:
            continue
        if pds is None and "Product Disclosure Statement (PDS)" in txt:
            pds = tbl
        elif tmd is None and "Target Market Determination (TMD)" in txt:
            tmd = tbl
    return pds, tmd

def main():
    lib = {}
    for fn in sorted(os.listdir(SRC)):
        if not fn.endswith(".docx") or "Template" not in fn:
            continue
        plat, model = parse_platform_model(fn)
        if not plat or not model:
            continue
        with zipfile.ZipFile(os.path.join(SRC, fn)) as z:
            root = etree.fromstring(z.read("word/document.xml"))
        pds, tmd = find_tables(root)
        key = f"{plat}|{model}"
        entry = {}
        if pds is not None:
            entry["pds"] = etree.tostring(normalise_titles(flatten_hyperlinks(pds), plat)).decode()
        if tmd is not None:
            entry["tmd"] = etree.tostring(normalise_titles(flatten_hyperlinks(tmd), plat)).decode()
        lib[key] = entry
        print(f"{key:26} PDS={'Y' if 'pds' in entry else '-'} TMD={'Y' if 'tmd' in entry else '-'}  ({fn[:40]})")
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(lib, f)
    print(f"\nWROTE {OUT_JSON}  ({len(lib)} platform|model entries)")

if __name__ == "__main__":
    main()
