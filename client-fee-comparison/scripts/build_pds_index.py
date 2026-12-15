#!/usr/bin/env python3
"""Index the Superfund PDS folder so the skill can find a fund's fee card fast.

Usage:
    python build_pds_index.py "<path to the Superfund PDS folder>"

Source (Brightday SharePoint / OneDrive):
    Admin ( Do Not Touch ) / Superfund PDS
    (URL: https://<tenant>.sharepoint.com/sites/<site> →
     Shared Documents/Admin ( Do Not Touch )/Superfund PDS)

The folder holds the current PDS / fee-card PDFs for super & pension products,
laid out as `<Industry|Retail> Funds/<Fund>/<product>.pdf`. This script writes a
lightweight index (`data/superfund_pds_index.json`) mapping each fund to its
PDF(s) and to the matching platform_fees.json / features-bank product key. The
index is committed to the repo so Brightly resolves a fund's fee card instantly
without scanning SharePoint each run — the PDFs stay in OneDrive. Refresh the
index whenever the folder changes.
"""
import json
import re
import sys
from pathlib import Path

# Fund-folder name -> product key used in platform_fees.json / platform_features.json.
# None means the fund isn't modelled yet (add it when first needed).
KEY_HINT = {
    "australian retirement trust": "art_super_savings",
    "australiansuper": "australiansuper_accum",
    "aware super": "aware_super_accum",
    "cbus": "cbus_accum",
    "caresuper": "caresuper_accum",
    "hesta super": "hesta_accum",
    "hostplus": "hostplus_accum",
    "unisuper": "unisuper_accum",
    "mediasuper": "mediasuper_accum",
    "qsuper": "qsuper_accum",
    "amp mynorth": "amp_mynorth_super",
    "cfs": "cfs_edge_super",           # also CFS FirstChoice — see files
    "hub24": "hub24_super_choice",
    "mlc super": "mlc_super_accum",
    "netwealth": "netwealth_super_plus",
    "vanguard super": "vanguard_super_accum",
    "bt": "bt_panorama_full",
    "rest super": "rest_super_accum",
    "dash": "dash_super_simplifier",
    "amp super": "amp_super_fund",
    "acclaim weath": "acclaim_super",
    "macquarie super consolidator ii": "macquarie_consolidator2_super",
}


ARCHIVE_DIRS = {"archive", "archived", "old", "superseded"}
_MONTHS = {m: i for i, m in enumerate(
    ["january", "february", "march", "april", "may", "june", "july", "august",
     "september", "october", "november", "december"], 1)}


def pds_date(filename):
    """The PDS issue date from its filename, as "YYYY-MM-DD", or None.

    Brightday names PDS files with the issue date first ("20261001-Super Simplifier
    Product Disclosure Statement (PDS).pdf"); "2026-10-01 …" and "… 1 October 2026 …"
    are understood too."""
    name = Path(filename).name
    m = re.match(r"(20\d{2})-?([01]\d)-?([0-3]\d)\b", name)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.search(r"\b([0-3]?\d)\s+(" + "|".join(_MONTHS) + r")\s+(20\d{2})\b", name, re.I)
    if m:
        return f"{m.group(3)}-{_MONTHS[m.group(2).lower()]:02d}-{int(m.group(1)):02d}"
    return None


def _is_archived(rel):
    return any(p.lower() in ARCHIVE_DIRS for p in rel.split("/")[:-1])


def build(folder, out_path):
    """Index every fund's PDS files, newest first, ignoring Archive/ (Old/, Superseded/)
    subfolders. Each fund records its `latest_pds` + `latest_pds_date` — the PDS to read
    fees from. A superseded PDS left beside the new one (not yet archived) is still
    listed, but after it; `undated_pds` flags files whose date the name doesn't show,
    so the newest version must be checked by opening them."""
    folder = Path(folder)
    pdfs = sorted(folder.rglob("*.pdf"))
    if not pdfs:
        sys.exit(f"No PDFs found under {folder}")
    funds = {}
    archived = 0
    for pdf in pdfs:
        rel = pdf.relative_to(folder).as_posix()
        if _is_archived(rel):
            archived += 1
            continue
        parts = rel.split("/")
        category = parts[0].replace(" Funds", "") if len(parts) >= 2 else "Uncategorised"
        fund = parts[1] if len(parts) >= 3 else (parts[0] if len(parts) == 2 else "?")
        entry = funds.setdefault(fund, {
            "category": category,
            "product_key_hint": KEY_HINT.get(fund.lower()),
            "pds_files": [],
        })
        entry["pds_files"].append(rel)
    for entry in funds.values():
        # Newest dated file first; undated files after the dated ones.
        dated =sorted((f for f in entry["pds_files"] if pds_date(f)), key=pds_date, reverse=True)
        undated = [f for f in entry["pds_files"] if not pds_date(f)]
        entry["pds_files"] = dated + undated
        entry["latest_pds"] = dated[0] if dated else None
        entry["latest_pds_date"] = pds_date(dated[0]) if dated else None
        if undated:
            entry["undated_pds"] = True
    data = {
        "_source": "SharePoint: Admin ( Do Not Touch )/Superfund PDS",
        "_note": ("Fee-card / PDS index for super & pension products. The skill reads a fund's "
                  "'Fees and costs' section from its LATEST PDS (`latest_pds`, newest issue date "
                  "from the filename's YYYYMMDD prefix; Archive/ subfolders are ignored) to add or "
                  "verify its entry in platform_fees.json. `product_key_hint` links to the modelled "
                  "product key (null = not modelled yet). calc_fees.py warns when a product's "
                  "`as_at` is older than `latest_pds_date`. Refresh with build_pds_index.py."),
        "folder_relative": "Admin ( Do Not Touch )/Superfund PDS",
        "fund_count": len(funds),
        "pdf_count": len(pdfs) - archived,
        "archived_pdf_count": archived,
        "funds": dict(sorted(funds.items())),
    }
    Path(out_path).write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    modelled = sum(1 for f in funds.values() if f["product_key_hint"])
    print(f"Wrote {out_path}: {len(funds)} funds, {len(pdfs)} PDFs "
          f"({modelled} linked to a product key, {len(funds)-modelled} not modelled yet)")


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from mstar_location import find_superfund_pds_folder
    found = find_superfund_pds_folder()
    default = str(found) if found else str(Path.home() / "Library/CloudStorage/OneDrive-brightday"
                                           / "Brightday Australia - Admin ( Do Not Touch )"
                                           / "Superfund PDS")
    src = sys.argv[1] if len(sys.argv) > 1 else default
    out = Path(__file__).resolve().parent.parent / "data" / "superfund_pds_index.json"
    build(src, out)
