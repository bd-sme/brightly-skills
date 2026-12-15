"""Find Brightday's shared fee sources: the Superfund PDS folder and the Morningstar fee file.

Both live in SharePoint at `Admin ( Do Not Touch )/Superfund PDS`, synced by OneDrive.
The Morningstar file is built from Brightday's licensed Morningstar exports, so it is
NOT in the public copy of this repo and must never be committed to one.

Superfund PDS folder lookup (find_superfund_pds_folder):
  1. BRIGHTLY_SUPERFUND_PDS env var.
  2. Wherever OneDrive synced it: under the home folder (Windows) or
     ~/Library/CloudStorage (macOS), either inside the "Brightday Australia - Documents"
     library or as a synced "... Admin ( Do Not Touch )" shortcut.

Morningstar file lookup (find_mstar_file):
  1. BRIGHTLY_MSTAR_FEES env var: the file itself, or a folder holding it.
  2. This skill's own data/morningstar_fees.json (private repos ship it).
  3. The Superfund PDS folder: the newest morningstar_fees*.json there.

Each returns a Path, or None when nothing is reachable (the calculator then needs the
ICR from the PDS for any holding not in data/investment_fees.json).
"""
import os
from pathlib import Path

NAME = "morningstar_fees.json"
ADMIN = "Admin ( Do Not Touch )"
PDS_DIR = "Superfund PDS"
_LIBRARY = "Brightday Australia - Documents"


def _roots():
    home = Path.home()
    return [r for r in (home, home / "Library" / "CloudStorage") if r.is_dir()]


def _pds_candidates():
    env = os.environ.get("BRIGHTLY_SUPERFUND_PDS", "").strip()
    if env:
        yield Path(env).expanduser()
    for root in _roots():
        for pattern in (f"{_LIBRARY}/{ADMIN}/{PDS_DIR}", f"*/{_LIBRARY}/{ADMIN}/{PDS_DIR}",
                        f"*/*/{_LIBRARY}/{ADMIN}/{PDS_DIR}", f"*/*{ADMIN}/{PDS_DIR}"):
            yield from sorted(root.glob(pattern))


def find_superfund_pds_folder():
    for p in _pds_candidates():
        try:
            if p.is_dir():
                return p
        except OSError:
            continue
    return None


def _mstar_candidates():
    env = os.environ.get("BRIGHTLY_MSTAR_FEES", "").strip()
    if env:
        p = Path(env).expanduser()
        yield p / NAME if p.is_dir() else p
    yield Path(__file__).resolve().parent.parent / "data" / NAME
    pds = find_superfund_pds_folder()
    if pds:
        # dated copies (morningstar_fees_2026-09-17.json) sort after the undated name
        yield from sorted(pds.glob("morningstar_fees*.json"), reverse=True)


def find_mstar_file():
    for p in _mstar_candidates():
        try:
            if p.is_file():
                return p
        except OSError:
            continue
    return None
