"""Find data/morningstar_fees.json.

The Morningstar fee file is built from Brightday's licensed Morningstar exports, so
it is NOT in the public copy of this repo. Lookup order:

  1. BRIGHTLY_MSTAR_FEES env var: the file itself, or a folder holding it.
  2. This skill's own data/ folder (private repos and the SharePoint backup ship it).
  3. The paraplanners' synced SharePoint folder
     "Admin ( Do Not Touch )/Brightly Skills - Claude Backup", wherever OneDrive
     mounted it (Windows: under the home folder; macOS: ~/Library/CloudStorage).

Returns a Path, or None when no copy is reachable (the calculator then needs the
ICR from the PDS for any holding not in data/investment_fees.json).
"""
import os
from pathlib import Path

NAME = "morningstar_fees.json"
_IN_BACKUP = Path("Admin ( Do Not Touch )", "Brightly Skills - Claude Backup",
                  "client-fee-comparison", "data", NAME)
_LIBRARY = "Brightday Australia - Documents"


def _candidates():
    env = os.environ.get("BRIGHTLY_MSTAR_FEES", "").strip()
    if env:
        p = Path(env).expanduser()
        yield p / NAME if p.is_dir() else p
    yield Path(__file__).resolve().parent.parent / "data" / NAME
    home = Path.home()
    roots = [home, home / "Library" / "CloudStorage"]
    for root in roots:
        if not root.is_dir():
            continue
        # <root>/<sync folder>/Brightday Australia - Documents/Admin ...  (and one level deeper)
        for pattern in (f"*/{_LIBRARY}", f"*/*/{_LIBRARY}", _LIBRARY):
            for lib in sorted(root.glob(pattern)):
                yield lib / _IN_BACKUP
        # a shortcut that syncs the Admin folder on its own
        for lib in sorted(root.glob("*/*Admin ( Do Not Touch )*")):
            yield lib / _IN_BACKUP.relative_to("Admin ( Do Not Touch )")


def find_mstar_file():
    for p in _candidates():
        try:
            if p.is_file():
                return p
        except OSError:
            continue
    return None
