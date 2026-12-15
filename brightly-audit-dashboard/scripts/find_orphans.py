#!/usr/bin/env python3
"""
One-off scan for ORPHANED run logs.

The pre-guard `client-fee-comparison` bug passed a literal "[ClientFolder]" to
`changelog.py --client-folder`, which silently created a
`[ClientFolder]/Brightly/changelog.json` under whatever directory the skill was
running in — real run history stranded where no client, and no aggregator, will
ever find it. The guard now added to `changelog.py` stops NEW junk, but any log
already written this way still sits out there. This script finds it.

It walks a bounded set of search roots for every `Brightly/changelog.json` and
flags the ones that are NOT a legitimate per-client log, i.e. whose client folder
is not an immediate child of a known client root (Current Clients / New Business
Clients). It classifies:

  - placeholder-junk : some path component is literally a placeholder
                       ("[ClientFolder]", "<client_folder_root>", …) — definite junk.
  - orphan           : a Brightly/changelog.json somewhere it should not be
                       (e.g. a library root, a skill workspace, the home dir).

For each hit it reports where it physically is, how many entries it holds, which
skills and triggers appear inside, and the latest timestamp — so you can see what
history is stranded and which client it should have belonged to, then move it by
hand into the right client folder (this script never moves or deletes anything).

Usage:
    python3 find_orphans.py \
        --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" \
        [--search-root "<extra dir to walk>" ...] \
        [--max-depth 7] [--out docs/orphans.json]

If no search roots are given it walks the OneDrive base and the OpenClaw skills
workspace (`~/.openclaw/workspace/skills`) — the two places the junk is most
likely to have landed.
"""
import argparse
import datetime
import json
import os
import sys

PLACEHOLDER_CHARS = set("[]<>")
CLIENT_TIERS = {"Current Clients", "New Business Clients"}
# Directories never worth walking into (huge, or definitely not client data).
SKIP_DIRS = {".git", "node_modules", "__pycache__", ".venv", "venv",
             "Caches", ".Trash", ".cache", "site-packages"}


def _default_onedrive_base():
    home = os.path.expanduser("~")
    for c in (os.path.join(home, "Library", "CloudStorage", "OneDrive-brightday"),
              os.path.join(home, "OneDrive-brightday"),
              os.path.join(home, "OneDrive")):
        if os.path.isdir(c):
            return c
    return None


def _legit_roots(onedrive_root, client_roots):
    """Absolute paths of the folders whose immediate children are real client
    folders (the two tiers under the client library, plus any explicit --client-root)."""
    roots = set()
    bases = []
    if onedrive_root:
        bases = [
            os.path.join(onedrive_root, "Brightday Australia - Client Folders"),
            os.path.join(onedrive_root, "Brightday Australia - Documents", "Client Folders"),
        ]
    for b in bases:
        for tier in CLIENT_TIERS:
            p = os.path.join(b, tier)
            if os.path.isdir(p):
                roots.add(os.path.abspath(p))
    for cr in client_roots or []:
        roots.add(os.path.abspath(cr))
    return roots


def _walk_bounded(root, max_depth):
    """os.walk, pruned to max_depth levels below root and skipping SKIP_DIRS."""
    root = os.path.abspath(root)
    base_depth = root.rstrip(os.sep).count(os.sep)
    for dirpath, dirnames, filenames in os.walk(root):
        depth = dirpath.rstrip(os.sep).count(os.sep) - base_depth
        if depth >= max_depth:
            dirnames[:] = []
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        yield dirpath, dirnames, filenames


def _summarise_log(path):
    """Safely read a changelog.json and return a compact summary of what it holds."""
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        entries = data.get("entries", []) if isinstance(data, dict) else []
    except (OSError, ValueError):
        return {"readable": False, "entries": 0, "skills": [], "triggers": [], "last": None}
    skills, triggers, last = set(), [], None
    for e in entries:
        skills.add(e.get("skill", "?"))
        t = e.get("trigger", "")
        if t and t not in triggers:
            triggers.append(t)
        ts = e.get("timestamp", "")
        if ts and (last is None or ts > last):
            last = ts
    return {"readable": True, "entries": len(entries), "skills": sorted(skills),
            "triggers": triggers[:5], "last": last}


def scan(search_roots, legit_roots, max_depth):
    hits = []
    seen = set()
    for sroot in search_roots:
        if not os.path.isdir(sroot):
            continue
        for dirpath, dirnames, filenames in _walk_bounded(sroot, max_depth):
            if os.path.basename(dirpath) != "Brightly":
                continue
            log = os.path.join(dirpath, "changelog.json")
            if not os.path.isfile(log):
                continue
            log_abs = os.path.abspath(log)
            if log_abs in seen:
                continue
            seen.add(log_abs)

            client_folder = os.path.dirname(dirpath)          # parent of "Brightly"
            parent_of_client = os.path.abspath(os.path.dirname(client_folder))
            is_legit = parent_of_client in legit_roots
            if is_legit:
                continue  # a normal per-client log — not our concern

            has_placeholder = bool(PLACEHOLDER_CHARS & set(log_abs))
            hits.append({
                "path": log_abs,
                "client_folder": os.path.abspath(client_folder),
                "kind": "placeholder-junk" if has_placeholder else "orphan",
                **_summarise_log(log_abs),
            })
    # placeholder-junk first, then by entry count desc
    hits.sort(key=lambda h: (0 if h["kind"] == "placeholder-junk" else 1, -h["entries"]))
    return hits


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--onedrive-root", help="OneDrive base (for locating legit client roots).")
    ap.add_argument("--client-root", action="append",
                    help="Explicit legitimate client root(s). Repeatable.")
    ap.add_argument("--search-root", action="append",
                    help="Directory to walk for stray logs. Repeatable. "
                         "Defaults to the OneDrive base + ~/.openclaw/workspace/skills.")
    ap.add_argument("--max-depth", type=int, default=7,
                    help="Max directory depth to walk below each search root (default 7).")
    ap.add_argument("--out", help="Optional JSON report path.")
    args = ap.parse_args()

    onedrive = args.onedrive_root or _default_onedrive_base()
    legit = _legit_roots(onedrive, args.client_root)

    search_roots = list(args.search_root or [])
    if not search_roots:
        if onedrive:
            search_roots.append(onedrive)
        skills_ws = os.path.expanduser("~/.openclaw/workspace/skills")
        if os.path.isdir(skills_ws):
            search_roots.append(skills_ws)
    if not search_roots:
        sys.exit("No search roots to scan. Pass --onedrive-root or --search-root.")

    hits = scan(search_roots, legit, args.max_depth)

    # Report.
    print(f"Orphaned-log scan - {datetime.datetime.now().astimezone().isoformat(timespec='seconds')}")
    print(f"  search roots : {len(search_roots)}  (depth <= {args.max_depth})")
    print(f"  legit roots  : {len(legit)} recognised client root(s)")
    if not hits:
        print("  result       : clean — no stray Brightly/changelog.json outside the client roots.")
    else:
        print(f"  result       : {len(hits)} stray log(s) found\n")
        for h in hits:
            tag = "JUNK " if h["kind"] == "placeholder-junk" else "ORPHAN"
            print(f"  [{tag}] {h['path']}")
            if h["readable"]:
                print(f"           {h['entries']} entr{'y' if h['entries']==1 else 'ies'}"
                      f" - skills: {', '.join(h['skills']) or '-'}"
                      f" - last: {h['last'] or '-'}")
                for t in h["triggers"]:
                    print(f"           - {t}")
            else:
                print("           (unreadable / malformed)")
            print("           -> move this file into the correct client's Brightly/ folder by hand, "
                  "then delete the stray directory. This script never moves or deletes anything.")
            print()

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump({"generated": datetime.datetime.now().astimezone().isoformat(timespec="seconds"),
                       "search_roots": [os.path.abspath(s) for s in search_roots],
                       "legit_roots": sorted(legit), "hits": hits}, f, indent=2, ensure_ascii=False)
        print(f"  JSON report  : {args.out}")

    # Exit non-zero if junk found, so it's usable in a check.
    sys.exit(1 if hits else 0)


if __name__ == "__main__":
    main()
