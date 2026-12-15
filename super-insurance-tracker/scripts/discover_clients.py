#!/usr/bin/env python3
"""
discover_clients.py -- locate client folders under "Current Clients" and
classify each client's source documents for the Super & Insurance tracker.

The tracker is a book-wide compilation (one row per client), but it can also be
run for a single client, one adviser, or an explicit list. This script only
*finds and categorises* the files; extraction happens in extract_client_docs.py
and the agent does the reading/reasoning.

Usage:
  # whole book
  python discover_clients.py --root "<.../Current Clients>" --out /tmp/manifest.json
  # a single client (case-insensitive partial match on folder name)
  python discover_clients.py --root "<...>" --client "Client One"
  # one adviser's clients (matched from each client's docs during extraction,
  #   so at discover time --adviser just tags the run; filtering by adviser is
  #   applied after extraction unless folders are already adviser-split)
  # an explicit list
  python discover_clients.py --root "<...>" --list "Client One,Client Two"

Output (JSON): { root, scope, count, clients: [ {name, folder, docs:{...}} ] }
where docs categorises the best candidate per type plus alternatives:
  soa_draft, soa_signed, kyc, fact_find, ofa, app_form, insurance, consent
Each entry is a list of paths, best candidate first.
"""
import argparse, json, os, re, sys

# --- classification -------------------------------------------------------

# (category, [regex patterns tested against the file's basename, case-insens.])
RULES = [
    ("kyc",        [r"\bkyc\b.*file\s*note", r"\bkyc\b"]),
    ("fact_find",  [r"fact\s*fin(d|der)", r"master\s*fact"]),
    ("ofa",        [r"\bofa\b", r"ongoing\s*fee\s*arrangement"]),
    ("app_form",   [r"dash.*app", r"app\s*form", r"application\s*form", r"\bapp\b.*form"]),
    ("consent",    [r"consent"]),
    ("insurance",  [r"insurance[-_ ]?summary", r"insurance\s*needs", r"needs[-_ ]?analysis",
                    r"pre[-_ ]?assessment", r"insurance\s*pre", r"omnilife", r"quote"]),
    # SOA rules are handled specially below so we can split draft vs signed.
]

SOA_PAT = re.compile(r"(statement\s*of\s*advice|\bsoa\b)", re.I)
SIGNED_PAT = re.compile(r"sign|final|executed|complete", re.I)
DRAFT_PAT = re.compile(r"draft", re.I)
ARCHIVE_PAT = re.compile(r"archive|old|superseded|backup", re.I)
DOC_EXT = (".docx", ".doc", ".pdf")
FF_EXT = (".xlsx", ".xlsm", ".xls")


def rank_key(path):
    """Sort key: prefer non-archive, editable formats, then most recent."""
    base = os.path.basename(path).lower()
    ext = os.path.splitext(base)[1]
    in_archive = 1 if ARCHIVE_PAT.search(path) else 0
    ext_rank = {".docx": 0, ".doc": 2, ".pdf": 1, ".xlsx": 0, ".xlsm": 1, ".xls": 2}.get(ext, 3)
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        mtime = 0
    # lower is better; negate mtime so newer wins
    return (in_archive, ext_rank, -mtime)


def classify_client(folder):
    docs = {k: [] for k, _ in RULES}
    docs["soa_draft"] = []
    docs["soa_signed"] = []
    for dirpath, _dirs, files in os.walk(folder):
        for fn in files:
            if fn.startswith("~$") or fn.startswith("."):
                continue
            low = fn.lower()
            path = os.path.join(dirpath, fn)
            ext = os.path.splitext(low)[1]

            # SOA (needs draft/signed split; docx/pdf only)
            if SOA_PAT.search(low) and ext in DOC_EXT:
                # "OSA" (Ongoing Service Agreement) is NOT a Statement of Advice
                if re.search(r"\bosa\b", low):
                    pass
                elif DRAFT_PAT.search(low) or "soa draft" in dirpath.lower():
                    docs["soa_draft"].append(path)
                elif SIGNED_PAT.search(low):
                    docs["soa_signed"].append(path)
                else:
                    # ambiguous SOA -> treat as draft candidate, also note as signed-ish
                    docs["soa_draft"].append(path)
                continue

            # fact finder (spreadsheet)
            if ext in FF_EXT and re.search(r"fact\s*fin", low):
                docs["fact_find"].append(path)
                continue

            # everything else by keyword
            for cat, pats in RULES:
                if cat == "fact_find" and ext not in FF_EXT:
                    # allow KYC/OFA etc as docs; fact_find must be a spreadsheet
                    if cat == "fact_find":
                        continue
                if any(re.search(p, low) for p in pats):
                    docs[cat].append(path)
                    break

    for k in docs:
        docs[k] = sorted(set(docs[k]), key=rank_key)
    return docs


def list_client_folders(root):
    return sorted(
        (e.name, e.path) for e in os.scandir(root)
        if e.is_dir() and not e.name.startswith((".", "_", "~"))
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", required=True, help="Path to the 'Current Clients' folder")
    ap.add_argument("--client", help="Single client (partial, case-insensitive folder match)")
    ap.add_argument("--list", dest="names", help="Comma-separated client names")
    ap.add_argument("--out", help="Write manifest JSON here (else stdout)")
    args = ap.parse_args()

    if not os.path.isdir(args.root):
        sys.exit(f"Current Clients root not found: {args.root}")

    folders = list_client_folders(args.root)
    wanted = None
    scope = "whole book"
    if args.client:
        wanted = [args.client.lower()]
        scope = f"client: {args.client}"
    elif args.names:
        wanted = [n.strip().lower() for n in args.names.split(",") if n.strip()]
        scope = f"list ({len(wanted)})"

    selected = []
    for name, path in folders:
        if wanted is not None and not any(w in name.lower() for w in wanted):
            continue
        selected.append((name, path))

    if wanted is not None and not selected:
        sys.exit(f"No client folder matched {wanted!r} under {args.root}")

    clients = [{"name": n, "folder": p, "docs": classify_client(p)} for n, p in selected]
    manifest = {"root": args.root, "scope": scope, "count": len(clients), "clients": clients}

    text = json.dumps(manifest, indent=2, ensure_ascii=False)
    if args.out:
        open(args.out, "w", encoding="utf-8").write(text)
        # brief human summary
        print(f"Scope: {scope} -> {len(clients)} client(s). Manifest: {args.out}\n")
        for c in clients:
            d = c["docs"]
            have = [k for k in ("soa_draft", "soa_signed", "kyc", "fact_find", "ofa",
                                "app_form", "insurance", "consent") if d.get(k)]
            print(f"  - {c['name']:<28} {', '.join(have) or 'NO DOCS FOUND'}")
    else:
        print(text)


if __name__ == "__main__":
    main()
