#!/usr/bin/env python3
"""
Render the audit dashboard: inject audit-state.json into the HTML template.

Reads TEMPLATE, replaces the block between the /*__BRIGHTLY_AUDIT_DATA__*/ and
/*__END_DATA__*/ markers with the full state JSON, and writes a single
self-contained HTML file. Never hand-edit the previous dashboard; always
regenerate from the template so the view can be restyled without touching state.

Usage:
    python3 render.py \
        --state docs/audit-state.json \
        --template audit-dashboard-template.html \
        --out "<DASHBOARD_DIR>/Brightly Audit Trail.html"

If --out's directory is not reachable (the Admin folder is not synced on this
machine), pass --fallback docs/ ; render.py then writes there instead and prints
where it landed, so a run never fails just because the Admin path is missing.
"""
import argparse
import json
import os
import sys

START = "/*__BRIGHTLY_AUDIT_DATA__*/"
END = "/*__END_DATA__*/"


def render(template_text, state_json_text):
    i = template_text.find(START)
    j = template_text.find(END)
    if i == -1 or j == -1 or j < i:
        raise ValueError("template is missing the data markers "
                         f"{START} … {END}")
    return template_text[:i + len(START)] + state_json_text + template_text[j:]


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--state", default="docs/audit-state.json")
    ap.add_argument("--template", default="audit-dashboard-template.html")
    ap.add_argument("--out", required=True,
                    help="Target HTML path (usually the Admin Caillin folder).")
    ap.add_argument("--fallback", default="docs",
                    help="Directory to write into if --out's dir is unreachable.")
    args = ap.parse_args()

    with open(args.template, "r", encoding="utf-8") as f:
        template_text = f.read()
    with open(args.state, "r", encoding="utf-8") as f:
        state = json.load(f)  # validate it parses
    state_json_text = json.dumps(state, ensure_ascii=False)

    html = render(template_text, state_json_text)

    out = args.out
    out_dir = os.path.dirname(os.path.abspath(out))
    used_fallback = False
    if not os.path.isdir(out_dir):
        try:
            os.makedirs(out_dir, exist_ok=True)
        except OSError:
            pass
    if not os.path.isdir(out_dir):
        # Admin path genuinely unreachable — fall back.
        used_fallback = True
        os.makedirs(args.fallback, exist_ok=True)
        out = os.path.join(args.fallback, os.path.basename(args.out))

    tmp = out + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(html)
    os.replace(tmp, out)

    if used_fallback:
        print(f"WARNING: target folder unreachable — wrote dashboard to fallback: {out}")
        print("         Copy it into the Admin Caillin folder manually.")
    else:
        print(f"Dashboard written to {out}")


if __name__ == "__main__":
    main()
