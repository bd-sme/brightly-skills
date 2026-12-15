#!/usr/bin/env python3
"""Maintain the platform features bank (data/platform_features.json).

Commands
--------
  check [--stamp] [--today YYYY-MM-DD]
      Currency review. Flags platforms whose `last_checked` is older than
      `stale_after_months`, and (at the 1 July financial-year rollover) flags
      every platform for re-verification. Reports whether a monthly review is
      due (last_review_month != this month). With --stamp, records this month
      as reviewed. Run this on the first skill use of each calendar month.

  list
      List banked platforms with as-at / last-checked / verified.

  import-dash <ProductRex.docx> [--as-at YYYY-MM-DD]
      Rebuild the DASH Super Simplifier feature set (and the taxonomy) from a
      ProductRex output document (its Recommended column).

  import-productrex <docx> <product_key> [--column current|recommended]
                    [--name "..."] [--type super|idps] [--as-at YYYY-MM-DD]
      Bank ANY platform's full feature column from a ProductRex output — the
      authoritative way to fill the deeper Client Management / Adviser Tools /
      Investments rows for a platform. Generate a ProductRex comparison with
      that platform rated, then import its column (default: current).

  set-platform <product_key> <features.json>
      Add/replace a platform entry from a JSON file:
        {"name": "...", "type": "super|idps", "as_at": "...", "source": "...",
         "verified": false, "features": {"<taxonomy row>": "value", ...}}
      Use this to bank a platform the skill just extracted from a PDS.

Dates come from the system clock (this is a plain CLI, run on Brightly), except
--today, which lets you pin the date for testing.
"""
import json
import sys
from datetime import date, datetime
from pathlib import Path

BANK = Path(__file__).resolve().parent.parent / "data" / "platform_features.json"


def load():
    return json.loads(BANK.read_text(encoding="utf-8"))


def save(bank):
    BANK.write_text(json.dumps(bank, indent=2, ensure_ascii=False), encoding="utf-8")


def _months_between(d1, d2):
    return (d2.year - d1.year) * 12 + (d2.month - d1.month)


def _parse(s):
    for fmt in ("%Y-%m-%d", "%Y-%m", "%Y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except (ValueError, TypeError):
            continue
    return None


def cmd_check(bank, today, stamp):
    review = bank.setdefault("_currency_review", {})
    stale_after = review.get("stale_after_months", 6)
    this_month = today.strftime("%Y-%m")
    due = review.get("last_review_month") != this_month
    fy_rollover = today.month == 7

    print(f"Currency review for {this_month} (staleness threshold: {stale_after} months)")
    print(f"Monthly review due: {'YES — first run this month' if due else 'no (already done this month)'}")
    if fy_rollover:
        print("1 July financial-year rollover — re-verify ALL platform fees & features against new PDSs.")

    fy_start = date(today.year, 7, 1)
    stale = []
    for key, p in bank.get("platforms", {}).items():
        lc = _parse(p.get("last_checked") or p.get("as_at") or "")
        old = (lc is None) or (_months_between(lc, today) >= stale_after)
        # at FY rollover, flag anything not re-checked since 1 July this year
        fy_flag = fy_rollover and (lc is None or lc < fy_start)
        if old or fy_flag:
            stale.append((key, p.get("name", key), p.get("last_checked") or p.get("as_at") or "unknown"))
    if stale:
        print(f"\n{len(stale)} platform(s) to re-verify against the current PDS:")
        for key, name, when in stale:
            print(f"  - {name} [{key}] — last checked {when}")
    else:
        print("\nAll platforms within the freshness window.")

    if stamp:
        review["last_review_month"] = this_month
        save(bank)
        print(f"\nStamped last_review_month = {this_month}.")
    elif due:
        print("\n(Run with --stamp once you've actioned the review to record it.)")


def cmd_list(bank):
    for key, p in bank.get("platforms", {}).items():
        print(f"{key:28} {p.get('name','?'):40} as_at={p.get('as_at','?')} "
              f"last_checked={p.get('last_checked','?')} verified={p.get('verified')}")


def _parse_productrex_features(docx_path):
    from docx import Document
    doc = Document(docx_path)
    tbl = None
    for t in doc.tables:
        head = [c.text.strip() for c in t.rows[0].cells]
        body = " ".join(c.text for r in t.rows for c in r.cells).lower()
        if head and head[0].lower() == "platform" and "basic features" in body and "type of fund" in body:
            tbl = t
            break
    if tbl is None:
        sys.exit("No ProductRex 'Platform Features' table found.")
    rows = [[c.text.strip().replace("\n", " ") for c in r.cells] for r in tbl.rows]
    header = rows[0]
    names = {"current": header[1] if len(header) > 1 else "Current",
             "recommended": header[-1]}
    taxonomy, by_cat, cols, cur = [], {}, {"current": {}, "recommended": {}}, None

    def get_cat(name):
        if name not in by_cat:
            e = {"category": name, "features": []}
            by_cat[name] = e
            taxonomy.append(e)
        return by_cat[name]

    for r in rows[1:]:
        label = r[0]
        if not label:
            continue
        if all((c == label) for c in r if c):
            cur = get_cat(label)
            continue
        if cur is None:
            cur = get_cat("General")
        if label not in cols["recommended"]:
            cur["features"].append(label)
        cols["current"][label] = r[1] if len(r) > 1 and r[1] and r[1] != "-" else "Not stated"
        cols["recommended"][label] = r[-1] if r[-1] and r[-1] != "-" else "Not stated"
    return taxonomy, cols, names


def cmd_import_productrex(bank, docx_path, key, column, as_at, name, ptype):
    """Bank a platform's full feature column from a ProductRex output. column is
    'current' or 'recommended'. Also refreshes the taxonomy from the document."""
    taxonomy, cols, names = _parse_productrex_features(docx_path)
    bank["taxonomy"] = taxonomy
    feats = cols[column]
    p = bank.setdefault("platforms", {}).setdefault(key, {})
    p.update({
        "name": name or p.get("name") or names[column],
        "type": ptype or p.get("type", "super"),
        "as_at": as_at or p.get("as_at", "unknown"),
        "source": f"ProductRex Platform Features ({Path(docx_path).name}) — {names[column]} column",
        "verified": False, "last_checked": as_at or p.get("last_checked", "unknown"),
        "features": feats,
    })
    if key == "dash_super_simplifier":
        p["role"] = "recommended"
    save(bank)
    n = sum(1 for v in feats.values() if v != "Not stated")
    print(f"Imported '{names[column]}' -> {key}: {n} stated of {len(feats)} rows, "
          f"{len(taxonomy)} categories.")


def cmd_import_dash(bank, docx_path, as_at):
    cmd_import_productrex(bank, docx_path, "dash_super_simplifier", "recommended",
                          as_at, "DASH Super Simplifier", "super")


def cmd_set_platform(bank, key, json_path):
    entry = json.loads(Path(json_path).read_text(encoding="utf-8"))
    entry.setdefault("features", {})
    bank.setdefault("platforms", {})[key] = entry
    save(bank)
    print(f"Banked platform '{key}' ({entry.get('name', key)}) — {len(entry['features'])} features.")


def main():
    argv = sys.argv[1:]
    if not argv:
        sys.exit(__doc__)
    cmd = argv[0]
    today = date.today()
    if "--today" in argv:
        today = _parse(argv[argv.index("--today") + 1])
    bank = load()
    if cmd == "check":
        cmd_check(bank, today, "--stamp" in argv)
    elif cmd == "list":
        cmd_list(bank)
    elif cmd == "import-dash":
        as_at = argv[argv.index("--as-at") + 1] if "--as-at" in argv else None
        cmd_import_dash(bank, argv[1], as_at)
    elif cmd == "import-productrex":
        def opt(flag, default=None):
            return argv[argv.index(flag) + 1] if flag in argv else default
        cmd_import_productrex(bank, argv[1], argv[2], opt("--column", "current"),
                              opt("--as-at"), opt("--name"), opt("--type", "super"))
    elif cmd == "set-platform":
        cmd_set_platform(bank, argv[1], argv[2])
    else:
        sys.exit(f"Unknown command: {cmd}\n{__doc__}")


if __name__ == "__main__":
    main()
