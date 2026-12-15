#!/usr/bin/env python3
"""
Self-contained smoke test for the audit aggregator and the orphan scanner. Builds
synthetic fixtures in a temp dir (no real client data), runs aggregate.aggregate()
and find_orphans.scan(), and asserts the findings, attribution, every self-audit
gap type, and the orphaned-log classification. Run:

    python3 tests/smoke_test.py
"""
import datetime
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
import aggregate  # noqa: E402
import find_orphans  # noqa: E402


def _write(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        if isinstance(obj, str):
            f.write(obj)
        else:
            json.dump(obj, f)


def build_fixture(root):
    cc = os.path.join(root, "Current Clients")
    # Avery: full pipeline, one auto-fixed flag, one critical open, one staff-fixed.
    _write(os.path.join(cc, "Avery Synthetic", "Brightly", "changelog.json"), {"entries": [
        {"entry_id": "kycnote-1", "timestamp": "2026-08-30T10:00:00+10:00", "skill": "kycnote",
         "trigger": "run kycnote on Avery", "status": "completed", "flags": []},
        {"entry_id": "newsoatool-1", "timestamp": "2026-08-30T11:00:00+10:00", "skill": "newsoatool",
         "trigger": "draft the SOA for Avery", "status": "completed", "flags": [
             {"severity": "material", "field": "payment_frequency", "issue": "placeholder unresolved",
              "resolution": "applied", "resolved_by": "auto"}]},
        {"entry_id": "soa-compliance-check-1", "timestamp": "2026-09-01T09:00:00+10:00",
         "skill": "soa-compliance-check", "trigger": "qacheck Avery", "status": "completed", "flags": [
             {"severity": "critical", "field": "current_super_table", "issue": "cells render blank",
              "resolution": "unresolved", "resolved_by": "unresolved"},
             {"severity": "minor", "field": "fee_rounding", "issue": "one cent out",
              "resolution": "applied", "resolved_by": "paraplanner_instruction"}]},
    ]})
    # Morgan: generated but not QA'd, a failed run, and a stale open flag (old date).
    _write(os.path.join(cc, "Jordan Norcott", "Brightly", "changelog.json"), {"entries": [
        {"entry_id": "newsoatool-2", "timestamp": "2026-08-01T11:00:00+10:00", "skill": "newsoatool",
         "trigger": "draft SOA for Morgan", "status": "completed", "flags": [
             {"severity": "material", "field": "payment_frequency", "issue": "placeholder unresolved",
              "resolution": "unresolved", "resolved_by": "unresolved"}]},
        {"entry_id": "inscalc-2", "timestamp": "2026-08-01T10:00:00+10:00", "skill": "inscalc",
         "trigger": "run inscalc Morgan", "status": "failed", "flags": [], "notes": "recalc failed"},
    ]})
    # Corrupt log + quarantine sibling.
    _write(os.path.join(cc, "Corrupt Example", "Brightly", "changelog.json"), '{"entries":[ {"skill":')
    _write(os.path.join(cc, "Corrupt Example", "Brightly", "changelog.json.corrupt-1725000000"), "{}")
    return cc


def main():
    with tempfile.TemporaryDirectory() as tmp:
        cc = build_fixture(tmp)
        # Fixed "now" so the stale-flag assertion is deterministic.
        now = datetime.datetime.fromisoformat("2026-09-02T12:00:00+10:00")
        state = aggregate.aggregate([(cc, True)], stale_days=14, now=now)

        t = state["totals"]
        gap_types = {g["type"] for g in state["gaps"]}
        by_id = {f["id"]: f for f in state["findings"]}
        checks = []

        def ok(name, cond):
            checks.append((name, bool(cond)))

        ok("3 clients scanned", t["clients_active"] == 3)
        ok("5 runs logged", t["runs"] == 5)
        ok("4 findings", t["flags"] == 4)
        ok("2 open flags", t["open_flags"] == 2)
        ok("1 critical open", t["critical_open"] == 1)
        ok("fixed_by_brightly == 1 (auto)", t["fixed_by_brightly"] == 1)
        ok("fixed_by_staff == 1 (paraplanner)", t["fixed_by_staff"] == 1)
        ok("gap: run-failed", "run-failed" in gap_types)
        ok("gap: corrupt-log", "corrupt-log" in gap_types)
        ok("gap: quarantined-log", "quarantined-log" in gap_types)
        ok("gap: not-qa-checked", "not-qa-checked" in gap_types)
        ok("gap: stale-flag", "stale-flag" in gap_types)
        ok("gap: systemic (2 clients)", "systemic" in gap_types)
        ok("a critical finding is ESCALATED",
           any(f["status"] == "ESCALATED" and f["severity"] == "critical" for f in by_id.values()))

        # --- Orphan scanner: legit log ignored, placeholder-junk + orphan found. ---
        base = os.path.join(tmp, "OneDrive-brightday")
        legit_cc = os.path.join(base, "Brightday Australia - Client Folders", "Current Clients")
        _write(os.path.join(legit_cc, "Avery Real", "Brightly", "changelog.json"),
               {"entries": [{"skill": "newsoatool", "trigger": "draft SOA for Avery",
                             "status": "completed", "timestamp": "2026-09-01T10:00:00+10:00"}]})
        _write(os.path.join(tmp, "skills", "client-fee-comparison", "[ClientFolder]",
                            "Brightly", "changelog.json"),
               {"entries": [{"skill": "client-fee-comparison", "trigger": "run fee skill on Morgan",
                             "status": "completed", "timestamp": "2026-08-15T14:00:00+10:00"}]})
        _write(os.path.join(base, "Brightday Australia - Client Folders", "Brightly", "changelog.json"),
               {"entries": [{"skill": "kycnote", "trigger": "run kycnote on Dave",
                             "status": "completed", "timestamp": "2026-07-01T09:00:00+10:00"}]})
        legit = find_orphans._legit_roots(base, None)
        hits = find_orphans.scan([base, os.path.join(tmp, "skills")], legit, max_depth=8)
        kinds = {h["kind"] for h in hits}
        hit_paths = " ".join(h["path"] for h in hits)
        ok("orphan: 2 stray logs found", len(hits) == 2)
        ok("orphan: placeholder-junk classified", "placeholder-junk" in kinds)
        ok("orphan: orphan classified", "orphan" in kinds)
        ok("orphan: legit client log NOT flagged", "Avery Real" not in hit_paths)

        failed = [n for n, c in checks if not c]
        for n, c in checks:
            print(("  PASS " if c else "  FAIL ") + n)
        if failed:
            print(f"\n{len(failed)} check(s) failed.")
            sys.exit(1)
        print(f"\nAll {len(checks)} checks passed.")


if __name__ == "__main__":
    main()
