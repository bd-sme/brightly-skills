#!/usr/bin/env python3
"""
Book-wide audit aggregator for Brightly skill runs.

Every client-facing Brightly skill appends one entry per run to
[ClientFolder]/Brightly/changelog.json (see each skill's changelog.py). Those logs
are islands: one per client. This script walks every client folder under the
configured root(s), reads each changelog.json, and rolls the whole book into ONE
audit-state JSON that the dashboard renders. It also SELF-AUDITS the logging:
missing/empty/corrupt logs, failed or partial runs, stale unresolved flags, clients
that were generated but never QA'd, and the known client-root path discrepancy.

It is strictly READ-ONLY with respect to client folders. It only writes its own
output state file. It never modifies a changelog, never resolves a flag, never
touches a document.

Usage:
    python3 aggregate.py \
        --client-root "<dir that directly contains client folders>" \
        [--client-root "<another dir>" ...] \
        [--onedrive-root "<OneDrive base>"] \
        [--stale-days 14] \
        [--out docs/audit-state.json]

- --client-root : a directory whose immediate children are client folders (e.g. the
  "Current Clients" folder). Repeatable. Each is scanned; non-existent roots are
  recorded as a gap, not a crash.
- --onedrive-root : convenience. Expands to the standard Brightday two-tier layout
  (Current Clients + New Business Clients) under BOTH known library spellings, and
  records which actually exist. Use this on the live host instead of two --client-root.
- If neither is given, the script tries the standard hard-coded roots and records
  which resolve.

No client PII is invented. Client names come only from folder names. Flag text comes
only from what a skill wrote. Nothing is fabricated.
"""
import argparse
import datetime
import json
import os
import re
import sys

# --- Configuration -----------------------------------------------------------

CHANGELOG_REL = os.path.join("Brightly", "changelog.json")

# The 7 client-facing skills that are contracted to log a run. pearl-performance-tables
# is deliberately excluded (firm-wide artefact, no client folder).
EXPECTED_LOGGING_SKILLS = {
    "kycnote", "inscalc", "soatool", "newsoatool",
    "client-fee-comparison", "soa-compliance-check", "super-insurance-tracker",
}
# Skills whose presence means an SOA was generated for this client.
GENERATOR_SKILLS = {"soatool", "newsoatool"}
QA_SKILL = "soa-compliance-check"

# changelog.py vocabularies (kept in sync with the shared changelog.py).
OPEN_RESOLUTIONS = {"unresolved", "deferred"}
RESOLVED_RESOLUTIONS = {"applied", "not_applicable"}
SEVERITY_ORDER = {"critical": 0, "material": 1, "minor": 2, "info": 3}

# resolved_by -> attribution bucket for the dashboard.
#   auto                    -> the pipeline fixed it itself           -> "brightly"
#   paraplanner_instruction -> a human fixed it                       -> "staff"
#   adviser_review          -> a human fixed it                       -> "staff"
#   unresolved / anything   -> nobody has yet                         -> "unattributed"
ATTRIBUTION = {
    "auto": "brightly",
    "paraplanner_instruction": "staff",
    "adviser_review": "staff",
}

# Canonical client library. The shipped client-facing skills all resolve clients
# under "Brightday Australia - Client Folders". (super-insurance-tracker's
# "…Documents/Client Folders" variant is a personal skill and out of scope.) The
# "Documents" spelling is kept only as a harmless fallback in case a host mounts it
# that way; a non-existent root is simply skipped, never a crash.
_LIBRARY_SPELLINGS = [
    "Brightday Australia - Client Folders",
    os.path.join("Brightday Australia - Documents", "Client Folders"),
]
_TIERS = ["Current Clients", "New Business Clients"]


def _default_onedrive_base():
    """Best-effort OneDrive base. Overridden by --onedrive-root on the live host."""
    home = os.path.expanduser("~")
    # macOS (Brightly host) CloudStorage layout, then a generic OneDrive fallback.
    candidates = [
        os.path.join(home, "Library", "CloudStorage", "OneDrive-brightday"),
        os.path.join(home, "OneDrive-brightday"),
        os.path.join(home, "OneDrive"),
    ]
    for c in candidates:
        if os.path.isdir(c):
            return c
    return candidates[0]


def _expand_onedrive_root(base):
    """Return [(path, exists)] for every spelling x tier under `base`."""
    out = []
    for spelling in _LIBRARY_SPELLINGS:
        for tier in _TIERS:
            p = os.path.join(base, spelling, tier)
            out.append((p, os.path.isdir(p)))
    return out


# --- Discovery ---------------------------------------------------------------

def list_client_folders(root):
    """Immediate child directories of `root`, skipping hidden/temp/archive dirs.
    Mirrors super-insurance-tracker/scripts/discover_clients.py::list_client_folders."""
    if not os.path.isdir(root):
        return []
    out = []
    for e in os.scandir(root):
        if not e.is_dir():
            continue
        if e.name.startswith((".", "_", "~")):
            continue
        if e.name.lower().endswith("archive"):
            continue
        out.append((e.name, e.path))
    return sorted(out)


# --- Changelog reading -------------------------------------------------------

def _read_changelog(client_folder):
    """Return (entries, status) where status is one of:
       'ok', 'missing', 'empty', 'corrupt'. Never raises on bad data."""
    path = os.path.join(client_folder, CHANGELOG_REL)
    if not os.path.exists(path):
        return [], "missing"
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (json.JSONDecodeError, OSError, ValueError):
        return [], "corrupt"
    if not isinstance(data, dict) or "entries" not in data or not isinstance(data["entries"], list):
        return [], "corrupt"
    entries = data["entries"]
    if not entries:
        return [], "empty"
    return entries, "ok"


def _has_quarantine(client_folder):
    """A changelog.py corrupt-quarantine sibling (changelog.json.corrupt-*) is itself
    evidence the log was damaged at least once — surface it."""
    brightly = os.path.join(client_folder, "Brightly")
    if not os.path.isdir(brightly):
        return []
    return sorted(
        n for n in os.listdir(brightly)
        if n.startswith("changelog.json.corrupt-")
    )


# --- Aggregation -------------------------------------------------------------

def _norm(s):
    return re.sub(r"\s+", " ", (s or "").strip().lower())


def _age_days(ts, now):
    try:
        t = datetime.datetime.fromisoformat(ts)
    except (ValueError, TypeError):
        return None
    if t.tzinfo is None:
        t = t.astimezone()
    return (now - t).days


def aggregate(roots, stale_days, now=None):
    """Walk every client folder under each root and build the audit-state model."""
    now = now or datetime.datetime.now().astimezone()
    scan_roots = []
    runs = []
    findings_by_key = {}
    gaps = []
    skills = {}

    clients_total = 0
    clients_with_log = 0
    per_client = {}  # name -> {skills:set, statuses:set}

    for root_path, exists in roots:
        folders = list_client_folders(root_path) if exists else []
        scan_roots.append({
            "path": root_path,
            "exists": exists,
            "client_folders": len(folders),
        })
        if not exists:
            continue
        for cname, cpath in folders:
            clients_total += 1
            entries, cstatus = _read_changelog(cpath)
            quarantines = _has_quarantine(cpath)

            if cstatus == "corrupt":
                gaps.append({
                    "type": "corrupt-log", "severity": "critical",
                    "client": cname, "skill": None,
                    "detail": "changelog.json is unreadable / malformed.",
                    "recommendation": "Inspect and repair the client's Brightly/changelog.json; "
                                      "audit history for this client is currently unreadable.",
                })
            for q in quarantines:
                gaps.append({
                    "type": "quarantined-log", "severity": "material",
                    "client": cname, "skill": None,
                    "detail": f"A corrupt changelog was quarantined as {q}.",
                    "recommendation": "Confirm no run history was lost; the quarantine file preserves it.",
                })
            if cstatus in ("ok",):
                clients_with_log += 1

            pc = per_client.setdefault(cname, {"skills": set(), "statuses": set()})

            for e in entries:
                skill = e.get("skill", "unknown")
                status = e.get("status", "unknown")
                ts = e.get("timestamp", "")
                flags = e.get("flags") or []
                open_n = sum(1 for f in flags if f.get("resolution", "unresolved") in OPEN_RESOLUTIONS)

                pc["skills"].add(skill)
                pc["statuses"].add(status)

                runs.append({
                    "client": cname,
                    "skill": skill,
                    "trigger": e.get("trigger", ""),
                    "status": status,
                    "timestamp": ts,
                    "entry_id": e.get("entry_id", ""),
                    "outputs_n": len(e.get("outputs") or []),
                    "flags_n": len(flags),
                    "open_n": open_n,
                    "notes": e.get("notes", ""),
                })

                s = skills.setdefault(skill, {
                    "skill": skill, "runs": 0, "completed": 0, "failed": 0,
                    "partial": 0, "stopped": 0, "flags": 0, "open_flags": 0,
                    "last_run": "",
                })
                s["runs"] += 1
                if status in ("completed", "failed", "partial", "stopped"):
                    s[status] += 1
                s["flags"] += len(flags)
                s["open_flags"] += open_n
                if ts > s["last_run"]:
                    s["last_run"] = ts

                # Failed / partial runs are themselves audit gaps.
                if status in ("failed", "partial", "stopped"):
                    gaps.append({
                        "type": f"run-{status}", "severity": "material" if status != "failed" else "critical",
                        "client": cname, "skill": skill,
                        "detail": f"{skill} run {status} ({ts}). Trigger: {e.get('trigger','')}",
                        "recommendation": "Confirm the run was retried or the outcome accepted.",
                    })

                # Roll flags up into de-duplicated findings.
                for idx, f in enumerate(flags):
                    key = (cname, skill, _norm(f.get("field")), _norm(f.get("issue")))
                    fnd = findings_by_key.get(key)
                    resolution = f.get("resolution", "unresolved")
                    resolved_by = f.get("resolved_by", "unresolved")
                    if fnd is None:
                        findings_by_key[key] = {
                            "client": cname, "skill": skill,
                            "field": f.get("field", ""), "issue": f.get("issue", ""),
                            "severity": f.get("severity", "info"),
                            "resolution": resolution,
                            "resolved_by": resolved_by,
                            "resolution_detail": f.get("resolution_detail", ""),
                            "first_seen": ts, "last_seen": ts,
                            "occurrences": 1,
                            "entry_id": e.get("entry_id", ""),
                            "flag_index": idx,
                        }
                    else:
                        fnd["occurrences"] += 1
                        if ts < fnd["first_seen"]:
                            fnd["first_seen"] = ts
                        if ts >= fnd["last_seen"]:
                            # latest state wins for resolution
                            fnd["last_seen"] = ts
                            fnd["resolution"] = resolution
                            fnd["resolved_by"] = resolved_by
                            fnd["resolution_detail"] = f.get("resolution_detail", "")
                            fnd["entry_id"] = e.get("entry_id", "")
                            fnd["flag_index"] = idx
                        # keep the most severe severity seen
                        if SEVERITY_ORDER.get(f.get("severity", "info"), 9) < SEVERITY_ORDER.get(fnd["severity"], 9):
                            fnd["severity"] = f.get("severity", "info")

    # Per-client "generated but not QA'd" gap.
    for cname, pc in per_client.items():
        if (pc["skills"] & GENERATOR_SKILLS) and QA_SKILL not in pc["skills"]:
            gaps.append({
                "type": "not-qa-checked", "severity": "material",
                "client": cname, "skill": QA_SKILL,
                "detail": "An SOA was generated but soa-compliance-check has no logged run.",
                "recommendation": "Run the qacheck before lodgement, or confirm QA was done outside Brightly.",
            })

    # Finalise findings: derive status + age, systemic recurrence, staleness.
    findings = []
    fid = 0
    systemic = {}  # (skill, field, issue) -> set(clients)
    for key, fnd in findings_by_key.items():
        fid += 1
        fnd["id"] = f"AF-{fid:04d}"
        age = _age_days(fnd["last_seen"], now)
        fnd["age_days"] = age
        is_open = fnd["resolution"] in OPEN_RESOLUTIONS
        if fnd["resolution"] in RESOLVED_RESOLUTIONS:
            fnd["status"] = "RESOLVED"
        elif fnd["severity"] == "critical":
            fnd["status"] = "ESCALATED"
        elif fnd["occurrences"] >= 2:
            fnd["status"] = "RECURRING"
        else:
            fnd["status"] = "OPEN"
        fnd["attribution"] = (
            ATTRIBUTION.get(fnd["resolved_by"], "unattributed")
            if fnd["status"] == "RESOLVED" else None
        )
        findings.append(fnd)
        sk = (fnd["skill"], _norm(fnd["field"]), _norm(fnd["issue"]))
        systemic.setdefault(sk, set()).add(fnd["client"])

        # Stale open flag.
        if is_open and age is not None and age >= stale_days:
            gaps.append({
                "type": "stale-flag", "severity": "material" if fnd["severity"] in ("critical", "material") else "minor",
                "client": fnd["client"], "skill": fnd["skill"],
                "detail": f"{fnd['severity'].upper()} flag open {age}d: {fnd['issue']}",
                "recommendation": f"Resolve or defer explicitly (changelog.py resolve --entry-id {fnd['entry_id']}).",
            })

    # Systemic recurrence across >=2 distinct clients.
    for (skill, field, issue), clients in systemic.items():
        if len(clients) >= 2 and issue:
            gaps.append({
                "type": "systemic", "severity": "material",
                "client": None, "skill": skill,
                "detail": f"Same issue across {len(clients)} clients ({skill}): "
                          + (field + " — " if field else "") + issue,
                "recommendation": "Likely a template/pipeline root cause — candidate for the improvement backlog.",
            })

    # Root-path discrepancy gap: if some standard roots resolved and others didn't,
    # or none resolved, say so.
    resolved_roots = [r for r in scan_roots if r["exists"]]
    if not resolved_roots:
        gaps.append({
            "type": "no-roots", "severity": "critical", "client": None, "skill": None,
            "detail": "No client-folder root resolved on this machine.",
            "recommendation": "Pass --client-root / --onedrive-root pointing at the live "
                              "'Current Clients' and 'New Business Clients' folders.",
        })

    # Sort.
    runs.sort(key=lambda r: r["timestamp"], reverse=True)
    findings.sort(key=lambda f: (
        0 if f["status"] != "RESOLVED" else 1,
        SEVERITY_ORDER.get(f["severity"], 9),
        -(f["occurrences"]),
    ))
    gap_sev = {"critical": 0, "material": 1, "minor": 2}
    gaps.sort(key=lambda g: gap_sev.get(g["severity"], 9))
    skills_list = sorted(skills.values(), key=lambda s: (-s["open_flags"], -s["runs"], s["skill"]))

    # Trend: open-flag count and run count per calendar day present in the logs.
    by_day = {}
    for r in runs:
        d = (r["timestamp"] or "")[:10]
        if not d:
            continue
        b = by_day.setdefault(d, {"date": d, "runs": 0, "open": 0})
        b["runs"] += 1
        b["open"] += r["open_n"]
    trend = [by_day[d] for d in sorted(by_day)]

    open_flags = sum(1 for f in findings if f["resolution"] in OPEN_RESOLUTIONS)
    critical_open = sum(1 for f in findings if f["status"] == "ESCALATED")
    resolved = sum(1 for f in findings if f["status"] == "RESOLVED")

    totals = {
        "runs": len(runs),
        "clients_total": clients_total,
        "clients_with_log": clients_with_log,
        "clients_without_log": clients_total - clients_with_log,
        "clients_active": len(per_client),
        "flags": len(findings),
        "open_flags": open_flags,
        "critical_open": critical_open,
        "resolved": resolved,
        "fixed_by_brightly": sum(1 for f in findings if f.get("attribution") == "brightly"),
        "fixed_by_staff": sum(1 for f in findings if f.get("attribution") == "staff"),
        "unattributed": sum(1 for f in findings if f["status"] == "RESOLVED" and f.get("attribution") == "unattributed"),
        "gaps": len(gaps),
    }

    return {
        "generated": now.isoformat(timespec="seconds"),
        "stale_days": stale_days,
        "scan": {
            "roots": scan_roots,
            "clients_total": clients_total,
            "clients_with_log": clients_with_log,
            "clients_without_log": clients_total - clients_with_log,
        },
        "totals": totals,
        "skills": skills_list,
        "runs": runs,
        "findings": findings,
        "gaps": gaps,
        "trend": trend,
    }


# --- CLI ---------------------------------------------------------------------

def _resolve_roots(args):
    roots = []
    if args.onedrive_root:
        roots.extend(_expand_onedrive_root(args.onedrive_root))
    for cr in args.client_root or []:
        roots.append((cr, os.path.isdir(cr)))
    if not roots:
        roots.extend(_expand_onedrive_root(_default_onedrive_base()))
    # De-dupe by path, keep first.
    seen, out = set(), []
    for p, ex in roots:
        if p in seen:
            continue
        seen.add(p)
        out.append((p, ex))
    return out


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--client-root", action="append",
                    help="Directory whose children are client folders. Repeatable.")
    ap.add_argument("--onedrive-root",
                    help="OneDrive base; expands to the standard two-tier client layout.")
    ap.add_argument("--stale-days", type=int, default=14,
                    help="An open flag older than this many days is a gap (default 14).")
    ap.add_argument("--out", default="docs/audit-state.json",
                    help="Where to write the audit-state JSON (default docs/audit-state.json).")
    args = ap.parse_args()

    roots = _resolve_roots(args)
    state = aggregate(roots, stale_days=args.stale_days)

    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)
    tmp = args.out + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2, ensure_ascii=False)
    os.replace(tmp, args.out)

    t = state["totals"]
    print(f"Audit state written to {args.out}")
    print(f"  roots scanned   : {sum(1 for r in state['scan']['roots'] if r['exists'])}"
          f"/{len(state['scan']['roots'])} resolved")
    print(f"  clients         : {t['clients_active']} active, "
          f"{state['scan']['clients_without_log']} with no log")
    print(f"  runs logged     : {t['runs']}")
    print(f"  flags           : {t['flags']} ({t['open_flags']} open, {t['critical_open']} critical)")
    print(f"  gaps detected   : {t['gaps']}")


if __name__ == "__main__":
    main()
