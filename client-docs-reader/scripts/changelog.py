#!/opt/homebrew/bin/python3
"""
Shared per-client changelog for Brightly skill runs.

Every skill that touches a client's Brightly folder appends ONE entry per run to
[ClientFolder]/Brightly/changelog.json, capturing: what ran, what was flagged, and
what was fixed/left unresolved. Skills further down the pipeline (soa-compliance-check
in particular) read prior entries as context and append their own findings to the
SAME file — building one continuous, timestamped audit trail per client that ties
generation-time flags to the eventual QA pass.

Usage (CLI, called from a SKILL.md bash step):

    # Brightly writes the structured entry to a temp JSON file first (same idiom as
    # soa-compliance-check's --findings), then appends it:
    python3 changelog.py append --client-folder "<path>" --entry /tmp/entry.json

    # Read the log back — used by qacheck to pull prior unresolved flags as context,
    # and by anyone wanting a client's full skill-run history:
    python3 changelog.py read --client-folder "<path>" [--skill NAME] [--unresolved-only] [--since ISO8601] [--format json|text]

    # Print a one-screen summary: last run per skill, open flag counts, most recent ts:
    python3 changelog.py summary --client-folder "<path>"

    # Mark a specific flag on a specific entry as resolved (post-adviser action):
    python3 changelog.py resolve --client-folder "<path>" --entry-id <id> \\
        --flag-index <n> --resolution applied \\
        --resolved-by paraplanner_instruction \\
        --detail "Per adviser instruction, updated to 'managed and stable'"

Entry schema (fields Brightly supplies in the JSON file passed to --entry):
{
  "skill":    "kycnote",                  # required — which skill this run belongs to
  "trigger":  "run kycnote on Avery Ashdown", # required — what was asked / how it was invoked
  "status":   "completed",                # required — completed | failed | stopped | partial
  "outputs":  ["/path/to/file.docx"],     # optional — files this run produced/touched
  "flags": [                              # optional — issues raised during this run
    {
      "severity": "critical",             # critical | material | minor | info
      "field": "significant_health_issues",
      "issue": "Field ticked No but notes mention arthritis",
      "resolution": "applied",            # applied | deferred | unresolved | not_applicable
      "resolution_detail": "Per adviser instruction, updated to 'managed and stable'",
      "resolved_by": "paraplanner_instruction"  # paraplanner_instruction | auto | adviser_review | unresolved
    }
  ],
  "notes": "free text"                    # optional
}

The script fills in "entry_id" and "timestamp" automatically — do not supply them.
Unset "resolution"/"resolved_by"/"resolution_detail" on a flag default to
"unresolved" — an unresolved flag is the safe default, never silently dropped.

Appends are atomic (write-temp + os.replace) and lock-guarded (a sibling .lock file)
so two near-simultaneous runs for the same client can't corrupt the file. A corrupt
existing file is quarantined (renamed, never deleted) and a fresh log started, rather
than losing history or crashing the skill.
"""
import argparse
import json
import os
import sys
import time
import uuid
import datetime

CHANGELOG_NAME = "changelog.json"
VALID_STATUS = {"completed", "failed", "stopped", "partial"}
VALID_SEVERITY = {"critical", "material", "minor", "info"}
VALID_RESOLUTION = {"applied", "deferred", "unresolved", "not_applicable"}

# Severity display order (most severe first) for summary/text output
_SEVERITY_ORDER = {"critical": 0, "material": 1, "minor": 2, "info": 3}
# Open resolutions (flag is still live)
_OPEN_RESOLUTIONS = {"unresolved", "deferred"}


def _log_path(client_folder):
    brightly_dir = os.path.join(client_folder, "Brightly")
    os.makedirs(brightly_dir, exist_ok=True)
    return os.path.join(brightly_dir, CHANGELOG_NAME)


def _lock(path, timeout=10):
    """Simple advisory lock via a sibling .lock file (best-effort; fine for a single
    Mac mini, not NFS-safe). Breaks a stuck lock after `timeout`s rather than hang a
    skill forever if a prior process crashed without cleaning up."""
    lock_path = path + ".lock"
    start = time.time()
    while True:
        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            return lock_path
        except FileExistsError:
            if time.time() - start > timeout:
                try:
                    os.unlink(lock_path)
                except OSError:
                    pass
                continue
            time.sleep(0.05)


def _unlock(lock_path):
    try:
        os.unlink(lock_path)
    except OSError:
        pass


def _load(path):
    if not os.path.exists(path):
        return {"entries": []}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict) or "entries" not in data:
            raise ValueError("malformed changelog — missing 'entries'")
        return data
    except (json.JSONDecodeError, ValueError) as e:
        # Never lose history to a corrupt file — quarantine it (never delete) and
        # start fresh, loudly, rather than crash the calling skill.
        quarantine = path + f".corrupt-{int(time.time())}"
        os.replace(path, quarantine)
        print(f"WARNING: existing changelog was corrupt ({e}); moved to {quarantine}, "
              f"starting a new one.", file=sys.stderr)
        return {"entries": []}


def _save(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def _validate_entry(entry):
    if not entry.get("skill"):
        raise ValueError("entry missing required 'skill'")
    if not entry.get("trigger"):
        raise ValueError("entry missing required 'trigger'")
    status = entry.get("status")
    if status not in VALID_STATUS:
        raise ValueError(f"entry 'status' must be one of {sorted(VALID_STATUS)}, got {status!r}")
    for i, flag in enumerate(entry.get("flags") or []):
        sev = flag.get("severity")
        if sev not in VALID_SEVERITY:
            raise ValueError(f"flag[{i}] 'severity' must be one of {sorted(VALID_SEVERITY)}, got {sev!r}")
        res = flag.get("resolution", "unresolved")
        if res not in VALID_RESOLUTION:
            raise ValueError(f"flag[{i}] 'resolution' must be one of {sorted(VALID_RESOLUTION)}, got {res!r}")
        flag["resolution"] = res
        flag.setdefault("resolved_by", "unresolved")
        flag.setdefault("resolution_detail", "")
        flag.setdefault("field", "")


_PLACEHOLDER_CHARS = set("[]<>")


def _require_real_client_folder(client_folder):
    """Refuse to write against an unsubstituted placeholder or a non-existent
    folder. Without this, a template value like "[ClientFolder]" or
    "<client_folder_root>" reaching --client-folder would silently create a junk
    "[ClientFolder]/Brightly/changelog.json" and write run history nowhere anyone
    can find it. A skipped substitution should fail loudly, not corrupt the trail."""
    if not client_folder or _PLACEHOLDER_CHARS & set(client_folder):
        raise ValueError(
            f"client-folder looks like an unsubstituted placeholder: {client_folder!r}. "
            "Pass the resolved client folder path, not a template like [ClientFolder]."
        )
    if not os.path.isdir(client_folder):
        raise ValueError(
            f"client-folder does not exist: {client_folder!r}. The client's folder must "
            "exist before logging — check the path (a placeholder or typo?)."
        )


MAX_OUTPUT_STALENESS_SECONDS = 15 * 60  # append_entry's own freshness check, below


def _verify_outputs(entry, ts, max_staleness_seconds=MAX_OUTPUT_STALENESS_SECONDS):
    """2026-09-09: confirmed on a real client (Blake Brookfield) — a "completed" run
    claimed two outputs (the fee-comparison .docx and .xlsx); the .docx was
    genuinely fresh, but the .xlsx on disk was 95 minutes OLDER than the run that
    supposedly just produced it — a stale leftover from an earlier attempt, not
    proof that THIS run actually wrote it. A plain "does the file exist" check
    would have missed this (the stale file exists and has real bytes); this also
    checks the file's mtime is close to this entry's own timestamp. Only applies
    to a "completed" status — a "failed"/"partial"/"stopped" run isn't claiming
    its outputs are current. Never raises and never blocks the append — logging
    the discrepancy is strictly better than refusing to log at all — but injects
    a visible flag so it isn't silently trusted."""
    if entry.get("status") != "completed":
        return
    problems = []
    for p in entry.get("outputs") or []:
        if not p or not os.path.isabs(p):
            continue  # not a real filesystem path (e.g. a JSON/temp artefact) — nothing to check
        if not os.path.exists(p):
            problems.append(f"listed as an output but does not exist on disk: {p}")
            continue
        try:
            age = (ts - datetime.datetime.fromtimestamp(
                os.path.getmtime(p), tz=ts.tzinfo)).total_seconds()
        except OSError:
            continue
        if age > max_staleness_seconds:
            problems.append(
                f"listed as an output but was last modified {age/60:.0f} min before "
                f"this entry was logged — likely a stale file from an earlier attempt, "
                f"not something this run actually (re)wrote: {p}")
    if not problems:
        return
    message = "Output verification failed: " + "; ".join(problems)
    print(f"⚠️  {message}", file=sys.stderr, flush=True)
    entry.setdefault("flags", []).append({
        "severity": "material",
        "field": "output_verification",
        "issue": message,
        "resolution": "unresolved",
        "resolved_by": "unresolved",
        "resolution_detail": "",
    })


def append_entry(client_folder, entry):
    """Validate and append one run entry to the client's changelog. Returns the
    finalised entry (with entry_id/timestamp filled in)."""
    _require_real_client_folder(client_folder)
    _validate_entry(entry)
    entry = dict(entry)  # don't mutate caller's dict
    ts = datetime.datetime.now().astimezone()
    entry["entry_id"] = f"{entry['skill']}-{ts.strftime('%Y%m%dT%H%M%S')}-{uuid.uuid4().hex[:6]}"
    entry["timestamp"] = ts.isoformat(timespec="seconds")
    entry.setdefault("outputs", [])
    entry.setdefault("flags", [])
    entry.setdefault("notes", "")
    _verify_outputs(entry, ts)

    path = _log_path(client_folder)
    lock_path = _lock(path)
    try:
        data = _load(path)
        data["entries"].append(entry)
        _save(path, data)
    finally:
        _unlock(lock_path)
    return entry


def read_entries(client_folder, skill=None, unresolved_only=False, since=None):
    path = _log_path(client_folder)
    data = _load(path)
    entries = data["entries"]
    if skill:
        entries = [e for e in entries if e.get("skill") == skill]
    if since:
        entries = [e for e in entries if e.get("timestamp", "") >= since]
    if unresolved_only:
        out = []
        for e in entries:
            unresolved = [f for f in e.get("flags", [])
                         if f.get("resolution") in _OPEN_RESOLUTIONS]
            if unresolved:
                out.append({**e, "flags": unresolved})
        entries = out
    return entries


def resolve_flag(client_folder, entry_id, flag_index, resolution,
                 resolved_by="paraplanner_instruction", detail=""):
    """Update a single flag's resolution on an existing entry. Raises ValueError
    if entry_id is not found, flag_index is out of range, or resolution is invalid."""
    if resolution not in VALID_RESOLUTION:
        raise ValueError(f"resolution must be one of {sorted(VALID_RESOLUTION)}, got {resolution!r}")

    path = _log_path(client_folder)
    lock_path = _lock(path)
    try:
        data = _load(path)
        matched = [e for e in data["entries"] if e.get("entry_id") == entry_id]
        if not matched:
            raise ValueError(f"entry_id {entry_id!r} not found in changelog")
        entry = matched[0]
        flags = entry.get("flags", [])
        if flag_index < 0 or flag_index >= len(flags):
            raise ValueError(
                f"flag_index {flag_index} out of range for entry {entry_id!r} "
                f"(has {len(flags)} flag(s))"
            )
        flag = flags[flag_index]
        flag["resolution"] = resolution
        flag["resolved_by"] = resolved_by
        flag["resolution_detail"] = detail
        flag["resolved_at"] = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
        _save(path, data)
    finally:
        _unlock(lock_path)
    return entry


def summarise(client_folder):
    """Return a dict with high-level statistics for the client's changelog."""
    path = _log_path(client_folder)
    data = _load(path)
    entries = data["entries"]

    last_run_per_skill = {}
    total_flags = 0
    open_flags = 0
    flags_by_severity = {s: 0 for s in _SEVERITY_ORDER}
    open_by_severity = {s: 0 for s in _SEVERITY_ORDER}
    most_recent_ts = None

    for e in entries:
        skill = e.get("skill", "unknown")
        ts = e.get("timestamp", "")
        if skill not in last_run_per_skill or ts > last_run_per_skill[skill]["timestamp"]:
            last_run_per_skill[skill] = {"timestamp": ts, "status": e.get("status"), "entry_id": e.get("entry_id")}
        if most_recent_ts is None or ts > most_recent_ts:
            most_recent_ts = ts
        for f in e.get("flags", []):
            sev = f.get("severity", "info")
            total_flags += 1
            flags_by_severity[sev] = flags_by_severity.get(sev, 0) + 1
            if f.get("resolution") in _OPEN_RESOLUTIONS:
                open_flags += 1
                open_by_severity[sev] = open_by_severity.get(sev, 0) + 1

    return {
        "total_entries": len(entries),
        "most_recent_run": most_recent_ts,
        "last_run_per_skill": last_run_per_skill,
        "total_flags": total_flags,
        "open_flags": open_flags,
        "flags_by_severity": flags_by_severity,
        "open_by_severity": open_by_severity,
    }


def _render_entries_text(entries):
    """Render a list of entries as a human-readable text block."""
    if not entries:
        return "(no matching entries)"
    lines = []
    for e in entries:
        lines.append(f"[{e.get('timestamp', '?')}] {e.get('skill','?')} — {e.get('status','?')}")
        lines.append(f"  entry_id : {e.get('entry_id','?')}")
        lines.append(f"  trigger  : {e.get('trigger','?')}")
        flags = e.get("flags", [])
        if flags:
            lines.append(f"  flags ({len(flags)}):")
            # Sort by severity for readability but preserve original index
            # (original index matches what resolve --flag-index expects)
            for orig_i, f in sorted(enumerate(flags),
                                    key=lambda x: _SEVERITY_ORDER.get(x[1].get("severity", "info"), 9)):
                res = f.get("resolution", "?")
                sev = f.get("severity", "?").upper()
                field = f" [{f['field']}]" if f.get("field") else ""
                lines.append(f"    [idx={orig_i}] {sev}{field}: {f.get('issue', '')}")
                lines.append(f"         → {res}" + (f" ({f['resolution_detail']})" if f.get("resolution_detail") else ""))
        if e.get("notes"):
            lines.append(f"  notes    : {e['notes']}")
        lines.append("")
    return "\n".join(lines).rstrip()


def _render_summary_text(s):
    """Render the summary dict as a human-readable text block."""
    lines = [
        f"Changelog summary",
        f"  Total entries  : {s['total_entries']}",
        f"  Most recent run: {s['most_recent_run'] or 'n/a'}",
        f"  Total flags    : {s['total_flags']} ({s['open_flags']} open / {s['total_flags'] - s['open_flags']} resolved)",
    ]
    if s["open_by_severity"]:
        open_detail = ", ".join(
            f"{v} {k}" for k, v in sorted(s["open_by_severity"].items(), key=lambda x: _SEVERITY_ORDER.get(x[0], 9))
            if v > 0
        )
        if open_detail:
            lines.append(f"  Open by sev    : {open_detail}")
    lines.append("  Last run per skill:")
    for skill, info in sorted(s["last_run_per_skill"].items()):
        lines.append(f"    {skill:<30} {info['timestamp']}  [{info['status']}]  {info['entry_id']}")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    ap_append = sub.add_parser("append", help="Append one run entry to the client's changelog")
    ap_append.add_argument("--client-folder", required=True)
    ap_append.add_argument("--entry", required=True,
                           help="Path to a JSON file with the entry (see module docstring)")

    ap_read = sub.add_parser("read", help="Read entries from the client's changelog")
    ap_read.add_argument("--client-folder", required=True)
    ap_read.add_argument("--skill", default=None)
    ap_read.add_argument("--unresolved-only", action="store_true")
    ap_read.add_argument("--since", default=None,
                         help="ISO8601 timestamp — only entries at/after this")
    ap_read.add_argument("--format", dest="fmt", choices=["json", "text"], default="json",
                         help="Output format: json (default, machine-readable) or text (human-readable)")

    ap_summary = sub.add_parser("summary", help="Print a one-screen summary: last run per skill, open flag counts")
    ap_summary.add_argument("--client-folder", required=True)
    ap_summary.add_argument("--format", dest="fmt", choices=["json", "text"], default="text",
                            help="Output format: text (default) or json")

    ap_resolve = sub.add_parser(
        "resolve",
        help="Mark a specific flag on an existing entry as resolved (post-adviser action)"
    )
    ap_resolve.add_argument("--client-folder", required=True)
    ap_resolve.add_argument("--entry-id", required=True, help="entry_id from the changelog")
    ap_resolve.add_argument("--flag-index", required=True, type=int,
                            help="0-based index of the flag within that entry")
    ap_resolve.add_argument("--resolution", required=True,
                            choices=sorted(VALID_RESOLUTION),
                            help="New resolution status")
    ap_resolve.add_argument("--resolved-by", default="paraplanner_instruction",
                            help="Who resolved it (default: paraplanner_instruction)")
    ap_resolve.add_argument("--detail", default="",
                            help="Optional free-text description of how it was resolved")

    args = ap.parse_args()

    if args.cmd == "append":
        with open(args.entry, "r", encoding="utf-8") as f:
            entry = json.load(f)
        try:
            saved = append_entry(args.client_folder, entry)
        except ValueError as e:
            print(f"ERROR: invalid changelog entry: {e}", file=sys.stderr)
            sys.exit(1)
        print(f"Logged {saved['skill']} run {saved['entry_id']} "
              f"({len(saved['flags'])} flag(s)) -> {_log_path(args.client_folder)}", flush=True)

    elif args.cmd == "read":
        entries = read_entries(args.client_folder, skill=args.skill,
                               unresolved_only=args.unresolved_only, since=args.since)
        if args.fmt == "text":
            print(_render_entries_text(entries))
        else:
            print(json.dumps(entries, indent=2, ensure_ascii=False))

    elif args.cmd == "summary":
        s = summarise(args.client_folder)
        if args.fmt == "json":
            print(json.dumps(s, indent=2, ensure_ascii=False))
        else:
            print(_render_summary_text(s))

    elif args.cmd == "resolve":
        try:
            entry = resolve_flag(
                args.client_folder,
                entry_id=args.entry_id,
                flag_index=args.flag_index,
                resolution=args.resolution,
                resolved_by=args.resolved_by,
                detail=args.detail,
            )
        except ValueError as e:
            print(f"ERROR: {e}", file=sys.stderr)
            sys.exit(1)
        flag = entry["flags"][args.flag_index]
        print(f"Resolved flag[{args.flag_index}] on {args.entry_id}: "
              f"{flag.get('severity','?').upper()} → {args.resolution} "
              f"(by {args.resolved_by})")


if __name__ == "__main__":
    main()
