#!/usr/bin/env python3
"""
overrides.json — the one place a hand correction lives (2026-09-02, Workstream 6d).

Before this, a paraplanner's correction (a re-parsed income figure, a corrected
debt total, a chosen scenario) lived only in edited inputs/changelog entries —
so re-running the pipeline "in place" silently reverted every one of them (the
Lange incident: the SAME income-parsing bug and the SAME missing investment-
property debt had already been manually fixed once, then came straight back on
the next run). An override recorded here is read by every pipeline step and
never gets lost to a re-run.

File: <ClientFolder>/Brightly/overrides.json — a JSON array of:
    {"field": "<name>", "value": <any>, "who": "<person>", "date": "YYYY-MM-DD",
     "reason": "<why>"}

`field` names match the inscalc inputs dict / preflight's resolved keys, e.g.
"annual_gross_income", "other_debts", "years_income_to_leave_family",
"liquid_savings", "ip_benefit_period", "scenario", "recommended_insurer".
Only ONE override per field is meaningful — if more than one entry names the
same field, the LAST one in the file wins (so a correction can be superseded
by a later one without deleting history).
"""
import json
import os


def load_overrides(client_folder):
    """Return the list of override entries for this client, or [] if the file
    doesn't exist or can't be read. Never raises — a missing/corrupt overrides
    file should degrade to "no overrides", not break the pipeline."""
    if not client_folder:
        return []
    path = os.path.join(client_folder, "Brightly", "overrides.json")
    if not os.path.exists(path):
        return []
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except Exception:
        return []


def overrides_by_field(overrides):
    """Collapse a list of override entries to {field: entry}, last-one-wins."""
    out = {}
    for entry in overrides:
        field = entry.get("field")
        if field:
            out[field] = entry
    return out


def get_override_value(overrides, field, default=None):
    """The active override value for `field`, or `default` if none exists."""
    by_field = overrides if isinstance(overrides, dict) else overrides_by_field(overrides)
    entry = by_field.get(field)
    return entry["value"] if entry and "value" in entry else default
