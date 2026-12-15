"""
SOA Tool — Brightday Australia
OpenClaw Skill Processor

Reads:  Fact Finder (.xlsx)      → client data fields
        KYC File Note (.docx)    → risk profile, scope, goals  (optional)
        SOA Template (.docx)     → find & replace {{codes}}
        OFA Template (.docx)     → optional, generated alongside SOA

Outputs: Completed SOA draft (.docx) with all insertions in red font.
         Auto-populated fields left as raw {{code}} for manual adviser completion.
         If OFA template supplied: both SOA and OFA saved individually (no zip).
         All output files are saved to a 'Brightly' subfolder under the client folder.

Usage
-----
  # Extract KYC note data (prints JSON to stdout):
  python3 soatool.py --extract-kyc --kyc-note path/to/kyc.docx

  # Generate SOA (and optionally OFA) from a JSON config:
  python3 soatool.py --config path/to/config.json

Config JSON format:
  {
    "fact_finder":    "/absolute/path/to/ff.xlsx",
    "soa_template":   "/absolute/path/to/soa_template.docx",
    "kyc_note":        "/absolute/path/to/kyc.docx",          // optional
    "ofa_template":   "/absolute/path/to/ofa.docx",         // optional
    "insurance_quote": "/absolute/path/to/ins-summary.doc", // optional — auto-discovered if omitted
    "risk_profile":   "Balanced",
    "scenario":       "2",                              // optional — read from KYC "Scenario: N" if omitted
                                                        // 1=Group→Apply(Partial) 2=UW→Replace(Partial)
                                                        // 3=UW→Maintain(Partial) 4=None→Apply(Full)
                                                        // 5=None→NA(Full) 6=Group→OptIn(Partial) 7=UW→Amend(Partial)
                                                        // rollover_type is ALWAYS derived from scenario — do not set it
    "no_insurance":   false,
    "no_trauma":      false,
    "no_salsac":      false,
    "insurance_only": false,
    "goals": {
      "super":            "",
      "insurance":        "",
      "salary_sacrifice": "",
      "estate_planning":  "",
      "retirement":       ""
    },
    "output_dir": "/absolute/path/to/output"            // optional — defaults to fact_finder's dir
  }

Dependencies:
    pip3 install python-docx python-calamine
"""

from docx import Document
from docx.shared import RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import date, timedelta
import io
import zipfile
import traceback
import re
import copy
import os
import argparse
import json
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "shared"))
import skill_queue as _skill_queue

# ─────────────────────────────────────────────
# SKILL DIRECTORY
# Resolves the location of bundled assets (scenario_library.docx).
# ─────────────────────────────────────────────
SKILL_DIR = os.path.dirname(os.path.abspath(__file__))

# ─────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────
RED   = RGBColor(0xFF, 0x00, 0x00)
BLUE  = RGBColor(0x1D, 0x29, 0x51)   # Brightly suggestions (Space Cadet Blue — brand navy)
BLACK = RGBColor(0x00, 0x00, 0x00)

# Fact Finder tab — column letters for multi-fund fields (up to 6 funds)
# Columns: B=2, D=4, F=6, H=8, J=10, L=12
FUND_COLS = [2, 4, 6, 8, 10, 12]

# Rollover type derived from insurance scenario.
# Scenarios 4 and 5 involve no existing underwritten insurance so the full
# super balance can roll over.  All others retain partial cover to preserve
# existing insurance while the new policy is established.
_SCENARIO_ROLLOVER = {
    "1": "Partial",   # Group insurance → underwritten (Apply)
    "2": "Partial",   # Underwritten → new underwritten (Replace)
    "3": "Partial",   # Underwritten → maintain
    "4": "Full",      # No insurance → underwritten (Apply)
    "5": "Full",      # No insurance, no new insurance (NA)
    "6": "Partial",   # Group insurance → opt in, no new underwriting
    "7": "Partial",   # Underwritten → amend / review
}


# ─────────────────────────────────────────────
# KYC FILE NOTE READER
# ─────────────────────────────────────────────

def read_kyc_note(docx_bytes):
    """
    Parse a KYC File Note (.docx) and return:
        risk_profile  str   (from Paraplanning Request → Risk Profile)
        scope         dict  (super/insurance/salary_sacrifice/estate_planning/retirement → 'in'|'out')
        goals         dict  (5 verbatim goal paragraphs keyed by section)
        meta          dict  (client_name, adviser, meeting_date, platform, model)
    """
    from docx import Document as _DocxDocument
    doc = _DocxDocument(io.BytesIO(docx_bytes))

    sections = []
    current = {"level": 0, "heading": "", "text": ""}
    sections.append(current)

    def _norm_dashes(s):
        return s.replace("—", "-").replace("–", "-").replace("−", "-")

    for p in doc.paragraphs:
        text = p.text.strip()
        style_name = (p.style.name if p.style else "").strip()
        is_h1 = style_name.startswith("Heading 1")
        is_h2 = style_name.startswith("Heading 2")
        is_h3 = style_name.startswith("Heading 3")
        if is_h1 or is_h2 or is_h3:
            current = {"level": 1 if is_h1 else (2 if is_h2 else 3), "heading": text, "text": ""}
            sections.append(current)
        elif text:
            if current["text"]:
                current["text"] += "\n\n"
            current["text"] += text

    def find_section(*keywords, level=None):
        for s in sections:
            h = s["heading"].lower()
            if all(k.lower() in h for k in keywords) and (level is None or s["level"] == level):
                return s
        return None

    risk_profile = ""
    platform     = ""
    model        = ""
    full_doc_text = "\n".join(p.text for p in doc.paragraphs)
    paraplanning = find_section("paraplanning")
    search_body = paraplanning["text"] if paraplanning else full_doc_text
    m = re.search(r"^\s*Platform:\s*(.+?)\s*$",     search_body, re.IGNORECASE | re.MULTILINE)
    if m: platform = m.group(1).strip()
    m = re.search(r"^\s*Risk Profile:\s*(.+?)\s*$", search_body, re.IGNORECASE | re.MULTILINE)
    if m: risk_profile = m.group(1).strip()
    m = re.search(r"^\s*Model:\s*(.+?)\s*$",        search_body, re.IGNORECASE | re.MULTILINE)
    if m: model = m.group(1).strip()
    if paraplanning and not (risk_profile and platform and model):
        if not platform:
            m = re.search(r"^\s*Platform:\s*(.+?)\s*$", full_doc_text, re.IGNORECASE | re.MULTILINE)
            if m: platform = m.group(1).strip()
        if not risk_profile:
            m = re.search(r"^\s*Risk Profile:\s*(.+?)\s*$", full_doc_text, re.IGNORECASE | re.MULTILINE)
            if m: risk_profile = m.group(1).strip()
        if not model:
            m = re.search(r"^\s*Model:\s*(.+?)\s*$", full_doc_text, re.IGNORECASE | re.MULTILINE)
            if m: model = m.group(1).strip()

    GOAL_KEYS = [
        ("super",            ["superannuation goals"]),
        ("insurance",        ["insurance goals"]),
        ("salary_sacrifice", ["super contribution goals"]),
        ("estate_planning",  ["estate planning goals"]),
        ("retirement",       ["retirement goal"]),
    ]

    goals = {}
    scope = {}
    for key, keywords in GOAL_KEYS:
        sect = None
        for kw in keywords:
            sect = find_section(kw, level=3)
            if sect: break
            sect = find_section(kw, level=2)
            if sect: break
        if sect:
            goals[key] = sect["text"].strip()
            heading_norm = _norm_dashes(sect["heading"]).lower()
            if "scoped out" in heading_norm:
                scope[key] = "out"
            elif "scoped in" in heading_norm:
                scope[key] = "in"
            else:
                scope[key] = "in"
        else:
            goals[key] = ""
            scope[key] = "in"

    client_name  = ""
    adviser      = ""
    meeting_date = ""
    m = re.search(r"^\s*Client:\s*(.+?)\s*$",  full_doc_text, re.IGNORECASE | re.MULTILINE)
    if m: client_name = m.group(1).strip()
    m = re.search(r"^\s*Adviser:\s*(.+?)\s*$", full_doc_text, re.IGNORECASE | re.MULTILINE)
    if m: adviser = m.group(1).strip()
    m = re.search(r"^\s*Date:\s*(.+?)\s*$",    full_doc_text, re.IGNORECASE | re.MULTILINE)
    if m: meeting_date = m.group(1).strip()

    # Insurance scenario number (1–7).
    # Written by the paraplanner in the Paraplanning Request section as e.g.:
    #   "Scenario: 2"  or  "Insurance Scenario: 4 - No insurance..."
    # Searched in the paraplanning section first, then the full document.
    scenario = ""
    _SCENARIO_RE = re.compile(r'\bScenario[\s:()\-#]*([1-7])\b', re.IGNORECASE)
    for _body in ([search_body, full_doc_text] if search_body != full_doc_text
                  else [full_doc_text]):
        m = _SCENARIO_RE.search(_body)
        if m:
            scenario = m.group(1)
            break

    # Acclaim flag — "Acclaim" was a purchased book of clients; whether this client is an
    # Acclaim (MDA) client is noted in the KYC file note (not derivable from the Fact
    # Finder). Drives the "no upfront fee — already in a Managed Discretionary Account"
    # note. Best-effort auto-detect from the KYC body; config can override.
    acclaim = bool(re.search(r'\bacclaim\b', full_doc_text, re.IGNORECASE))

    return {
        "risk_profile": risk_profile,
        "scenario":     scenario,
        "scope":        scope,
        "goals":        goals,
        "meta": {
            "client_name":  client_name,
            "adviser":      adviser,
            "meeting_date": meeting_date,
            "platform":     platform,
            "model":        model,
            "acclaim":      acclaim,
        },
    }


# ─────────────────────────────────────────────
# OMNILIFE INSURANCE QUOTE READER
# ─────────────────────────────────────────────

def read_omnilife_quote(docx_bytes):
    """
    Parse an OMNILife insurance summary (.docx converted from .doc) and return
    a substitution dict ready to be merged into the SOA/OFA data map.

    Document structure (produced by OMNILife comparison software):
      Table 0  — Client details
      Table 1  — Comparison summary: ordered list of insurers with premium + score
      Tables 2+ — One 9-table block per insurer (same order as Table 1):
                  [0] Life detail      [1] TPD detail     [2] Trauma detail
                  [3] IP detail        [4] Premium breakdown  [5] Score breakdown
                  [6] Sum Insured projection  [7] Premium projection  [8] Crossover

    Returns codes for:
      Recommended (pos 1): {{RecommendedInsurer}}, {{r1}}–{{r4}}, {{p1}}, {{p2}},
                           {{f1}}, {{waitingperiod}}, {{benefitperiod}}
      Alt 1 (pos 2):       {{altInsurer1}}, {{r1_2}}, {{p2_2}}, {{f2}}
      Alt 2 (pos 3):       {{altInsurer2}}, {{r1_3}}, {{p2_3}}, {{f3}}
    """
    doc = Document(io.BytesIO(docx_bytes))
    tables = doc.tables

    if len(tables) < 2:
        return {}

    def tbl_rows(tbl):
        return [[c.text.strip() for c in row.cells] for row in tbl.rows]

    def find_row(rows, key, col=0):
        """Return first row where rows[i][col] contains key (case-insensitive)."""
        kl = key.lower()
        for row in rows:
            if row and kl in row[col].lower():
                return row
        return None

    def find_value(rows, key):
        """Return the value for `key` from a detail table, checking BOTH label
        positions these tables use: the left label/value pair (col 0/1) and the
        right label/value pair (col 3/4, separated by a blank spacer at col 2) --
        e.g. TPD's row ['Structure', 'Variable age-stepped', '', 'Life Buy Back',
        '1 year']. find_row()/row[1] alone only ever sees the left pair, silently
        missing every right-pair field (Life Buy Back, Premium Waiver on the TPD
        table; Increasing Claim Benefit, IP Features on the IP table) -- found
        2026-09-22 on a real client's TAL quote, where this returned "" for
        all four."""
        kl = key.lower()
        for row in rows:
            if not row:
                continue
            if len(row) > 1 and kl in row[0].lower():
                return row[1]
            if len(row) > 4 and kl in row[3].lower():
                return row[4]
        return None

    # ── Table 1: comparison summary ──────────────────────────────────────────
    summary = tbl_rows(tables[1])
    insurers_ordered = []
    for row in summary[1:]:          # skip header row
        if len(row) >= 4 and row[1]:
            insurers_ordered.append({
                "name":    row[1],   # Policy Name
                "premium": row[2],   # Yearly Premium (= p2)
                "score":   row[3],   # Feature Score (= f*)
            })

    if not insurers_ordered:
        return {}

    # ── Per-insurer blocks (9 tables each, starting after the 2 special tables) ──
    TABLES_PER_INSURER = 9
    BLOCK_OFFSET       = 2

    def parse_block(block_tables):
        """Extract all fields from one insurer's 9-table block."""
        result = {}
        life_rows = tpd_rows = trauma_rows = ip_rows = premium_rows = None

        for t in block_tables:
            rows = tbl_rows(t)
            if not rows or not rows[0]:
                continue
            h = rows[0][0].lower()
            ncols = len(rows[0])
            if h == "life":
                life_rows = rows
            elif "total and permanent" in h:
                tpd_rows = rows
            elif "trauma extension" in h:
                trauma_rows = rows
            elif h == "income protection":
                ip_rows = rows
            elif "product" in h and ncols >= 5:
                # Premium breakdown table (5 columns: Product, Covered Needs,
                # Yearly Super, Yearly Non Super, Yearly Premium)
                premium_rows = rows

        # r1 — Life Sum Insured
        if life_rows:
            row = find_row(life_rows, "Sum Insured")
            if row and len(row) > 1:
                result["r1"] = row[1]

        if life_rows:
            v = find_value(life_rows, "Premium Waiver")
            if v:
                result["life_premium_waiver"] = v

        # r2 — TPD Sum Insured
        if tpd_rows:
            row = find_row(tpd_rows, "Sum Insured")
            if row and len(row) > 1:
                result["r2"] = row[1]
            v = find_value(tpd_rows, "Occupation Type")
            if v:
                result["tpd_occupation_type"] = v
            v = find_value(tpd_rows, "Life Buy Back")
            if v:
                result["tpd_life_buyback"] = v
            v = find_value(tpd_rows, "Premium Waiver")
            if v:
                result["tpd_premium_waiver"] = v

        # r4 — Trauma Sum Insured
        if trauma_rows:
            row = find_row(trauma_rows, "Sum Insured")
            if row and len(row) > 1:
                result["r4"] = row[1]

        # r3, waitingperiod, benefitperiod — from IP table
        if ip_rows:
            row = find_row(ip_rows, "Monthly Benefit")
            if row and len(row) > 1:
                result["r3"] = row[1]
            row = find_row(ip_rows, "Waiting Period")
            if row and len(row) > 1:
                result["waitingperiod"] = row[1]
            row = find_row(ip_rows, "Benefit Period")
            if row and len(row) > 1:
                result["benefitperiod"] = row[1]
            v = find_value(ip_rows, "Increasing Claim Benefit")
            if v:
                result["ip_increasing_claim_benefit"] = v
            v = find_value(ip_rows, "IP Features")
            if v:
                result["ip_features"] = v

        # p1 (before rollover) and p2 (total after rebate) — from premium table
        # The "before rollover" label has a known typo: "rellover"
        if premium_rows:
            row = find_row(premium_rows, "Premium before re")   # matches both spellings
            if row and len(row) > 4:
                result["p1"] = row[4]
            row = find_row(premium_rows, "Total")
            if row and len(row) > 4:
                result["p2"] = row[4]

        return result

    # Parse each insurer block in summary-table order
    insurer_data = []
    for i, ins in enumerate(insurers_ordered):
        start = BLOCK_OFFSET + i * TABLES_PER_INSURER
        end   = min(start + TABLES_PER_INSURER, len(tables))
        if start >= len(tables):
            break
        block_data = parse_block(tables[start:end])
        block_data["name"]  = ins["name"]
        block_data["score"] = ins["score"]
        # Fallback: use summary-table premium if breakdown table didn't parse
        if not block_data.get("p2"):
            block_data["p2"] = ins["premium"]
        insurer_data.append(block_data)

    if not insurer_data:
        return {}

    # ── Build substitution map ────────────────────────────────────────────────
    subs = {}

    # Recommended insurer (position 1 in summary table = top row)
    rec = insurer_data[0]
    subs["{{RecommendedInsurer}}"] = rec.get("name", "")
    subs["{{r1}}"]                 = rec.get("r1", "")
    subs["{{r2}}"]                 = rec.get("r2", "")
    subs["{{r3}}"]                 = rec.get("r3", "")
    subs["{{r4}}"]                 = rec.get("r4", "")
    subs["{{p1}}"]                 = rec.get("p1", "")
    subs["{{p2}}"]                 = rec.get("p2", "")
    subs["{{f1}}"]                 = rec.get("score", "")
    subs["{{waitingperiod}}"]      = rec.get("waitingperiod", "")
    subs["{{benefitperiod}}"]      = rec.get("benefitperiod", "")
    subs["{{lifePremiumWaiver}}"]  = rec.get("life_premium_waiver", "")
    subs["{{tpdOccupationType}}"]  = rec.get("tpd_occupation_type", "")
    subs["{{tpdLifeBuyback}}"]     = rec.get("tpd_life_buyback", "")
    subs["{{tpdPremiumWaiver}}"]   = rec.get("tpd_premium_waiver", "")
    subs["{{ipIncreasingClaimBenefit}}"] = rec.get("ip_increasing_claim_benefit", "")
    subs["{{ipFeatures}}"]         = rec.get("ip_features", "")

    # Alt insurer 1 (position 2)
    # {{altInsurer1}} = product provider name; {{p2_2}} = alternative 1 total premium
    if len(insurer_data) >= 2:
        alt1 = insurer_data[1]
        subs["{{altInsurer1}}"] = alt1.get("name", "")
        subs["{{r1_2}}"]        = alt1.get("r1", "")
        subs["{{p2_2}}"]        = alt1.get("p2", "")
        subs["{{f2}}"]          = alt1.get("score", "")

    # Alt insurer 2 (position 3)
    # {{altInsurer2}} = product provider name; {{p2_3}} = alternative 2 total premium
    if len(insurer_data) >= 3:
        alt2 = insurer_data[2]
        subs["{{altInsurer2}}"] = alt2.get("name", "")
        subs["{{r1_3}}"]        = alt2.get("r1", "")
        subs["{{p2_3}}"]        = alt2.get("p2", "")
        subs["{{f3}}"]          = alt2.get("score", "")

    return subs


def _find_client_root(ff_path, first_name, last_name):
    """
    Walk UP from the Fact Finder's directory to locate the client root folder.

    The insurance summary may live in a sibling subfolder of the FF, so we
    need to start the search from the folder that contains everything for this
    client — typically a folder whose name includes the client's first or last
    name (e.g. "Kendall Kingsley").

    Strategy:
      1. Walk up the directory tree (max 6 levels) looking for a folder whose
         name contains the client's first or last name — that is the client root.
      2. If no named match is found, fall back to the immediate parent of the
         FF's directory (one level up), which is broader than the FF folder
         itself and covers most subfolder structures.
    """
    ff_abs   = os.path.abspath(ff_path)
    fn_first = (first_name or "").lower()
    fn_last  = (last_name  or "").lower()
    current  = os.path.dirname(ff_abs)
    fallback = os.path.dirname(current)   # one level above FF's directory

    for _ in range(6):
        dirname_lower = os.path.basename(current).lower()
        if (fn_first and fn_first in dirname_lower) or \
           (fn_last  and fn_last  in dirname_lower):
            return current
        parent = os.path.dirname(current)
        if parent == current:             # filesystem root — stop
            break
        current = parent

    return fallback if os.path.isdir(fallback) else os.path.dirname(ff_abs)


def _insurance_quote_rank(path):
    """Sort key for choosing among multiple OMNILife quote files. Strongly prefer a name
    containing 'recommended' (the adviser's chosen quote), de-prioritise 'alt'/'alternative',
    skip Word lock/temp files (~$), and tie-break by name for a stable, deterministic pick."""
    n = os.path.basename(path).lower()
    score = 0
    if n.startswith("~$"):                    score += 1000
    if "recommended" in n:                    score -= 100
    if "alt" in n or "alternative" in n:      score += 100
    return (score, n)


def _find_insurance_quote(search_root, first_name, last_name):
    """
    Recursively search search_root for an OMNILife insurance summary file.

    Matches any .doc/.docx file whose name contains both 'insurance' and
    'summary' (case-insensitive) and at least one of the client's names.

    A folder often holds several quotes (e.g. "recommended - …" and "alt 1 - …").
    os.walk order is filesystem-dependent, so returning the first match made the chosen
    insurer/premium non-deterministic between runs. We therefore collect ALL candidates
    and rank them: strongly prefer a name containing 'recommended', avoid 'alt'/'alternative',
    skip Word lock/temp files (~$), and tie-break by name so the result is stable. When more
    than one candidate exists we log the choice so the paraplanner can override via config.
    """
    if not search_root or not os.path.isdir(search_root):
        return None
    fn_first = (first_name or "").lower()
    fn_last  = (last_name  or "").lower()
    candidates = []
    for root, _dirs, files in os.walk(search_root):
        for f in files:
            fl = f.lower()
            if ("insurance" in fl and "summary" in fl
                    and fl.endswith((".doc", ".docx"))):
                if (fn_first and fn_first in fl) or (fn_last and fn_last in fl):
                    candidates.append(os.path.join(root, f))
    if not candidates:
        return None

    candidates.sort(key=_insurance_quote_rank)
    best = candidates[0]
    if len(candidates) > 1:
        print(f"NOTE: {len(candidates)} insurance quotes found; using "
              f"{os.path.basename(best)!r} (others: "
              f"{[os.path.basename(c) for c in candidates[1:]]}). "
              f"Set 'insurance_quote' in the config to override.", file=sys.stderr)
    return best


def _wait_for_stable_file(path, timeout=20.0, interval=0.5):
    """
    Block until `path`'s size stops changing (or `timeout` elapses), before reading it.

    Client documents live in a OneDrive/SharePoint-synced folder. A file a paraplanner
    JUST uploaded can appear in a directory listing before OneDrive has finished
    downloading it locally — reading it at that instant silently yields a truncated
    or empty file, which then fails whatever parser tries to read it next (e.g. an
    OMNILife quote reading as 0 insurers).

    Polling file size is OneDrive-agnostic (no dependency on a specific sync client's
    placeholder API) and good enough: two consecutive equal, non-zero size reads is
    treated as "fully materialized". Never raises — if the file never stabilizes
    within `timeout` it proceeds anyway, so a genuinely-stuck file still fails loudly
    at the read/parse step rather than hanging a run forever.
    """
    import time
    deadline = time.monotonic() + timeout
    last_size = -1
    while time.monotonic() < deadline:
        try:
            size = os.path.getsize(path)
        except OSError:
            time.sleep(interval)
            continue
        if size > 0 and size == last_size:
            return
        last_size = size
        time.sleep(interval)


def _prepare_file_for_read(path):
    """
    Best-effort make `path` safe to open(): wait for it to stop growing, then force
    OneDrive to hydrate it if it's still a cloud-only placeholder.

    These are two distinct OneDrive failure modes and neither alone covers the
    other. _wait_for_stable_file() only catches a file mid-download (its size keeps
    changing). A "Files On-Demand" placeholder that hasn't started downloading at
    all reports its correct, final size immediately — it looks "stable" right
    away — but actually reading its bytes raises OSError (EDEADLK). ensure_hydrated()
    (kycnote's onedrive_hydrate helper, vendored alongside this script) is what
    forces that download and retries/nudges if the provider is wedged.

    This is called explicitly at every read site — not just for config-supplied
    paths — because the OMNILife insurance quote is commonly auto-discovered
    inside this script rather than passed in via config, and never reaches the
    earlier config-keyed hydration loop. Never raises: a file that's still
    genuinely cloud-only after this is left for the caller's own read/parse to
    fail on, loudly.
    """
    _wait_for_stable_file(path)
    try:
        from onedrive_hydrate import ensure_hydrated
        ensure_hydrated(path, min_bytes=1)
    except Exception:
        pass  # hydration helper unavailable — fall through to the read.


def _beneficiary_example_clause(marital_status):
    """The BDBN recommendation's example beneficiary, or "" to drop the clause.

    2026-09-06: the master template hardcoded "— for example, your spouse —"
    regardless of marital status. Brightly's own review annotation flagged this
    as wrong on several real single/de facto clients checked during a live
    triage (all with no spouse). Married -> "spouse"; de facto -> "de facto
    partner"; anything else (single, divorced, widowed, separated, unstated)
    has no partner to use as an example, so the clause is dropped rather than
    guessed."""
    m = (marital_status or "").strip().lower()
    if m == "married":
        return " — for example, your spouse —"
    if m in ("de facto", "defacto", "de-facto"):
        return " — for example, your de facto partner —"
    return ""


# 2026-09-06: read_kyc_note()'s goal fields ({{SuperGoal}} etc.) are the RAW KYC
# section text verbatim — whatever the paraplanner typed under "Superannuation
# Goals" or found by the text-pattern fallback. Confirmed on two independent real
# clients: unedited narrative — including a direct client quote containing
# profanity — reached the client-facing "Your Goals and Objectives" section
# unchanged, and had to be manually rewritten by the adviser before the SOA could
# go out. A small, explicit word list, masked unconditionally as defense in depth
# (regardless of whether the flag below also fires).
_GOAL_PROFANITY_RE = re.compile(
    r"\b(fuck(?:ing|ed)?|shit|bullshit|crap|damn|bloody|bastard)\b", re.IGNORECASE)

# Heuristic for "this reads like unedited KYC narrative, not a client-ready goal
# statement" — a first/second-person narrative marker (the paraplanner's own
# write-up of what the client said) combined with a quoted fragment (the client's
# literal words) or simply being long. None of this can reliably REWRITE the text
# into something client-ready — that needs a human (or an LLM reasoning pass this
# plain script doesn't have) — so it's flagged, matching this codebase's existing
# "⚑ Brightly Review:" convention for a quality issue the tool noticed but can't
# safely resolve itself, rather than silently passed through looking finished.
_GOAL_NARRATIVE_RE = re.compile(
    r"\byou\s+(mentioned|said|described|confirmed|were|currently\s+hold|indicated)\b",
    re.IGNORECASE)
_GOAL_QUOTE_RE = re.compile(r"[\"“”'‘’][^\"“”'‘’]{8,}[\"“”'‘’]")


def _sanitize_goal_text(text):
    """Mask profanity unconditionally, then flag (never silently pass through)
    text that reads like unedited KYC narrative rather than a short, client-ready
    goal statement. Never raises; "" in, "" out."""
    text = text or ""
    if not text.strip():
        return text
    text = _GOAL_PROFANITY_RE.sub(lambda m: m.group(0)[0] + "*" * (len(m.group(0)) - 1), text)
    looks_like_narrative = (
        _GOAL_NARRATIVE_RE.search(text) or _GOAL_QUOTE_RE.search(text)
        or len(text.split()) > 40)
    if looks_like_narrative and not text.lstrip().startswith("⚑"):
        text = ("⚑ Brightly Review: the text below is unedited KYC narrative, not "
                "a client-ready goal statement — rewrite as 1-2 concise sentences "
                "before this goes to the client.\n\n" + text)
    return text


def _convert_doc_to_bytes(path):
    """
    Return the contents of a Word file as .docx bytes.

    For .docx files: reads directly.
    For .doc files:
      1. LibreOffice soffice (preferred on all platforms — preserves tables)
      2. macOS textutil (fallback when LibreOffice is not installed)

    textutil is intentionally tried LAST because it strips complex table
    structures from OMNILife .doc files, causing read_omnilife_quote() to
    return {} even though the conversion "succeeds".

    Raises RuntimeError if all converters fail.
    """
    import subprocess, tempfile, sys as _sys

    _prepare_file_for_read(path)

    if path.lower().endswith(".docx"):
        with open(path, "rb") as f:
            return f.read()

    with tempfile.TemporaryDirectory() as tmpdir:
        # ── 1. LibreOffice (best fidelity, preserves tables) ──────────────────
        try:
            r = subprocess.run(
                ["soffice", "--headless", "--convert-to", "docx",
                 "--outdir", tmpdir, path],
                capture_output=True,
            )
            if r.returncode == 0:
                for fn in os.listdir(tmpdir):
                    if fn.endswith(".docx"):
                        with open(os.path.join(tmpdir, fn), "rb") as f:
                            return f.read()
        except FileNotFoundError:
            pass  # soffice not installed — try the next converter

        # ── 2. Windows: MS Word via COM (native, preserves tables) ────────────
        if _sys.platform == "win32":
            def _word_pids():
                try:
                    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE",
                                        "/FO", "CSV", "/NH"], capture_output=True, text=True)
                    return set(re.findall(r'"WINWORD\.EXE","(\d+)"', r.stdout))
                except Exception:
                    return set()
            try:
                import win32com.client as _w32
                import pythoncom, gc as _gc
            except Exception:
                _w32 = None
            for _attempt in (1, 2):   # a lingering Word from a prior run can fail attempt 1
                if _w32 is None:
                    break
                before = _word_pids()
                pythoncom.CoInitialize()
                word = doc = None
                out = os.path.abspath(os.path.join(tmpdir, f"out{_attempt}.docx"))
                try:
                    word = _w32.DispatchEx("Word.Application")  # isolated instance
                    word.Visible = False
                    word.DisplayAlerts = 0
                    doc = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
                    doc.SaveAs2(out, FileFormat=16)   # 16 = wdFormatDocumentDefault (.docx)
                    doc.Close(False)
                except Exception as _e:
                    if _attempt == 2:
                        print(f"[word-com] {type(_e).__name__}: {_e}", file=_sys.stderr)
                finally:
                    if word is not None:
                        try: word.Quit()
                        except Exception: pass
                    word = doc = None
                    _gc.collect()
                    pythoncom.CoUninitialize()
                    # terminate only the Word instance(s) WE spawned, if any lingered
                    for pid in (_word_pids() - before):
                        subprocess.run(["taskkill", "/F", "/PID", pid], capture_output=True)
                if os.path.exists(out):
                    with open(out, "rb") as f:
                        return f.read()

        # ── 3. macOS textutil (fallback — plain-text fidelity only) ───────────
        if _sys.platform == "darwin":
            out = os.path.join(tmpdir, "out.docx")
            r = subprocess.run(
                ["textutil", "-convert", "docx", "-output", out, path],
                capture_output=True,
            )
            if r.returncode == 0 and os.path.exists(out):
                with open(out, "rb") as f:
                    return f.read()

    raise RuntimeError(
        f"Could not convert {path!r} to .docx — "
        "install LibreOffice for reliable .doc conversion "
        "(brew install --cask libreoffice on macOS)."
    )


# ─────────────────────────────────────────────
# SCENARIO TRAINING DOCUMENT (LIBRARY) READER
# ─────────────────────────────────────────────

SCENARIO_MARKER_RE = re.compile(
    r'\{\{Scenario([1-7])(?:([a-z])|(optIn|AdviceLimitation))\}\}',
    re.IGNORECASE,   # tolerate case typos in template markers (e.g. "optin")
)

def _get_para_text(el):
    return "".join(t.text or "" for t in el.iter(qn('w:t')))


def read_scenario_library(docx_bytes):
    """
    Parse the Scenario Training .docx into a dict of marker -> [body XML elements].
    Returns: dict { '{{Scenario1a}}': [<w:p>, <w:tbl>, ...], ... }
    """
    from docx import Document as _DocxDocument
    doc = _DocxDocument(io.BytesIO(docx_bytes))
    body = doc.element.body

    library = {}
    current_marker = None
    current_elements = []

    SECTION_DIVIDER_RE = re.compile(r'^\s*Scenario\s*-\s*\(\s*[1-7]\s*\)\s*-', re.IGNORECASE)

    for el in list(body):
        tag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
        if tag == 'sectPr':
            continue
        text = _get_para_text(el) if tag in ('p', 'tbl') else ""
        if tag == 'p' and SECTION_DIVIDER_RE.match(text):
            if current_marker:
                library[current_marker] = current_elements
            current_marker = None
            current_elements = []
            continue
        m = SCENARIO_MARKER_RE.search(text) if tag == 'p' else None
        if m:
            if current_marker:
                library[current_marker] = current_elements
            current_marker = m.group()
            current_elements = []
            continue
        if current_marker:
            current_elements.append(el)

    if current_marker:
        library[current_marker] = current_elements

    return library


def _load_bundled_scenario_library():
    """Load the bundled scenario_library.docx from the skill directory."""
    try:
        path = os.path.join(SKILL_DIR, "scenario_library.docx")
        if os.path.exists(path):
            with open(path, "rb") as f:
                return read_scenario_library(f.read())
    except Exception:
        pass
    return None


DEFAULT_SCENARIO_LIBRARY = _load_bundled_scenario_library()


def _load_scenario_rel_map():
    """Map the scenario library's document relationships {rId: (reltype, target, is_external)}.
    Injected body content (e.g. hyperlinks) references these rIds; they must be re-created in
    the TARGET package or Word reports the file corrupted (the rId resolves to a different
    relationship there)."""
    try:
        import zipfile
        path = os.path.join(SKILL_DIR, "scenario_library.docx")
        z = zipfile.ZipFile(path)
        RE = "{http://schemas.openxmlformats.org/package/2006/relationships}"
        root = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        return {r.get("Id"): (r.get("Type"), r.get("Target"), r.get("TargetMode") == "External")
                for r in root.findall(f"{RE}Relationship")}
    except Exception:
        return {}


SCENARIO_REL_MAP = _load_scenario_rel_map()
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _remap_injected_rels(el, doc):
    """For a copied scenario element, re-point every relationship reference (hyperlinks etc.)
    at a freshly-created relationship in the target package. External targets (URLs) are
    re-related; anything unresolvable has its reference removed so it can't corrupt the file."""
    from docx.oxml.ns import qn as _qn
    for node in el.iter():
        for attr in ("r:id", "r:embed", "r:link"):
            rid = node.get(_qn(attr))
            if not rid:
                continue
            info = SCENARIO_REL_MAP.get(rid)
            if info and info[2]:                       # external (hyperlink/URL) → re-relate
                reltype, target, _ = info
                try:
                    node.set(_qn(attr), doc.part.relate_to(target, reltype, is_external=True))
                    continue
                except Exception:
                    pass
            # internal or unresolvable → drop the dangling reference (keeps display text)
            del node.attrib[_qn(attr)]

# Bundled risk-allocation generator (master template {{RiskAllocationTable}}).
# Guarded: if the module or openpyxl is unavailable the marker is simply left in place.
try:
    import build_risk_allocation as _risk_alloc
except Exception:
    _risk_alloc = None

# Bundled comment stripper — removes Word review comments from every generated SOA.
try:
    import strip_comments as _strip_comments
except Exception:
    _strip_comments = None

# Fee-comparison sequencing — runs client-fee-comparison BEFORE generation to feed
# dash_costs_more and splice the {{PlatformProductTable}} fee table.
try:
    import fee_integration as _fee_int
except Exception:
    _fee_int = None

# Platform library — injects the correct platform x model PDS/TMD reference tables.
try:
    import platform_library as _plat_lib
except Exception:
    _plat_lib = None

# Holdings generator — splits the client's balance across the model's underlying securities.
try:
    import build_holdings as _holdings
except Exception:
    _holdings = None


# ─────────────────────────────────────────────
# INFLATION-ADJUSTED GROWTH TABLE
# ─────────────────────────────────────────────

_INFLATION_SCENARIOS = [
    (0.0,    "No inflation"),
    (0.025,  "2.5% inflation*"),
    (0.0275, "2.75% inflation**"),
    (0.04,   "4.0% inflation***"),
]

_GROSS_RETURNS = [0.025, 0.05, 0.075, 0.10, 0.125, 0.15]
_RETURN_LABELS = ["2.5%", "5%", "7.5%", "10%", "12.5%", "15%"]


def _net_rate(gross_return, inflation):
    """Net real rate after 15% tax on gains, 1% annual fee, and inflation."""
    return gross_return * 0.85 - 0.01 - inflation


def build_inflation_growth_table_elements(balance, years):
    """
    Build the inflation-adjusted growth projection as REAL Word table XML elements.
    Returns a list of body-level elements ready to splice into the document:
        [<w:tbl>, <w:p assumptions footer>]
    Returns an empty list if inputs are invalid (table won't be inserted; marker stripped).

    Table styling:
      - Navy header row (#1D2951) with white bold text
      - Alternating row shading on data rows (#F2F2F2 light gray)
      - Currency cells right-aligned, label cells left-aligned
      - Width: ~9000 DXA (full content width at 1" margins)
    """
    if not balance or balance <= 0 or not years or years < 1:
        return []
    try:
        years   = int(years)
        balance = float(balance)
    except (TypeError, ValueError):
        return []

    from lxml import etree
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    NAVY       = "1D2951"
    LIGHT_GRAY = "F2F2F2"
    TEXT_NAVY  = "1D2951"
    TEXT_MUTED = "1D2951"

    col_widths = [1972] + [1372] * 6   # 1972 + 6×1372 = 10204 = full usable width (A4, 0.59" margins)

    def E(tag, attrs=None):
        el = etree.Element(f"{{{W}}}{tag}")
        if attrs:
            for k, v in attrs.items():
                el.set(f"{{{W}}}{k}", str(v))
        return el

    def make_cell(width_dxa, text, *, bold=False, color=TEXT_NAVY, fill=None, align="left"):
        tc   = E("tc")
        tcPr = E("tcPr"); tc.append(tcPr)
        tcPr.append(E("tcW", {"w": str(width_dxa), "type": "dxa"}))
        if fill:
            tcPr.append(E("shd", {"fill": fill, "val": "clear"}))
        tcPr.append(E("noWrap"))            # keep dollar amounts on one line
        tcPr.append(E("vAlign", {"val": "center"}))
        p   = E("p")
        pPr = E("pPr"); p.append(pPr)
        pPr.append(E("jc",      {"val": align}))
        pPr.append(E("spacing", {"after": "0"}))
        r   = E("r")
        rPr = E("rPr"); r.append(rPr)
        if bold:
            rPr.append(E("b"))
        rPr.append(E("color", {"val": color}))
        rPr.append(E("sz",    {"val": "22"}))   # 11pt Calibri to match the document body
        rPr.append(E("rFonts", {"ascii": "Calibri", "hAnsi": "Calibri"}))
        t = E("t"); t.text = text
        r.append(t); p.append(r); tc.append(p)
        return tc

    # ── <w:tbl> ──
    tbl   = E("tbl")
    tblPr = E("tblPr"); tbl.append(tblPr)
    tblPr.append(E("tblW", {"w": "10204", "type": "dxa"}))
    tblBorders = E("tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = E(side)
        b.set(f"{{{W}}}val",   "single")
        b.set(f"{{{W}}}sz",    "4")
        b.set(f"{{{W}}}color", "CCCCCC")
        tblBorders.append(b)
    tblPr.append(tblBorders)
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    tblPr.append(E("tblLayout", {"type": "fixed"}))

    tblGrid = E("tblGrid"); tbl.append(tblGrid)
    for w in col_widths:
        tblGrid.append(E("gridCol", {"w": str(w)}))

    # ── Header row ──
    tr   = E("tr")
    trPr = E("trPr"); tr.append(trPr)
    trPr.append(E("tblHeader"))
    tr.append(make_cell(col_widths[0], "Inflation Scenario",
                        bold=True, color="FFFFFF", fill=NAVY, align="left"))
    for i, label in enumerate(_RETURN_LABELS):
        tr.append(make_cell(col_widths[i + 1], label,
                            bold=True, color="FFFFFF", fill=NAVY, align="right"))
    tbl.append(tr)

    # ── Data rows ──
    for row_idx, (inflation, infl_label) in enumerate(_INFLATION_SCENARIOS):
        tr   = E("tr")
        fill = LIGHT_GRAY if row_idx % 2 == 0 else None
        tr.append(make_cell(col_widths[0], infl_label,
                            bold=False, color="000000", fill=fill, align="left"))
        for i, gross in enumerate(_GROSS_RETURNS):
            projected = balance * ((1 + _net_rate(gross, inflation)) ** years)
            tr.append(make_cell(col_widths[i + 1], f"${projected:,.0f}",
                                bold=False, color="000000", fill=fill, align="right"))
        tbl.append(tr)

    # ── Assumptions footer paragraph (italic, small, muted) ──
    p   = E("p")
    pPr = E("pPr"); p.append(pPr)
    pPr.append(E("spacing", {"before": "120", "after": "120"}))
    r   = E("r")
    rPr = E("rPr"); r.append(rPr)
    rPr.append(E("i"))
    rPr.append(E("sz",     {"val": "16"}))          # 8pt
    rPr.append(E("color",  {"val": TEXT_MUTED}))
    rPr.append(E("rFonts", {"ascii": "Calibri", "hAnsi": "Calibri"}))
    t = E("t")
    t.text = (f"Assumptions: {years} years to retirement | "
              "1% p.a. fee | 15% tax on gains | No contributions | No additional fees")
    r.append(t); p.append(r)

    return [tbl, p]


def scenario_marker_present(doc, marker):
    """Return True if any body paragraph contains the given marker text."""
    body = doc.element.body
    for el in list(body):
        if el.tag.split('}')[-1] != 'p':
            continue
        if marker in _get_para_text(el):
            return True
    return False


def insert_inflation_growth_table(doc, balance, years):
    """
    Find ALL {{InflationGrowthTable}} marker paragraphs and replace each with
    the real Word table built by build_inflation_growth_table_elements().
    Templates may contain two markers (e.g. one per scenario block), so all
    occurrences are replaced.
    If balance/years are invalid the marker paragraphs are still removed (clean output).
    """
    if not scenario_marker_present(doc, "{{InflationGrowthTable}}"):
        return
    body = doc.element.body
    # Collect all marker elements first — modifying the tree while iterating is unsafe
    markers = [
        el for el in list(body)
        if (el.tag.split('}')[-1] if '}' in el.tag else el.tag) == 'p'
        and "{{InflationGrowthTable}}" in _get_para_text(el)
        and el.getparent() is not None
    ]
    for el in markers:
        # Build a fresh set of elements for each marker (lxml nodes can't be reused)
        elements = build_inflation_growth_table_elements(balance, years)
        parent = el.getparent()
        idx = list(parent).index(el)
        for i, new_el in enumerate(elements):
            parent.insert(idx + 1 + i, new_el)
        parent.remove(el)


def build_current_super_table_elements(funds_data):
    """
    Build a per-fund 'Your Current Super' Word table from the _funds_data list.

    Produces one navy-header section per fund, with rows for type, balance,
    insurance policy, and (when insurance is present) life/TPD/IP/waiting/
    benefit period/premiums.

    Returns a list of lxml elements ready to be spliced into the document body.
    """
    from lxml import etree
    W      = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    NAVY   = "1D2951"
    LGRAY  = "F2F2F2"
    WHITE  = "FFFFFF"
    DGRAY  = "D9D9D9"

    def qn(tag):
        return f"{{{W}}}{tag}"

    def _rpr(bold=False, color="000000", sz=20, font="Calibri"):
        rPr = etree.SubElement(etree.Element("_"), qn("rPr"))
        rPr.tag = qn("rPr")
        if bold:
            b = etree.SubElement(rPr, qn("b"))
        col_el = etree.SubElement(rPr, qn("color"))
        col_el.set(qn("val"), color)
        sz_el = etree.SubElement(rPr, qn("sz"))
        sz_el.set(qn("val"), str(sz))
        szCs = etree.SubElement(rPr, qn("szCs"))
        szCs.set(qn("val"), str(sz))
        f_el = etree.SubElement(rPr, qn("rFonts"))
        f_el.set(qn("ascii"), font)
        f_el.set(qn("hAnsi"), font)
        return rPr

    def _shd(hex_fill):
        shd = etree.Element(qn("shd"))
        shd.set(qn("val"), "clear")
        shd.set(qn("color"), "auto")
        shd.set(qn("fill"), hex_fill)
        return shd

    def _make_cell(text, bold=False, bg=None, fg="000000", sz=20, indent=False):
        tc   = etree.Element(qn("tc"))
        tcPr = etree.SubElement(tc, qn("tcPr"))
        if bg:
            tcPr.append(_shd(bg))
        p  = etree.SubElement(tc, qn("p"))
        pPr = etree.SubElement(p, qn("pPr"))
        if indent:
            ind = etree.SubElement(pPr, qn("ind"))
            ind.set(qn("left"), "360")
        r  = etree.SubElement(p, qn("r"))
        rPr = _rpr(bold=bold, color=fg, sz=sz, font="Calibri")
        r.append(rPr)
        t  = etree.SubElement(r, qn("t"))
        t.text = text
        if text and (text[0] == " " or text[-1] == " "):
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return tc

    def _make_row(label, value, bg=LGRAY, label_bold=True, indent=False):
        tr   = etree.Element(qn("tr"))
        tc1  = _make_cell(label, bold=label_bold, bg=bg, indent=indent)
        tc2  = _make_cell(value, bold=False, bg=bg)
        tr.append(tc1)
        tr.append(tc2)
        return tr

    def _make_header_row(fund_name):
        tr   = etree.Element(qn("tr"))
        tc   = _make_cell(fund_name, bold=True, bg=NAVY, fg=WHITE, sz=22)
        # Span both columns
        tcPr = tc.find(qn("tcPr"))
        gridSpan = etree.SubElement(tcPr, qn("gridSpan"))
        gridSpan.set(qn("val"), "2")
        tr.append(tc)
        return tr

    def _make_spacer_row():
        tr  = etree.Element(qn("tr"))
        for _ in range(2):
            tc  = etree.Element(qn("tc"))
            tcPr = etree.SubElement(tc, qn("tcPr"))
            tcPr.append(_shd(WHITE))
            tc_h = etree.SubElement(tcPr, qn("tcH"))
            tc_h.set(qn("val"), "120")
            tc_h.set(qn("type"), "exact")
            p = etree.SubElement(tc, qn("p"))
            tr.append(tc)
        return tr

    tbl = etree.Element(qn("tbl"))

    # Table properties — full width, no outer border, simple inner grid
    tblPr = etree.SubElement(tbl, qn("tblPr"))
    tblW  = etree.SubElement(tblPr, qn("tblW"))
    tblW.set(qn("w"),    "9360")
    tblW.set(qn("type"), "dxa")
    tblBorders = etree.SubElement(tblPr, qn("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(tblBorders, qn(side))
        b.set(qn("val"),   "none" if side in ("top","left","bottom","right") else "single")
        b.set(qn("sz"),    "4")
        b.set(qn("space"), "0")
        b.set(qn("color"), "CCCCCC")

    # Column widths: label ~40%, value ~60%
    tblGrid = etree.SubElement(tbl, qn("tblGrid"))
    for w in (3744, 5616):
        gc = etree.SubElement(tblGrid, qn("gridCol"))
        gc.set(qn("w"), str(w))

    for i, fund in enumerate(funds_data):
        if i > 0:
            tbl.append(_make_spacer_row())

        tbl.append(_make_header_row(fund["name"]))
        tbl.append(_make_row("Type",            fund["type"],             bg=LGRAY))
        tbl.append(_make_row("Current Balance", fund["balance"],          bg=WHITE))

        if fund["has_insurance"]:
            tbl.append(_make_row("Insurance Policy",  fund["insurance_policy"], bg=LGRAY))
            if fund["life"]:
                tbl.append(_make_row("Life Insurance",    fund["life"],          bg=WHITE))
            if fund["tpd"]:
                tbl.append(_make_row("TPD Insurance",     fund["tpd"],           bg=LGRAY))
            if fund["ip_month"]:
                tbl.append(_make_row("Income Protection", fund["ip_month"],      bg=WHITE))
            if fund["ip_wait"]:
                tbl.append(_make_row("- Waiting Period",  fund["ip_wait"],       bg=LGRAY, label_bold=False, indent=True))
            if fund["ip_benefit"]:
                tbl.append(_make_row("- Benefit Period",  fund["ip_benefit"],    bg=WHITE, label_bold=False, indent=True))
            if fund["premiums"]:
                tbl.append(_make_row("Insurance Premiums", fund["premiums"],     bg=LGRAY))
        else:
            tbl.append(_make_row("Insurance Policy", "None", bg=LGRAY))

    return [tbl]


def insert_current_super_table(doc, funds_data):
    """
    Find ALL {{tbl_CurrentSuperFundsRiskProfilePerformance}} marker paragraphs
    and replace each with a per-fund Current Super table.
    """
    if not funds_data:
        return
    if not scenario_marker_present(doc, "{{tbl_CurrentSuperFundsRiskProfilePerformance}}"):
        return
    body = doc.element.body
    markers = [
        el for el in list(body)
        if (el.tag.split('}')[-1] if '}' in el.tag else el.tag) == 'p'
        and "{{tbl_CurrentSuperFundsRiskProfilePerformance}}" in _get_para_text(el)
        and el.getparent() is not None
    ]
    for el in markers:
        elements = build_current_super_table_elements(funds_data)
        parent = el.getparent()
        idx = list(parent).index(el)
        for i, new_el in enumerate(elements):
            parent.insert(idx + 1 + i, new_el)
        parent.remove(el)


# ─────────────────────────────────────────────
# FACT FINDER READER
# ─────────────────────────────────────────────

def read_fact_finder(xlsx_bytes, risk_profile, no_insurance_flag,
                     no_trauma_flag=False, no_salsac_flag=False,
                     insurance_only_flag=False, scenario="",
                     goal_overrides=None, rollover_type="", platform="", acclaim=False,
                     dash_costs_more=None):
    """
    Read the Fact Finder xlsx and return:
        data dict         { "{{CODE}}": "value" }
        conditionals dict { "DELETE_KEY": True/False }
    """
    from python_calamine import CalamineWorkbook
    cal_wb   = CalamineWorkbook.from_filelike(io.BytesIO(xlsx_bytes))
    sheet    = cal_wb.get_sheet_by_name("Fact Finder")
    raw_rows = sheet.to_python(skip_empty_area=False)

    cell_data = {}
    for r_idx, row in enumerate(raw_rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            cell_data[(r_idx, c_idx)] = val

    # ── Type Here fallback (newer template format) ─────────────────────────────
    # In newer Fact Finder templates the "Fact Finder" sheet is a label-only
    # display sheet; the adviser fills data into "Type Here" (col C).  Detect
    # this by checking whether first_name (FF row 11 col 2) is absent.
    if not cell_data.get((11, 2)):
        try:
            th_sheet  = cal_wb.get_sheet_by_name("Type Here")
            th_raw    = th_sheet.to_python(skip_empty_area=False)
            th_data   = {}
            for _r, _row in enumerate(th_raw):
                for _c, _val in enumerate(_row):
                    th_data[(_r, _c)] = _val

            def _th(r0, c0):
                """Return a TH value (0-indexed) or None if absent/placeholder."""
                v = th_data.get((r0, c0))
                if v is None:
                    return None
                if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) == 0.0:
                    return None
                if isinstance(v, str) and v.strip() in ("", "-", "None", "0", "0.0"):
                    return None
                return v

            # Mapping: (FF 1-indexed row, FF 1-indexed col) → (TH 0-indexed row, TH 0-indexed col)
            # FF col 2 = column B (where values live in the old Fact Finder sheet)
            # TH col 2 = column C (where the adviser types answers)
            _TH_MAP = {
                (10, 2): (7,   2),   # Title
                (11, 2): (8,   2),   # First Name
                (12, 2): (9,   2),   # Middle Name
                (13, 2): (10,  2),   # Last Name
                (15, 2): (12,  2),   # Date of Birth
                (16, 2): (13,  2),   # Phone
                (17, 2): (14,  2),   # Email
                (18, 2): (40,  2),   # Address line 1
                (19, 2): (41,  2),   # Suburb
                (20, 2): (42,  2),   # State
                (21, 2): (43,  2),   # Postcode
                (23, 2): (35,  2),   # Employment Status
                (28, 2): (17,  2),   # Occupation
                (32, 2): (18,  2),   # Gross Income p.a.
                (34, 2): (20,  2),   # SGC %
                (35, 2): (21,  2),   # Salary Sacrifice p.a.
                (36, 2): (22,  2),   # Personal Deductible Contributions
                (37, 2): (23,  2),   # Non-Concessional Contributions
                (8,  2): (27,  2),   # Age to access super
                (9,  2): (28,  2),   # Retirement age (if different)
                (45, 2): (130, 2),   # Marital Status
                (46, 2): (131, 2),   # Spouse Name (truthy → has_spouse)
                (47, 2): (132, 2),   # Spouse DOB
                (49, 2): (134, 2),   # Spouse Income
                (50, 2): (135, 2),   # Spouse super balance
                (71, 2): (119, 2),   # Liquid assets value
                (73, 2): (121, 2),   # Primary Residence value
                (74, 2): (122, 2),   # Primary Residence debt
                (75, 2): (123, 2),   # Investment Property count
                (76, 2): (124, 2),   # Investment Property value
                (77, 2): (125, 2),   # Investment Property debt
                (78, 2): (126, 2),   # Other Asset 1 name
                (79, 2): (127, 2),   # Other Asset 1 value
                (80, 2): (128, 2),   # Other Debt 1 name
                (81, 2): (129, 2),   # Other Debt 1 value
                # Super Fund 1 data (FUND_COL 2 = col B in FF = Fund 1)
                (92,  2): (54, 2),   # Super/fund name
                (93,  2): (59, 2),   # Investment option name
                (94,  2): (55, 2),   # Account balance
                (97,  2): (60, 2),   # 5yr rolling average net of fees
                (99,  2): (58, 2),   # Receiving contributions?
                (100, 2): (63, 2),   # Insurance paid by this fund?
                (101, 2): (64, 2),   # Approx. insurance commencement
                (102, 2): (65, 2),   # Life insurance sum insured
                (103, 2): (66, 2),   # TPD sum insured
                (104, 2): (67, 2),   # IP monthly benefit
                (105, 2): (68, 2),   # IP wait period
                (106, 2): (69, 2),   # IP benefit period
                (107, 2): (70, 2),   # Annual premium
                (108, 2): (71, 2),   # Default/Medically Underwritten?
                (109, 2): (72, 2),   # External rollovers?
                (112, 2): (75, 2),   # Existing nomination?
            }

            # Fund 2, 3, 4 … (TH uses sequential cols 3,4,5…; FF uses cols 4,6,8…)
            _FUND_FF_ROWS = [92, 93, 94, 97, 99, 100, 101, 102, 103, 104, 105, 106, 107, 108, 109, 112]
            _FUND_TH_ROWS = [54, 59, 55, 60, 58, 63, 64,  65,  66,  67,  68,  69,  70,  71,  72,  75]
            for _ff_col, _th_col in [(4, 3), (6, 4), (8, 5), (10, 6), (12, 7)]:
                for _ff_row, _th_row in zip(_FUND_FF_ROWS, _FUND_TH_ROWS):
                    _TH_MAP[(_ff_row, _ff_col)] = (_th_row, _th_col)

            # Apply: only overwrite if FF cell is empty
            for (_ff_r, _ff_c), (_th_r, _th_c) in _TH_MAP.items():
                if not cell_data.get((_ff_r, _ff_c)):
                    v = _th(_th_r, _th_c)
                    if v is not None:
                        cell_data[(_ff_r, _ff_c)] = v

        except Exception:
            pass  # If Type Here sheet is absent or malformed, continue with what we have
    # ── end Type Here fallback ─────────────────────────────────────────────────

    def cell(row, col):
        v = cell_data.get((row, col))
        if v is None:
            return ""
        if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) == 0:
            return ""
        s = str(v).strip()
        if s in ("", "0", "0.0", "00:00:00", "#REF!", "None"):
            return ""
        return s

    def cells_across(row, cols=FUND_COLS):
        return [cell(row, c) for c in cols if cell(row, c)]

    def join_funds(row, sep=", "):
        vals = cells_across(row)
        return sep.join(vals) if vals else ""

    def sum_funds(row):
        total = 0
        for c in FUND_COLS:
            v = cell_data.get((row, c))
            try:
                total += float(str(v).replace(",", "").replace("$", ""))
            except Exception:
                pass
        return total

    def currency(row, col):
        v = cell_data.get((row, col))
        if v is None:
            return ""
        try:
            n = float(str(v).replace(',', '').replace('$', ''))
        except (ValueError, TypeError):
            return ""
        if n == 0:
            return ""
        return f"${n:,.2f}" if n != int(n) else f"${n:,.0f}"

    def currency_sum(row):
        s = sum_funds(row)
        if not s:
            return ""
        return f"${s:,.2f}" if s != int(s) else f"${s:,.0f}"

    def age_from_dob(row, col=2):
        v = cell_data.get((row, col))
        if not v:
            return None
        try:
            from datetime import datetime
            if hasattr(v, 'year'):
                dob = v
            else:
                for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
                    try:
                        dob = datetime.strptime(str(v), fmt)
                        break
                    except ValueError:
                        continue
                else:
                    return None
            today = date.today()
            return today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))
        except Exception:
            return None

    def _whole_num(s):
        if not s:
            return s
        try:
            n = float(s)
            return str(int(n)) if n == int(n) else str(s)
        except (ValueError, TypeError):
            return str(s)

    def format_au_phone(raw):
        if not raw:
            return ""
        s = str(raw)
        if s.endswith(".0"):
            s = s[:-2]  # strip float suffix from Excel-stored numbers
        digits = "".join(c for c in s if c.isdigit())
        if len(digits) == 11 and digits.startswith("61"):
            digits = "0" + digits[2:]
        if len(digits) == 9:  # AU mobile missing leading zero
            digits = "0" + digits
        if len(digits) == 10 and digits.startswith("0"):
            return f"{digits[:4]} {digits[4:7]} {digits[7:]}"
        return s.strip()

    def format_date(row, col=2):
        v = cell_data.get((row, col))
        if not v:
            return ""
        try:
            if hasattr(v, 'strftime'):
                if v.year == 1900 and v.month == 1 and v.day == 1:
                    return ""  # Excel stores empty date cells as the epoch zero-date
                return v.strftime("%d/%m/%Y")
            # Reject non-date strings that python-calamine returns for empty time cells
            s = str(v).strip()
            if s in ("00:00:00", "0", "0.0", ""):
                return ""
            return s
        except Exception:
            return str(v)

    # ── Personal Details ──
    title       = cell(10, 2)
    first_name   = cell(11, 2)
    middle_name  = cell(12, 2)
    last_name    = cell(13, 2)
    full_name    = " ".join(p for p in [first_name, middle_name, last_name] if p)
    dob_str     = format_date(15, 2)
    age         = age_from_dob(15, 2)
    phone       = format_au_phone(cell(16, 2))
    email       = cell(17, 2)
    address_parts = [_whole_num(p) for p in [cell(18,2), cell(19,2), cell(20,2), cell(21,2)] if p]
    address     = ", ".join(address_parts)

    # ── Employment ──
    occupation  = cell(28, 2)
    emp_status  = cell(23, 2)

    # ── Income ──
    gross_income_raw = cell_data.get((32, 2))
    try:
        gross_income_num = float(str(gross_income_raw).replace(",","").replace("$",""))
        gross_income = f"${gross_income_num:,.0f}"
    except Exception:
        gross_income_num = 0
        gross_income = ""

    sgc_pct_raw = cell_data.get((34, 2))
    try:
        raw_val = float(str(sgc_pct_raw).replace("%", "").replace(",", ""))
        # Excel may store SGC as a decimal (0.12) or a whole percentage (12.0)
        sgc_pct = raw_val if raw_val < 1 else raw_val / 100
    except Exception:
        sgc_pct = 0.12
    super_contribution = f"${gross_income_num * sgc_pct:,.0f}" if gross_income_num else ""

    salary_sacrifice_raw = cell_data.get((35, 2))
    try:
        salary_sacrifice = f"${float(str(salary_sacrifice_raw).replace(',','').replace('$','')):,.0f}"
    except Exception:
        salary_sacrifice = ""

    personal_deductible_contributions_raw = cell_data.get((36, 2))
    try:
        personal_deductible_contributions = f"${float(str(personal_deductible_contributions_raw).replace(',','').replace('$','')):,.0f}"
    except Exception:
        personal_deductible_contributions = ""

    # Notice of intent (NOI) to claim a deduction applies only to PERSONAL (after-tax) contributions the client may
    # claim as a deduction: personal deductible contributions (row 36), or non-concessional contributions (row 37)
    # that the client might still choose to claim. Salary sacrifice (row 35) and SG are employer contributions and
    # never need an NOI. Parse as numbers so "$0", "0.00" and blanks all count as nil.
    def _contrib_amount(raw):
        try:
            return float(str(raw).replace(",", "").replace("$", "").strip())
        except (TypeError, ValueError):
            return 0.0
    data_noi_pdc = _contrib_amount(cell_data.get((36, 2)))
    data_noi_ncc = _contrib_amount(cell_data.get((37, 2)))

    non_concessional_contributions_raw = cell_data.get((37, 2))
    try:
        non_concessional_contributions = f"${float(str(non_concessional_contributions_raw).replace(',','').replace('$','')):,.0f}"
    except Exception:
        non_concessional_contributions = ""

    # ── Retirement Age ──
    ret_age_1 = cell(8, 2)
    ret_age_2 = cell(9, 2)
    retirement_age = ret_age_2 if (ret_age_2 and ret_age_2 != ret_age_1) else ret_age_1
    retirement_age = _whole_num(retirement_age) if retirement_age else retirement_age

    # ── Spouse ──
    spouse_dob  = format_date(47, 2)
    spouse_income_raw = cell_data.get((49, 2))
    try:
        spouse_income = f"${float(str(spouse_income_raw).replace(',','').replace('$','')):,.0f}"
    except Exception:
        spouse_income = ""
    spouse_balance_raw = cell_data.get((50, 2))
    try:
        spouse_balance = f"${float(str(spouse_balance_raw).replace(',','').replace('$','')):,.0f}"
    except Exception:
        spouse_balance = ""

    # ── Dependants ──
    has_spouse = bool(cell(46, 2))
    dep_ages = cells_across(56)
    # Use only the dedicated child-ages row (R56) for child count.
    # Row 62 is the beneficiary/nominee name row — do NOT use it as a proxy
    # for children; a client's partner listed as beneficiary would be double-counted.
    child_count = len(dep_ages)
    no_dependants = (1 if has_spouse else 0) + child_count
    # Row 62 = nominated beneficiary / nominee name (estate-planning wording).
    beneficiary_name = cell(62, 2)

    # ── Assets & Liabilities ──
    primary_residence_val  = currency(73, 2)
    primary_residence_debt = currency(74, 2)
    investment_prop_val    = currency(76, 2)
    investment_prop_debt   = currency(77, 2)
    other_asset1_name      = cell(78, 2)
    other_asset1_val       = currency(79, 2)
    other_asset2_name      = cell(78, 4)
    other_asset2_val       = currency(79, 4)
    other_asset3_name      = cell(78, 6)
    other_asset3_val       = currency(79, 6)
    personal_loan1_name    = cell(80, 2)
    personal_loan1_val     = currency(81, 2)
    personal_loan2_name    = cell(80, 4)
    personal_loan2_val     = currency(81, 4)

    def _add_cell_to_total(running_total, row, col):
        v = cell_data.get((row, col))
        try:
            return running_total + float(str(v).replace(",", "").replace("$", ""))
        except Exception:
            return running_total

    total_assets = 0
    total_assets = _add_cell_to_total(total_assets, 71, 2)
    total_assets = _add_cell_to_total(total_assets, 73, 2)
    for c in FUND_COLS:
        total_assets = _add_cell_to_total(total_assets, 76, c)
        total_assets = _add_cell_to_total(total_assets, 79, c)
    total_assets_str = f"${total_assets:,.0f}" if total_assets else ""

    total_liabilities = 0
    total_liabilities = _add_cell_to_total(total_liabilities, 74, 2)
    for c in FUND_COLS:
        total_liabilities = _add_cell_to_total(total_liabilities, 77, c)
        total_liabilities = _add_cell_to_total(total_liabilities, 81, c)
    total_liabilities_str = f"${total_liabilities:,.0f}" if total_liabilities else ""

    # ── Super Funds ──
    current_super_funds   = join_funds(92)
    current_super_balance = currency_sum(94)
    current_balance       = current_super_balance

    # ── Insurance across funds ──
    # Row 108 per fund column indicates the insurance type:
    #   "Default" or "Group"          → group / employer insurance (inside super)
    #   "Medically Underwritten"       → individually underwritten standalone policy
    #
    # type_filter: None = all funds (legacy), "group" = Default/Group only,
    #              "underwritten" = Medically Underwritten only.
    _GROUP_TYPES        = {"default", "group"}
    _UNDERWRITTEN_TYPES = {"medically underwritten"}

    def insurance_across(row, currency=False, type_filter=None):
        vals = []
        for c in FUND_COLS:
            # Apply row-108 type filter when requested
            if type_filter is not None:
                ins_type = str(cell_data.get((108, c)) or "").strip().lower()
                if type_filter == "group" and ins_type not in _GROUP_TYPES:
                    continue
                if type_filter == "underwritten" and ins_type not in _UNDERWRITTEN_TYPES:
                    continue
            v = cell_data.get((row, c))
            if v is None:
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) == 0:
                continue
            s = str(v).strip()
            if s in ("", "0", "0.0", "None"):
                continue
            try:
                n = float(s.replace(",", "").replace("$", ""))
                if currency:
                    s_clean = f"${n:,.2f}" if n != int(n) else f"${n:,.0f}"
                elif n == int(n):
                    s_clean = str(int(n))
                else:
                    s_clean = s
            except (ValueError, TypeError):
                s_clean = s
            vals.append(s_clean)
        if not vals:
            return ""
        unique = list(dict.fromkeys(vals))
        return " / ".join(unique)

    # Group insurance (Default / Group funds only)
    grp_life_ins   = insurance_across(102, currency=True,  type_filter="group")
    grp_tpd_ins    = insurance_across(103, currency=True,  type_filter="group")
    grp_ip_month   = insurance_across(104, currency=True,  type_filter="group")
    grp_ip_wait    = insurance_across(105, type_filter="group")
    grp_ip_benefit = insurance_across(106, type_filter="group")
    grp_premiums   = insurance_across(107, currency=True,  type_filter="group")

    # Underwritten insurance (Medically Underwritten funds only)
    uw_life_ins    = insurance_across(102, currency=True,  type_filter="underwritten")
    uw_tpd_ins     = insurance_across(103, currency=True,  type_filter="underwritten")
    uw_trauma_ins  = insurance_across(103, currency=True,  type_filter="underwritten")  # placeholder — trauma row TBC
    uw_ip_month    = insurance_across(104, currency=True,  type_filter="underwritten")
    uw_ip_wait     = insurance_across(105, type_filter="underwritten")
    uw_ip_benefit  = insurance_across(106, type_filter="underwritten")
    uw_premiums    = insurance_across(107, currency=True,  type_filter="underwritten")

    # Legacy combined values (kept for any older templates that still use the old codes)
    life_ins   = insurance_across(102, currency=True)
    tpd_ins    = insurance_across(103, currency=True)
    ip_month   = insurance_across(104, currency=True)
    ip_wait    = insurance_across(105)
    ip_benefit = insurance_across(106)
    premiums   = insurance_across(107, currency=True)

    # ── Binding Death Nominee ──
    nominee_names = [cell(62, c) for c in FUND_COLS if cell(62, c)]
    if not nominee_names:
        binding_death_nominee = "N/A"
    elif len(nominee_names) == 1:
        binding_death_nominee = nominee_names[0]
    elif len(nominee_names) == 2:
        binding_death_nominee = " and ".join(nominee_names)
    else:
        binding_death_nominee = ", ".join(nominee_names)

    # ── Current Date ──
    current_date = date.today().strftime("%d %B %Y")

    # ── Ongoing Fee Agreement (OFA) dates ──
    import calendar as _cal
    def _add_months(d, months):
        new_month_idx = d.month - 1 + months
        new_year  = d.year + new_month_idx // 12
        new_month = new_month_idx % 12 + 1
        new_day   = min(d.day, _cal.monthrange(new_year, new_month)[1])
        return date(new_year, new_month, new_day)

    _today = date.today()
    presentation_date    = _today + timedelta(days=2)
    reference_date       = _add_months(presentation_date, 12)
    arrangement_end_date = reference_date + timedelta(days=150)
    DATE_FMT_LONG        = "%d %B %Y"
    reference_date_str       = reference_date.strftime(DATE_FMT_LONG)
    arrangement_end_date_str = arrangement_end_date.strftime(DATE_FMT_LONG)

    # ── Ongoing Advice Fee ──
    _total_super = sum_funds(94)
    _ongoing_fee = min(_total_super * 0.011, 10_000.0)
    _ongoing_fee_monthly = _ongoing_fee / 12 if _ongoing_fee > 0 else 0
    ongoing_fee_str         = f"{_ongoing_fee:,.2f}"         if _ongoing_fee > 0 else ""
    ongoing_fee_monthly_str = f"{_ongoing_fee_monthly:,.2f}" if _ongoing_fee_monthly > 0 else ""

    # ── Upfront Advice Fee ──
    _upfront_fee_total = min(4_950.0, _total_super * 0.033) if _total_super > 0 else 0
    if _upfront_fee_total > 0:
        upfront_fee_100_str = f"{_upfront_fee_total:,.2f}"
        upfront_fee_45_str  = f"{_upfront_fee_total * 0.45:,.2f}"
        upfront_fee_225_str = f"{_upfront_fee_total * 0.225:,.2f}"
        upfront_fee_10_str  = f"{_upfront_fee_total * 0.10:,.2f}"
    else:
        upfront_fee_100_str = upfront_fee_45_str = upfront_fee_225_str = upfront_fee_10_str = ""

    current_risk_profile = risk_profile

    # ─────────────────────────────────
    # BUILD DATA DICT
    # ─────────────────────────────────
    data = {
        "{{Title}}":                              title,
        "{{ClientFullName}}":                     full_name,
        "{{ClientFirstName}}":                    first_name,
        "{{ClientMiddleName}}":                   middle_name,
        "{{ClientLastName}}":                     last_name,
        "{{ClientDOB}}":                          dob_str,
        "{{ClientAddress}}":                      address,
        "{{ClientPhone}}":                        phone,
        "{{ClientEmail}}":                        email,
        "{{ClientOccupation}}":                   occupation,
        "{{ClientSalary}}":                       gross_income,
        "{{fld_SuperContribution}}":              super_contribution,
        "{{fld_SalarySacrifice}}":                salary_sacrifice,
        "{{CurrentSuperFunds}}":                  current_super_funds,
        "{{SpouseDOB}}":                          spouse_dob,
        "{{SpouseIncome}}":                       spouse_income,
        "{{SpouseBalance}}":                      spouse_balance,
        "{{NoDependants}}":                       str(no_dependants),
        "{{fld_CurrentSuperannuationBalance}}":   current_super_balance,
        # Group insurance (Default / Group funds — row 108 filter)
        "{{CurrentGroupLifeInsurance}}":                          grp_life_ins,
        "{{CurrentGroupTPDInsurance}}":                           grp_tpd_ins,
        "{{CurrentGroupIncomeProtectionPerMonth}}":               grp_ip_month,
        "{{CurrentGroupIncomeProtectionWaitingPeriod}}":          grp_ip_wait,
        "{{CurrentGroupIncomeProtectionBenefitPeriod}}":          grp_ip_benefit,
        "{{CurrentGroupSuperPremiums}}":                          grp_premiums,
        # Underwritten insurance (Medically Underwritten funds — row 108 filter)
        "{{CurrentUnderwrittenLifeInsurance}}":                   uw_life_ins,
        "{{CurrentUnderwrittenTPDInsurance}}":                    uw_tpd_ins,
        "{{CurrentUnderwrittenTraumaInsurance}}":                 uw_trauma_ins,
        "{{CurrentUnderwrittenIncomeProtectionPerMonth}}":        uw_ip_month,
        "{{CurrentUnderwrittenIncomeProtectionWaitingPeriod}}":   uw_ip_wait,
        "{{CurrentUnderwrittenIncomeProtectionBenefitPeriod}}":   uw_ip_benefit,
        "{{CurrentUnderwrittenInsurancePremiumAfterRebate}}":     uw_premiums,
        "{{CurrentUnderwrittenInsurancePremiumBeforeRebate}}":    uw_premiums,
        # Legacy combined codes (for older templates)
        "{{CurrentLifeInsurance}}":               life_ins,
        "{{CurrentTPDInsurance}}":                tpd_ins,
        "{{CurrentIncomeProtectionPerMonth}}":    ip_month,
        "{{CurrentIncomeProtectionWaitingPeriod}}": ip_wait,
        "{{CurrentIncomeProtectionBenefitPeriod}}": ip_benefit,
        "{{CurrentSuperPremiums}}":               premiums,
        "{{ValueOfPrimaryResidence}}":            primary_residence_val,
        "{{DebtOnPrimaryResidence}}":             primary_residence_debt,
        "{{ValueOfInvestmentProperty}}":          investment_prop_val,
        "{{DebtOnInvestmentProperty}}":           investment_prop_debt,
        "{{OtherAsset1}}": other_asset1_name,
        "{{OtherAsset1Value}}": other_asset1_val,
        "{{OtherAsset2}}": other_asset2_name,
        "{{OtherAsset2Value}}": other_asset2_val,
        "{{OtherAsset3}}": other_asset3_name,
        "{{OtherAsset3Value}}": other_asset3_val,
        "{{PersonalLoan1}}": personal_loan1_name,
        "{{PersonalLoan1Value}}": personal_loan1_val,
        "{{PersonalLoan2}}": personal_loan2_name,
        "{{PersonalLoan2Value}}": personal_loan2_val,
        "{{TotalAssetValue}}":                    total_assets_str,
        "{{TotalLiabilityValue}}":                total_liabilities_str,
        "{{RetirementAge}}":                      retirement_age,
        "{{CurrentBalance}}":                     current_balance,
        "{{CurrentAge}}":                         str(age) if age else "",
        "{{CurrentDate}}":                        current_date,
        "{{Date}}":                               current_date,   # "…return as at {{Date}}" report date
        # Estate planning — nominated beneficiary. Left as a red adviser prompt unless a
        # beneficiary/nominee is captured from the fact-finder (client-specific, rarely structured).
        "{{Beneficiary}}":                        beneficiary_name or "[adviser to insert nominated beneficiary]",
        "{{ Presentation date + 12 months}}":     reference_date_str,
        "{{ Reference date + 5 months}}":         arrangement_end_date_str,
        "{{zzz}}":                                ongoing_fee_str,
        "{{zzz/12}}":                             ongoing_fee_monthly_str,
        "{{zzzMonthly}}":                         ongoing_fee_monthly_str,
        "{{100%ofSuperBalance}}":                 upfront_fee_100_str,
        "{{45%ofSuperBalance}}":                  upfront_fee_45_str,
        "{{22.5%ofSuperBalance}}":                upfront_fee_225_str,
        "{{10%ofSuperBalance}}":                  upfront_fee_10_str,
        "{{PersonalDeductibleContributions}}":    personal_deductible_contributions,
        "{{NonConcessionalContributions}}":       non_concessional_contributions,
        "{{BindingDeathNominee}}":                binding_death_nominee,
        "{{CurrentRiskProfile}}":                 current_risk_profile,
        "{{EmploymentStatus}}":                   emp_status,
        "{{MaritalStatus}}":                      cell(45, 2),
    }

    # ─────────────────────────────────
    # CONDITIONALS
    # ─────────────────────────────────
    total_balance          = sum_funds(94)
    super_contribution_num = gross_income_num * sgc_pct if gross_income_num else 0

    has_any_insurance = any(
        str(cell_data.get((100, c)) or "").strip().lower() == "yes"
        for c in FUND_COLS
    )

    has_underwritten = any(
        str(cell_data.get((108, c)) or "").strip().lower() == "medically underwritten"
        for c in FUND_COLS
    )

    fund_count = sum(1 for c in FUND_COLS if cell(92, c))

    # ── Per-fund data (side-channel for table builder) ──────────────────────
    # Row references (Fact Finder "Fact Finder" sheet):
    #   Row 91  — Fund Type (Accumulation / Defined Benefit)
    #   Row 92  — Super Name
    #   Row 94  — Account Balance
    #   Row 97  — Is this fund receiving contributions? (yes/no)
    #   Row 100 — Is there insurance paid by this super fund? (yes/no)
    #   Row 102-107 — Insurance detail rows (see insurance_across())
    #   Row 108 — Insurance type (Default / Group / Medically Underwritten)
    _funds_data = []
    for _c in FUND_COLS:
        _name = cell(92, _c)
        if not _name:
            continue
        _has_ins = str(cell_data.get((100, _c)) or "").strip().lower() == "yes"
        def _fmt_currency_cell(row, col):
            v = cell_data.get((row, col))
            if v is None:
                return ""
            try:
                n = float(str(v).replace(",", "").replace("$", ""))
            except (ValueError, TypeError):
                return ""
            if n == 0:
                return ""
            return f"${n:,.0f}"
        def _raw_cell(row, col):
            v = cell_data.get((row, col))
            s = str(v).strip() if v is not None else ""
            return "" if s in ("", "0", "0.0", "None") else s
        _bal_raw = cell_data.get((94, _c))
        try:
            _bal_num = float(str(_bal_raw).replace(",", "").replace("$", ""))
            _bal_str = f"${_bal_num:,.2f}" if _bal_num else ""
        except Exception:
            _bal_str = str(_bal_raw).strip() if _bal_raw else ""
        _receiving = str(cell_data.get((97, _c)) or "").strip().lower()
        _fund_type  = _raw_cell(91, _c)
        _funds_data.append({
            "name":                    _name,
            "type":                    _fund_type or "Accumulation",
            "balance":                 _bal_str,
            "has_insurance":           _has_ins,
            "insurance_policy":        "Yes" if _has_ins else "No",
            "life":                    _fmt_currency_cell(102, _c),
            "tpd":                     _fmt_currency_cell(103, _c),
            "ip_month":                _fmt_currency_cell(104, _c),
            "ip_wait":                 _raw_cell(105, _c),
            "ip_benefit":              _raw_cell(106, _c),
            "premiums":                _fmt_currency_cell(107, _c),
            "receiving_contributions": _receiving,
        })
    data["_funds_data"] = _funds_data

    # ── Rollover fund name codes ─────────────────────────────────────────────
    # Rollover type is determined by whether the fund has active insurance:
    #   Has insurance (row 100 = Yes) → partial rollover
    #     (must keep a balance in the fund to maintain the insurance opt-in)
    #   No insurance (row 100 = No)   → full rollover
    _full_names    = [f["name"] for f in _funds_data if not f["has_insurance"]]
    _partial_names = [f["name"] for f in _funds_data if     f["has_insurance"]]
    data["{{FullRolloverFunds}}"]    = ", ".join(_full_names)    if _full_names    else ""
    data["{{PartialRolloverFunds}}"] = ", ".join(_partial_names) if _partial_names else ""

    conditionals = {
        "DeleteIfAgeGreaterThan55":               (age is not None and age >= 55),
        "DeleteIfAgeLessThan55":                  (age is not None and age < 55),
        "DeleteIfBalanceBelow450k":               (total_balance < 450_000),
        "DeleteIfSuperContributionsBelow27k":     (super_contribution_num < 27_000),
        "DeleteIfNoCurrentInsurance":             (not has_any_insurance),
        "DeleteIfNoInsuranceAtAll":               no_insurance_flag,
        "DeleteIfNoInsuranceAdvice":              no_insurance_flag,
        "DeleteIfNoScopedTrauma":                 no_trauma_flag,
        # Inverse: keep the trauma paragraph in Advice Limitations when trauma is NOT advised
        # (trauma is a limitation precisely because it is out of scope); drop it when it is.
        "DeleteIfScopedTrauma":                   (not no_trauma_flag),
        "DeleteIfNoSalarySacrificeAdvice":        no_salsac_flag,
        "DeleteIfInsuranceOnlyClient":            insurance_only_flag,
        "DeleteIfNoScopedInsurance":              (scenario in {"5", "6"}),
        "DeleteIfNoTrauma":                       no_trauma_flag,
        # Keep the NOI reminder only when personal deductible OR non-concessional contributions are above $0.
        # (Was salary sacrifice + PDC by text presence: a $15,600 salary sacrifice with $0 personal contributions
        # wrongly kept it -- a real client case, 2026-10-26.)
        "DeleteIfPersonalDeductibleContributions": not (data_noi_pdc > 0 or data_noi_ncc > 0),
        "DeleteIfNoDebts":                        (total_liabilities == 0),
        "DeleteIfClientHasDebts":                 (total_liabilities > 0),
        "DeleteifNoCurrentUnderwrittenInsurance": (not has_underwritten),
        "DeleteIfOneSuperFund":                   (fund_count == 1),
        "DeleteIfFullRollover":                   (rollover_type == "Full"),
        "DeleteIfPartialRollover":                (rollover_type == "Partial"),
    }

    for n in range(1, 8):
        conditionals[f"DeleteScenario{n}"] = (scenario != "" and scenario != str(n))

    # ── MDA toggle (master template) ─────────────────────────────────────────
    # Pearl Lite / SAA are non-MDA (no Managed Discretionary Account); Pearl X and
    # Pearl Plus are MDAs. Unknown/blank platform → assume MDA so nothing is stripped
    # (safe default for the existing 12 templates, which carry no {{DeleteIfNonMDA}}).
    _p = (platform or "").strip().lower()
    _is_mda = True if not _p else (("lite" not in _p) and ("saa" not in _p))
    conditionals["DeleteIfNonMDA"] = (not _is_mda)
    conditionals["DeleteIfMDA"]    = _is_mda   # e.g. suppress the upfront-fee breakdown (MDA = no upfront fee)

    # ── Marital & Acclaim toggles (master template) ──────────────────────────
    # has_spouse is computed above from the Fact Finder (spouse name present).
    conditionals["DeleteIfSingle"]     = (not has_spouse)   # remove couple-only wording for singles
    conditionals["DeleteIfCouple"]     = has_spouse          # remove single-only wording for couples
    # Acclaim (purchased book) flag comes from the KYC note / config, not the Fact Finder.
    conditionals["DeleteIfNotAcclaim"] = (not bool(acclaim))

    # ── DASH cost-comparison note toggle ─────────────────────────────────────
    # The template carries two mutually-exclusive notes: one for when DASH is more
    # cost-effective than the current arrangement, and one justifying DASH when it costs
    # more. Which survives is decided by the fee comparison (client-fee-comparison).
    # dash_costs_more: True → DASH costs more; False → DASH cheaper; None → undetermined,
    # keep BOTH notes for the adviser to resolve (status quo — asserts nothing).
    conditionals["DeleteIfDashCostsMore"] = (dash_costs_more is True)   # wraps the "DASH cheaper" note
    conditionals["DeleteIfDashCheaper"]   = (dash_costs_more is False)  # wraps the "DASH costs more" note

    # ── Side-channel for the inflation growth table ──────────────────────────────
    # process_soa uses these to BUILD a real Word table and splice it at the
    # {{InflationGrowthTable}} marker (rather than doing string find-and-replace).
    # Sentinel keys (leading underscore — never appear as {{codes}} in templates).
    data["_noi_pdc"] = data_noi_pdc
    data["_noi_ncc"] = data_noi_ncc
    data["_inflation_balance"] = _total_super
    data["_rollover_type"] = rollover_type   # for the holdings split (full vs partial)
    try:
        data["_inflation_years"] = (
            int(retirement_age) - age
            if (retirement_age and age and str(retirement_age).isdigit())
            else None
        )
    except (TypeError, ValueError):
        data["_inflation_years"] = None

    # ── Goal overrides ──
    if goal_overrides:
        GOAL_CODE_MAP = {
            "super":            "{{SuperGoal}}",
            "insurance":        "{{InsuranceGoal}}",
            "salary_sacrifice": "{{SalarySacrificeGoal}}",
            "estate_planning":  "{{EstatePlanningGoal}}",
            "retirement":       "{{RetirementGoal}}",
        }
        for k, code in GOAL_CODE_MAP.items():
            v = (goal_overrides.get(k) or "").strip()
            if v:
                data[code] = _sanitize_goal_text(v)

    return data, conditionals


# ─────────────────────────────────────────────
# SOA DOCUMENT PROCESSOR
# ─────────────────────────────────────────────

UNMAPPED_CODES = {

    "{{NeedsAnalysisLifeInsurance}}",
    "{{NeedsAnalysisTPD}}",
    "{{NeedsAnalysisIP}}",
    "{{NeedsAnalysisTrauma}}",
    "{{Tbl_SalarySacrifice}}",
    "{{Make personal deductible contributions/Salary sacrifice}}",
    "{{CurrentInsuer}}",
    "{{SalarySacrificeAmount}}",
    "{{SalarySacrificeFrequency}}",
    "{{NetTaxSavings}}",
    "{{SuperGoal}}",
    "{{InsuranceGoal}}",
    "{{SalarySacrificeGoal}}",
    "{{EstatePlanningGoal}}",
    "{{RetirementGoal}}",
    "{{DeleteIfNoInsuranceAtAll}}",
    "{{EndDeleteIfNoInsuranceAtAll}}",
}

CONDITIONAL_PAIRS = [
    ("{{DeleteIfAgeGreaterThan55}}",               "{{EndDeleteIfAgeGreaterThan55}}",               "DeleteIfAgeGreaterThan55"),
    ("{{DeleteIfAgeLessThan55}}",                  "{{EndDeleteIfAgeLessThan55}}",                  "DeleteIfAgeLessThan55"),
    ("{{DeleteIfBalanceBelow450k}}",               "{{EndDeleteIfBalanceBelow450k}}",               "DeleteIfBalanceBelow450k"),
    ("{{DeleteIfSuperContributionsBelow27k}}",     "{{EndDeleteIfSuperContributionsBelow27k}}",     "DeleteIfSuperContributionsBelow27k"),
    ("{{DeleteIfNoCurrentInsurance}}",             "{{EndDeleteIfNoCurrentInsurance}}",             "DeleteIfNoCurrentInsurance"),
    ("{{DeleteifNoCurrentUnderwrittenInsurance}}", "{{EndDeleteifNoCurrentUnderwrittenInsurance}}", "DeleteifNoCurrentUnderwrittenInsurance"),
    ("{{DeleteIfNoInsuranceAdvice}}",              "{{EndDeleteIfNoInsuranceAdvice}}",              "DeleteIfNoInsuranceAdvice"),
    ("{{DeleteIfNoScopedTrauma}}",                 "{{EndDeleteIfNoScopedTrauma}}",                 "DeleteIfNoScopedTrauma"),
    ("{{DeleteIfScopedTrauma}}",                   "{{EndDeleteIfScopedTrauma}}",                   "DeleteIfScopedTrauma"),
    ("{{DeleteIfMDA}}",                            "{{EndDeleteIfMDA}}",                            "DeleteIfMDA"),
    ("{{DeleteIfTPDNotAboveLife}}",                "{{EndDeleteIfTPDNotAboveLife}}",                "DeleteIfTPDNotAboveLife"),
    ("{{DeleteIfNoTrauma}}",                       "{{EndDeleteIfNoTrauma}}",                       "DeleteIfNoTrauma"),
    ("{{DeleteIfNoSalarySacrificeAdvice}}",        "{{EndDeleteIfNoSalarySacrificeAdvice}}",        "DeleteIfNoSalarySacrificeAdvice"),
    ("{{DeleteIfInsuranceOnlyClient}}",            "{{EndDeleteIfInsuranceOnlyClient}}",            "DeleteIfInsuranceOnlyClient"),
    ("{{DeleteIfNoScopedInsurance}}",              "{{EndDeleteIfNoScopedInsurance}}",              "DeleteIfNoScopedInsurance"),
    ("{{DeleteIfNoDebts}}",                        "{{EndDeleteIfNoDebts}}",                        "DeleteIfNoDebts"),
    ("{{DeleteIfClientHasDebts}}",                 "{{EndDeleteIfClientHasDebts}}",                 "DeleteIfClientHasDebts"),
    ("{{DeleteIfPersonalDeductibleContributions}}","{{EndDeleteIfPersonalDeductibleContributions}}","DeleteIfPersonalDeductibleContributions"),
    ("{{DeleteIfOneSuperFund}}",                   "{{EndDeleteIfOneSuperFund}}",                   "DeleteIfOneSuperFund"),
    ("{{DeleteIfFullRollover}}",                   "{{EndDeleteIfFullRollover}}",                   "DeleteIfFullRollover"),
    ("{{DeleteIfPartialRollover}}",                "{{EndDeleteIfPartialRollover}}",                "DeleteIfPartialRollover"),
    # Master-template MDA toggle: removes the MDA contract/Schedule/appendix regions for
    # non-MDA platforms (Pearl Lite / SAA). Existing templates carry no such markers → no-op.
    ("{{DeleteIfNonMDA}}",                         "{{EndDeleteIfNonMDA}}",                         "DeleteIfNonMDA"),
    # Master-template marital & Acclaim toggles (replace the old Word-comment reminders).
    ("{{DeleteIfSingle}}",                         "{{EndDeleteIfSingle}}",                         "DeleteIfSingle"),
    ("{{DeleteIfCouple}}",                         "{{EndDeleteIfCouple}}",                         "DeleteIfCouple"),
    ("{{DeleteIfNotAcclaim}}",                     "{{EndDeleteIfNotAcclaim}}",                     "DeleteIfNotAcclaim"),
    ("{{DeleteIfDashCostsMore}}",                  "{{EndDeleteIfDashCostsMore}}",                  "DeleteIfDashCostsMore"),
    ("{{DeleteIfDashCheaper}}",                    "{{EndDeleteIfDashCheaper}}",                    "DeleteIfDashCheaper"),
    ("{{Scenario1}}", "{{EndScenario1}}", "DeleteScenario1"),
    ("{{Scenario2}}", "{{EndScenario2}}", "DeleteScenario2"),
    ("{{Scenario3}}", "{{EndScenario3}}", "DeleteScenario3"),
    ("{{Scenario4}}", "{{EndScenario4}}", "DeleteScenario4"),
    ("{{Scenario5}}", "{{EndScenario5}}", "DeleteScenario5"),
    ("{{Scenario6}}", "{{EndScenario6}}", "DeleteScenario6"),
    ("{{Scenario7}}", "{{EndScenario7}}", "DeleteScenario7"),
]

NO_INSURANCE_SINGLE_TAG = "{{DeleteIfNoInsuranceAtAll}}"


def get_full_text(paragraph):
    return "".join(run.text for run in paragraph.runs)


def para_contains(paragraph, code):
    return code in get_full_text(paragraph)


def replace_code_in_run(run, code, value, use_red, suggestion=None):
    """Replace {{code}} in run with value (red) and optional Brightly suggestion (blue)."""
    if code not in run.text:
        return
    parts = run.text.split(code)
    if len(parts) == 2:
        before, after = parts
        run.text = before
        p = run._r.getparent()
        idx = list(p).index(run._r)

        def make_run(text, color_hex):
            r_el = OxmlElement('w:r')
            if run._r.find(qn('w:rPr')) is not None:
                rPr = copy.deepcopy(run._r.find(qn('w:rPr')))
                color_el = rPr.find(qn('w:color'))
                if color_el is None:
                    color_el = OxmlElement('w:color')
                    rPr.append(color_el)
                if color_hex:
                    color_el.set(qn('w:val'), color_hex)
                else:
                    color_el.set(qn('w:val'), 'auto')
                r_el.append(rPr)
            else:
                if color_hex:
                    rPr = OxmlElement('w:rPr')
                    color_el = OxmlElement('w:color')
                    color_el.set(qn('w:val'), color_hex)
                    rPr.append(color_el)
                    r_el.append(rPr)
            t_el = OxmlElement('w:t')
            t_el.text = text
            if text.startswith(' ') or text.endswith(' '):
                t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            r_el.append(t_el)
            return r_el

        offset = 1
        if value:
            p.insert(idx + offset, make_run(value, 'FF0000' if use_red else None))
            offset += 1
        if suggestion:
            # Blue suggestion appended inline: " [Brightly: <suggestion>]"
            p.insert(idx + offset, make_run(f" [Brightly: {suggestion}]", '0070C0'))
            offset += 1
        if after:
            p.insert(idx + offset, make_run(after, None))
    else:
        new_text = run.text.replace(code, value)
        run.text = new_text
        if use_red and value:
            run.font.color.rgb = RED


def consolidate_runs_for_code(paragraph, code):
    runs = paragraph.runs
    if not runs:
        return
    full = "".join(r.text for r in runs)
    idx = full.find(code)
    if idx < 0:
        return
    end_idx = idx + len(code)
    pos = 0
    start_run_idx = None
    end_run_idx   = None
    for i, r in enumerate(runs):
        run_end = pos + len(r.text)
        if start_run_idx is None and pos <= idx < run_end:
            start_run_idx = i
        if end_run_idx is None and pos < end_idx <= run_end:
            end_run_idx = i
            break
        pos = run_end
    if start_run_idx is None or end_run_idx is None:
        return
    if start_run_idx == end_run_idx:
        return
    base = runs[start_run_idx]
    appended = "".join(runs[j].text for j in range(start_run_idx + 1, end_run_idx + 1))
    base.text = base.text + appended
    for j in range(end_run_idx, start_run_idx, -1):
        parent = runs[j]._r.getparent()
        if parent is not None:
            parent.remove(runs[j]._r)


def process_paragraph_text(paragraph, data, unmapped, brightly_suggestions=None):
    full = get_full_text(paragraph)
    if "{{" not in full:
        return
    codes_present = re.findall(r'\{\{[^}]+\}\}', full)
    for code in codes_present:
        if code in unmapped:
            continue
        if code in data:
            value = data[code]
            # Red is reserved for genuine adviser prompts the paraplanner must complete
            # (e.g. "[adviser to insert …]", "⚑ …"), NOT for resolved real data — those
            # were rendering client-facing values like "growth" in red.
            v = (value or "").strip()
            is_prompt = v.startswith("[") or v.startswith("⚑") or "ADVISER" in v
            suggestion = (brightly_suggestions or {}).get(code)
            consolidate_runs_for_code(paragraph, code)
            for run in paragraph.runs:
                if code in run.text:
                    replace_code_in_run(run, code, value, use_red=is_prompt, suggestion=suggestion)
                    break


def process_table(table, data, unmapped, brightly_suggestions=None):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                process_paragraph_text(paragraph, data, unmapped, brightly_suggestions)
            for nested_table in cell.tables:
                process_table(nested_table, data, unmapped, brightly_suggestions)


def apply_conditional_deletions(doc, conditionals):
    body = doc.element.body

    def get_para_text(el):
        return "".join(t.text or "" for t in el.iter(qn('w:t')))

    for start_tag, end_tag, condition_key in CONDITIONAL_PAIRS:
        should_delete = conditionals.get(condition_key, False)
        if not should_delete:
            to_remove = []
            for el in list(body):
                txt = get_para_text(el)
                if start_tag in txt or end_tag in txt:
                    to_remove.append(el)
            for el in to_remove:
                body.remove(el)
            continue
        in_block = False
        to_remove = []
        for el in list(body):
            txt = get_para_text(el)
            if start_tag in txt:
                in_block = True
            if in_block:
                to_remove.append(el)
            if end_tag in txt and in_block:
                in_block = False
        for el in to_remove:
            try:
                body.remove(el)
            except ValueError:
                pass

    should_delete_no_ins = conditionals.get("DeleteIfNoInsuranceAtAll", False)
    to_remove = []
    in_block  = False
    for el in list(body):
        txt = get_para_text(el)
        if NO_INSURANCE_SINGLE_TAG in txt:
            to_remove.append(el)
            if should_delete_no_ins:
                in_block = True
            continue
        if in_block:
            tag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
            if tag == 'p':
                style = el.find('.//' + qn('w:pStyle'))
                style_val = style.get(qn('w:val'), '') if style is not None else ''
                if 'Heading' in style_val or style_val.startswith('h'):
                    in_block = False
                    continue
            to_remove.append(el)
    for el in to_remove:
        try:
            body.remove(el)
        except ValueError:
            pass


def insert_scenario_content(doc, library, scenario_num):
    if not scenario_num:
        return
    target = str(scenario_num)
    have_library = bool(library)
    library = library or {}

    def _has_real_content(elements):
        for src in elements:
            t = src.tag.split('}')[-1] if '}' in src.tag else src.tag
            if t == 'tbl':
                return True
            if t == 'p' and _get_para_text(src).strip():
                return True
        return False

    body = doc.element.body
    for el in list(body):
        tag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
        if tag != 'p':
            continue
        text = _get_para_text(el)
        m = SCENARIO_MARKER_RE.search(text)
        if not m:
            continue
        marker_scenario = m.group(1)
        marker_full     = m.group()
        parent = el.getparent()
        if parent is None:
            continue
        if marker_scenario == target:
            content = library.get(marker_full, [])
            if _has_real_content(content):
                idx = list(parent).index(el)
                for i, src_el in enumerate(content):
                    new_el = copy.deepcopy(src_el)
                    _remap_injected_rels(new_el, doc)   # re-point hyperlinks into this package
                    parent.insert(idx + 1 + i, new_el)
                parent.remove(el)
            elif have_library:
                parent.remove(el)
        else:
            parent.remove(el)


_ROW_COND_RE = re.compile(r'\{\{RowDeleteIf(\w+)\}\}')

def apply_row_conditional_deletions(doc, conditionals):
    """Table-ROW level conditionals. A cell marker {{RowDeleteIf<Key>}} removes its whole
    <w:tr> when conditionals['DeleteIf<Key>'] is True; otherwise the marker text is
    stripped and the row kept. Complements apply_conditional_deletions (which only removes
    body-level paragraphs/tables). Works on base-template tables AND scenario-injected
    tables, since it runs after both are in the document."""
    body = doc.element.body
    for tbl in list(body.iter(qn('w:tbl'))):
        for tr in list(tbl.findall(qn('w:tr'))):
            txt = "".join(t.text or "" for t in tr.iter(qn('w:t')))
            m = _ROW_COND_RE.search(txt)
            if not m:
                continue
            key = "DeleteIf" + m.group(1)
            if conditionals.get(key, False):
                parent = tr.getparent()
                if parent is not None:
                    parent.remove(tr)
            else:
                for t in tr.iter(qn('w:t')):
                    if t.text and 'RowDeleteIf' in t.text:
                        t.text = _ROW_COND_RE.sub('', t.text)


_REC_RESET_RE = re.compile(r'Our Recommended Strategies|Our strategy recommendations', re.I)
_REC_LINE_RE  = re.compile(r'^\s*Recommendation\s+\d+', re.I)

def renumber_recommendations(doc):
    """Single-source the recommendation numbering (fixes QA #2: the '1,2,3,3' defect).

    Runs AFTER conditional deletions, so it renumbers only the recommendations that
    actually survived for this client. Each list ('Our Recommended Strategies' summary
    and 'Our strategy recommendations' detail) resets to 1 and counts up, so the two
    lists always agree and the numbering is dynamic (e.g. salary sacrifice scoped out ->
    the estate recommendation becomes 3, not 4). Only edits the number, preserving run
    formatting; the table of contents follows the detail headings on field refresh.

    Skips paragraphs styled 'TOC 1'/'TOC 2' (Word's cached table-of-contents field
    text). Those still hold the pre-deletion heading list at this point in the pipeline
    (apply_conditional_deletions only touches body headings, not the TOC's cached run
    text; prune_orphan_toc_entries, which fixes the TOC, runs AFTER this) -- without
    this guard the stale TOC entries fire the reset trigger and get counted first,
    inflating the real surviving recommendation's number (e.g. a client whose only
    surviving recommendation is baked in as "Recommendation 4" was coming out numbered
    "Recommendation 5", because the TOC's ghost "Our strategy recommendations" heading
    plus its 4 ghost "Recommendation N" entries were walked and counted before the real,
    surviving heading was reached) -- found 2026-09-22 on a real client's SOA."""
    body = doc.element.body
    counter = 0
    active = False
    for p in body.iter(qn('w:p')):
        pPr = p.find(qn('w:pPr'))
        pStyle = pPr.find(qn('w:pStyle')) if pPr is not None else None
        style_val = (pStyle.get(qn('w:val')) or '') if pStyle is not None else ''
        if style_val.lower().replace(' ', '').startswith('toc'):
            continue
        full = "".join(t.text or "" for t in p.iter(qn('w:t')))
        if _REC_RESET_RE.search(full):
            counter = 0
            active = True
            continue
        if not active or not _REC_LINE_RE.match(full):
            continue
        counter += 1
        for t in p.iter(qn('w:t')):
            if t.text and re.search(r'Recommendation\s+\d+', t.text, re.I):
                t.text = re.sub(r'(Recommendation\s+)\d+', rf'\g<1>{counter}', t.text,
                                count=1, flags=re.I)
                break


def renumber_appendices(doc):
    """Renumber the BODY 'Appendix N' headings 1..k after conditional deletions, so a
    removed appendix (the MDA appendix for a non-MDA Lite client) leaves no gap. Only the
    body headings are touched (skips everything before 'Executive Summary', i.e. the table
    of contents, which is a field that regenerates from the headings on refresh). Robust to
    run-splitting: rewrites the number across the paragraph's text runs."""
    body = doc.element.body
    in_body = False
    counter = 0
    for p in body.iter(qn('w:p')):
        full = "".join(t.text or "" for t in p.iter(qn('w:t')))
        if not in_body:
            if full.strip() == "Executive Summary":
                in_body = True
            continue
        m = re.match(r'^\s*Appendix\s+(\d+)\b', full)
        if not m:
            continue
        counter += 1
        if int(m.group(1)) != counter:
            new = re.sub(r'(Appendix\s+)\d+', rf'\g<1>{counter}', full, count=1)
            ts = list(p.iter(qn('w:t')))
            if ts:
                ts[0].text = new
                for t in ts[1:]:
                    t.text = ""


_TRAUMA_LIST_PATTERNS = [
    (re.compile(r'\s*/\s*[Tt]rauma(?:\s+cover)?\b'), ''),      # slash lists: "IP/Trauma"
    (re.compile(r'\s*&\s*[Tt]rauma\s+(Insurance|Cover)\b'), r' \1'),  # "& Trauma Insurance" -> " Insurance"
    (re.compile(r'\s*&\s*[Tt]rauma\b'), ''),                   # trailing "& Trauma"
    (re.compile(r',\s*[Tt]rauma\s*,'), ','),                   # ", trauma," -> ","
    (re.compile(r',\s*[Tt]rauma\s+(and\b)'), r' \1'),          # ", trauma and" -> " and"
    (re.compile(r',\s*and\s+[Tt]rauma\b'), ''),                # ", and trauma"
]


def scrub_client_facing_trauma(doc):
    """When trauma is NOT advised, remove it from client-facing enumerations (scope
    heading, recommendation lines) at the RUN level so hyperlinks/formatting survive.
    Leaves back-matter methodology/reference prose untouched (client-facing only)."""
    def scrub_paras(paras):
        for p in paras:
            for run in p.runs:
                if 'rauma' in run.text:
                    new = run.text
                    for pat, repl in _TRAUMA_LIST_PATTERNS:
                        new = pat.sub(repl, new)
                    if new != run.text:
                        run.text = new
    scrub_paras(doc.paragraphs)
    for tb in doc.tables:
        for row in tb.rows:
            for c in row.cells:
                scrub_paras(c.paragraphs)
                for nt in c.tables:
                    for r2 in nt.rows:
                        for c2 in r2.cells:
                            scrub_paras(c2.paragraphs)


def filter_insurer_pdstmd(doc, recommended_insurer):
    """Appendix: the PDS / TMD 'for Insurance Providers' tables list every insurer.
    Keep only the recommended insurer's row (+ the title/header rows). No-op if the
    recommended insurer is unknown or the tables are absent (e.g. removed with the
    no-insurance appendix)."""
    if not recommended_insurer:
        return 0
    # Distinctive token to match the row against, e.g. "OnePath" from "OnePath OneCare".
    tokens = [t for t in re.split(r'\s+', recommended_insurer.strip()) if len(t) >= 3]
    if not tokens:
        return 0
    key = tokens[0].lower()
    removed = 0
    for tb in doc.tables:
        head = " ".join(c.text for c in tb.rows[0].cells) if tb.rows else ""
        if not (("Product Disclosure Statements for Insurance Providers" in head)
                or ("Target Market Determination for Insurance Providers" in head)):
            continue
        for row in list(tb.rows):
            first = row.cells[0].text.strip()
            low = first.lower()
            # Title/header rows: keep. They restate the section name or are the "Date" header.
            if (low.startswith("product disclosure statements for")
                    or low.startswith("target market determination for")
                    or low in ("", "date")):
                continue
            # Insurer data row: keep only if it names the recommended insurer.
            if key not in low:
                row._tr.getparent().remove(row._tr)
                removed += 1
    return removed


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Canonical child order for the OOXML properties elements we build by hand. Word (unlike
# LibreOffice) rejects a document whose property children are out of schema order with
# "the file appears to be corrupted". A single normalisation pass over the finished
# document guarantees valid order regardless of how each generator appended them.
_OOXML_CHILD_ORDER = {
    "rPr": ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike",
            "outline","shadow","emboss","imprint","noProof","snapToGrid","vanish","webHidden",
            "color","spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr",
            "shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish","oMath"],
    "pPr": ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl","numPr",
            "suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap",
            "overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd",
            "snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap",
            "jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle",
            "rPr","sectPr","pPrChange"],
    "tblPr": ["tblStyle","tblpPr","tblOverlap","bidiVisual","tblStyleRowBandSize","tblStyleColBandSize",
              "tblW","jc","tblCellSpacing","tblInd","tblBorders","shd","tblLayout","tblCellMar",
              "tblLook","tblCaption","tblDescription","tblPrChange"],
    "tcPr": ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap","tcMar",
             "textDirection","tcFit","vAlign","hideMark","cellIns","cellDel","cellMerge","tcPrChange"],
    "trPr": ["cnfStyle","divId","gridBefore","gridAfter","wBefore","wAfter","cantSplit","trHeight",
             "tblHeader","tblCellSpacing","jc","hidden","ins","del","trPrChange"],
}


def clean_bookmarks(doc):
    """After conditional deletions / scenario injection the document can carry orphaned
    bookmarkStart/End (a delete cut through a bookmark span) and duplicate bookmark ids
    (injected content reused ids). Both make Word report the file as corrupted. This pass
    reassigns every bookmark a unique id, pairs Start↔End by original id in document order,
    and removes any orphan. Returns the number of elements removed."""
    from docx.oxml.ns import qn as _qn
    from collections import defaultdict
    START, END = _qn("w:bookmarkStart"), _qn("w:bookmarkEnd")
    BODY = _qn("w:body")
    counter = 0
    pending = defaultdict(list)   # original id -> queue of new ids assigned to open starts
    remove = []

    # Scenario injection / conditional deletion can leave a bookmark whose start sits inside a
    # table cell and whose end lands in a different cell or out at body level (or vice versa).
    # Such cross-boundary bookmarks make Word report the file corrupted (LibreOffice ignores
    # them). Remove BOTH endpoints of any bookmark whose start/end nearest-cell differ; the
    # pairing pass below then also sweeps any partner left orphaned. These are scenario-content
    # anchors, not TOC targets, so dropping them is safe.
    TC = _qn("w:tc")

    def _cell_of(el):
        p = el.getparent()
        while p is not None:
            if p.tag == TC:
                return p
            p = p.getparent()
        return None

    starts_by_id = defaultdict(list)
    for el in doc.element.iter(START):
        starts_by_id[el.get(_qn("w:id"))].append(el)
    for e in list(doc.element.iter(END)):
        eid = e.get(_qn("w:id"))
        s = starts_by_id.get(eid, [None])[0]
        if s is not None and _cell_of(s) is not _cell_of(e):
            for victim in (s, e):
                if victim.getparent() is not None:
                    victim.getparent().remove(victim)
    # Any remaining marker sitting directly under <w:body> is also invalid — drop it.
    for el in list(doc.element.iter(START)) + list(doc.element.iter(END)):
        if el.getparent() is not None and el.getparent().tag == BODY:
            el.getparent().remove(el)
    for el in list(doc.element.iter()):
        if el.tag == START:
            oid = el.get(_qn("w:id"))
            nid = str(counter); counter += 1
            el.set(_qn("w:id"), nid)
            pending[oid].append(nid)
        elif el.tag == END:
            oid = el.get(_qn("w:id"))
            if pending.get(oid):
                el.set(_qn("w:id"), pending[oid].pop(0))
            else:
                remove.append(el)                 # orphan end
    # any starts still open had no matching end → orphan starts
    open_ids = {nid for q in pending.values() for nid in q}
    if open_ids:
        for el in list(doc.element.iter(START)):
            if el.get(_qn("w:id")) in open_ids:
                remove.append(el)
    for el in remove:
        p = el.getparent()
        if p is not None:
            p.remove(el)
    return len(remove)


def normalize_ooxml_child_order(doc):
    """Reorder children of rPr/pPr/tblPr/tcPr/trPr to schema order so Word accepts the file."""
    from docx.oxml.ns import qn as _qn
    fixed = 0
    for tag, order in _OOXML_CHILD_ORDER.items():
        idx = {name: i for i, name in enumerate(order)}
        for el in doc.element.iter(_qn("w:" + tag)):
            kids = [c for c in el if isinstance(c.tag, str)]
            def _key(c):
                local = c.tag.split("}")[-1]
                return idx.get(local, len(order) + 1)   # unknown → keep at end, stable
            ordered = sorted(kids, key=_key)
            if ordered != kids:
                for c in kids:
                    el.remove(c)
                for c in ordered:
                    el.append(c)
                fixed += 1
    return fixed


def remove_trauma_cover_column(doc):
    """Cover-summary table 'Life cover | TPD cover | Income protection | Trauma' — when
    trauma is not advised, drop the Trauma column so it doesn't sit empty. Removes the
    matching cell from every row plus one tblGrid column, redistributing its width."""
    from docx.oxml.ns import qn as _qn
    removed = 0
    for tb in doc.tables:
        rows = tb.rows
        if not rows:
            continue
        header_txt = " ".join(c.text for c in rows[0].cells)
        if "Life cover" not in header_txt or "Trauma" not in header_txt:
            continue
        # find the column index whose header cell mentions Trauma
        col = next((i for i, c in enumerate(rows[0].cells) if "Trauma" in c.text), None)
        if col is None:
            continue
        tbl = tb._tbl
        grid = tbl.find(_qn("w:tblGrid"))
        cols = grid.findall(_qn("w:gridCol")) if grid is not None else []
        # width to redistribute
        try:
            freed = int(cols[col].get(_qn("w:w"))) if col < len(cols) else 0
        except (TypeError, ValueError):
            freed = 0
        # remove the cell at `col` in each row
        for tr in tbl.findall(_qn("w:tr")):
            tcs = tr.findall(_qn("w:tc"))
            if col < len(tcs):
                tr.remove(tcs[col])
        # remove the grid column, spread its width across the rest
        if col < len(cols):
            grid.remove(cols[col])
            rest = grid.findall(_qn("w:gridCol"))
            if rest and freed:
                add = freed // len(rest)
                for gc in rest:
                    try:
                        gc.set(_qn("w:w"), str(int(gc.get(_qn("w:w"))) + add))
                    except (TypeError, ValueError):
                        pass
        removed += 1
    return removed


def fill_insurance_commissions(doc):
    """Fill the blank $ amounts in the 'Insurance Fees – Fee from Product' commission tables.
    Layout: Upfront Commission = 66% of premium, On-Going = 22%; each split 10% Licensee /
    90% Brightday. Amounts are computed from the premium shown in the row's Premium cell.
    A cell reads e.g. '$0.0 p.a. (66%)', '$ p.a. (10%)', or (the "On-Going Commission"
    columns — a template inconsistency, no leading "$" at all) '0.0 p.a. (22%)'; we set
    the leading amount (adding a "$" if one isn't already there)."""
    import re as _re

    def _num(s):
        m = _re.search(r'\$?\s*([\d,]+(?:\.\d+)?)', s or "")
        return float(m.group(1).replace(",", "")) if m else None

    filled = 0
    for tb in doc.tables:
        if not tb.rows:
            continue
        hdr = [c.text.strip() for c in tb.rows[0].cells]
        if not any("Commission" in h for h in hdr):
            continue
        # premium (before rebate) from the first data row's premium column (col 1)
        prem = None
        for row in tb.rows[1:]:
            if len(row.cells) > 1:
                prem = _num(row.cells[1].text)
                if prem:
                    break
        if not prem:
            continue
        upfront_total = 0.66 * prem
        ongoing_total = 0.22 * prem
        # classify each column as upfront / ongoing / other from the header text
        col_kind = ["upfront" if "Upfront" in h else "ongoing" if "On-Going" in h or "Ongoing" in h
                    else "other" for h in hdr]
        for row in tb.rows[1:]:
            for ci, cell in enumerate(row.cells):
                if ci >= len(col_kind) or col_kind[ci] == "other":
                    continue
                txt = cell.text
                mpct = _re.search(r'\((\d+)%\)', txt)
                if not mpct:
                    continue
                # 2026-09-06 fix: the template's "On-Going Commission" placeholder cells
                # ("0.0 p.a. (22%)") never carried a leading "$" (unlike the "Upfront
                # Commission" cells, "$0.0 p.a. (66%)") — the old guard required a
                # literal "$" to consider a cell fillable, so every ongoing-commission
                # figure silently stayed "0.0" forever regardless of premium.
                base = upfront_total if col_kind[ci] == "upfront" else ongoing_total
                pct = int(mpct.group(1))
                if pct in (66, 22):
                    amt = base
                elif pct in (10, 90):
                    amt = base * pct / 100.0
                else:
                    continue
                new_txt = _re.sub(r'^\$?\s*[\d,]*(?:\.\d+)?\s*', f"${amt:,.2f} ", txt, count=1)
                if new_txt != txt:
                    p = cell.paragraphs[0]
                    if p.runs:
                        p.runs[0].text = new_txt
                        for r in p.runs[1:]:
                            r.text = ""
                        filled += 1
    return filled


_ALT_INSURER_CODES = ("{{altInsurer1}}", "{{altInsurer2}}", "{{p2_2}}", "{{p2_3}}",
                      "{{f2}}", "{{f3}}", "{{r1_2}}", "{{r1_3}}")


def remove_unfilled_alt_insurer_rows(doc):
    """The feature-comparison table has rows for a 2nd/3rd alternative insurer. When the quote
    lists fewer insurers those cells stay as unresolved {{altInsurer2}} etc. Remove any table
    row still carrying an alternative-insurer placeholder so no {{ }} reaches the client."""
    from docx.oxml.ns import qn as _qn
    removed = 0
    for tb in doc.tables:
        for row in list(tb.rows):
            txt = "".join(t.text or "" for t in row._tr.iter(_qn("w:t")))
            if any(code in txt for code in _ALT_INSURER_CODES):
                row._tr.getparent().remove(row._tr)
                removed += 1
    return removed


def process_soa(template_bytes, data, conditionals, scenario_library=None, scenario_num="",
                brightly_suggestions=None):
    """
    brightly_suggestions: dict mapping {{code}} → suggestion string.
    When provided, each replaced code gets its auto-populated value in red
    followed by the Brightly suggestion in blue inline.
    """
    import gc
    buf = io.BytesIO(template_bytes)
    doc = Document(buf)
    del template_bytes, buf
    gc.collect()

    runtime_unmapped = UNMAPPED_CODES - {k for k, v in data.items() if v}

    # Step 1: Splice scenario content first so every DeleteIf* marker injected
    # by scenario sub-blocks (Insurance Fees tables, trauma blocks, etc.) is
    # present in the document before the deletion pass runs.
    if scenario_num:
        insert_scenario_content(doc, scenario_library, scenario_num)

    # Step 1a: Splice in Word tables for marker codes.
    # Runs AFTER scenario insertion and BEFORE find-and-replace so marker text
    # is never touched as a string substitution.
    insert_inflation_growth_table(
        doc,
        data.get("_inflation_balance"),
        data.get("_inflation_years"),
    )
    # insert_current_super_table removed — {{tbl_CurrentSuperFundsRiskProfilePerformance}}
    # placeholder has been removed from all templates (table already appears in
    # 'Your Current Super' via a separate mechanism; marker caused a duplicate).

    # Step 1a(ii): Master template — generate the risk/model allocation table from the
    # allocation spreadsheet and splice it at {{RiskAllocationTable}}. No-op if the
    # module is unavailable or the (platform, model) can't be resolved (marker left).
    if _risk_alloc is not None and data.get("_model"):
        try:
            _risk_alloc.insert_risk_allocation_table(
                doc,
                data.get("_platform", ""),
                data.get("_model", ""),
                xlsx_path=(data.get("_alloc_xlsx") or None),
            )
            _risk_alloc.insert_model_strategy_narrative(
                doc, data.get("_platform", ""), data.get("_model", ""),
                xlsx_path=(data.get("_alloc_xlsx") or None))
        except Exception as e:
            print(f"[risk-allocation] skipped: {e}")

    # Step 1a(ii-b): master template — inject the platform x model PDS/TMD reference tables.
    if _plat_lib is not None and data.get("_model"):
        try:
            _plat_lib.insert_pdstmd(doc, data.get("_platform", ""), data.get("_model", ""))
        except Exception as e:
            print(f"[platform-library] skipped: {e}")

    # Step 1a(ii-c): master template — split the client's balance across the model's
    # underlying securities (rollover-aware: full vs partial retention) at {{ModelHoldingsTable}}.
    if _holdings is not None and data.get("_model") and data.get("_inflation_balance"):
        try:
            _holdings.insert_holdings_table(
                doc, data.get("_platform", ""), data.get("_model", ""),
                data.get("_inflation_balance"), data.get("_rollover_type", ""))
        except Exception as e:
            print(f"[holdings] skipped: {e}")

    # Step 1a(iii): master template — splice the Current-vs-Recommended fee table from the
    # fee comparison result into {{PlatformProductTable}} (no-op if no fee result).
    if _fee_int is not None and data.get("_fee_result"):
        try:
            _fee_int.insert_product_table(doc, data["_fee_result"])
            _fee_int.insert_platform_fee_table(doc, data["_fee_result"])
        except Exception as e:
            print(f"[fee-table] skipped: {e}")

    # Step 1a(iv): master template — splice the full insurance needs-analysis table from the
    # inscalc dict into {{NeedsAnalysisTable}} (was just two summary figures + a red prompt).
    if data.get("_inscalc_raw"):
        try:
            _nn = insert_needs_analysis_table(
                doc, data["_inscalc_raw"], no_trauma=bool(conditionals.get("DeleteIfNoScopedTrauma")))
            if _nn:
                print(f"Inserted needs-analysis table ({_nn} marker(s))")
        except Exception as e:
            print(f"[needs-analysis-table] skipped: {e}")

    # Step 1b: Apply ALL conditional deletions in one pass over the fully-spliced
    # document — catches markers from both the top-level template and injected content.
    apply_conditional_deletions(doc, conditionals)

    # Step 1b(i-a): NOI reminder wording. With personal deductible contributions the client "must" lodge the notice;
    # with only non-concessional contributions it applies only if they decide to claim a deduction.
    if (data.get("_noi_pdc") or 0) <= 0 and (data.get("_noi_ncc") or 0) > 0:
        _noi_old = "As you are currently making personal deductible contributions to your superannuation fund, you must"
        _noi_new = ("You have made personal (after-tax) contributions to your superannuation fund this financial year. "
                    "If you intend to claim a tax deduction for any of them, you must")
        for _p in doc.paragraphs:
            if _noi_old in _p.text:
                _ts = list(_p._p.iter(qn("w:t")))
                _full = "".join(t.text or "" for t in _ts).replace(_noi_old, _noi_new, 1)
                if _ts:
                    _ts[0].text = _full
                    for _t in _ts[1:]:
                        _t.text = ""
                break
    # Step 1b(ii): table-ROW conditionals ({{RowDeleteIf<Key>}} inside a cell).
    apply_row_conditional_deletions(doc, conditionals)
    # Step 1b(iii): renumber recommendations across the surviving set (single-source #2).
    renumber_recommendations(doc)
    # Step 1b(iv): renumber body appendix headings so a removed MDA appendix leaves no gap.
    renumber_appendices(doc)
    # Step 1b(v): filter the PDS/TMD insurer appendix tables to the recommended insurer only.
    _rec_ins = data.get("{{RecommendedInsurer}}", "")
    if _rec_ins:
        _n = filter_insurer_pdstmd(doc, _rec_ins)
        if _n:
            print(f"Filtered insurer PDS/TMD appendix to '{_rec_ins}' ({_n} other rows removed)")

    for paragraph in doc.paragraphs:
        process_paragraph_text(paragraph, data, runtime_unmapped, brightly_suggestions)

    for table in doc.tables:
        process_table(table, data, runtime_unmapped, brightly_suggestions)

    for section in doc.sections:
        for hdr in [section.header, section.footer,
                    section.even_page_header, section.even_page_footer,
                    section.first_page_header, section.first_page_footer]:
            if hdr:
                for paragraph in hdr.paragraphs:
                    process_paragraph_text(paragraph, data, runtime_unmapped, brightly_suggestions)
                for table in hdr.tables:
                    process_table(table, data, runtime_unmapped, brightly_suggestions)

    # Post-process: collapse any $$ → $ produced when the template has a literal $
    # immediately before a {{code}} whose substituted value also starts with $.
    def _fix_double_dollars(paragraphs):
        for para in paragraphs:
            for run in para.runs:
                if "$$" in run.text:
                    run.text = run.text.replace("$$", "$")

    _fix_double_dollars(doc.paragraphs)
    for tbl in doc.tables:
        for row in tbl.rows:
            for tcell in row.cells:
                _fix_double_dollars(tcell.paragraphs)

    # Client-facing trauma cleanup (only when trauma is not advised): strip trauma from
    # scope headings / recommendation enumerations, leaving back-matter methodology alone.
    if conditionals.get("DeleteIfNoScopedTrauma"):
        scrub_client_facing_trauma(doc)
        remove_trauma_cover_column(doc)

    # Fill the blank commission $ amounts in the insurance fee tables (66%/22% of premium,
    # split 10% Licensee / 90% Brightday). Runs after replacement so the premium is populated.
    try:
        _nfilled = fill_insurance_commissions(doc)
        if _nfilled:
            print(f"Filled {_nfilled} insurance commission amounts")
    except Exception as e:
        print(f"[insurance-commissions] skipped: {e}")

    # Drop feature-comparison rows for alternative insurers the quote didn't provide.
    try:
        _nalt = remove_unfilled_alt_insurer_rows(doc)
        if _nalt:
            print(f"Removed {_nalt} unfilled alternative-insurer row(s)")
    except Exception as e:
        print(f"[alt-insurer-rows] skipped: {e}")
    for section in doc.sections:
        for hdr in [section.header, section.footer,
                    section.even_page_header, section.even_page_footer,
                    section.first_page_header, section.first_page_footer]:
            if hdr:
                _fix_double_dollars(hdr.paragraphs)

    # Repair bookmarks (orphans from deletions, duplicate ids from injection) then guarantee
    # schema-valid child ordering — both are Word "corrupted" triggers that LibreOffice ignores.
    try:
        clean_bookmarks(doc)
    except Exception as e:
        print(f"[bookmark-clean] skipped: {e}")
    try:
        normalize_ooxml_child_order(doc)
    except Exception as e:
        print(f"[ooxml-normalize] skipped: {e}")

    out = io.BytesIO()
    doc.save(out)
    del doc
    gc.collect()
    out.seek(0)

    # Strip any Word review comments from the output. The tasks those comments
    # represent (conditional deletions, generated tables, adviser prompts) are handled
    # by this skill; the comments themselves must never reach the client — especially as
    # finished SOAs are now run through ChatGPT by compliance and by prospective clients.
    if _strip_comments is not None:
        try:
            return io.BytesIO(_strip_comments.strip_comments(out.getvalue()))
        except Exception as e:
            print(f"[strip-comments] skipped: {e}")
    return out


# ─────────────────────────────────────────────
# AI REVIEW PASS
# ─────────────────────────────────────────────

def extract_soa_paragraphs(docx_bytes):
    """
    Extract all body paragraphs from a generated SOA for AI review.

    Returns a list of dicts:
        index  int  — position in doc.paragraphs (0-based)
        text   str  — full paragraph text
        style  str  — Word style name (e.g. 'Normal', 'Heading 1')

    Only non-empty paragraphs are returned.
    """
    doc = Document(io.BytesIO(docx_bytes))
    result = []
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text:
            result.append({
                "index": i,
                "text":  text,
                "style": para.style.name if para.style else "Normal",
            })
    return result


def build_review_context(data, conditionals, scenario=""):
    """
    Build a concise client fact summary for Brightly's AI review reasoning.

    Returns a plain-English dict that Brightly reads alongside the SOA paragraphs
    to identify factual contradictions.  Only includes facts relevant to spotting
    contradictions — not the full data map.
    """
    def _yn(val):
        return "Yes" if val else "No"

    no_dep_raw = data.get("{{NoDependants}}", "0") or "0"
    try:
        no_dep_total = int(no_dep_raw)
    except (ValueError, TypeError):
        no_dep_total = 0

    # Derive has_spouse from MaritalStatus — the authoritative field.
    # {{NoDependants}} was set as (1 if has_spouse else 0) + child_count during
    # extraction, so we must apply the same logic here to back-calculate child_count.
    marital_status_lc = data.get("{{MaritalStatus}}", "").strip().lower()
    _PARTNERED = {"married", "defacto", "de facto", "de-facto", "partner", "partnered"}
    has_spouse = marital_status_lc in _PARTNERED
    child_count = max(0, no_dep_total - (1 if has_spouse else 0))

    has_primary_prop  = bool(data.get("{{ValueOfPrimaryResidence}}", ""))
    has_invest_prop   = bool(data.get("{{ValueOfInvestmentProperty}}", ""))
    has_mortgage      = bool(data.get("{{DebtOnPrimaryResidence}}", "")
                             or data.get("{{DebtOnInvestmentProperty}}", ""))
    has_other_debt    = bool(data.get("{{PersonalLoan1Value}}", ""))
    has_any_debt      = not conditionals.get("DeleteIfNoDebts", False)

    has_current_ins   = not conditionals.get("DeleteIfNoCurrentInsurance", False)
    has_underwritten  = not conditionals.get("DeleteifNoCurrentUnderwrittenInsurance", False)
    no_insurance_adv  = conditionals.get("DeleteIfNoInsuranceAdvice", False)
    no_salsac         = conditionals.get("DeleteIfNoSalarySacrificeAdvice", False)

    age_str = data.get("{{CurrentAge}}", "")
    try:
        age_val = int(age_str)
    except (ValueError, TypeError):
        age_val = None

    return {
        "client_name":                data.get("{{ClientFullName}}", ""),
        "age":                        age_str,
        "marital_status":             data.get("{{MaritalStatus}}", ""),
        "has_spouse_or_partner":      _yn(has_spouse),
        "total_dependants":           str(no_dep_total),
        "has_children":               _yn(child_count > 0),
        "child_count":                str(child_count),
        "owns_primary_residence":     _yn(has_primary_prop),
        "owns_investment_property":   _yn(has_invest_prop),
        "has_mortgage":               _yn(has_mortgage),
        "has_other_debts":            _yn(has_other_debt),
        "has_any_debt":               _yn(has_any_debt),
        "has_current_super_insurance":_yn(has_current_ins),
        "has_underwritten_insurance": _yn(has_underwritten),
        "insurance_advice_scoped_in": _yn(not no_insurance_adv),
        "salary_sacrifice_scoped_in": _yn(not no_salsac),
        "insurance_scenario":         scenario,
        "rollover_type":              _SCENARIO_ROLLOVER.get(scenario, ""),
        "employment_status":          data.get("{{EmploymentStatus}}", ""),
        "current_super_balance":      data.get("{{fld_CurrentSuperannuationBalance}}", ""),
        "retirement_age":             data.get("{{RetirementAge}}", ""),
        "gross_salary":               data.get("{{ClientSalary}}", ""),
    }


def apply_ai_suggestions(docx_bytes, suggestions):
    """
    Apply AI review suggestions to a generated SOA docx.

    For each suggestion, finds the first body paragraph whose text contains
    `search_text` (case-insensitive), highlights that paragraph in yellow, and
    inserts a clearly formatted "Brightly Review" note paragraph immediately
    before it so the paraplanner can see the reason and decide.

    Args:
        docx_bytes  (bytes): Generated SOA as bytes.
        suggestions (list):  Each item must have:
                               search_text  str  — verbatim phrase from the paragraph
                               reason       str  — plain-English explanation for the flag

    Returns:
        (io.BytesIO, int): Modified docx bytes and count of suggestions applied.
                           If no suggestions match, original bytes are returned unchanged.
    """
    from docx.enum.text import WD_COLOR_INDEX

    REVIEW_HEX  = "C05000"   # dark orange — prominent but not alarming
    YELLOW      = WD_COLOR_INDEX.YELLOW

    doc         = Document(io.BytesIO(docx_bytes))
    paras       = doc.paragraphs
    annotated   = set()   # paragraph indices already annotated (avoid duplicates)
    applied     = 0

    for suggestion in suggestions:
        search_text = (suggestion.get("search_text") or "").strip().lower()
        reason      = (suggestion.get("reason")      or "").strip()
        if not search_text or not reason:
            continue

        # Find first matching paragraph not already annotated
        match_idx = None
        for i, para in enumerate(paras):
            if search_text in para.text.lower() and i not in annotated:
                match_idx = i
                break
        if match_idx is None:
            continue

        annotated.add(match_idx)
        para = paras[match_idx]

        # ── 1. Yellow-highlight every run in the flagged paragraph ──────────
        for run in para.runs:
            run.font.highlight_color = YELLOW

        # ── 2. Build the review-note paragraph element ───────────────────────
        # Styled: bold italic 8pt Arial in dark orange, tight spacing above.
        review_el = OxmlElement('w:p')

        pPr = OxmlElement('w:pPr')
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:before'), '0')
        spacing.set(qn('w:after'),  '40')
        pPr.append(spacing)
        review_el.append(pPr)

        r_el = OxmlElement('w:r')
        rPr  = OxmlElement('w:rPr')
        rPr.append(OxmlElement('w:b'))
        rPr.append(OxmlElement('w:i'))
        sz = OxmlElement('w:sz');    sz.set(qn('w:val'), '16');   rPr.append(sz)   # 8pt
        sz2 = OxmlElement('w:szCs'); sz2.set(qn('w:val'), '16');  rPr.append(sz2)
        col = OxmlElement('w:color'); col.set(qn('w:val'), REVIEW_HEX); rPr.append(col)
        fnt = OxmlElement('w:rFonts')
        fnt.set(qn('w:ascii'), 'Calibri'); fnt.set(qn('w:hAnsi'), 'Calibri')
        rPr.append(fnt)
        r_el.append(rPr)

        t_el = OxmlElement('w:t')
        t_el.text = f"⚑ Brightly Review: {reason}"
        t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        r_el.append(t_el)
        review_el.append(r_el)

        # ── 3. Insert the note immediately before the flagged paragraph ──────
        para._element.addprevious(review_el)
        applied += 1

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf, applied


# ─────────────────────────────────────────────
# CLI ENTRY POINT
# ─────────────────────────────────────────────

def _check_deps():
    missing = []
    try:
        import python_calamine  # noqa: F401
    except ImportError:
        missing.append("python-calamine")
    try:
        import docx  # noqa: F401
    except ImportError:
        missing.append("python-docx")
    if missing:
        print(f"ERROR: Missing dependencies: {', '.join(missing)}", file=sys.stderr)
        print(f"       Run: pip3 install {' '.join(missing)}", file=sys.stderr)
        sys.exit(1)


def build_needs_analysis_table_elements(ins, no_trauma=True):
    """Build the full insurance needs-analysis table (Life / TPD / IP [/ Trauma]) from the
    inscalc dict, so the SOA shows the whole calculation, not just two summary figures.
    Returns [<w:tbl>] or [] if there's nothing to show."""
    if not ins:
        return []
    from lxml import etree
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    NAVY, SECTION, GREY = "1D2951", "960145", "F2F2F2"

    def E(tag, attrs=None):
        el = etree.Element(f"{{{W}}}{tag}")
        for k, v in (attrs or {}).items():
            el.set(f"{{{W}}}{k}", str(v))
        return el

    def money(x):
        try:
            return f"${float(x):,.0f}"
        except (TypeError, ValueError):
            return ""

    def cell(text, w, *, bold=False, color="000000", fill=None, align="left", span=None):
        tc = E("tc"); tcPr = E("tcPr"); tc.append(tcPr)
        tcPr.append(E("tcW", {"w": w, "type": "dxa"}))
        if span:
            tcPr.append(E("gridSpan", {"val": span}))
        if fill:
            tcPr.append(E("shd", {"val": "clear", "fill": fill}))
        p = E("p"); pPr = E("pPr"); p.append(pPr)
        pPr.append(E("jc", {"val": align}))
        pPr.append(E("spacing", {"after": "0"}))
        r = E("r"); rPr = E("rPr"); r.append(rPr)
        if bold:
            rPr.append(E("b"))
        rPr.append(E("color", {"val": color}))
        rPr.append(E("sz", {"val": "22"}))
        rPr.append(E("rFonts", {"ascii": "Calibri", "hAnsi": "Calibri"}))
        t = E("t"); t.text = text or ""
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t); p.append(r); tc.append(p)
        return tc

    W1, W2 = "7000", "3204"
    tbl = E("tbl"); tblPr = E("tblPr"); tbl.append(tblPr)
    tblPr.append(E("tblW", {"w": "10204", "type": "dxa"}))
    bdr = E("tblBorders")
    for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = E(s); b.set(f"{{{W}}}val", "single"); b.set(f"{{{W}}}sz", "4"); b.set(f"{{{W}}}color", "CCCCCC")
        bdr.append(b)
    tblPr.append(bdr)
    tblPr.append(E("tblLayout", {"type": "fixed"}))
    grid = E("tblGrid"); tbl.append(grid)
    grid.append(E("gridCol", {"w": W1})); grid.append(E("gridCol", {"w": W2}))

    def row(label, amount, *, bold=False, fill=None, color="000000"):
        tr = E("tr")
        tr.append(cell(label, W1, bold=bold, fill=fill, color=color))
        tr.append(cell(amount, W2, bold=bold, fill=fill, align="right", color=color))
        tbl.append(tr)

    def section(title):
        tr = E("tr")
        tr.append(cell(title, "10204", bold=True, color="FFFFFF", fill=SECTION, span=2))
        tbl.append(tr)

    # header
    tr = E("tr"); trPr = E("trPr"); tr.append(trPr); trPr.append(E("tblHeader"))
    tr.append(cell("Insurance Needs Analysis", W1, bold=True, color="FFFFFF", fill=NAVY))
    tr.append(cell("Amount", W2, bold=True, color="FFFFFF", fill=NAVY, align="right"))
    tbl.append(tr)

    sa = ins.get("strategy_a", {}) or {}
    life = ins.get("life", {}) or {}
    dime = life.get("strategy_a_dime", {}) or {}
    life_rec = sa.get("life_recommended", dime.get("cover_required"))
    if life_rec is not None:
        section("Life Insurance — Strategy A (Top Cover, DIME method)")
        if dime.get("i_income") is not None:
            row("Income replacement (I)", money(dime["i_income"]))
        if dime.get("m_mortgage") is not None:
            row("Mortgage (M)", money(dime["m_mortgage"]))
        if dime.get("e_expenses") is not None:
            row("Education / final expenses (E)", money(dime["e_expenses"]))
        if dime.get("less_existing"):
            row("Less: existing cover and assets available", f"({money(dime['less_existing'])})")
        row("Assessed life insurance cover", money(life_rec), bold=True, fill=GREY)
        life_c = life.get("strategy_c_self_insurance", {}) or {}
        if life_c.get("triggered") and life_c.get("cover_required") is not None:
            row("Strategy C — Self-Insurance Alternative", money(life_c["cover_required"]),
                bold=True, color="E6006E")

    tpd = ins.get("tpd", {}) or {}
    tpd_rec = sa.get("tpd_recommended", (tpd.get("strategy_a_needs", {}) or {}).get("cover_required"))
    if tpd_rec is not None:
        section("Total & Permanent Disability (TPD)")
        row("Assessed TPD cover (needs checklist)", money(tpd_rec), bold=True, fill=GREY)
        tpd_c = tpd.get("strategy_c_self_insurance", {}) or {}
        if tpd_c.get("triggered") and tpd_c.get("cover_required") is not None:
            row("Strategy C — Self-Insurance Alternative", money(tpd_c["cover_required"]),
                bold=True, color="E6006E")

    ip = ins.get("ip", {}) or {}
    ipm = ip.get("recommended_monthly_benefit_gross", ip.get("monthly_gross_benefit_70pct"))
    if ipm is not None:
        section("Income Protection")
        row("Monthly benefit (70% of income)", f"{money(ipm)} per month", bold=True, fill=GREY)
        if ip.get("after_tax_monthly_benefit") is not None:
            row("After-tax monthly benefit", f"{money(ip['after_tax_monthly_benefit'])} per month")
        if ip.get("suggested_waiting_period"):
            row("Waiting period", str(ip["suggested_waiting_period"]))
        if ip.get("recommended_benefit_period"):
            row("Benefit period", str(ip["recommended_benefit_period"]))

    if not no_trauma:
        tr_ = ins.get("trauma", {}) or {}
        rec = tr_.get("strategy_a_recovery", {}) or {}
        trauma_rec = sa.get("trauma_recommended", rec.get("cover_required"))
        if trauma_rec is not None:
            section("Trauma / Critical Illness — Strategy A (Recovery Cost)")
            row("Assessed trauma cover",
                "Deferred" if rec.get("deferred") else money(trauma_rec), bold=True, fill=GREY)

    return [tbl]


def insert_needs_analysis_table(doc, ins, no_trauma=True):
    """Replace each {{NeedsAnalysisTable}} marker paragraph with the generated table."""
    els = build_needs_analysis_table_elements(ins, no_trauma)
    if not els:
        return 0
    body = doc.element.body
    n = 0
    for p in list(body):
        if p.tag.split('}')[-1] != 'p':
            continue
        if "{{NeedsAnalysisTable}}" in _get_para_text(p):
            idx = list(body).index(p)
            import copy as _copy
            for i, e in enumerate(els):
                body.insert(idx + 1 + i, _copy.deepcopy(e))
            body.remove(p)
            n += 1
    return n


def read_inscalc(path):
    """Read the inscalc needs-analysis JSON and return a {code: value} dict so the SAME
    assessed figures flow into every place the SOA quotes them (single-source; fixes the
    strategy-page vs needs-analysis mismatches, QA #10). Returns {} on any problem."""
    try:
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
    except Exception:
        return {}
    def money(x):
        try:
            return f"${float(x):,.0f}"
        except (TypeError, ValueError):
            return ""
    life, tpd, ip, tr = (d.get(k, {}) or {} for k in ("life", "tpd", "ip", "trauma"))
    sa = d.get("strategy_a", {}) or {}
    out = {}
    life_rec = sa.get("life_recommended", (life.get("strategy_a_dime", {}) or {}).get("cover_required"))
    if life_rec is not None:
        out["{{NeedsAnalysisLifeInsurance}}"] = money(life_rec)
    tpd_rec = sa.get("tpd_recommended", (tpd.get("strategy_a_needs", {}) or {}).get("cover_required"))
    if tpd_rec is not None:
        out["{{NeedsAnalysisTPD}}"] = money(tpd_rec)
    ipm = ip.get("recommended_monthly_benefit_gross", ip.get("monthly_gross_benefit_70pct"))
    if ipm is not None:
        m = money(ipm)
        if m:
            out["{{NeedsAnalysisIP}}"] = f"{m} per month"
    rec = tr.get("strategy_a_recovery", {}) or {}
    trauma_rec = sa.get("trauma_recommended", rec.get("cover_required"))
    if trauma_rec is not None:
        out["{{NeedsAnalysisTrauma}}"] = "Deferred" if rec.get("deferred") else money(trauma_rec)
    life_c = life.get("strategy_c_self_insurance", {}) or {}
    if life_c.get("triggered") and life_c.get("cover_required") is not None:
        out["{{NeedsAnalysisLifeC}}"] = f"{money(life_c['cover_required'])} (debts + $50k, self-insurance alternative)"
    tpd_c = tpd.get("strategy_c_self_insurance", {}) or {}
    if tpd_c.get("triggered") and tpd_c.get("cover_required") is not None:
        out["{{NeedsAnalysisTPDC}}"] = f"{money(tpd_c['cover_required'])} (debts + $50k, self-insurance alternative)"
    return out


def autodiscover_client(client_folder):
    """Given a client folder, locate the standard input files and read the KYC's
    structured fields so 'run soatool on [client]' needs almost no manual config.
    Returns a partial config dict; explicit config keys always win over discovery.

    Derived: fact_finder, kyc_note, inscalc_output, insurance_quote, output_dir,
    risk_profile, platform (= KYC Pearl family), model (= risk profile unless the
    adviser named a specific model), scenario (if the KYC stated one), acclaim,
    no_insurance / no_salsac (from KYC scope)."""
    import glob
    cfg = {}
    def first(*globs, exclude=()):
        for g in globs:
            for h in sorted(glob.glob(g, recursive=True)):
                base = os.path.basename(h).lower()
                if any(x in base for x in exclude):
                    continue
                return h
        return ""
    # Fact Finder: handle both "Fact Find" and "Fact Finder" folders and client-named files;
    # exclude the calculator / inscalc / holdings spreadsheets; when several exist prefer an
    # "UPDATED" one and avoid an "OLD" one (a common data-integrity trap).
    _xl_exclude = ("calculator", "inscalc", "insurance", "holdings", "morningstar", "productrex")
    _ff_cands = []
    for g in (os.path.join(client_folder, "Fact Find*", "*.xlsx"),
              os.path.join(client_folder, "**", "*[Ff]act*[Ff]ind*.xlsx"),
              os.path.join(client_folder, "*.xlsx"),
              os.path.join(client_folder, "**", "*.xlsx")):
        for h in sorted(glob.glob(g, recursive=True)):
            b = os.path.basename(h).lower()
            if not any(x in b for x in _xl_exclude) and h not in _ff_cands:
                _ff_cands.append(h)
    _updated = [c for c in _ff_cands if "updated" in os.path.basename(c).lower()]
    _not_old = [c for c in _ff_cands if "old" not in os.path.basename(c).lower()]
    ff = (_updated or _not_old or _ff_cands or [""])[0]
    cfg["_ff_candidates"] = _ff_cands
    kyc = first(os.path.join(client_folder, "**", "*KYC*File Note*.docx"),
                os.path.join(client_folder, "**", "*KYC*.docx"),
                os.path.join(client_folder, "**", "*File*Note*.docx"))
    ins = first(os.path.join(client_folder, "**", "*_inscalc.json"))
    # Several quotes may exist ("recommended - …", "alt 1 - …"); rank so the recommended one
    # wins deterministically instead of taking whatever sorts/globs first.
    _quotes = [h for h in glob.glob(
        os.path.join(client_folder, "**", "*[Ii]nsurance*[Ss]ummary*.doc*"), recursive=True)
        if not os.path.basename(h).startswith("~$")]
    quote = sorted(_quotes, key=_insurance_quote_rank)[0] if _quotes else ""
    if ff:    cfg["fact_finder"] = ff
    if kyc:   cfg["kyc_note"] = kyc
    if ins:   cfg["inscalc_output"] = ins
    if quote: cfg["insurance_quote"] = quote
    cfg["output_dir"] = os.path.join(client_folder, "Brightly")
    if kyc:
        with open(kyc, "rb") as f:
            k = read_kyc_note(f.read())
        if k.get("risk_profile"): cfg["risk_profile"] = k["risk_profile"]
        if k.get("scenario"):     cfg["scenario"] = k["scenario"]
        meta = k.get("meta", {}) or {}
        fam = (meta.get("model") or "").strip()          # KYC "model" = Pearl family
        if fam: cfg["platform"] = fam
        cfg["model"] = k.get("risk_profile", "")          # risk model (adviser overrides for High Conviction)
        if meta.get("acclaim"): cfg["acclaim"] = True
        scope = k.get("scope", {}) or {}
        if scope.get("insurance") == "out":        cfg["no_insurance"] = True
        if scope.get("salary_sacrifice") == "out": cfg["no_salsac"] = True
    return cfg


def scan_client_documents(client_folder):
    """Walk the whole client folder and categorise supplementary documents that may hold
    data useful to the SOA (super statements, OFA/adviser fee, Morningstar, ProductRex,
    OMNILife quotes, prior SOAs, insurance calculators). Returns {category: [paths]} plus
    a 'hints' list telling Brightly what each is good for."""
    import glob
    found = {}
    def add(cat, path):
        found.setdefault(cat, []).append(path)
    for path in glob.glob(os.path.join(client_folder, "**", "*"), recursive=True):
        if not os.path.isfile(path):
            continue
        rel = os.path.relpath(path, client_folder).replace("\\", "/").lower()
        n = os.path.basename(path).lower()
        ext = os.path.splitext(n)[1]
        # Screenshots / images (a regular input) — read for super/investment/insurance data.
        # Skip identity documents (ID folder) and logos, which are not advice data.
        if ext in (".png", ".jpg", ".jpeg"):
            if "/id/" not in f"/{rel}" and "logo" not in n and "signature" not in n:
                add("screenshots_images", path)
            continue
        if ext not in (".pdf", ".doc", ".docx", ".xlsx", ".xls"):
            continue
        # NOTE: the OFA is an OUTPUT (generated with the SOA), not an input — don't rely on it.
        if "statement of advice" in n or n.startswith("soa") or " soa " in n or "_soa" in n:
            add("prior_soa", path)
        elif "statement" in n and ext == ".pdf":
            add("super_or_fund_statement", path)
        elif "insurance" in n and "summary" in n:
            add("omnilife_quote", path)
        elif "morningstar" in n:
            add("morningstar_report", path)
        elif "productrex" in n or "product rex" in n:
            add("productrex", path)
        elif "insurance" in n and ("calculator" in n or "needs" in n):
            add("insurance_calculator", path)
    hints = []
    if found.get("super_or_fund_statement"):
        hints.append("Super/fund statement(s) found — READ these: they give the current fund's "
                     "investment option, balance, insurance cover and ICR (fills the current-side "
                     "fee comparison and holdings). Statements are a primary data source.")
    if found.get("screenshots_images"):
        hints.append("Screenshot(s)/image(s) found — READ them: they regularly contain current "
                     "super, investment or insurance details the Fact Finder may not fully capture.")
    if found.get("morningstar_report"):
        hints.append("Morningstar report found — read the current investment's ICR / holdings.")
    if found.get("omnilife_quote"):
        hints.append("OMNILife insurance quote found — soatool reads it for the recommended "
                     "insurer, sums insured and premiums.")
    if found.get("productrex"):
        hints.append("ProductRex output found — source for the platform features/benefits (s947D).")
    return found, hints


# Typical growth-asset band for each risk profile (used to sanity-check the recommended
# model against the client's assessed profile — a best-interests alignment check).
PROFILE_GROWTH_BAND = {
    "conservative": (10, 35), "moderately conservative": (28, 50), "moderate": (28, 50),
    "balanced": (48, 72), "growth": (70, 88), "high growth": (85, 100),
}

INSURANCE_SCENARIOS = {
    "1": "Has group insurance, wants underwritten insurance",
    "2": "Has underwritten insurance, wants new underwritten insurance",
    "3": "Has underwritten insurance, wants to maintain underwritten insurance",
    "4": "No insurance, wants underwritten insurance",
    "5": "No insurance, doesn't want insurance",
    "6": "Has group insurance, doesn't want new insurance",
    "7": "Has underwritten insurance, wants to amend / review",
}

def _suggest_scenario(insurance_goal, facts):
    """Best-effort insurance-scenario suggestion from the KYC insurance narrative.
    Returns (scenario_or_None, reason)."""
    t = (insurance_goal or "").lower()
    has_group = "group" in t or facts.get("has_current_super_insurance") == "Yes"
    has_uw    = facts.get("has_underwritten_insurance") == "Yes" or "underwritten" in t and "existing" in t
    wants_new = any(w in t for w in ("apply", "new ", "take out", "full insurance review", "review", "increase"))
    declines  = any(w in t for w in ("do not wish", "does not want", "not in scope", "no insurance", "declined"))
    if declines and not wants_new:
        return (("6" if has_group else "5"), "narrative indicates the client is not taking new cover")
    if has_group and wants_new:
        return ("1", "narrative mentions existing group cover and a move to underwritten cover")
    if has_uw and wants_new:
        return ("2", "narrative mentions existing underwritten cover and new cover")
    if not has_group and not has_uw and wants_new:
        return ("4", "narrative indicates no current cover and new underwritten cover")
    return (None, "could not infer confidently from the KYC")

def preflight_client(client_folder):
    """Pre-vetting gate. Auto-resolve what we can from the client folder + KYC + Fact
    Finder, then surface the DECISIONS a paraplanner must make and the DATA-QUALITY issues
    to sanitise BEFORE generation. Returns a structured report; the agent asks the
    decisions, the paraplanner fixes the data, then generation runs clean."""
    report = {"client_folder": client_folder, "resolved": {}, "decisions": [], "data_issues": []}
    cfg = autodiscover_client(client_folder)
    report["files"] = {k: cfg.get(k, "") for k in
                       ("fact_finder", "kyc_note", "inscalc_output", "insurance_quote")}

    # Explore the folder for supplementary documents that may hold useful data.
    docs, doc_hints = scan_client_documents(client_folder)
    report["additional_documents"] = {k: v for k, v in docs.items()}
    report["helpful_data"] = doc_hints

    # Flag super/fund statements that can't be read (password-protected) so the paraplanner
    # provides an unlocked copy or transcribes the key data — otherwise the current-side
    # data silently doesn't flow through.
    def _pdf_unreadable(path):
        if not path.lower().endswith(".pdf"):
            return False
        try:
            from pypdf import PdfReader
            r = PdfReader(path)
            if r.is_encrypted:
                try:
                    if r.decrypt("") == 0:
                        return True
                except Exception:
                    return True
            return not (r.pages[0].extract_text() or "").strip()
        except Exception:
            return True
    for stmt in docs.get("super_or_fund_statement", []):
        if _pdf_unreadable(stmt):
            report["data_issues"].append(
                f"Super/fund statement '{os.path.basename(stmt)}' is password-protected or "
                f"unreadable — provide an unlocked copy or transcribe the current option, "
                f"balance, insurance and ICR into the Fact Finder.")
    # If an OMNILife quote turned up in the wider scan, feed it back to discovery — ranked so
    # the recommended quote wins over any alternative (walk order is otherwise arbitrary).
    if not cfg.get("insurance_quote") and docs.get("omnilife_quote"):
        cfg["insurance_quote"] = sorted(docs["omnilife_quote"], key=_insurance_quote_rank)[0]

    kyc = {}
    if cfg.get("kyc_note"):
        with open(cfg["kyc_note"], "rb") as f:
            kyc = read_kyc_note(f.read())
    if not cfg.get("fact_finder"):
        report["data_issues"].append("No Fact Finder (.xlsx) found in the client folder — required.")
        return report

    risk_profile = cfg.get("risk_profile", "")
    with open(cfg["fact_finder"], "rb") as f:
        data, cond = read_fact_finder(f.read(), risk_profile or "Balanced", False,
                                      platform=cfg.get("platform", ""))
    facts = build_review_context(data, cond)

    # ── Resolved ──
    R = report["resolved"]
    R["client"]       = data.get("{{ClientFullName}}", facts.get("client_name", ""))
    R["platform"]     = cfg.get("platform", "") or "(not in KYC — confirm)"
    R["model"]        = cfg.get("model", risk_profile)
    R["risk_profile"] = risk_profile or "(not in KYC — confirm)"
    R["balance"]      = data.get("{{CurrentBalance}}", "")
    R["age"]          = facts.get("age", "")
    R["scope"]        = kyc.get("scope", {})
    R["acclaim"]      = bool((kyc.get("meta", {}) or {}).get("acclaim"))

    # ── Decisions ──
    scen = kyc.get("scenario", "")
    scen_known = scen in INSURANCE_SCENARIOS
    _sug = None
    if not scen_known:
        _sug, _why = _suggest_scenario((kyc.get("goals", {}) or {}).get("insurance", ""), facts)
        report["decisions"].append({
            "id": "scenario",
            "question": "Which insurance scenario applies to this client?",
            "options": [{"value": k, "label": v} for k, v in INSURANCE_SCENARIOS.items()],
            "suggested": _sug, "why": _why})
    # Rollover is set by the insurance scenario; show it from the known/suggested one.
    _eff_scen = scen if scen_known else _sug
    R["rollover"] = (_SCENARIO_ROLLOVER.get(_eff_scen, "(set by the insurance scenario)")
                     if _eff_scen else "(set by the insurance scenario)")

    # Multiple Fact Finders (e.g. OLD vs UPDATED) — confirm which to use.
    if len(cfg.get("_ff_candidates", [])) > 1:
        report["data_issues"].append(
            "Multiple Fact Finders found (" +
            ", ".join(os.path.basename(c) for c in cfg["_ff_candidates"]) +
            f") — using '{os.path.basename(cfg.get('fact_finder',''))}'. Confirm it is the current one.")

    if (cfg.get("model", risk_profile) or "").strip().lower() == "high growth":
        report["decisions"].append({
            "id": "model",
            "question": "Recommend the standard High Growth model, or the more intense High Conviction model?",
            "options": [{"value": "High Growth", "label": "High Growth (standard)"},
                        {"value": "High Conviction", "label": "High Conviction (concentrated; same High Growth risk profile)"}],
            "suggested": "High Growth", "why": "KYC risk profile is High Growth; High Conviction is a deliberate model choice"})

    # Insurer figures need an OMNILife quote; the fee comparison needs the CURRENT holdings
    # (from a super statement / screenshot / Fact Finder). The adviser fee is the Brightday
    # standard (1.1% p.a. capped $10k) unless the paraplanner specifies otherwise — NOT an OFA
    # (the OFA is generated with the SOA, so it does not exist yet).
    have_quote  = bool(cfg.get("insurance_quote"))
    have_current = bool(docs.get("super_or_fund_statement") or docs.get("morningstar_report")
                        or docs.get("screenshots_images"))
    insurance_in = (kyc.get("scope", {}) or {}).get("insurance") != "out"
    if insurance_in and not have_quote:
        report["decisions"].append({
            "id": "insurance_quote",
            "question": "Insurance is in scope but no OMNILife quote was found. Provide one now "
                        "(fills the recommended-insurer, sums-insured and premium figures), or "
                        "generate and complete the insurer tables later?",
            "options": [{"value": "provide", "label": "Provide the OMNILife quote now"},
                        {"value": "skip", "label": "Generate now; adviser adds insurer figures later"}],
            "suggested": "provide", "why": "the recommended-insurer/premium figures come from the OMNILife quote"})
    if not have_current:
        report["decisions"].append({
            "id": "current_holdings",
            "question": "No super/fund statement, Morningstar report or screenshot was found for "
                        "the CURRENT holdings. The fee comparison's current side needs the current "
                        "fund's investment option and ICR — confirm from the Fact Finder, or supply "
                        "a statement?",
            "options": [{"value": "fact_finder", "label": "Use what's in the Fact Finder (may lack the ICR)"},
                        {"value": "statement", "label": "Add a super statement / screenshot for accurate current fees"}],
            "suggested": "statement", "why": "a statement gives the accurate current option + ICR for the fee comparison"})

    # ── Data-quality issues (paraplanner sanitises) ──
    D = report["data_issues"]
    if not R["balance"]:
        D.append("Current super balance is missing or zero in the Fact Finder.")
    # Multiple current super funds captured as one comma-joined name (e.g. "Acclaim Wealth,
    # Australian Super"). The Current-Super table, Product Cost comparison and Feature
    # Comparison then treat them as a single fund with one balance. Flag so the paraplanner
    # splits them into separate funds — each with its own balance and type — or confirms which
    # is the fund being rolled over.
    _cur_funds = (data.get("{{CurrentSuperFunds}}", "") or "").strip()
    _fund_names = [x.strip() for x in _cur_funds.split(",") if x.strip()]
    if len(_fund_names) > 1:
        D.append(
            f"Multiple current super funds are recorded as one entry ({_cur_funds!r}). "
            f"Split them into separate funds — each with its own balance and type — so the "
            f"'Your Current Super' table, Product Cost comparison and Feature Comparison show "
            f"them accurately; otherwise only the combined balance is compared. If only one is "
            f"being rolled over, record just that fund as the current fund.")
    if not R["age"]:
        D.append("Date of birth / age is missing in the Fact Finder.")
    if not facts.get("gross_salary"):
        D.append("Gross income appears missing — needed for salary sacrifice / IP needs analysis.")
    # scope conflict: salary sacrifice marked IN but the narrative says otherwise.
    # (Insurance is intentionally excluded — its narrative often says a SUB-cover like
    #  trauma is 'not in scope', which is not a whole-of-insurance conflict.)
    ss_goal = (kyc.get("goals", {}) or {}).get("salary_sacrifice", "").lower()
    if (kyc.get("scope", {}) or {}).get("salary_sacrifice") == "in" and "not in scope" in ss_goal:
        D.append("Scope conflict: salary sacrifice is marked IN scope but the KYC narrative "
                 "says 'not in scope' — confirm whether to include it.")
    # estate scoped in but no beneficiary named
    if (kyc.get("scope", {}) or {}).get("estate_planning") == "in" and not data.get("{{BindingDeathNominee}}"):
        D.append("Estate planning is in scope but no beneficiary/nominee is captured — adviser must name one.")
    # placeholder / test contact data
    email = (data.get("{{ClientEmail}}", "") or "").lower()
    if any(x in email for x in ("test", "example.com", "@@", "asdf")):
        D.append(f"Client email looks like placeholder/test data: {email!r}.")
    phone = re.sub(r"\D", "", data.get("{{ClientPhone}}", "") or "")
    if phone and len(set(phone)) <= 1:
        D.append(f"Client phone looks like placeholder data: {data.get('{{ClientPhone}}')!r}.")
    # retirement age missing (needed for the inflation projection / IP benefit period)
    if not data.get("{{RetirementAge}}"):
        D.append("Retirement age is missing — needed for the retirement projection and IP benefit period.")
    # rollover sanity: partial rollover expected but no fund carries insurance to justify it
    if scen_known and R["rollover"] == "Partial" and not data.get("{{PartialRolloverFunds}}"):
        D.append("Rollover is 'Partial' but no current fund is recorded as carrying insurance — "
                 "confirm whether a balance actually needs to be retained.")

    # QA #12 — assets/liabilities data-integrity (a recurring Fact Finder corruption).
    _LIAB_WORDS = ("loan", "debt", "credit", "card", "mortgage", "owing", "hecs",
                   "help debt", "afterpay", "liability", "finance", "buy now")
    assets = {(data.get("{{OtherAsset%d}}" % i, "") or "").strip() for i in (1, 2, 3)}
    assets = {a for a in assets if a}
    liabs  = {(data.get("{{PersonalLoan%d}}" % i, "") or "").strip() for i in (1, 2)}
    liabs  = {l for l in liabs if l}
    for a in assets:
        if any(w in a.lower() for w in _LIAB_WORDS):
            D.append(f"Possible LIABILITY listed under Assets: {a!r} — a loan/debt should sit "
                     f"under liabilities (Fact Finder data-integrity, QA #12).")
    for a in assets:
        for l in liabs:
            if a.lower() == l.lower():
                D.append(f"Item {a!r} appears in BOTH the assets and liabilities — reconcile the "
                         f"Fact Finder (QA #12).")

    # Surface the assessed insurance needs (from inscalc) so the paraplanner sees them at
    # pre-flight — helps confirm the insurance scenario and whether a quote matches the need.
    if cfg.get("inscalc_output") and os.path.exists(cfg["inscalc_output"]):
        ins = read_inscalc(cfg["inscalc_output"])
        if ins:
            R["assessed_needs"] = {k.replace("{{NeedsAnalysis", "").replace("Insurance", "")
                                    .replace("}}", ""): v for k, v in ins.items()}

    # Best-interests alignment: does the recommended model's growth allocation suit the
    # client's assessed risk profile? (Catches a model that doesn't match the profile.)
    if _risk_alloc is not None and cfg.get("platform") and (risk_profile or "").lower() in PROFILE_GROWTH_BAND:
        try:
            _alloc = _risk_alloc.read_allocation(cfg["platform"], cfg.get("model", risk_profile))
            g, _ = _risk_alloc._target_split(_alloc)
            lo, hi = PROFILE_GROWTH_BAND[(risk_profile or "").lower()]
            if not (lo - 6 <= g <= hi + 6):
                D.append(f"Model suitability: the recommended '{cfg.get('model', risk_profile)}' model "
                         f"targets ~{g:.0f}% growth assets, outside the usual ~{lo}-{hi}% for a "
                         f"'{risk_profile}' risk profile — confirm the model suits the client's "
                         f"assessed profile (best-interests, s961B).")
        except Exception:
            pass

    # Concessional-contribution-cap position (FY26 cap $30,000). Sum SGC + salary sacrifice
    # + personal deductible. Flag a breach; otherwise surface the headroom for salary sacrifice.
    def _dollar(v):
        try:
            return float(re.sub(r"[^\d.]", "", str(v))) if v else 0.0
        except ValueError:
            return 0.0
    CAP = 30000.0
    concessional = (_dollar(data.get("{{fld_SuperContribution}}"))
                    + _dollar(data.get("{{fld_SalarySacrifice}}"))
                    + _dollar(data.get("{{PersonalDeductibleContributions}}")))
    if concessional > CAP:
        D.append(f"Concessional contributions (~${concessional:,.0f}) exceed the ${CAP:,.0f} cap "
                 f"— the salary-sacrifice / contribution recommendation must not breach it.")
    elif concessional > 0:
        R["concessional_position"] = (f"~${concessional:,.0f} of ${CAP:,.0f} cap used; "
                                      f"~${CAP - concessional:,.0f} headroom for salary sacrifice.")

    # Preservation-age / retirement suitability note.
    try:
        _age = int(facts.get("age") or 0)
    except (ValueError, TypeError):
        _age = 0
    if _age >= 58:
        report.setdefault("notes", []).append(
            f"Client is {_age} — at/near preservation age (60). Consider transition-to-retirement, "
            f"pension-phase eligibility and any condition-of-release implications for the advice.")

    # Overall readiness verdict — a clear go/no-go for the paraplanner.
    report["ready_to_generate"] = (not report["data_issues"]
                                   and all(d.get("suggested") for d in report["decisions"]))
    report["summary"] = (f"{len(report['decisions'])} decision(s) to confirm and "
                         f"{len(report['data_issues'])} data issue(s) to clear before generating."
                         if (report["decisions"] or report["data_issues"])
                         else "Ready to generate — no open decisions or data issues.")
    return report


def _atomic_write_bytes(data, dest):
    """Write bytes to dest without ever exposing a partially-written file to OneDrive.

    doc.save()/wb.save() truncate-then-stream, so a syncing folder can upload a partial
    multi-MB document mid-write. Instead: write to a local temp file, copy the finished
    bytes into the destination directory once as a `.part`, then os.replace() it over the
    target (atomic rename on the same filesystem)."""
    import tempfile, shutil
    fd, staged = tempfile.mkstemp(suffix=".tmp", dir=tempfile.gettempdir())
    part = dest + ".part"
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        shutil.copy2(staged, part)
        os.replace(part, dest)
    finally:
        for leftover in (staged, part):
            try:
                os.unlink(leftover)
            except OSError:
                pass


def _run_generate(config):
    # ── One-instruction mode: "run soatool on [client]" ──────────────────────
    # If a client_folder is given, auto-discover the input files and KYC-derived
    # settings. Explicit config keys still win.
    if config.get("client_folder"):
        discovered = autodiscover_client(config["client_folder"])
        print("Auto-discovered from client folder:", flush=True)
        for k in ("fact_finder", "kyc_note", "inscalc_output", "insurance_quote",
                  "platform", "model", "risk_profile", "scenario", "acclaim"):
            if k in discovered:
                print(f"  {k}: {discovered[k]}", flush=True)
        for k, v in discovered.items():
            config.setdefault(k, v)

    # Default to the master template bundled with the skill, so "run soatool on [client]"
    # needs only the client folder (+ scenario). Explicit soa_template still wins.
    if not config.get("soa_template"):
        _bundled_master = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                       "Master_SOA_Template.docx")
        if os.path.exists(_bundled_master):
            config["soa_template"] = _bundled_master

    # ── Hydrate OneDrive inputs before any read ──────────────────────────────
    # OneDrive "Files On-Demand" leaves files as cloud-only placeholders that
    # appear in listings but whose bytes are not local; headless reads then get
    # a stub or raise EDEADLK. Force each resolved input local first, so we fail
    # loudly ("cloud-only, sync pending") rather than silently degrading.
    try:
        from onedrive_hydrate import ensure_hydrated
        for _key, _minb in (("fact_finder", 1024), ("kyc_note", 1024),
                            ("soa_template", 1024), ("ofa_template", 1024),
                            ("inscalc_output", 1), ("insurance_quote", 1)):
            _p = config.get(_key)
            if _p and os.path.exists(_p) and not ensure_hydrated(_p, min_bytes=_minb):
                print(f"⚠️  {_key} is cloud-only (OneDrive sync pending): {_p}\n"
                      f"    Open it once in its app to force a download, or pin its "
                      f"folder to 'Always keep on this device', then re-run.",
                      flush=True)
    except Exception as _e:
        print(f"  (hydration helper unavailable: {_e}; proceeding with direct reads)",
              flush=True)

    ff_path  = config.get("fact_finder", "")
    soa_path = config.get("soa_template", "")

    if not ff_path or not os.path.exists(ff_path):
        print(f"ERROR: Fact Finder not found: {ff_path!r}", file=sys.stderr)
        sys.exit(1)
    if not soa_path or not os.path.exists(soa_path):
        print(f"ERROR: SOA Template not found: {soa_path!r}", file=sys.stderr)
        sys.exit(1)

    risk_profile = config.get("risk_profile", "").strip()

    if not risk_profile:
        print("ERROR: risk_profile is required", file=sys.stderr)
        sys.exit(1)

    no_insurance   = bool(config.get("no_insurance",   False))
    no_trauma      = bool(config.get("no_trauma",      False))
    no_salsac      = bool(config.get("no_salsac",      False))
    insurance_only = bool(config.get("insurance_only", False))
    goals_cfg      = config.get("goals", {})

    output_dir = config.get("output_dir") or os.path.dirname(os.path.abspath(ff_path))
    os.makedirs(output_dir, exist_ok=True)

    # ── KYC File Note (read FIRST — provides scenario and goals) ─────────────
    goal_overrides = dict(goals_cfg)
    kyc_data       = {}
    kyc_path       = config.get("kyc_note", "")
    if kyc_path and os.path.exists(kyc_path):
        print("Reading KYC File Note...", flush=True)
        _prepare_file_for_read(kyc_path)
        with open(kyc_path, "rb") as f:
            kyc_data = read_kyc_note(f.read())
        # Merge goals: explicit config takes precedence, KYC fills the rest
        kyc_goals = kyc_data.get("goals", {})
        for k in ("super", "insurance", "salary_sacrifice", "estate_planning", "retirement"):
            if not goal_overrides.get(k):
                goal_overrides[k] = kyc_goals.get(k, "")
    elif kyc_path:
        print(f"WARNING: KYC note not found at {kyc_path!r} — skipping", file=sys.stderr)

    # ── Scenario: config key overrides KYC; KYC is the primary source ────────
    # The paraplanner records the scenario in the KYC Paraplanning Request section
    # (e.g. "Scenario: 2").  An explicit "scenario" key in the config overrides it.
    scenario = str(config.get("scenario", "")).strip()
    if not scenario:
        scenario = kyc_data.get("scenario", "")

    if scenario not in {"1", "2", "3", "4", "5", "6", "7"}:
        print(
            f"ERROR: scenario must be 1–7.  "
            f"Set it in the config or add 'Scenario: N' to the KYC Paraplanning Request section.  "
            f"Got: {scenario!r}",
            file=sys.stderr,
        )
        sys.exit(1)

    # ── Acclaim flag: config overrides; otherwise taken from the KYC note ────
    # Acclaim was a purchased book of clients; Acclaim-with-MDA status is flagged in the
    # KYC file note. Drives the "no upfront fee (already in an MDA)" conditional content.
    acclaim_flag = bool(config.get("acclaim",
                                   (kyc_data.get("meta", {}) or {}).get("acclaim", False)))

    # ── Fee comparison (run BEFORE generation) ───────────────────────────────
    # If a fee scenario is supplied, run the client-fee-comparison calculator now so the
    # SOA's cost note and fee table are driven by the actual numbers. dash_costs_more from
    # the fee result overrides any manual config flag.
    dash_costs_more = config.get("dash_costs_more", None)
    fee_result = None
    fee_scenario_path = config.get("fee_scenario", "")
    allow_missing_fee = bool(config.get("allow_missing_fee_comparison", False))
    if fee_scenario_path and os.path.exists(fee_scenario_path):
        # A fee scenario was supplied, so the SOA's product-replacement cost disclosure
        # (s947D) is meant to be driven by real numbers. If we CANNOT compute them, HARD
        # STOP rather than silently emit an SOA with an unresolved/again-manual cost note.
        # The paraplanner can re-run with "allow_missing_fee_comparison": true to proceed
        # deliberately (leaving the cost tables/flag for manual completion).
        def _fee_stop(reason):
            if allow_missing_fee:
                print(f"⚠️  Fee comparison NOT computed ({reason}). Proceeding WITHOUT it "
                      f"because allow_missing_fee_comparison=true — the s947D cost note and "
                      f"{{{{PlatformProductTable}}}} will be left for manual completion.",
                      file=sys.stderr, flush=True)
                return
            print(f"ERROR: fee comparison could not be computed: {reason}", file=sys.stderr)
            print("STOP: a fee_scenario was supplied, so this SOA's product-replacement cost "
                  "disclosure (s947D) depends on it. Fix the cause (see below) and re-run, or "
                  "re-run with \"allow_missing_fee_comparison\": true to deliberately generate "
                  "the SOA with the cost note left for manual completion.", file=sys.stderr)
            print("  • fee skill not importable → confirm client-fee-comparison/scripts sits "
                  "beside this skill (see DEPLOYMENT.md).", file=sys.stderr)
            print("  • scenario invalid → check the fee_scenario JSON has ≥2 product columns.",
                  file=sys.stderr)
            sys.exit(1)

        if _fee_int is None:
            _fee_stop("client-fee-comparison scripts not found next to this skill")
        else:
            try:
                with open(fee_scenario_path, encoding="utf-8") as f:
                    _scn = json.load(f)
                _ev = _fee_int.evaluate_scenario(_scn)
            except Exception as e:
                _ev = None
                _fee_stop(f"error evaluating fee_scenario: {e}")
            if _ev:
                dash_costs_more = _ev["dash_costs_more"]
                fee_result = _ev["result"]
                print(f"Fee comparison: current ${_ev['current_total']:,.0f} vs "
                      f"recommended ${_ev['recommended_total']:,.0f} p.a. → "
                      f"dash_costs_more={dash_costs_more}", flush=True)
            else:
                _fee_stop("evaluate_scenario returned no result (need ≥2 product columns)")

    # ── Rollover type: always derived from the scenario — not a config input ──
    #   Scenarios 4 & 5 → Full rollover (no existing underwritten cover to protect)
    #   All others       → Partial rollover
    rollover_type = _SCENARIO_ROLLOVER[scenario]
    print(
        f"Scenario {scenario} → rollover type: {rollover_type}",
        flush=True,
    )

    # Optional OFA template
    ofa_bytes = None
    ofa_path  = config.get("ofa_template", "")
    if ofa_path and os.path.exists(ofa_path):
        print("Loading OFA template...", flush=True)
        with open(ofa_path, "rb") as f:
            ofa_bytes = f.read()
    elif ofa_path:
        print(f"WARNING: OFA template not found at {ofa_path!r} — skipping", file=sys.stderr)

    # Read Fact Finder (must come before insurance quote auto-discovery so we have
    # the client's first/last name available for the filename search).
    print("Reading Fact Finder...", flush=True)
    _prepare_file_for_read(ff_path)
    with open(ff_path, "rb") as f:
        ff_bytes = f.read()

    print("Extracting client data fields...", flush=True)
    data, conditionals = read_fact_finder(
        ff_bytes, risk_profile, no_insurance,
        no_trauma_flag=no_trauma,
        no_salsac_flag=no_salsac,
        insurance_only_flag=insurance_only,
        scenario=scenario,
        goal_overrides=goal_overrides,
        rollover_type=rollover_type,
        platform=config.get("platform", ""),
        acclaim=acclaim_flag,
        dash_costs_more=dash_costs_more,
    )
    data["_fee_result"] = fee_result

    # Master template context (two-axis rule): the adviser picks the MODEL; the risk
    # profile is derived elsewhere. Fall back to risk_profile as the model if no explicit
    # "model" is given (back-compat with the per-template flow).
    data["_platform"]   = config.get("platform", "")
    _model_val          = config.get("model") or risk_profile or ""
    data["_model"]      = _model_val
    data["_alloc_xlsx"] = config.get("allocation_xlsx", "")

    # Master-template two-axis codes (introduced when the prose was tokenised):
    #   {{RiskProfile}} / {{RiskProfileLower}} — the client's risk profile classification
    #   {{ModelName}}    / {{ModelNameLower}}   — the recommended Pearl model
    data["{{RiskProfile}}"]      = risk_profile
    data["{{RiskProfileLower}}"] = (risk_profile or "").lower()
    data["{{ModelName}}"]        = _model_val
    data["{{ModelNameLower}}"]   = _model_val.lower()

    # Draft risk-profile justification bullet (replaces the old "⚑ set out the reasons" prompt
    # and the "Justification2" placeholder). Profile-appropriate wording the adviser can refine.
    _rp = (risk_profile or "").lower()
    if "high" in _rp or "conviction" in _rp:
        _just = ("you are seeking to maximise long-term capital growth and indicated you are "
                 "comfortable accepting higher short-term volatility in pursuit of that objective, "
                 "consistent with your timeframe to retirement.")
    elif "growth" in _rp:
        _just = ("you are seeking strong long-term capital growth and indicated you are comfortable "
                 "accepting short-term market fluctuations to achieve it over your investment timeframe.")
    elif "balanced" in _rp:
        _just = ("you are seeking a balance between capital growth and stability, and indicated a "
                 "moderate tolerance for short-term market movements over your investment timeframe.")
    elif "moderate" in _rp:
        _just = ("you prioritise stability and capital preservation while still seeking modest growth, "
                 "and indicated a lower tolerance for short-term volatility.")
    elif "conservative" in _rp:
        _just = ("you prioritise capital preservation and income stability, and indicated a low "
                 "tolerance for short-term market fluctuations.")
    else:
        _just = "[adviser to set out why this risk profile suits the client's goals, timeframe and tolerance for risk]"
    data["{{RiskProfileJustification}}"] = _just

    # The BDBN recommendation's "for example, your spouse" clause was hardcoded in
    # the master template regardless of marital status (2026-09-06 fix, ported
    # from newsoatool). Derive the correct example (or drop it) from the same
    # {{MaritalStatus}} field DeleteIfSingle/DeleteIfCouple already use.
    data["{{BeneficiaryExampleClause}}"] = _beneficiary_example_clause(
        data.get("{{MaritalStatus}}", ""))

    # Current-holdings data Brightly reads from a super statement / screenshot flows in here:
    #   current_option     -> the current fund's investment option (performance table)
    #   current_5yr_return -> its 5-year annualised net return (performance table)
    # Left blank (red for the adviser) if not supplied.
    if config.get("current_option"):
        data["{{CurrentInvestmentOption}}"] = str(config["current_option"])
    if config.get("current_5yr_return"):
        data["{{Current5yrReturn}}"] = str(config["current_5yr_return"])

    # Platform/product display names (fixes wrong-platform wording in the master, which is
    # cut from a Pearl X (DAA) base). Client-facing SOA names carry the (DAA)/(SAA) suffix
    # for X/Lite; Pearl Plus has none. The non-MDA comparator is always the SAA (Pearl Lite).
    _pl = (config.get("platform", "") or "").strip().lower()
    _disp = ("Pearl Lite (SAA)" if ("lite" in _pl or "saa" in _pl)
             else "Pearl Plus" if "plus" in _pl
             else "Pearl X (DAA)")
    data["{{PlatformName}}"]       = _disp
    data["{{RecommendedProduct}}"] = f"{_disp} {_model_val}".strip()
    data["{{NonMDAComparator}}"]   = f"Pearl Lite (SAA) {_model_val}".strip()

    # Recommended-performance figure = factsheet 5-year gross return NET of the managed-account
    # fee (factsheet returns are before fees). Shown as a single net figure — the paraplanner
    # does not want the "gross - fee" arithmetic left on the page.
    try:
        _plat_key = ("Pearl Lite" if ("lite" in _pl or "saa" in _pl)
                     else "Pearl Plus" if "plus" in _pl else "Pearl X")
        _pr_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pearl_returns.json")
        with open(_pr_path, encoding="utf-8") as _prf:
            _pe = json.load(_prf).get(f"{_plat_key}|{_model_val}")
        if _pe and _pe.get("return_5yr") is not None:
            _mg = _pe.get("mgt_fee")
            _net = _pe["return_5yr"] - _mg if _mg is not None else _pe["return_5yr"]
            data["{{ModelPerformance}}"] = f"{_net:.2f}% p.a."
    except Exception:
        pass

    # "As at" date for the back-tested performance = the most recent completed calendar
    # quarter-end (Pearl factsheets / Morningstar ARC are quarterly), NOT today's report date.
    try:
        _t = date.today()
        _q_ends = [date(_t.year, 3, 31), date(_t.year, 6, 30),
                   date(_t.year, 9, 30), date(_t.year, 12, 31)]
        _asat = max(d for d in [date(_t.year - 1, 12, 31)] + _q_ends if d <= _t)
        data["{{PerformanceAsAtDate}}"] = _asat.strftime("%-d %B %Y") if os.name != "nt" \
            else f"{_asat.day} {_asat.strftime('%B %Y')}"
    except Exception:
        data["{{PerformanceAsAtDate}}"] = ""

    # Single-source the assessed insurance figures from the inscalc needs-analysis JSON,
    # so the strategy page and needs-analysis section quote identical numbers (QA #10).
    _inscalc = config.get("inscalc_output", "")
    if _inscalc and os.path.exists(_inscalc):
        for _k, _v in read_inscalc(_inscalc).items():
            if _v:
                data[_k] = _v
        try:                                    # raw dict for the full needs-analysis table
            with open(_inscalc, encoding="utf-8") as _f:
                data["_inscalc_raw"] = json.load(_f)
        except Exception:
            pass

    # Optional OMNILife insurance quote
    # Auto-discovers a file matching "*insurance*summary*.doc*" anywhere inside the
    # client folder tree.  Explicit override: set "insurance_quote" in the config.
    ins_quote_path = config.get("insurance_quote", "").strip()
    if not ins_quote_path:
        first_name  = data.get("{{ClientFirstName}}", "")
        last_name   = data.get("{{ClientLastName}}",  "")
        search_root = _find_client_root(ff_path, first_name, last_name)
        ins_quote_path = _find_insurance_quote(search_root, first_name, last_name) or ""

    if ins_quote_path and os.path.exists(ins_quote_path):
        print(f"Reading insurance quote: {os.path.basename(ins_quote_path)}", flush=True)
        try:
            quote_bytes = _convert_doc_to_bytes(ins_quote_path)
            quote_subs  = read_omnilife_quote(quote_bytes)
            if quote_subs:
                # Scenario-library sum/premium tokens carry their own leading "$"
                # (e.g. "${{r1}}"), so strip any "$" the quote value already has to
                # avoid "$$352,942".
                for _k in ("{{r1}}", "{{r2}}", "{{r3}}", "{{r4}}", "{{p1}}", "{{p2}}",
                           "{{r1_2}}", "{{p2_2}}", "{{r1_3}}", "{{p2_3}}"):
                    if _k in quote_subs and isinstance(quote_subs[_k], str):
                        quote_subs[_k] = quote_subs[_k].lstrip("$").strip()
                data.update(quote_subs)
                print(
                    f"  → Loaded {len(quote_subs)} insurance fields "
                    f"(recommended: {quote_subs.get('{{RecommendedInsurer}}', '?')})",
                    flush=True,
                )
            else:
                print("  WARNING: Insurance quote parsed but no fields extracted — "
                      "check document format.", file=sys.stderr)
        except Exception as exc:
            print(f"  WARNING: Could not process insurance quote: {exc}", file=sys.stderr)
    elif ins_quote_path:
        print(f"WARNING: Insurance quote not found at {ins_quote_path!r} — skipping",
              file=sys.stderr)

    client_name = data.get("{{ClientFullName}}", "Client")
    import re as _re
    client_slug = _re.sub(r'[^\w\-]', '_', client_name).strip('_') or "Client"
    today_str   = date.today().strftime("%Y%m%d")
    soa_name    = f"SOA_Draft_{client_slug}_{today_str}.docx"
    ofa_name    = f"OFA_Draft_{client_slug}_{today_str}.docx"

    # The linked Life/TPD structure note only applies when the recommended TPD sum exceeds the
    # assessed Life need. Remove it otherwise (QA defect: it claimed Life was set to match TPD
    # even when TPD < Life). Prefer the assessed needs; fall back to the quoted sums insured.
    def _num(s):
        m = re.search(r'[\d,]+(?:\.\d+)?', str(s or ""))
        return float(m.group().replace(",", "")) if m else 0.0
    _life = _num(data.get("{{NeedsAnalysisLifeInsurance}}")) or _num(data.get("{{r1}}"))
    _tpd  = _num(data.get("{{NeedsAnalysisTPD}}"))          or _num(data.get("{{r2}}"))
    conditionals["DeleteIfTPDNotAboveLife"] = not (_tpd > _life > 0)

    # Adviser-completion prompts for fields with no data source — render as red prompts, not
    # raw {{ }} that would reach the client (QA: unresolved merge fields).
    if not (data.get("{{ClientQuote}}") or "").strip():
        data["{{ClientQuote}}"] = "[adviser to insert the client's own words / reason for seeking advice]"
    if not (data.get("{{Current5yrReturn}}") or "").strip():
        data["{{Current5yrReturn}}"] = "[confirm the current fund's 5-year return from a statement]"

    print("Populating SOA template...", flush=True)
    with open(soa_path, "rb") as f:
        template_bytes = f.read()

    # Load Brightly pre-generation suggestions if provided
    brightly_suggestions = None
    bs_path = config.get("brightly_suggestions")
    if bs_path and os.path.exists(bs_path):
        with open(bs_path) as f:
            brightly_suggestions = json.load(f)
        print(f"Loaded {len(brightly_suggestions)} Brightly suggestions from {bs_path}", flush=True)

    soa_out = process_soa(
        template_bytes, data, conditionals,
        scenario_library=DEFAULT_SCENARIO_LIBRARY,
        scenario_num=scenario,
        brightly_suggestions=brightly_suggestions,
    )

    soa_out_path = os.path.join(output_dir, soa_name)
    # Advice documents (SOA/ROA) are always Calibri -- shared/house_font.py. The OFA keeps its own fonts.
    from house_font import calibri_bytes
    _atomic_write_bytes(calibri_bytes(soa_out.getvalue(), soa_out_path), soa_out_path)
    print(f"OUTPUT: {soa_out_path}", flush=True)

    if ofa_bytes is not None:
        print("Populating OFA template...", flush=True)
        ofa_out = process_soa(ofa_bytes, data, conditionals)
        ofa_out_path = os.path.join(output_dir, ofa_name)
        _atomic_write_bytes(ofa_out.getvalue(), ofa_out_path)
        print(f"OUTPUT: {ofa_out_path}", flush=True)

    # ── Emit review context for the OpenClaw AI review pass ──────────────────
    # Brightly reads the REVIEW_CONTEXT line from stdout, then runs --extract-text
    # on the generated SOA, reasons about factual contradictions, and calls
    # --apply-review to annotate the document.
    review_ctx = build_review_context(data, conditionals, scenario=scenario)
    review_ctx["soa_path"] = soa_out_path
    print(f"REVIEW_CONTEXT: {json.dumps(review_ctx)}", flush=True)

    print("Done.", flush=True)


def main():
    _check_deps()

    parser = argparse.ArgumentParser(
        description="SOA Tool — Brightday Australia | OpenClaw Skill Processor",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--extract-kyc", action="store_true",
        help="Parse a KYC File Note and print extracted data as JSON",
    )
    parser.add_argument(
        "--kyc-note", metavar="PATH",
        help="Path to KYC File Note (.docx) — required with --extract-kyc",
    )
    parser.add_argument(
        "--config", metavar="PATH",
        help="Path to JSON config file for SOA/OFA generation",
    )
    parser.add_argument(
        "--extract-text", metavar="PATH",
        help="Extract body paragraphs from a generated SOA .docx and print as JSON",
    )
    parser.add_argument(
        "--apply-review", metavar="PATH",
        help="Apply AI review suggestions to a generated SOA .docx",
    )
    parser.add_argument(
        "--suggestions", metavar="PATH",
        help="Path to JSON suggestions file — required with --apply-review",
    )
    parser.add_argument(
        "--output", metavar="PATH",
        help="Output path for --apply-review (defaults to overwriting the input file)",
    )
    parser.add_argument(
        "--preflight", metavar="CLIENT_FOLDER",
        help="Pre-vetting gate: report what will be auto-resolved, the decisions needing a "
             "paraplanner, and data-quality issues — before generating.",
    )

    args = parser.parse_args()

    if args.preflight:
        if not os.path.isdir(args.preflight):
            print(f"ERROR: Client folder not found: {args.preflight!r}", file=sys.stderr)
            sys.exit(1)
        print(json.dumps(preflight_client(args.preflight), indent=2, default=str))

    elif args.extract_kyc:
        if not args.kyc_note:
            parser.error("--kyc-note is required when using --extract-kyc")
        if not os.path.exists(args.kyc_note):
            print(f"ERROR: File not found: {args.kyc_note!r}", file=sys.stderr)
            sys.exit(1)
        with open(args.kyc_note, "rb") as f:
            kyc_data = read_kyc_note(f.read())
        print(json.dumps(kyc_data, indent=2, default=str))

    elif args.extract_text:
        path = args.extract_text
        if not os.path.exists(path):
            print(f"ERROR: File not found: {path!r}", file=sys.stderr)
            sys.exit(1)
        with open(path, "rb") as f:
            docx_bytes = f.read()
        paragraphs = extract_soa_paragraphs(docx_bytes)
        print(json.dumps(paragraphs, indent=2, ensure_ascii=False))

    elif args.apply_review:
        soa_path = args.apply_review
        if not os.path.exists(soa_path):
            print(f"ERROR: SOA file not found: {soa_path!r}", file=sys.stderr)
            sys.exit(1)
        if not args.suggestions:
            parser.error("--suggestions is required with --apply-review")
        if not os.path.exists(args.suggestions):
            print(f"ERROR: Suggestions file not found: {args.suggestions!r}", file=sys.stderr)
            sys.exit(1)
        with open(soa_path, "rb") as f:
            docx_bytes = f.read()
        with open(args.suggestions, encoding="utf-8-sig") as f:
            suggestions = json.load(f)
        out_buf, applied = apply_ai_suggestions(docx_bytes, suggestions)
        out_path = args.output or soa_path
        with open(out_path, "wb") as f:
            f.write(out_buf.getvalue())
        print(f"REVIEW_APPLIED: {applied} suggestion(s) annotated -> {out_path}", flush=True)

    elif args.config:
        if not os.path.exists(args.config):
            print(f"ERROR: Config file not found: {args.config!r}", file=sys.stderr)
            sys.exit(1)
        with open(args.config) as f:
            config = json.load(f)
        # 2026-09-07 (feature/skill-run-queue): see newsoatool/soatool.py for
        # the rationale — serialises this against every other skill's runs
        # through the shared cross-skill queue.
        with _skill_queue.acquire("soatool"):
            _run_generate(config)

    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
