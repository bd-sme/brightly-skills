"""
SOA Tool — Brightday Australia
OpenClaw Skill Processor

Reads:  Fact Finder (.xlsx)      → client data fields
        KYC File Note (.docx)    → risk profile, scope, goals  (optional)
        SOA Template (.docx)     → find & replace {{codes}} (defaults to bundled master)
        OFA Template (.docx)     → generated alongside SOA (defaults to bundled OFA)

Outputs: Completed SOA draft (.docx) with all insertions in red font.
         Auto-populated fields left as raw {{code}} for manual adviser completion.
         An OFA draft is generated alongside the SOA by default (bundled template);
         both SOA and OFA are saved individually (no zip).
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
    "ofa_template":   "/absolute/path/to/ofa.docx",         // optional — defaults to bundled OFA
    "insurance_quote": "/absolute/path/to/ins-summary.doc", // optional — auto-discovered if omitted
    "risk_profile":   "Balanced",
    "scenario":       "2",                              // optional — read from KYC "Scenario: N" if omitted
                                                        // 1=Group→Apply(Partial) 2=UW→Replace(Partial)
                                                        // 3=UW→Maintain(Partial) 4=None→Apply(Full)
                                                        // 5=None→NA(Full) 6=Group→OptIn(Partial) 7=UW→Amend(Partial)
                                                        // rollover_type is ALWAYS derived from scenario — do not set it
    "no_insurance":   false,
    "no_trauma":      false,
    "no_tpd":         false,
    "no_salsac":      false,
    "insurance_only": false,
    "investment_switch": false,             // true = intra-platform investment switch (no rollover/platform change)
    "current_portfolio": "",                // e.g. "Pearl Plus High Growth" — the sleeve being switched FROM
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
import time
import copy
import os
import argparse
import json
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import entity_model
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "shared"))
import estate_scope                         # estate planning beyond nominations (shared/estate_scope.py)
from parse_money import parse_money as _parse_money
from overrides import load_overrides, overrides_by_field, get_override_value  # noqa: F401
import skill_queue as _skill_queue
import practice as _practice                # practice (CAR) templates, details and brand colours (shared/practices.json)

# ─────────────────────────────────────────────
# SKILL DIRECTORY
# Resolves the location of bundled assets (scenario_library.docx).
# ─────────────────────────────────────────────
SKILL_DIR = os.path.dirname(os.path.abspath(__file__))

# ─────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────
RED   = RGBColor(0xFF, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
REVIEW_HEX = "C05000"   # dark orange — adviser-review notes; prominent but not alarming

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
        raw_text      str   (full concatenated paragraph text, for targeted regex
                             lookups that don't warrant a dedicated structured field)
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

    # Text-pattern fallback for KYC notes whose goal sub-headings are NOT Word Heading styles
    # (some notes format "Superannuation Goals – Scoped in" etc. as bold Normal text). find_section
    # only builds sections from Heading 1/2/3, so those notes return every goal empty. Here we scan
    # the raw paragraph stream for a goal-label line and collect the paragraphs beneath it until the
    # next goal label / real heading / section-boundary line.
    _para_seq = [((_norm_dashes(p.text).strip()),
                  (p.style.name if p.style else "")) for p in doc.paragraphs]
    _GOAL_LABEL_RE = re.compile(
        r'^\s*(superannuation|insurance|super\s+contribution|salary\s+sacrifice|'
        r'estate(\s+planning)?|retirement)\b.*\bgoals?\b|future considerations', re.IGNORECASE)
    _GOAL_PATTERNS = {
        "super":            r'superannuation\b.*\bgoals?\b',
        "insurance":        r'insurance\b.*\bgoals?\b',
        "salary_sacrifice": r'(super\s+contribution|salary\s+sacrifice|contribution)\b.*\bgoals?\b',
        "estate_planning":  r'estate(\s+planning)?\b.*\bgoals?\b',
        "retirement":       r'(future considerations|retirement\b.*\bgoals?\b)',
    }
    _BOUNDARY_RE = re.compile(r'^\s*(companion document|based on your goals|risk profile|'
                              r'file note|scope discussion|general discussion)', re.IGNORECASE)

    def _goal_text_fallback(key):
        target = re.compile(_GOAL_PATTERNS[key], re.IGNORECASE)
        n = len(_para_seq)
        for i, (t, st) in enumerate(_para_seq):
            if not t or not target.search(t):
                continue
            heading_line, out = t, []
            for j in range(i + 1, n):
                tj, stj = _para_seq[j]
                if not tj:
                    continue
                if stj.lower().startswith("heading") or _GOAL_LABEL_RE.match(tj) or _BOUNDARY_RE.match(tj):
                    break
                out.append(tj)
                if len(out) >= 8:
                    break
            if out:
                return "\n\n".join(out).strip(), heading_line.lower()
        return "", ""

    goals = {}
    scope = {}
    for key, keywords in GOAL_KEYS:
        sect = None
        for kw in keywords:
            sect = find_section(kw, level=3)
            if sect: break
            sect = find_section(kw, level=2)
            if sect: break
        heading_norm = ""
        if sect and sect["text"].strip():
            goals[key] = sect["text"].strip()
            heading_norm = _norm_dashes(sect["heading"]).lower()
        else:
            # style-based lookup found nothing (or an empty section) → try the text-pattern scan
            fb_text, fb_heading = _goal_text_fallback(key)
            goals[key] = fb_text
            heading_norm = fb_heading or (_norm_dashes(sect["heading"]).lower() if sect else "")
        # 2026-09-02 (Workstream 6g): a real KYC heading reads "Super Contribution
        # Goals — Not in Scope — not discussed:" (the Lange case) — neither
        # "scoped out" nor "scoped in" appears literally, so this fell through to
        # the "in" default, when the heading is unambiguously saying the opposite.
        # Recognise every real-world phrasing seen so far.
        if any(p in heading_norm for p in ("scoped out", "not in scope", "not discussed",
                                            "out of scope")):
            scope[key] = "out"
        elif "scoped in" in heading_norm:
            scope[key] = "in"
        else:
            scope[key] = "in"

    # Holistic advice modules (kycnote holistic extension, 2026-11-16): a Heading 2
    # "Holistic Advice — …" followed by one Heading 3 per module, "<Module> — <scope>".
    # Empty for a super-and-insurance note, so nothing else changes.
    HOLISTIC_KEYS = {
        "cash flow": "cash_flow", "mortgage": "mortgage_debt", "investment property": "investment_property",
        "investments outside super": "investments_outside_super", "tax planning": "tax_planning",
        "education": "education_funding", "wider estate": "wider_estate",
    }
    holistic = {}
    in_holistic = False
    for s in sections:
        h = _norm_dashes(s["heading"]).lower()
        if s["level"] in (1, 2):
            in_holistic = s["level"] == 2 and h.startswith("holistic advice -") and "discussion" not in h
            continue
        if in_holistic and s["level"] == 3:
            module, _, scope_text = h.partition(" - ")
            key = next((v for k, v in HOLISTIC_KEYS.items() if module.startswith(k)), None)
            if key:
                out = any(p in scope_text for p in ("not in scope", "scoped out", "out of scope",
                                                    "not discussed", "declined", "not activated"))
                holistic[key] = {"scope": "out" if out else "in", "label": s["heading"], "text": s["text"].strip()}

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
        "holistic":     holistic,
        "raw_text":     full_doc_text,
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
# EXISTING (STANDALONE INSURER) COVER SUMMARY READER
# ─────────────────────────────────────────────
#
# Distinct from read_omnilife_quote() below: an OMNILife quote is for a NEW
# recommended policy being obtained; this reads a paraplanner's reference document
# for a client's EXISTING cover held with a standalone insurer (outside any super
# fund) — heading "<Insurer> — Existing Cover Summary", one "Policy N — <policy
# number>" sub-heading + a 2-column Field/Value table per policy. See
# tests/fixtures/synthetic/build_insurance_summary.py for the exact shape this reads.

def _read_cover_summary_pdf(pdf_bytes):
    """2026-09-02 (Workstream 6e): a real external policy's ONLY existing-cover
    document is often a Certificate of Currency PDF (e.g. Lange's TAL policy) — not
    the neat Field/Value docx table read_existing_cover_summary() expects. This is
    a best-effort text extraction (pdftotext, falling back to pypdf), never a hard
    requirement — CurrentInsurer must still resolve even when this can't parse a
    sum insured (the fund-column reclassification in preflight_client() is the
    other, independent path to the insurer name)."""
    import subprocess, tempfile, shutil as _shutil
    text = ""
    pdftotext = _shutil.which("pdftotext")
    if pdftotext:
        with tempfile.TemporaryDirectory() as td:
            pdf_path = os.path.join(td, "cert.pdf")
            with open(pdf_path, "wb") as f:
                f.write(pdf_bytes)
            txt_path = os.path.join(td, "cert.txt")
            try:
                subprocess.run([pdftotext, "-layout", pdf_path, txt_path],
                               check=False, timeout=60)
                if os.path.exists(txt_path):
                    with open(txt_path, encoding="utf-8", errors="replace") as f:
                        text = f.read()
            except Exception:
                text = ""
    if not text:
        try:
            from pypdf import PdfReader
            reader = PdfReader(io.BytesIO(pdf_bytes))
            text = "\n".join((p.extract_text() or "") for p in reader.pages)
        except Exception:
            text = ""

    insurer = ""
    for name in entity_model.KNOWN_INSURERS:
        if re.search(rf"\b{re.escape(name)}\b", text, re.IGNORECASE):
            insurer = name
            break

    def _find_dollar(*labels):
        for label in labels:
            m = re.search(rf"{re.escape(label)}[^\d$]{{0,20}}(\$[\d,]+(?:\.\d+)?)",
                          text, re.IGNORECASE)
            if m:
                return _parse_money(m.group(1))["value"] or 0.0
        return 0.0

    policy_number_m = re.search(r"Policy\s*(?:No\.?|Number)\s*[:\-]?\s*(\S+)", text, re.IGNORECASE)
    raw_policies = []
    life_v = _find_dollar("Life sum insured", "Life Cover", "Death Cover", "Life")
    tpd_v = _find_dollar("TPD sum insured", "TPD Cover", "Total and Permanent Disability", "TPD")
    if insurer or life_v or tpd_v:
        raw_policies.append({
            "policy_number": policy_number_m.group(1) if policy_number_m else "",
            "type_raw": "",
            "life_sum_insured": life_v,
            "tpd_sum_insured": tpd_v,
            "annual_premium": _find_dollar("Annual premium", "Premium"),
            "funding": "",
            "commenced": "",
        })
    return insurer, raw_policies


def read_existing_cover_summary(docx_bytes, path=None):
    """Return (insurer_name, [raw_policy_dict, ...]) — each raw_policy_dict has
    policy_number, type_raw, life_sum_insured, tpd_sum_insured, annual_premium,
    funding, commenced (strings/numbers as found; not yet split into cover items —
    see entity_model.policies_from_cover_summary for that).

    `path` is optional — when it names a `.pdf` (e.g. a Certificate of Currency,
    2026-09-02 Workstream 6e), this dispatches to a best-effort text extraction
    instead of the structured docx table reader."""
    if path and str(path).lower().endswith(".pdf"):
        return _read_cover_summary_pdf(docx_bytes)

    from docx import Document as _DocxDocument
    doc = _DocxDocument(io.BytesIO(docx_bytes))

    insurer = ""
    for p in doc.paragraphs:
        style_name = (p.style.name if p.style else "").strip()
        if style_name.startswith("Heading 1"):
            m = re.match(r"\s*(.+?)\s*[-—]\s*Existing Cover Summary\s*$", p.text)
            if m:
                insurer = m.group(1).strip()
                break
        m = re.search(r"^\s*Insurer:\s*(.+?)\s*$", p.text, re.MULTILINE)
        if m:
            insurer = m.group(1).strip()

    policy_numbers = []
    for p in doc.paragraphs:
        style_name = (p.style.name if p.style else "").strip()
        if style_name.startswith("Heading 2"):
            m = re.match(r"\s*Policy\s+\d+\s*[-—]\s*(.+?)\s*$", p.text)
            if m:
                policy_numbers.append(m.group(1).strip())

    def _dollar(v):
        return _parse_money(v)["value"] or 0.0

    raw_policies = []
    for idx, table in enumerate(doc.tables):
        fields = {}
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            fields[row.cells[0].text.strip()] = row.cells[1].text.strip()
        raw_policies.append({
            "policy_number":    policy_numbers[idx] if idx < len(policy_numbers) else "",
            "type_raw":         fields.get("Type", ""),
            "life_sum_insured": _dollar(fields.get("Life sum insured")),
            "tpd_sum_insured":  _dollar(fields.get("TPD sum insured")),
            "annual_premium":   _dollar(fields.get("Annual premium")),
            "funding":          fields.get("Funding", ""),
            "commenced":        fields.get("Commenced", ""),
        })
    return insurer, raw_policies


# ─────────────────────────────────────────────
# OMNILIFE INSURANCE QUOTE READER
# ─────────────────────────────────────────────

def read_omnilife_quote(docx_bytes, recommended_override=None):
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

    # ── Per-insurer blocks (variable size, starting after the 2 special tables) ──
    # 2026-09-28 (Omri Roets): OMNILife's per-insurer block is NOT always 9 tables —
    # it only emits tables for the cover types actually quoted. A quote comparing
    # Life+TPD+IP (no Trauma) is an 8-table block; an IP-only quote (Omri's case) is
    # a 6-table block (Income Protection, Product, Score Breakdown, Year (Age),
    # Total Yearly Premium Projection, Age — no Life/TPD/Trauma tables at all). The
    # old code assumed a fixed TABLES_PER_INSURER=9 stride regardless, which for
    # Omri's 6-table blocks sliced tables[2:11] for insurer 0 (bleeding into
    # insurer 1's tables), tables[11:20] for insurer 1 (bleeding into insurer 2's),
    # and tables[20:20] (empty!) for insurer 2 — losing an insurer entirely and
    # mixing two different insurers' data in each remaining slice.
    #
    # This ALSO silently mis-sliced Aniket Khairatkar's real 8-table-block quote
    # (Life+TPD+IP) the exact same way — undetected only because all 3 compared
    # insurers there happened to quote IDENTICAL sum-insured/waiting/benefit-period
    # figures (a deliberate like-for-like comparison), so bleeding in a table or two
    # from the adjacent insurer produced numerically indistinguishable results. It
    # would silently attribute the wrong insurer's r1-r4/waitingperiod/benefitperiod
    # the moment two compared insurers quote genuinely different cover levels.
    #
    # Fixed by detecting block boundaries dynamically: each insurer's block starts
    # with the same table type (whichever cover type is quoted first — "Life" or
    # "Income Protection"), so a new block begins each time that same label recurs.
    def _block_label(t):
        rows = tbl_rows(t)
        return rows[0][0].strip().lower() if rows and rows[0] else ""

    rest = tables[2:]
    blocks = []
    if rest:
        start_label = _block_label(rest[0])
        current = []
        for t in rest:
            if _block_label(t) == start_label and current:
                blocks.append(current)
                current = []
            current.append(t)
        if current:
            blocks.append(current)

    def parse_block(block_tables):
        """Extract all fields from one insurer's block (table count varies by
        which cover types were actually quoted)."""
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

        # r2 — TPD Sum Insured
        if tpd_rows:
            row = find_row(tpd_rows, "Sum Insured")
            if row and len(row) > 1:
                result["r2"] = row[1]

        # Policy-feature fields (2026-09-22, Workstream: a real client Summary
        # of Risk Recommendations table) — Premium Waiver, Life Buyback and
        # Occupation Type read from the Life/TPD detail tables; falls back to "" (not
        # a guessed default) when a quote's table omits the row, e.g. a group/default
        # policy with no TPD extension.
        if life_rows:
            v = find_value(life_rows, "Premium Waiver")
            if v:
                result["life_premium_waiver"] = v
        if tpd_rows:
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
        if i >= len(blocks):
            break
        block_data = parse_block(blocks[i])
        block_data["name"]  = ins["name"]
        block_data["score"] = ins["score"]
        # Fallback: use summary-table premium if breakdown table didn't parse
        if not block_data.get("p2"):
            block_data["p2"] = ins["premium"]
        insurer_data.append(block_data)

    if not insurer_data:
        return {}

    # ── Which insurer is "recommended"? (2026-09-02, Workstream 6f) ─────────────
    # Never infer this from row order or price — a real quote comparison exists
    # PRECISELY to let the adviser pick from several priced/scored options. This
    # is exactly what went wrong for the Lange case: a 3-insurer table (Zurich,
    # TAL, NEOS — no "recommended" marker at all) silently took row 1 (Zurich,
    # merely the cheapest), when the adviser had actually chosen TAL. Only ONE
    # insurer in the table is unambiguous (nothing to choose between); for more
    # than one, require either an explicit in-document marker (the policy name
    # itself says "recommended") or an overrides.json "recommended_insurer" entry
    # naming which one — never guess.
    rec_index = 0
    ambiguous = False
    defaulted_to_cheapest = False
    if len(insurer_data) > 1:
        rec_index = None
        for i, ins in enumerate(insurer_data):
            if "recommend" in (ins.get("name") or "").lower():
                rec_index = i
                break
        if rec_index is None and recommended_override:
            ov = recommended_override.strip().lower()
            for i, ins in enumerate(insurer_data):
                if ov in (ins.get("name") or "").lower():
                    rec_index = i
                    break
        if rec_index is None:
            # 2026-11-12 (owner decision): no marker and no override → default to the
            # CHEAPEST insurer by premium after rebate — Brightday's rule, and what the
            # template's "Other Insurance Strategies Considered" paragraph already says
            # ("{{RecommendedInsurer}} is cheaper than the two listed insurers"). Flagged
            # loudly so the paraplanner confirms it; an adviser who wants a dearer insurer
            # records it via the quote marker or overrides.json "recommended_insurer".
            # A tie or an unreadable premium is still ambiguous: stop and ask, never guess.
            # (Replaces "never infer from price", which left the gap for an agent to pick
            # an insurer by feature score on 2026-11-12.)
            prices = [(_parse_money(str(ins.get("p2") or ""))["value"], i)
                      for i, ins in enumerate(insurer_data)]
            known = sorted((v, i) for v, i in prices if v)
            if len(known) == len(insurer_data) and known[0][0] < known[1][0]:
                rec_index = known[0][1]
                defaulted_to_cheapest = True
            else:
                ambiguous = True
                rec_index = None

    # ── Build substitution map ────────────────────────────────────────────────
    subs = {}

    if ambiguous:
        subs["_recommended_insurer_ambiguous"] = True
        subs["_recommended_insurer_candidates"] = [ins.get("name", "") for ins in insurer_data]
        subs["_quote_meta"] = {"insurers_in_summary": len(insurers_ordered),
                                "fields_named": 0, "is_complete": False}
        return subs

    # Recommended insurer (position 1 in summary table = top row, UNLESS a marker
    # or override resolved a different index above)
    rec = insurer_data[rec_index]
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

    # Cheapest-insurer bookkeeping (2026-11-12). The template's comparison paragraph says
    # the recommended insurer "is cheaper than the two listed insurers"; when it isn't
    # (an adviser chose a dearer one), the paragraph must be annotated for the adviser's
    # reason — never silently reworded by an agent to justify the choice.
    _prices = [(_parse_money(str(i.get("p2") or ""))["value"], i.get("name", "")) for i in insurer_data]
    _known = [(v, n) for v, n in _prices if v]
    # Every insurer the quote compared, whichever path chose the recommended one.
    subs["_recommended_insurer_candidates"] = [i.get("name", "") for i in insurer_data]
    if defaulted_to_cheapest:
        subs["_recommended_insurer_defaulted_cheapest"] = rec.get("name", "")
    if len(_known) > 1:
        _rec_price = _parse_money(str(rec.get("p2") or ""))["value"]
        _cheap_price, _cheap_name = min(_known)
        if _rec_price and _rec_price > _cheap_price:
            subs["_recommended_not_cheapest"] = {
                "recommended": rec.get("name", ""), "recommended_premium": _rec_price,
                "cheapest": _cheap_name, "cheapest_premium": _cheap_price}

    # Alt insurers — every OTHER insurer in the table, excluding whichever index
    # was actually recommended (never assumed to be position 0 — see above).
    _alts = [ins for i, ins in enumerate(insurer_data) if i != rec_index]
    if len(_alts) >= 1:
        alt1 = _alts[0]
        subs["{{altInsurer1}}"] = alt1.get("name", "")
        subs["{{r1_2}}"]        = alt1.get("r1", "")
        subs["{{p2_2}}"]        = alt1.get("p2", "")
        subs["{{f2}}"]          = alt1.get("score", "")

    if len(_alts) >= 2:
        alt2 = _alts[1]
        subs["{{altInsurer2}}"] = alt2.get("name", "")
        subs["{{r1_3}}"]        = alt2.get("r1", "")
        subs["{{p2_3}}"]        = alt2.get("p2", "")
        subs["{{f3}}"]          = alt2.get("score", "")

    # Completeness metadata so the caller can warn when a degraded .doc conversion
    # produced only a partial parse (e.g. 1 insurer, or the recommended row missing
    # its feature score). Consumed and popped by the caller — never merged into the doc.
    _named = [k for k in ("{{RecommendedInsurer}}", "{{altInsurer1}}", "{{altInsurer2}}")
              if (subs.get(k) or "").strip()]
    subs["_quote_meta"] = {
        "insurers_in_summary": len(insurers_ordered),
        "insurers_populated":  len(_named),
        "recommended_name":    bool((subs.get("{{RecommendedInsurer}}") or "").strip()),
        "recommended_premium": bool((subs.get("{{p2}}") or "").strip()),
        "recommended_score":   bool((subs.get("{{f1}}") or "").strip()),
    }
    return subs


def _omnilife_quote_complete(docx_bytes):
    """Validator for _convert_doc_to_bytes: True only if the converted docx parses into a
    COMPLETE OMNILife quote — recommended insurer name + feature score present, and every
    insurer listed in the comparison summary got populated. Rejects degraded conversions
    (mangled/stripped tables) so the converter falls through to a better one."""
    try:
        m = read_omnilife_quote(docx_bytes).get("_quote_meta") or {}
    except Exception:
        return False
    n = m.get("insurers_in_summary", 0)
    return bool(m.get("recommended_name") and m.get("recommended_score")
                and n >= 1 and m.get("insurers_populated", 0) >= n)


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
    OMNILife quote reading as 0 insurers, or a cover-summary read raising and being
    swallowed). This is the likely cause of a run failing once and then succeeding
    moments later on an unmodified file (the Logan Marlow "print text failed" case).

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
    paths — because several documents (the OMNILife insurance quote, an existing
    cover-summary) are commonly auto-discovered inside this script rather than
    passed in via config, and never reach the earlier config-keyed hydration loop.
    Never raises: a file that's still genuinely cloud-only after this is left for
    the caller's own read/parse to fail on, loudly.
    """
    _wait_for_stable_file(path)
    try:
        from onedrive_hydrate import ensure_hydrated
        ensure_hydrated(path, min_bytes=1)
    except Exception:
        pass  # hydration helper unavailable — fall through to the read.


def _convert_doc_to_bytes(path, validate=None):
    """
    Return the contents of a Word file as .docx bytes.

    For .docx files: reads directly.
    For .doc files, tries converters in order of fidelity:
      1. LibreOffice soffice (preferred on all platforms — preserves tables)
      2. Windows: MS Word via COM
      3. macOS textutil (last — strips complex table structure)

    `validate(bytes) -> bool` (optional): a converter's output is only ACCEPTED if
    it passes validation. This guards against a converter that "succeeds" but
    produces a degraded docx (e.g. textutil, or a flaky Word-COM run) whose tables
    are mangled — the cause of OMNILife quotes parsing to only 1 insurer / no
    fields. If no converter passes validation, the first non-empty conversion is
    returned as a last resort (caller then warns).

    Raises RuntimeError if all converters fail to produce any output.
    """
    import subprocess, tempfile, sys as _sys

    _prepare_file_for_read(path)

    if path.lower().endswith(".docx"):
        with open(path, "rb") as f:
            return f.read()

    best = None  # first non-empty conversion, kept as a fallback if none validate

    def _accept(data):
        nonlocal best
        if data and best is None:
            best = data
        return bool(data) and (validate is None or bool(validate(data)))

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
                            data = f.read()
                        if _accept(data):
                            return data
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
                        data = f.read()
                    if _accept(data):
                        return data

        # ── 3. macOS textutil (fallback — plain-text fidelity only) ───────────
        if _sys.platform == "darwin":
            out = os.path.join(tmpdir, "out.docx")
            r = subprocess.run(
                ["textutil", "-convert", "docx", "-output", out, path],
                capture_output=True,
            )
            if r.returncode == 0 and os.path.exists(out):
                with open(out, "rb") as f:
                    data = f.read()
                if _accept(data):
                    return data

    # No converter passed validation — return the best non-empty attempt (the caller
    # validates the parse and warns the paraplanner that the quote read incompletely).
    if best is not None:
        return best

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
        from lxml import etree      # not imported at module level: without this the map was always empty and
                                    # every library hyperlink (e.g. Omnium) lost its target -> "Error! Hyperlink
                                    # reference not valid" in Word (fixed 2 Dec 2026)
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

# Model-asset swap — replaces the template's hardcoded *Balanced* allocation chart and
# Pearl fact-sheet images with the recommended model's versions (post-save, on the docx
# media). Guarded: if matplotlib / PyMuPDF are unavailable the images are left as-is.
try:
    import model_assets as _model_assets
except Exception:
    _model_assets = None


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

# General concessional contributions cap, keyed by the year the financial year ENDS
# (ATO "Contributions caps", checked 2026-10-29: $30,000 for 2024–25 and 2025–26; $32,500
# from 1 July 2026). Add the new year each July when the ATO announces indexation.
CONCESSIONAL_CAPS = {2025: 30_000, 2026: 30_000, 2027: 32_500}


def concessional_cap(today=None):
    """(label, cap) for the financial year containing `today`, e.g. ("2026/27", 32500).
    A year past the table uses the latest known cap (flagged in the label)."""
    d = today or date.today()
    fy_end = d.year + 1 if d.month >= 7 else d.year
    label = f"{fy_end - 1}/{str(fy_end)[2:]}"   # "2026/27" — house style
    if fy_end in CONCESSIONAL_CAPS:
        return label, CONCESSIONAL_CAPS[fy_end]
    latest = max(CONCESSIONAL_CAPS)
    return label + " [adviser to confirm the cap]", CONCESSIONAL_CAPS[latest]


def concessional_position(total, cap):
    """Client-facing sentence on the cap position. Over the cap → the excess plus a red
    adviser prompt: how it is managed is advice, never invented here."""
    if total <= cap:
        return "This is within the cap."
    return (f"This is above the cap by approximately ${total - cap:,.0f}. "
            "[adviser to set out how the excess will be managed — e.g. reducing salary "
            "sacrifice, or using unused cap amounts from previous years if eligible (total "
            "super balance under $500,000 on 30 June last year)]")


def pearl_display_name(platform):
    """The Pearl model name for client documents: "Pearl Lite", "Pearl X" or "Pearl Plus".
    Never the SAA/DAA labels DASH and the fact-sheet filenames use ("Pearl X (SAA)" is
    Pearl Lite, "Pearl X (DAA)" is Pearl X), which may still arrive in the input."""
    p = (platform or "").strip().lower()
    if "lite" in p or "saa" in p:
        return "Pearl Lite"
    if "plus" in p:
        return "Pearl Plus"
    return "Pearl X"


def _join_names(names):
    names = [n for n in names if n]
    return names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1] if names else ""


def collect_ff_overrides(config_value=None, override_entries=None):
    """Fact Finder cell corrections → {(row, col): value} (1-indexed FF-sheet coords).

    Two sources, so a correction can be one-off or permanent:
      - overrides.json entries with field "ff:<row>,<col>" (read by every run, incl. preflight);
      - the config's `ff_overrides` list of [row, col, value] (this run; wins over the file).
    Use only for CONFIRMED data-entry errors, never to invent data."""
    out = {}
    for field, entry in overrides_by_field(override_entries or []).items():
        m = re.fullmatch(r"ff:\s*(\d+)\s*,\s*(\d+)", str(field).strip())
        if m and "value" in entry:
            out[(int(m.group(1)), int(m.group(2)))] = entry["value"]
    for item in config_value or []:
        if (not isinstance(item, (list, tuple)) or len(item) != 3
                or not all(isinstance(x, int) and not isinstance(x, bool) and x >= 1 for x in item[:2])):
            raise ValueError(f"ff_overrides entry {item!r} must be [row, col, value] with 1-indexed row and col")
        out[(item[0], item[1])] = item[2]
    return out


def collect_data_overrides(config_value=None, override_entries=None):
    """Data-code substitutions → {"{{Code}}": value}. overrides.json entries with field
    "data:<Code>", then the config's `data_overrides` dict (wins). Braces are optional."""
    def _code(k):
        k = str(k).strip()
        return k if k.startswith("{{") else "{{" + k.strip("{}") + "}}"
    out = {}
    for field, entry in overrides_by_field(override_entries or []).items():
        if str(field).startswith("data:") and "value" in entry:
            out[_code(str(field)[5:])] = entry["value"]
    if config_value and not isinstance(config_value, dict):
        raise ValueError("data_overrides must be a dict of {code: value}")
    for k, v in (config_value or {}).items():
        out[_code(k)] = v
    return out


def apply_data_overrides(data, overrides):
    """Apply collect_data_overrides() output to the data map; returns what changed."""
    applied = []
    for code, value in (overrides or {}).items():
        before = data.get(code)
        data[code] = "" if value is None else str(value)
        applied.append({"code": code, "from": before, "to": data[code]})
        print(f"[data_override] {code}: {before!r} -> {data[code]!r}", file=sys.stderr, flush=True)
    return applied


def read_fact_finder(xlsx_bytes, risk_profile, no_insurance_flag,
                     no_trauma_flag=False, no_salsac_flag=False, no_tpd_flag=False,
                     insurance_only_flag=False, scenario="",
                     goal_overrides=None, rollover_type="", platform="", acclaim=False,
                     dash_costs_more=None, ff_overrides=None):
    """
    Read the Fact Finder xlsx and return:
        data dict         { "{{CODE}}": "value" }
        conditionals dict { "DELETE_KEY": True/False }
    ff_overrides: {(row, col): value} from collect_ff_overrides(); applied to the cells
    before anything is read, so derived values (children, spouse, mortgage…) follow.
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
                (28, 2): (17,  2),   # Occupation (free-text; often a duties description)
                (29, 2): (16,  2),   # Job Title (concise role name)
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
                # Super Fund 1 data (FUND_COL 2 = col B in FF = Fund 1).
                # Rows 97-99 corrected 2026-11-19 against the Fact Find 4.x template's own
                # ='Type Here'!C<n> formulas: FF 97 = TH 59 receiving contributions, FF 98 = TH 61
                # 5-year return, FF 99 = TH 62 adviser fee (was: 97 <- 5yr return, 99 <- receiving).
                (91,  2): (53, 2),   # Fund type (Accumulation / Defined Benefit)
                (92,  2): (54, 2),   # Super/fund name
                (93,  2): (59, 2),   # Investment option name
                (94,  2): (55, 2),   # Account balance
                (97,  2): (58, 2),   # Receiving contributions?
                (98,  2): (60, 2),   # 5yr rolling average net of fees
                (99,  2): (61, 2),   # Adviser fee + capped?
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
            _FUND_FF_ROWS = [91, 92, 93, 94, 97, 98, 99, 100, 101, 102, 103, 104, 105, 106, 107, 108, 109, 112]
            _FUND_TH_ROWS = [53, 54, 59, 55, 58, 60, 61,  63,  64,  65,  66,  67,  68,  69,  70,  71,  72,  75]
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

    # Confirmed corrections (config ff_overrides / overrides.json "ff:r,c"), applied after
    # the Type Here fallback so they win over both sheets.
    ff_overrides_applied = []
    for (_r, _c), _v in (ff_overrides or {}).items():
        _before = cell_data.get((_r, _c))
        cell_data[(_r, _c)] = _v
        ff_overrides_applied.append({"row": _r, "col": _c, "from": _before, "to": _v})
        print(f"[ff_override] Fact Finder row {_r} col {_c}: {_before!r} -> {_v!r}",
              file=sys.stderr, flush=True)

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
        # 2026-09-02 (Workstream 6e): never join a known insurer's name into a
        # "current super funds" string — "Mercer Super Trust, TAL Insurance" (the
        # Lange incident) must be impossible to produce. A fund-name-slot value
        # matching entity_model.KNOWN_INSURERS is a standalone policy, not a fund;
        # it's picked up separately (see _insurer_fund_column_policies below).
        vals = [v for v in cells_across(row) if not entity_model.is_known_insurer(v)]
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
                # 4-digit-year formats first, then 2-digit-year (e.g. "30/11/86") — python's
                # %y maps 00–68 → 2000–2068 and 69–99 → 1969–1999, so "86" → 1986.
                for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y"):
                    try:
                        dob = datetime.strptime(str(v).strip(), fmt)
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
            # Normalise a parseable date string to DD/MM/YYYY (handles 2-digit years like
            # "30/11/86" → "30/11/1986") so dates render consistently and unambiguously.
            from datetime import datetime as _dt
            for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y"):
                try:
                    return _dt.strptime(s, fmt).strftime("%d/%m/%Y")
                except ValueError:
                    continue
            return s
        except Exception:
            return str(v)

    # ── Personal Details ──
    title       = cell(10, 2)
    first_name   = cell(11, 2)
    middle_name  = cell(12, 2)
    if middle_name.strip("-–—.") == "":
        # Fact Finders commonly use "-" (or similar) as an explicit "none" marker for an
        # optional field — without this, a client with no middle name gets one built
        # literally from the placeholder (e.g. "Abhana - Tiwari" instead of "Abhana Tiwari").
        middle_name = ""
    last_name    = cell(13, 2)
    full_name    = " ".join(p for p in [first_name, middle_name, last_name] if p)
    dob_str     = format_date(15, 2)
    age         = age_from_dob(15, 2)
    phone       = format_au_phone(cell(16, 2))
    email       = cell(17, 2)
    address_parts = [_whole_num(p) for p in [cell(18,2), cell(19,2), cell(20,2), cell(21,2)] if p]
    address     = ", ".join(address_parts)

    # ── Employment ──
    # The Fact Finder has both a concise "Job Title" (e.g. "Customer Engagement Coordinator")
    # and a free-text "Occupation" that advisers often fill with a duties description
    # ("Speaking to clients, responding to email, office based work (Bonus $30,000)…"). The
    # SOA sentence reads "working as a <status> <occupation>", so use whichever is the more
    # precise occupational term — i.e. a clean role name, not a rambling duties paragraph.
    def _pick_occupation(job_title, occ):
        def _clean(s):
            s = re.sub(r'\s+', ' ', str(s or '').strip())
            return re.sub(r'\s*[-–—:]+\s*$', '', s).strip()   # trailing dash/colon junk
        jt, oc = _clean(job_title), _clean(occ)
        if not jt:
            return oc
        if not oc:
            return jt
        def descriptive(s):   # looks like a duties description, not a job title
            return ('$' in s or '(' in s or ')' in s
                    or s.count(',') >= 2 or len(s.split()) > 6)
        jt_d, oc_d = descriptive(jt), descriptive(oc)
        if jt_d and not oc_d:
            return oc
        if oc_d and not jt_d:
            return jt
        if jt_d and oc_d:                 # both messy → the shorter is usually the more precise
            return jt if len(jt) <= len(oc) else oc
        return jt                          # both clean → Job Title is the designated role name

    occupation  = _pick_occupation(cell(29, 2), cell(28, 2))
    emp_status  = cell(23, 2)

    # ── Income ──
    # A plain number parses directly. Advisers often type composite free text into the
    # gross-income cell instead (e.g. "$185,000 base + $65,000 annual bonus", or
    # "$195k Base Salary + 120k Bonus ($300k total)") — via the shared parse_money()
    # (2026-09-02), which applies the "explicit total wins" rule and correctly scales
    # k/m suffixes. The previous ad-hoc regex here summed raw digit tokens with no
    # magnitude multiplier at all — a real production incident (the Lange case)
    # parsed "$195k...$300k total" as $195 + $300 = $495.
    gross_income_raw = cell_data.get((32, 2))
    _parsed_income = _parse_money(gross_income_raw)
    gross_income_num = _parsed_income["value"] or 0
    gross_income = f"${gross_income_num:,.0f}" if _parsed_income["value"] is not None else ""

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
    # A spouse name may linger in the Fact Finder after a relationship ends; the marital-status
    # field is the authority. If it explicitly says single/divorced/widowed/separated, treat as
    # single regardless of a stale spouse name (blank marital → fall back to name presence).
    _marital_lc = str(cell(45, 2) or "").strip().lower()
    has_spouse = bool(cell(46, 2)) and _marital_lc not in ("single", "divorced", "widowed", "separated")
    dep_ages_numeric = cells_across(56)
    # The numeric "Fact Finder" sheet's row 56 is only ONE of two conventions a real
    # Fact Finder can use for dependant ages — the "Type Here" sheet has its own wide-row
    # format (one row per field label, ages spread across columns C-G, one per dependant
    # slot — the same convention kycnote's extract_deps() reads). A Fact Finder using
    # Type Here exclusively previously came back with ZERO dependants here, since only
    # row 56 was ever read — the root cause of a real client showing an incorrect
    # dependant count downstream. Check both sources and flag if they disagree, rather
    # than silently trusting whichever happens to be non-empty.
    dep_ages_type_here = []
    try:
        _th_sheet_dep = cal_wb.get_sheet_by_name("Type Here")
        _th_rows_dep  = _th_sheet_dep.to_python(skip_empty_area=False)
        for _row in _th_rows_dep:
            if len(_row) > 1 and str(_row[1]).strip() == "What are the ages of your dependents?":
                dep_ages_type_here = [str(_row[c]).strip() for c in range(2, min(7, len(_row)))
                                      if str(_row[c] or "").strip() not in ("", "0", "0.0")]
                break
    except Exception:
        pass
    dep_ages = dep_ages_numeric or dep_ages_type_here
    # A real Fact Finder normally uses ONE format or the other, never both — so ONE source
    # being empty while the other has data is the ordinary, expected case (the fallback
    # above handles it), not a disagreement worth flagging. Only flag when BOTH sources
    # have data and it doesn't match — that's a genuine data-quality problem.
    dependant_age_sources_disagree = (
        bool(dep_ages_numeric) and bool(dep_ages_type_here)
        and set(dep_ages_numeric) != set(dep_ages_type_here)
    )
    # Row 62 is the beneficiary/nominee name row — do NOT use it as a proxy
    # for children; a client's partner listed as beneficiary would be double-counted.
    child_count = len(dep_ages)
    no_dependants = (1 if has_spouse else 0) + child_count
    # Row 62 = nominated beneficiary / nominee name (estate-planning wording).
    beneficiary_name = cell(62, 2)

    # Beneficiary relationship (paraplanner request #3/#6b/#9): render "your wife Hilary",
    # not "your Hilary". Derive from the spouse match + client title (gender) + marital status;
    # otherwise leave a red adviser prompt for the paraplanner to choose.
    _ben_lc    = (beneficiary_name or "").strip().lower()
    _spouse_lc = str(cell(46, 2) or "").strip().lower()
    _title_lc  = str(title or "").strip().lower().rstrip(".")
    if _ben_lc and has_spouse and _spouse_lc and (_ben_lc == _spouse_lc or _ben_lc in _spouse_lc or _spouse_lc in _ben_lc):
        if _marital_lc in ("de facto", "defacto", "de-facto"):
            beneficiary_relation = "partner"
        elif _title_lc in ("mr",):
            beneficiary_relation = "wife"
        elif _title_lc in ("mrs", "ms", "miss"):
            beneficiary_relation = "husband"
        else:
            beneficiary_relation = "spouse"
    else:
        beneficiary_relation = "[wife / husband / partner / child]"

    # ── Assets & Liabilities ──
    primary_residence_val  = currency(73, 2)
    primary_residence_debt = currency(74, 2)
    # Every investment property the Fact Finder lists (one per column), as the totals below add.
    # The rows used to show only the first column, so a second property (e.g. a block of units
    # in column D) sat in Total Assets / Total Liabilities with no row: the tables didn't add up.
    investment_prop_val    = currency_sum(76)
    investment_prop_debt   = currency_sum(77)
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
            # Apply row-108 type filter when requested. Substring match, not exact
            # equality — a real Fact Finder cell often reads a fuller description (e.g.
            # "Default (auto-accept, no medical)") rather than the bare word "Default";
            # an exact match against {"default","group"} silently dropped every such
            # fund's group cover out of the current-insurance summary.
            if type_filter is not None:
                ins_type = str(cell_data.get((108, c)) or "").strip().lower()
                if type_filter == "group" and not any(g in ins_type for g in _GROUP_TYPES):
                    continue
                if type_filter == "underwritten" and not any(u in ins_type for u in _UNDERWRITTEN_TYPES):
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
    # The Fact Find has no trauma sum insured per fund; it only asks whether trauma cover is held
    # outside super (row 137, Yes/No). This used to read row 103 (TPD), so the SOA showed the TPD
    # figure as "Trauma Cover" (found 2026-11-19). Show what is actually known instead; an amount
    # can still be supplied with data_overrides {"CurrentUnderwrittenTraumaInsurance": "$…"}.
    _ext_trauma = str(cell_data.get((137, 2)) or "").strip().lower()
    if _ext_trauma.startswith("y"):
        uw_trauma_ins = "Not confirmed"          # held, amount not recorded in the Fact Find
    elif _ext_trauma.startswith("n"):
        uw_trauma_ins = "Nil"
    elif uw_life_ins or uw_tpd_ins:
        uw_trauma_ins = "Not confirmed"          # other underwritten cover, trauma not answered
    else:
        uw_trauma_ins = ""
    uw_ip_month    = insurance_across(104, currency=True,  type_filter="underwritten")
    uw_ip_wait     = insurance_across(105, type_filter="underwritten")
    uw_ip_benefit  = insurance_across(106, type_filter="underwritten")
    uw_premiums    = insurance_across(107, currency=True,  type_filter="underwritten")

    # A fund with SOME cover (Life or TPD) but genuinely no Income Protection component
    # should read "Nil" on the IP/Waiting/Benefit Period rows, not a blank cell — a blank
    # cell is indistinguishable from "we don't know", but this is a known, positive fact
    # (the fund simply doesn't offer/hold IP). Only applies when the fund has SOME cover
    # at all; a fund with no insurance at all already renders "None" for the whole
    # Insurance Policy row (see insert_current_super_table), so this doesn't double up.
    if (grp_life_ins or grp_tpd_ins) and not grp_ip_month:
        grp_ip_month = "Nil"
    if (grp_life_ins or grp_tpd_ins) and not grp_ip_wait:
        grp_ip_wait = "N/A"
    if (grp_life_ins or grp_tpd_ins) and not grp_ip_benefit:
        grp_ip_benefit = "N/A"
    if (uw_life_ins or uw_tpd_ins) and not uw_ip_month:
        uw_ip_month = "Nil"
    if (uw_life_ins or uw_tpd_ins) and not uw_ip_wait:
        uw_ip_wait = "N/A"
    if (uw_life_ins or uw_tpd_ins) and not uw_ip_benefit:
        uw_ip_benefit = "N/A"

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
        "{{Beneficiary}}":                        beneficiary_name or "[FLAG: Beneficiary]",
        "{{BeneficiaryRelation}}":                beneficiary_relation,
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
    data["_dependant_ages_numeric_sheet"]   = dep_ages_numeric
    data["_dependant_ages_type_here_sheet"] = dep_ages_type_here
    data["_dependant_age_sources_disagree"] = dependant_age_sources_disagree

    # ─────────────────────────────────
    # CONDITIONALS
    # ─────────────────────────────────
    total_balance          = sum_funds(94)

    has_any_insurance = any(
        str(cell_data.get((100, c)) or "").strip().lower() == "yes"
        for c in FUND_COLS
    )

    has_underwritten_fund_linked = any(
        str(cell_data.get((108, c)) or "").strip().lower() == "medically underwritten"
        for c in FUND_COLS
    )

    # A genuinely standalone external policy (never recorded as a fund-column
    # entry at all — e.g. it isn't inside super, or the paraplanner had nowhere
    # else on the sheet to put it) is only visible via these four single Q&A
    # rows, never via the row-108 fund-linked check above. Found on a real
    # client whose external Life/TPD policy had no fund-column entry whatsoever
    # (unlike the insurer-as-fund-column shape seen on other real clients), so
    # has_underwritten_fund_linked alone read False even though she clearly has
    # underwritten cover — which then left {{CurrentInsurer}} unresolved and the
    # scenario content wrongly implying she holds no current insurance.
    # Row 134 — Existing life insurance outside super? (Yes/No)
    # Row 135 — Existing TPD insurance outside super? (Yes/No)
    # Row 136 — Existing IP insurance outside super? (Yes/No)
    # Row 137 — Existing trauma insurance outside super? (Yes/No)
    def _outside_super_yes(row):
        return str(cell_data.get((row, 2)) or "").strip().lower() == "yes"

    has_ext_life   = _outside_super_yes(134)
    has_ext_tpd    = _outside_super_yes(135)
    has_ext_ip     = _outside_super_yes(136)
    has_ext_trauma = _outside_super_yes(137)

    has_underwritten = has_underwritten_fund_linked or has_ext_life or has_ext_tpd or has_ext_ip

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
    # 2026-09-02 (Workstream 6e): a fund-name-slot column whose value matches a
    # known standalone insurer (see entity_model.KNOWN_INSURERS) is reclassified as
    # a standalone policy here, never added to _funds_data — this is the exact
    # real-world shape that produced "Mercer Super Trust, TAL Insurance" as a
    # single current-fund string (the Lange incident): the insurer's own Life/TPD
    # figures were recorded in a second fund-name column purely because that's the
    # only place on the sheet to put them.
    _insurer_columns_reclassified = []
    for _c in FUND_COLS:
        _name = cell(92, _c)
        if not _name:
            continue
        if entity_model.is_known_insurer(_name):
            _life_v = cell_data.get((102, _c))
            _tpd_v = cell_data.get((103, _c))
            _premium_v = cell_data.get((107, _c))
            for _cover_type, _sv in (("life", _life_v), ("tpd", _tpd_v)):
                try:
                    _sv_num = float(str(_sv).replace(",", "").replace("$", ""))
                except (TypeError, ValueError):
                    _sv_num = 0
                if _sv_num:
                    _insurer_columns_reclassified.append(entity_model.make_policy(
                        _name, "", _cover_type, _sv_num, premium=_premium_v))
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
    data["_insurer_fund_column_policies"] = _insurer_columns_reclassified

    # Which cover types the client actually CURRENTLY holds — combines the
    # standalone-external Q&A rows (134-137, above) with fund-linked signals
    # (a reclassified standalone insurer's life/tpd sum insured, or an actual
    # fund column with has_insurance=Yes and a non-empty life/tpd/IP cell).
    # Feeds {{CurrentCoverTypesList}} so scenario content never asserts a fixed
    # "Life, TPD and Income Protection" (or "...and Trauma") regardless of what
    # the client actually has — found hardcoded and wrong on two different real
    # clients (one falsely claimed to hold TPD they'd never held; another
    # falsely claimed Income Protection and Trauma, neither ever held).
    _reclassified_life = any(p.get("cover_type") == "life" for p in _insurer_columns_reclassified)
    _reclassified_tpd  = any(p.get("cover_type") == "tpd" for p in _insurer_columns_reclassified)
    _fund_linked_life = any(f["has_insurance"] and f["life"] for f in _funds_data)
    _fund_linked_tpd  = any(f["has_insurance"] and f["tpd"] for f in _funds_data)
    _fund_linked_ip   = any(f["has_insurance"] and f["ip_month"] for f in _funds_data)

    current_cover_types = []
    if has_ext_life or _reclassified_life or _fund_linked_life:
        current_cover_types.append("Life")
    if has_ext_tpd or _reclassified_tpd or _fund_linked_tpd:
        current_cover_types.append("TPD")
    if has_ext_ip or _fund_linked_ip:
        current_cover_types.append("Income Protection")
    if has_ext_trauma:
        current_cover_types.append("Trauma")

    def _join_cover_types(types):
        if not types:
            return ""
        if len(types) == 1:
            return types[0]
        return ", ".join(types[:-1]) + " and " + types[-1]

    data["{{CurrentCoverTypesList}}"] = _join_cover_types(current_cover_types)

    # ── Rollover fund name codes ─────────────────────────────────────────────
    # Rollover type is determined by whether the fund has active insurance:
    #   Has insurance (row 100 = Yes) → partial rollover
    #     (must keep a balance in the fund to maintain the insurance opt-in)
    #   No insurance (row 100 = No)   → full rollover
    _full_names    = [f["name"] for f in _funds_data if not f["has_insurance"]]
    _partial_names = [f["name"] for f in _funds_data if     f["has_insurance"]]
    data["{{FullRolloverFunds}}"]    = ", ".join(_full_names)    if _full_names    else ""
    data["{{PartialRolloverFunds}}"] = ", ".join(_partial_names) if _partial_names else ""

    # Partial rollover — "Contributions and your retained account" block (adviser request
    # 2026-10-29: QA kept flagging that partial-rollover SOAs never said where SG/salary
    # sacrifice go, how the retained account pays its premiums, or the client's cap position).
    data["{{RetainedFund}}"] = (_join_names(_partial_names) if _partial_names
                                else current_super_funds)
    ss_num = _parse_money(salary_sacrifice)["value"] or 0.0
    pdc_num = _parse_money(personal_deductible_contributions)["value"] or 0.0
    # Inline clause, filled by code (not a {{DeleteIf}} span) because a kept conditional
    # block drops any paragraph that contains its tag.
    data["{{SalarySacrificeClause}}"] = (
        " and your salary sacrifice contributions" if (ss_num > 0 or not no_salsac_flag) else "")
    cap_year, cap = concessional_cap()
    data["{{ConcessionalCap}}"] = f"${cap:,.0f}"
    data["{{ConcessionalCapYear}}"] = cap_year
    # Carry-forward eligibility is tested on the total super balance at 30 June BEFORE the
    # financial year: FY 2026/27 → 30 June 2026.
    data["{{CarryForwardTestYear}}"] = cap_year[:4]
    conc_total = None
    if gross_income_num:
        conc_total = gross_income_num * sgc_pct + ss_num + pdc_num
        data["{{ConcessionalTotal}}"] = f"${conc_total:,.0f}"
        data["{{ConcessionalCapPosition}}"] = concessional_position(conc_total, cap)
    # No salary on file → {{ConcessionalTotal}}/{{ConcessionalCapPosition}} stay unset and
    # render as red adviser prompts (see _MARKER_PROMPTS), never a guessed figure.

    conditionals = {
        "DeleteIfAgeGreaterThan55":               (age is not None and age >= 55),
        "DeleteIfAgeLessThan55":                  (age is not None and age < 55),
        "DeleteIfBalanceBelow450k":               (total_balance < 450_000),
        # Concessional-cap disclaimer ("… is expected to exceed the concessional contribution
        # cap …", adviser wording 2026-11-06): shown only when SG + salary sacrifice + personal
        # deductible contributions exceed this year's cap. Replaces the old SG-only ≥ $27,000
        # "close to the cap of $30,000" test, which ignored salary sacrifice.
        "DeleteIfConcessionalWithinCap":          (conc_total is None or conc_total <= cap),
        "DeleteIfNoCurrentInsurance":             (not has_any_insurance),
        "DeleteIfNoInsuranceAtAll":               no_insurance_flag,
        "DeleteIfNoInsuranceAdvice":              no_insurance_flag,
        "DeleteIfNoScopedTrauma":                 no_trauma_flag,
        # Inverse: keep the trauma paragraph in Advice Limitations when trauma is NOT advised
        # (trauma is a limitation precisely because it is out of scope); drop it when it is.
        # But only when insurance is otherwise genuinely in scope (Life/TPD/IP recommended,
        # trauma specifically excluded) — this paragraph's wording assumes exactly that
        # ("Whilst you have agreed to undergo an insurance review to take out underwritten
        # Life, TPD and Income Protection cover, Trauma insurance was not discussed…"), which
        # is wrong when NO insurance was scoped in at all (found on Abhana Tiwari: a client
        # who declined an insurance review entirely still got this Trauma-specific limitation,
        # falsely implying she'd agreed to take out Life/TPD/IP cover).
        "DeleteIfScopedTrauma":                   (not no_trauma_flag) or scenario in {"5", "6"},
        "DeleteIfNoScopedTPD":                    no_tpd_flag,
        "DeleteIfScopedTPD":                      (not no_tpd_flag) or scenario in {"5", "6"},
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
        # Found on a real client whose SOA unconditionally stated "You own your
        # primary residence valued at approximately  with a mortgage of
        # approximately ." (blank merge fields, since she rents and has never
        # owned a home) — this sentence had no conditional at all. Gate it on
        # the same signal already used for the REVIEW_CONTEXT summary field.
        "DeleteIfNoPrimaryResidence":              (not primary_residence_val),
        "DeleteIfOwnsPrimaryResidence":            bool(primary_residence_val),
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
    conditionals["DeleteIfMDA"]    = _is_mda
    # Pearl Performance Fee insert: every Pearl model (Lite, X and Plus, MDA or not) carries the performance fee, so
    # the insert stays unless the platform is named and is not Pearl. Blank platform keeps it.
    conditionals["DeleteIfNoPearlPerformanceFee"] = bool(_p) and ("pearl" not in _p)

    # ── Marital & Acclaim toggles (master template) ──────────────────────────
    # has_spouse is computed above from the Fact Finder (spouse name present).
    conditionals["DeleteIfSingle"]     = (not has_spouse)   # remove couple-only wording for singles
    conditionals["DeleteIfCouple"]     = has_spouse          # remove single-only wording for couples
    # Acclaim (purchased book) flag comes from the KYC note / config, not the Fact Finder.
    conditionals["DeleteIfNotAcclaim"] = (not bool(acclaim))
    # The upfront advice fee (3.3% capped at $4,950) applies to EVERY new-advice client
    # regardless of platform; only Acclaim (purchased-book) clients have it waived. (MDA status
    # is NOT a factor — a prior build wrongly assumed "MDA = no upfront fee", which hid the
    # breakdown table for all Pearl X / Pearl Plus clients.) So:
    #   • the "no upfront fee applies" sentence shows ONLY for Acclaim clients, and
    #   • the fee-breakdown table shows for everyone EXCEPT Acclaim.
    conditionals["DeleteIfUpfrontFeeApplies"] = (not bool(acclaim))   # delete "no fee" line when a fee applies
    conditionals["DeleteIfNoUpfrontFee"]      = bool(acclaim)         # delete the breakdown table when no fee (Acclaim)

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

    # ── Objectives-list clause referencing the client's stated super goal ──
    # (outside the `if goal_overrides:` guard so the fallback still resolves when
    # there's no goal data at all). See _build_super_objective_clause.
    _clause_text, _clause_specific = _build_super_objective_clause(
        (goal_overrides or {}).get("super", ""))
    data["{{SuperObjectiveClause}}"] = _clause_text
    data["_super_objective_specific"] = _clause_specific
    # Short clauses for recommendation sentences that quote a goal inline (see
    # INLINE_GOAL_CLAUSES) — never the full, possibly flagged, KYC narrative.
    for _code, (_key, _fallback) in INLINE_GOAL_CLAUSES.items():
        data[_code] = build_inline_goal_clause((goal_overrides or {}).get(_key, ""), _fallback)

    data["_ff_overrides_applied"] = ff_overrides_applied
    return data, conditionals


# ─────────────────────────────────────────────
# SOA DOCUMENT PROCESSOR
# ─────────────────────────────────────────────

# Deliberately EMPTY (2026-09-01 correction): this used to exempt a fixed list of
# "known sometimes-unfilled" codes from the missing-code/[FLAG:] path, leaving them as
# raw, invisible {{code}} text instead. That's no longer acceptable — there is no code
# for which a raw, unstyled {{code}} reaching the draft is the correct outcome. Every
# code the old list covered now goes through the normal chain: `data` (goals resolve
# from the KYC/entity model where the paraplanner recorded them; salary-sacrifice/
# needs-analysis fields resolve when their conditional section is in scope and the
# source data exists), then _MARKER_PROMPTS (a friendly, still-red, still-visible
# prompt for a handful of specific fields), then "[FLAG: code_name]". Kept as a set
# (not deleted) because runtime_unmapped's construction and process_paragraph_text's
# signature still reference it — tests/test_template_code_registry.py asserts it stays
# empty as a regression guard against this exemption quietly coming back.
UNMAPPED_CODES = set()

CONDITIONAL_PAIRS = [
    ("{{DeleteIfAgeGreaterThan55}}",               "{{EndDeleteIfAgeGreaterThan55}}",               "DeleteIfAgeGreaterThan55"),
    ("{{DeleteIfAgeLessThan55}}",                  "{{EndDeleteIfAgeLessThan55}}",                  "DeleteIfAgeLessThan55"),
    ("{{DeleteIfBalanceBelow450k}}",               "{{EndDeleteIfBalanceBelow450k}}",               "DeleteIfBalanceBelow450k"),
    ("{{DeleteIfConcessionalWithinCap}}",          "{{EndDeleteIfConcessionalWithinCap}}",          "DeleteIfConcessionalWithinCap"),
    ("{{DeleteIfNoCurrentInsurance}}",             "{{EndDeleteIfNoCurrentInsurance}}",             "DeleteIfNoCurrentInsurance"),
    ("{{DeleteifNoCurrentUnderwrittenInsurance}}", "{{EndDeleteifNoCurrentUnderwrittenInsurance}}", "DeleteifNoCurrentUnderwrittenInsurance"),
    ("{{DeleteIfNoInsuranceAdvice}}",              "{{EndDeleteIfNoInsuranceAdvice}}",              "DeleteIfNoInsuranceAdvice"),
    ("{{DeleteIfNoScopedTrauma}}",                 "{{EndDeleteIfNoScopedTrauma}}",                 "DeleteIfNoScopedTrauma"),
    ("{{DeleteIfScopedTrauma}}",                   "{{EndDeleteIfScopedTrauma}}",                   "DeleteIfScopedTrauma"),
    ("{{DeleteIfNoScopedTPD}}",                    "{{EndDeleteIfNoScopedTPD}}",                    "DeleteIfNoScopedTPD"),
    ("{{DeleteIfScopedTPD}}",                      "{{EndDeleteIfScopedTPD}}",                      "DeleteIfScopedTPD"),
    ("{{DeleteIfMDA}}",                            "{{EndDeleteIfMDA}}",                            "DeleteIfMDA"),
    ("{{DeleteIfTPDNotAboveLife}}",                "{{EndDeleteIfTPDNotAboveLife}}",                "DeleteIfTPDNotAboveLife"),
    ("{{DeleteIfInvestmentSwitchOnly}}",           "{{EndDeleteIfInvestmentSwitchOnly}}",           "DeleteIfInvestmentSwitchOnly"),
    ("{{DeleteIfNotInvestmentSwitch}}",            "{{EndDeleteIfNotInvestmentSwitch}}",            "DeleteIfNotInvestmentSwitch"),
    ("{{DeleteIfNoTrauma}}",                       "{{EndDeleteIfNoTrauma}}",                       "DeleteIfNoTrauma"),
    ("{{DeleteIfNoSalarySacrificeAdvice}}",        "{{EndDeleteIfNoSalarySacrificeAdvice}}",        "DeleteIfNoSalarySacrificeAdvice"),
    ("{{DeleteIfInsuranceOnlyClient}}",            "{{EndDeleteIfInsuranceOnlyClient}}",            "DeleteIfInsuranceOnlyClient"),
    ("{{DeleteIfNoScopedInsurance}}",              "{{EndDeleteIfNoScopedInsurance}}",              "DeleteIfNoScopedInsurance"),
    ("{{DeleteIfNoDebts}}",                        "{{EndDeleteIfNoDebts}}",                        "DeleteIfNoDebts"),
    ("{{DeleteIfClientHasDebts}}",                 "{{EndDeleteIfClientHasDebts}}",                 "DeleteIfClientHasDebts"),
    ("{{DeleteIfNoPrimaryResidence}}",             "{{EndDeleteIfNoPrimaryResidence}}",             "DeleteIfNoPrimaryResidence"),
    ("{{DeleteIfOwnsPrimaryResidence}}",           "{{EndDeleteIfOwnsPrimaryResidence}}",           "DeleteIfOwnsPrimaryResidence"),
    ("{{DeleteIfPersonalDeductibleContributions}}","{{EndDeleteIfPersonalDeductibleContributions}}","DeleteIfPersonalDeductibleContributions"),
    ("{{DeleteIfOneSuperFund}}",                   "{{EndDeleteIfOneSuperFund}}",                   "DeleteIfOneSuperFund"),
    ("{{DeleteIfFullRollover}}",                   "{{EndDeleteIfFullRollover}}",                   "DeleteIfFullRollover"),
    ("{{DeleteIfPartialRollover}}",                "{{EndDeleteIfPartialRollover}}",                "DeleteIfPartialRollover"),
    # Partial rollover: where contributions go. Default = SG stays with the retained fund;
    # config "sg_destination": "dash" switches to the SG-to-DASH wording.
    ("{{DeleteIfSGToDash}}",                       "{{EndDeleteIfSGToDash}}",                       "DeleteIfSGToDash"),
    ("{{DeleteIfSGToRetained}}",                   "{{EndDeleteIfSGToRetained}}",                   "DeleteIfSGToRetained"),
    # Master-template MDA toggle: removes the MDA contract/Schedule/appendix regions for
    # non-MDA platforms (Pearl Lite / SAA). Existing templates carry no such markers → no-op.
    ("{{DeleteIfNonMDA}}",                         "{{EndDeleteIfNonMDA}}",                         "DeleteIfNonMDA"),
    # Pearl Performance Fee insert (the page after the Pearl fact sheet): kept for every Pearl model, removed otherwise.
    ("{{DeleteIfNoPearlPerformanceFee}}",          "{{EndDeleteIfNoPearlPerformanceFee}}",          "DeleteIfNoPearlPerformanceFee"),
    # Master-template marital & Acclaim toggles (replace the old Word-comment reminders).
    ("{{DeleteIfSingle}}",                         "{{EndDeleteIfSingle}}",                         "DeleteIfSingle"),
    ("{{DeleteIfCouple}}",                         "{{EndDeleteIfCouple}}",                         "DeleteIfCouple"),
    ("{{DeleteIfNotAcclaim}}",                     "{{EndDeleteIfNotAcclaim}}",                     "DeleteIfNotAcclaim"),
    ("{{DeleteIfUpfrontFeeApplies}}",              "{{EndDeleteIfUpfrontFeeApplies}}",              "DeleteIfUpfrontFeeApplies"),
    ("{{DeleteIfNoUpfrontFee}}",                   "{{EndDeleteIfNoUpfrontFee}}",                   "DeleteIfNoUpfrontFee"),
    ("{{DeleteIfDashCostsMore}}",                  "{{EndDeleteIfDashCostsMore}}",                  "DeleteIfDashCostsMore"),
    ("{{DeleteIfDashCheaper}}",                    "{{EndDeleteIfDashCheaper}}",                    "DeleteIfDashCheaper"),
    ("{{Scenario1}}", "{{EndScenario1}}", "DeleteScenario1"),
    ("{{Scenario2}}", "{{EndScenario2}}", "DeleteScenario2"),
    ("{{Scenario3}}", "{{EndScenario3}}", "DeleteScenario3"),
    ("{{Scenario4}}", "{{EndScenario4}}", "DeleteScenario4"),
    ("{{Scenario5}}", "{{EndScenario5}}", "DeleteScenario5"),
    ("{{Scenario6}}", "{{EndScenario6}}", "DeleteScenario6"),
    ("{{Scenario7}}", "{{EndScenario7}}", "DeleteScenario7"),
    # Further Advice and Service variants (shared/advice_blocks.json, C5)
    ("{{DeleteIfNotOngoingService}}",   "{{EndDeleteIfNotOngoingService}}",   "DeleteIfNotOngoingService"),
    ("{{DeleteIfNotFixedTermService}}", "{{EndDeleteIfNotFixedTermService}}", "DeleteIfNotFixedTermService"),
    ("{{DeleteIfNotNoFurtherService}}", "{{EndDeleteIfNotNoFurtherService}}", "DeleteIfNotNoFurtherService"),
]

# Alternative-insurer (position 2/3) OMNILife quote fields ONLY. The comparison
# routinely has fewer than 3 insurers (see _omnilife_quote_complete's own "only N of M
# insurers populated" check), and remove_unfilled_alt_insurer_rows() already deletes the
# ENTIRE feature-comparison row for an alt insurer the quote didn't provide — before
# process_paragraph_text ever sees these codes in the normal case. This exemption is a
# safety net for the rare case that row-removal doesn't fire, not the primary mechanism.
#
# The RECOMMENDED insurer's fields (RecommendedInsurer, r1-r4, p1, p2, f1, waitingperiod,
# benefitperiod) and CurrentInsurer used to be exempted here too, on the theory that the
# paraplanner fills them in by hand. That was the actual root cause of the Lange draft
# shipping with unfilled quote codes for the paraplanner to resolve manually (and
# CurrentInsurer being hand-filled with the wrong insurer) — removed 2026-09-01. They now
# go through the same data-check / _MARKER_PROMPTS / "[FLAG: code]" path as everything
# else: resolved (red) when a quote/entity-model source exists, flagged when it doesn't,
# never left as a raw, invisible {{code}} for someone to notice by hand.
ADVISER_RAW_FIELD_CODES = {
    "{{altInsurer1}}", "{{r1_2}}", "{{p2_2}}", "{{f2}}",
    "{{altInsurer2}}", "{{r1_3}}", "{{p2_3}}", "{{f3}}",
}

NO_INSURANCE_SINGLE_TAG = "{{DeleteIfNoInsuranceAtAll}}"


# ─────────────────────────────────────────────
# CONDITIONAL RULE OBJECTS (Workstream 4a)
# ─────────────────────────────────────────────
# Each CONDITIONAL_PAIRS entry is mechanically just (start_tag, end_tag, conditionals-key)
# — correct for apply_conditional_deletions(), but it doesn't say WHAT decides the key or
# WHAT each branch means, so that reasoning lives only in scattered comments near wherever
# `conditionals[key] = ...` happens to be set. A CONDITIONAL_RULE documents both explicitly,
# for the handful of conditionals whose deciding logic is non-obvious enough to be worth it.
#
# Fields: id, deciding_input (what data decides it — in plain English), keep (what survives
# when the condition is False / block is NOT deleted), delete (what survives in the opposite
# case), condition_key (the conditionals[] dict key CONDITIONAL_PAIRS keys off).
#
# Only ONE of the four originally scoped for this workstream (trauma employed/unemployed,
# linked-structure statement, premium frequency, rollover vs new policy) actually exists in
# Master_SOA_Template.docx today — the other three have no {{DeleteIf...}} marker pair or
# prose in the template at all; authoring them means writing new compliance-sensitive SOA
# text, which needs the paraplanner's exact wording, not an invented one. Deferred as a
# separate template-authoring task per the 2026-09-01 decision.
CONDITIONAL_RULES = [
    {
        "id": "linked_structure_statement",
        "deciding_input": "assessed Life insurance need vs. recommended TPD sum insured "
                          "({{NeedsAnalysisLifeInsurance}}/{{r1}} vs {{NeedsAnalysisTPD}}/{{r2}})",
        # 1 Dec 2026 (paraplanner): the linked-structure paragraph itself ('We recommend that your TPD insurance be
        # structured as an extension of your Life cover...') is in every SOA that recommends TPD (its own
        # DeleteIfNoScopedTPD / DeleteIfScopedTrauma blocks). This conditional now governs ONLY the sentence below it.
        "keep": "the '*As your recommended TPD cover exceeds your assessed Life insurance need, your Life cover has "
               "been set to match the TPD sum' sentence",
        "delete": "that sentence is removed (TPD does not exceed the assessed Life need); the linked-structure "
                  "paragraph itself stays",
        "condition_key": "DeleteIfTPDNotAboveLife",
        # Exact text of the "⚑ ADVISER:" note this conditional makes redundant — matched
        # by strip_internal_instruction_notes() to silently remove ONLY this specific note
        # (it's genuinely resolved by DeleteIfTPDNotAboveLife now). Any OTHER "⚑ ADVISER:"
        # line is NOT in this list — see TEMPLATE_TODO.md — so it renders as a visible
        # orange adviser flag instead of being silently stripped.
        "instruction_text": "if the assessed life need is below the tpd sum, retain the "
                            "linked-structure statement below.",
    },
]


def merge_runs(paragraph):
    """Merge adjacent runs that share IDENTICAL run formatting (rPr XML) into one.
    Word frequently splits what looks like one contiguous piece of text — including
    a {{code}} placeholder — across several runs with the same formatting (a common
    artifact of copy-paste, autocorrect, or track-changes history), which breaks any
    matcher that only checks a single run's text. Runs with DIFFERENT formatting are
    never merged: this must not change what the reader sees, only how python-docx
    sees the text. Call this BEFORE matching against a paragraph's text.

    IMPORTANT: python-docx 1.2.0's Run.text setter calls clear_content(), which removes
    ALL run children (not just w:t) — including fldChar, instrText, tab, br, drawing.
    Merging a run that contains any such structural element would destroy it. Only merge
    runs whose children are exclusively w:rPr and/or w:t (pure text runs)."""
    def _rpr_xml(run):
        from lxml import etree as _etree
        rpr = run._r.find(qn('w:rPr'))
        return _etree.tostring(rpr) if rpr is not None else b''

    _SAFE_TAGS = {qn('w:rPr'), qn('w:t')}

    def _is_text_only(run):
        """True if the run contains only w:rPr and/or w:t children — safe to merge."""
        return all(child.tag in _SAFE_TAGS for child in run._r)

    runs = paragraph.runs
    i = 0
    while i < len(runs) - 1:
        r1, r2 = runs[i], runs[i + 1]
        if _rpr_xml(r1) == _rpr_xml(r2) and _is_text_only(r1) and _is_text_only(r2):
            r1.text = (r1.text or '') + (r2.text or '')
            parent = r2._r.getparent()
            if parent is not None:
                parent.remove(r2._r)
            runs = paragraph.runs
        else:
            i += 1


def normalize_match_text(s):
    """Normalise text for substring matching against a verbatim search phrase: collapse
    non-breaking spaces to regular spaces and curly quotes to straight ones. Word's
    autocorrect commonly introduces both into template prose (e.g. "dependants'" often
    renders as "dependants’" on disk), which silently breaks a plain `in` check
    written with straight ASCII quotes and regular spaces."""
    if not s:
        return ""
    s = s.replace("\xa0", " ")
    for c in ("‘", "’", "ʼ"):
        s = s.replace(c, "'")
    for c in ("“", "”"):
        s = s.replace(c, '"')
    return s


def get_full_text(paragraph):
    return "".join(run.text for run in paragraph.runs)


def para_contains(paragraph, code):
    return code in get_full_text(paragraph)


def replace_code_in_run(run, code, value, use_red):
    if code not in run.text:
        return
    parts = run.text.split(code)
    if len(parts) == 2:
        before, after = parts
        run.text = before
        p = run._r.getparent()
        idx = list(p).index(run._r)

        def make_run(text, red):
            r_el = OxmlElement('w:r')
            if run._r.find(qn('w:rPr')) is not None:
                rPr = copy.deepcopy(run._r.find(qn('w:rPr')))
                color_el = rPr.find(qn('w:color'))
                if color_el is None:
                    color_el = OxmlElement('w:color')
                    rPr.append(color_el)
                if red:
                    color_el.set(qn('w:val'), 'FF0000')
                else:
                    color_el.set(qn('w:val'), 'auto')
                r_el.append(rPr)
            else:
                if red:
                    rPr = OxmlElement('w:rPr')
                    color_el = OxmlElement('w:color')
                    color_el.set(qn('w:val'), 'FF0000')
                    rPr.append(color_el)
                    r_el.append(rPr)
            t_el = OxmlElement('w:t')
            t_el.text = text
            if text.startswith(' ') or text.endswith(' '):
                t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            r_el.append(t_el)
            return r_el

        if value:
            p.insert(idx + 1, make_run(value, use_red))
        if after:
            p.insert(idx + 2, make_run(after, False))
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


def _run_color_hex(run):
    """Return the run's explicit <w:color w:val="..."/> (uppercased hex, no '#'), or
    '' if it has none set (i.e. inherits from style/theme)."""
    rpr = run._r.find(qn('w:rPr'))
    if rpr is None:
        return ''
    color_el = rpr.find(qn('w:color'))
    if color_el is None:
        return ''
    return (color_el.get(qn('w:val')) or '').upper()


def process_paragraph_text(paragraph, data, unmapped, missing=None):
    """Substitute every {{code}} in this paragraph. `missing`, if given, is a set that
    collects any code that is neither in `data` nor in the known `unmapped` set — i.e.
    genuinely has no resolver. Such a code is replaced with a red "[FLAG: code]" marker
    (rather than left as a raw, unstyled {{code}} that would otherwise silently reach
    the draft) and reported via flags.json — see the code-registry test,
    tests/test_template_code_registry.py, which asserts no *active* template code should
    ever reach this fallback path."""
    merge_runs(paragraph)
    full = get_full_text(paragraph)
    if "{{" not in full:
        return
    codes_present = re.findall(r'\{\{[^}]+\}\}', full)
    for code in codes_present:
        # Check `data` FIRST, always — a code that has a real resolved value this run must
        # be substituted regardless of which exemption set it also happens to belong to.
        # (Getting this order backwards was a real bug: it silently left resolved OMNILife
        # quote fields — {{r1}}, {{RecommendedInsurer}}, etc. — as raw {{code}} whenever
        # they were also listed in an exemption set, even with real data sitting in `data`.)
        if code in data:
            value = data[code]
        elif code in unmapped or code in ADVISER_RAW_FIELD_CODES:
            continue
        elif _STRUCTURAL_MARKER_RE.match(code):
            # Conditional/scenario/row-splice plumbing that an earlier pass should have
            # consumed (insert_scenario_content, apply_conditional_deletions,
            # apply_row_conditional_deletions). If one survives to here — e.g. no scenario
            # was selected this run — it's still processing artefact, not data: leave it
            # for redflag_unresolved_markers()'s later, dedicated strip pass rather than
            # treating it as a genuinely unresolved data field.
            continue
        elif _MARKER_PROMPTS.get(code.strip("{}")):
            # A known field that can legitimately be unresolved at the end of a run —
            # give the adviser a friendly, specific prompt rather than a bare code-name
            # flag (still red; still needs their attention, just not treated as "no
            # resolver at all" — it has one, _MARKER_PROMPTS, it just didn't fire).
            value = _MARKER_PROMPTS[code.strip("{}")]
        elif missing is not None:
            missing.add(code)
            # Strip the braces from the code name inside the marker itself — otherwise the
            # marker text would re-introduce a literal "{{...}}" substring into the draft,
            # which is exactly what this whole mechanism exists to eliminate (and what the
            # acceptance check "zero {{ in the output" tests for).
            value = f"[FLAG: {code.strip('{}')}]"
        else:
            continue
        # Every value Brightly substitutes into the template is rendered in RED so the
        # adviser / QA reviewer can see exactly what was auto-populated and verify it
        # before the draft is finalised (red is turned to black in the FINAL). This covers
        # resolved data, "[adviser to insert …]" / "⚑ …" completion prompts, and "[FLAG:
        # code]" markers for codes with no resolver at all — EXCEPT inside a cell whose
        # run colour is explicitly white (FFFFFF): that's a deliberately styled white-on-
        # dark design element (e.g. a highlight box), not something to mark up as
        # auto-populated, and red-on-dark can be unreadable.
        consolidate_runs_for_code(paragraph, code)
        for run in paragraph.runs:
            if code in run.text:
                use_red = _run_color_hex(run) != 'FFFFFF'
                replace_code_in_run(run, code, value, use_red=use_red)
                break


def process_table(table, data, unmapped, missing=None):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                process_paragraph_text(paragraph, data, unmapped, missing=missing)
            for nested_table in cell.tables:
                process_table(nested_table, data, unmapped, missing=missing)


def is_mda_platform(platform):
    """Pearl X and Pearl Plus are MDAs; Pearl Lite / SAA are not. Blank or unknown -> MDA (the master template's
    safe default, as for the DeleteIfNonMDA / DeleteIfMDA blocks)."""
    p = (platform or "").strip().lower()
    return True if not p else (("lite" not in p) and ("saa" not in p))


def _advice_blocks():
    """shared/advice_blocks.json (the shared advice wording)."""
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "shared", "advice_blocks.json"),
              encoding="utf-8") as _f:
        return json.load(_f)


def atp_documents_tail(platform):
    """The end of the ATP acknowledgement ({{ATPDocumentsTail}}): an MDA SOA names the MDA Contract and Investment
    Program, a Pearl Lite (non-MDA) SOA does not (owner, 23 Nov 2026). Wording: shared/advice_blocks.json atp."""
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "shared", "advice_blocks.json"),
              encoding="utf-8") as _f:
        a = json.load(_f)["atp"]
    return a["documents_mda"] if is_mda_platform(platform) else a["documents_non_mda"]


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


def drop_duplicate_insurance_goal(doc):
    """The master template's goals list opens with "Insurance goals: {{InsuranceGoal}}", and
    the insurance scenario's "b" block (scenarios 1-4, 7) repeats the same pair after
    "Superannuation goals". With both, the client's insurance goal printed twice: a long
    red flagged block before the super goal and again after it (paraplanner, 2026-11-10).
    When the scenario carries its own copy, drop the master's (the first). Scenarios 5/6
    have no insurance goal in their "b" block, so the master's copy is kept for them.
    Must run after insert_scenario_content and before placeholders are filled.
    Returns the number of paragraphs removed."""
    body = doc.element.body
    paras = [el for el in body if el.tag == qn("w:p")]
    goal_idx = [i for i, el in enumerate(paras) if _get_para_text(el).strip() == "{{InsuranceGoal}}"]
    if len(goal_idx) < 2:
        return 0
    first = goal_idx[0]
    drop = [paras[first]]
    if first > 0 and _get_para_text(paras[first - 1]).strip().rstrip(":").strip().lower() == "insurance goals":
        drop.insert(0, paras[first - 1])
    for el in drop:
        el.getparent().remove(el)
    return len(drop)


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


def _norm_heading(s):
    """Normalise a heading / TOC-entry title for matching: drop the trailing page number and
    dot-leaders, collapse whitespace, lowercase."""
    s = re.sub(r'[\s\.…\t\d]+$', '', s or '')   # trailing dot-leaders + page number
    return re.sub(r'\s+', ' ', s).strip().lower()


def prune_orphan_toc_entries(doc):
    """After conditional deletions, remove cached TOC lines whose heading no longer exists in the
    body (e.g. the MDA or salary-sacrifice sections dropped for a non-MDA / no-salsac client).
    Keeps the on-page contents list — and the cached text an LLM reader sees — consistent with the
    surviving sections, for EVERY conditional at once. Field-structure paragraphs (the TOC field's
    begin/separate/end) are never touched."""
    from docx.oxml.ns import qn as _qn
    heads = set()
    for p in doc.paragraphs:
        st = (p.style.name if p.style and p.style.name else "")
        if st.lower().startswith("heading"):
            n = _norm_heading("".join(x.text or "" for x in p._p.iter(_qn('w:t'))))
            if n:
                heads.add(n)
    if not heads:
        return 0

    # Protect ONLY the two paragraphs that carry the outer TOC field's begin/end fldChar. Every
    # TOC entry also holds its own PAGEREF/HYPERLINK field, so we cannot skip on "has a field" —
    # that would protect every line. Walk fldChars in document order, tracking nesting depth, and
    # capture the depth-0 begin whose instruction is the TOC (plus its matching end).
    protected = set()
    depth = 0
    outer_begin_el = None
    fld_order = []
    for fc in doc.element.body.iter(_qn('w:fldChar')):
        fld_order.append(fc)
    # instrText lookup: map a begin fldChar to whether its field instruction contains "TOC"
    for i, fc in enumerate(fld_order):
        typ = fc.get(_qn('w:fldCharType'))
        if typ == "begin":
            if depth == 0:
                outer_begin_el = fc
            depth += 1
        elif typ == "end":
            depth -= 1
            if depth == 0 and outer_begin_el is not None:
                # is this the TOC field? check the run-level instrText near the begin
                run = outer_begin_el.getparent()
                para = run.getparent() if run is not None else None
                instr = ""
                if para is not None:
                    instr = "".join(t.text or "" for t in para.iter(_qn('w:instrText')))
                if "TOC" in instr:
                    for el in (outer_begin_el, fc):
                        pp = el
                        while pp is not None and pp.tag != _qn('w:p'):
                            pp = pp.getparent()
                        if pp is not None:
                            protected.add(id(pp))
                outer_begin_el = None

    removed = 0
    for p in list(doc.paragraphs):
        st = (p.style.name if p.style and p.style.name else "")
        if not st.lower().startswith("toc"):
            continue
        pel = p._p
        if id(pel) in protected:
            continue   # carries the TOC field begin/end — removing it would break the field
        n = _norm_heading("".join(x.text or "" for x in pel.iter(_qn('w:t'))))
        if n and n not in heads:
            pel.getparent().remove(pel)
            removed += 1
    return removed


_RESOLVED_INSTRUCTION_TEXTS = {
    r.get("instruction_text") for r in CONDITIONAL_RULES if r.get("instruction_text")
}


def strip_internal_instruction_notes(doc):
    """Remove internal paraplanner-only instruction notes that must NEVER reach the client as
    body text — e.g. the "[Instructions for use – tailor this Client MDA Agreement …]" note in
    the MDA appendix (bracket-style notes: always stripped, matched on the leading marker so
    it's robust to wording). A "⚑ ADVISER:" note is different: it's a build-time reminder for
    whoever maintains the template, telling THEM which of two branches to keep by hand — safe
    to silently strip ONLY once a real {{DeleteIf...}}/{{End...}} conditional has made it
    genuinely redundant (see CONDITIONAL_RULES' instruction_text). Until a conditional exists
    for a given note (see TEMPLATE_TODO.md), stripping it would silently hide the fact that a
    decision still needs to be made by hand — instead it's rewritten in place as a visible
    orange adviser-flag paragraph, so the paraplanner sees it in the draft rather than it
    vanishing into body text or disappearing entirely.

    Returns (removed_count, flagged_count)."""
    from docx.oxml.ns import qn as _qn
    removed = 0
    flagged = 0
    _bracket_marks = ("[instructions for use", "[template note", "[internal use", "[do not send")
    for p in list(doc.paragraphs):
        t = "".join(x.text or "" for x in p._p.iter(_qn('w:t'))).strip()
        t_lower = t.lower()
        if any(t_lower.startswith(m) for m in _bracket_marks):
            p._p.getparent().remove(p._p)
            removed += 1
            continue
        if t_lower.startswith("⚑ adviser:"):
            note_body = t_lower[len("⚑ adviser:"):].strip()
            if note_body in _RESOLVED_INSTRUCTION_TEXTS:
                p._p.getparent().remove(p._p)
                removed += 1
            else:
                flag_el = build_review_note_paragraph(
                    f"⚑ Brightly Flag (template gap — see TEMPLATE_TODO.md): {t[len('⚑ ADVISER:'):].strip()}")
                p._p.addprevious(flag_el)
                p._p.getparent().remove(p._p)
                flagged += 1
    return removed, flagged


def mark_toc_dirty(doc):
    """Flag the document's fields dirty so Word refreshes the TOC page numbers on open (the pruned
    contents list keeps correct titles; page numbers still need Word to recompute)."""
    from docx.oxml.ns import qn as _qn
    marked = 0
    for fld in doc.element.body.iter(_qn('w:fldChar')):
        if fld.get(_qn('w:fldCharType')) == 'begin':
            fld.set(_qn('w:dirty'), 'true')
            marked += 1
    return marked


def renumber_appendices(doc):
    """Renumber the BODY 'Appendix N' headings 1..k after conditional deletions, so a
    removed appendix (the MDA appendix for a non-MDA Lite client) leaves no gap, and move the
    body text's references with them ("The assumptions ... are stated in Appendix 5" pointed at
    the wrong appendix in every Pearl Lite SOA until 2 Dec 2026). Only the body is touched
    (skips everything before 'Executive Summary', i.e. the table of contents, which is a field
    that regenerates from the headings on refresh). Run-preserving: only the digits change."""
    import appendix_numbers as _an
    in_body, counter, mapping, heads, paras = False, 0, {}, [], []
    for p in doc.element.body.iter(qn('w:p')):
        full = _an.ptext(p)
        if not in_body:
            if full.strip() == "Executive Summary":
                in_body = True
            continue
        old = _an.heading_number(p)
        if old is None:
            paras.append(p)
            continue
        counter += 1
        mapping.setdefault(old, counter)
        heads.append((p, counter))
    for p, n in heads:
        _an.set_heading_number(p, n)
    for p in paras:
        _an.rewrite_refs(p, mapping)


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


# Friendly adviser prompts for known data markers that can legitimately be unresolved at the
# end of a run (the client's inscalc / fact-find didn't carry the figure). Anything not listed
# gets a generic "[adviser to complete: <name>]". These all render RED for QA.
_MARKER_PROMPTS = {
    "SalarySacrificeAmount":            "[adviser to insert the recommended salary-sacrifice amount]",
    "SalarySacrificeFrequency":         "[adviser to confirm the frequency]",
    "SalarySacrificeFreq":              "[adviser to confirm the frequency]",
    "AnnualisedSalarySacrificeAmount":  "[adviser to insert the annualised salary-sacrifice amount]",
    "NetTaxSavings":                    "[adviser to insert the estimated net tax saving]",
    "Tbl_SalarySacrifice":              "[adviser to insert the salary-sacrifice contributions table]",
    "NeedsAnalysisLifeInsurance":       "[adviser to confirm the assessed Life cover]",
    "NeedsAnalysisTPD":                 "[adviser to confirm the assessed TPD cover]",
    "NeedsAnalysisTrauma":              "[adviser to confirm the assessed Trauma cover]",
    "NeedsAnalysisIncomeProtection":    "[adviser to confirm the assessed Income Protection benefit]",
    "ModelPDSTable":                    "[adviser to insert the PDS table for the recommended investments]",
    "ModelTMDTable":                    "[adviser to insert the TMD table for the recommended investments]",
    # Template-side typo (missing the second 'r'); matched on the template's actual text,
    # not "corrected" — editing the live Master_SOA_Template.docx to fix a spelling is a
    # separate, deliberate content change, not something to do silently as a side effect
    # of wiring up a resolver.
    "CurrentUnderwrittenInsuer":        "[adviser to confirm the client's current underwritten insurer]",
    "ConcessionalTotal":                "[adviser to insert the client's total concessional contributions for this year]",
    "ConcessionalCapPosition":          "[adviser to confirm whether this is within the cap and, if not, how the excess will be managed]",
}

# Structural markers (conditional/scenario/row splice tags) that should have been consumed by
# earlier passes. If any survive they are LEFTOVER PLUMBING, not data — strip them silently
# rather than turning them into an adviser prompt.
_STRUCTURAL_MARKER_RE = re.compile(r'\{\{(?:End)?(?:DeleteIf|RowDeleteIf|Scenario)\w*\}\}')


# Bracket-style placeholder resolvers (2026-09-01) — the second placeholder class,
# alongside {{code}}: prose brackets the template author left for someone to fill in by
# hand, e.g. "[Monthly/ Quarterly/Six Monthly/Annually] upon renewal" (premium frequency)
# or "[adviser to insert ...]" prompts. Each entry is (matcher, resolver): matcher tests
# the bracket's INNER text (regex, case-insensitive); resolver(data) returns the resolved
# string, or None to fall through to "[FLAG: ...]". Add new entries here as their exact
# deciding input becomes known — see TEMPLATE_TODO.md for candidates not yet resolvable.
def _premium_frequency_from_funding(data):
    """Annually for a rollover-funded policy, else None (fall through to FLAG).
    2026-09-02 (Workstream 6i, item 4): the cover-summary/certificate reader
    doesn't always yield a funding method (a PDF Certificate of Currency has no
    structured "Funding" field at all) — fall back to the KYC's own insurance
    narrative, which often states this in prose ("funded via rollover from your
    Mercer super"), before giving up and flagging."""
    data = data or {}
    if any("rollover" in (fm or "").lower()
           for fm in data.get("_policy_funding_methods", [])):
        return "Annually"
    if "rollover" in (data.get("_kyc_insurance_narrative") or "").lower():
        return "Annually"
    return None


BRACKET_RESOLVERS = [
    (re.compile(r'^Monthly/\s*Quarterly/\s*Six Monthly/\s*Annually$', re.I),
     _premium_frequency_from_funding),
]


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


# 2026-09-16: the objectives-list item ("Review your current super situation and
# provide a strategy and plan to achieve {{SuperObjectiveClause}}.") used to be static
# template text ("...the superannuation goal outlined above.") with NO placeholder at
# all -- so there was no way for the skill to reflect the client's actual stated goal
# there. Brightly had been hand-editing this one sentence directly in the generated
# .docx to splice the goal in, inconsistently (sometimes done, sometimes not, never
# flagged for review since it bypassed every normal code path). This gives it a real
# placeholder instead.
def _build_super_objective_clause(raw_goal_text):
    """Build the objectives-list clause referencing the client's stated super goal.

    Returns (clause_text, is_specific). is_specific is True only when real,
    client-specific wording was substituted -- the caller uses it to decide whether
    to flag the sentence for paraplanner review. Falls back to the original,
    generic wording (is_specific=False, never flagged) when there's no short,
    usable goal text: blank, an unresolved {{code}}, or text that already looks
    like unedited KYC narrative (reuses _sanitize_goal_text's own heuristic --
    never splice unsanitised narrative into this short sentence)."""
    fallback = "the superannuation goal outlined above"
    clause = _short_goal_text(raw_goal_text)
    if clause is None:
        return fallback, False
    return f"the superannuation objective of {clause}", True


def _short_goal_text(raw_goal_text):
    """The goal as a short in-sentence phrase (first letter lowered, trailing full stop
    dropped), or None when it isn't fit to splice into a sentence: blank, an unresolved
    {{code}}, already carrying a ⚑ review flag, or reading like unedited KYC narrative
    (_sanitize_goal_text's heuristic: "you said/mentioned…", a quote, or > 40 words)."""
    text = (raw_goal_text or "").strip()
    if not text or text.startswith("⚑") or "{{" in text:
        return None
    if _GOAL_NARRATIVE_RE.search(text) or _GOAL_QUOTE_RE.search(text) or len(text.split()) > 40:
        return None
    clause = text[0].lower() + text[1:] if len(text) > 1 else text.lower()
    return clause.rstrip(". ")


# Recommendation sentences that quote a goal inline ("…as it best supports your goal of
# {{InsuranceGoal}}.") used to receive the WHOLE goal — often several paragraphs of KYC
# narrative plus a red "⚑ Brightly Review" flag — mid-sentence (paraplanner, 2026-11-10).
# They now take a short clause: "your goal of <goal>" when the goal is short and
# client-ready, else a neutral pointer back to the goals list. The standalone goal
# paragraphs still carry the full {{…Goal}} text.
INLINE_GOAL_CLAUSES = {
    # clause code                     goal_overrides key   fallback
    "{{InsuranceGoalClause}}":       ("insurance",        "your insurance goals outlined above"),
    "{{SuperGoalClause}}":           ("super",            "your superannuation goals outlined above"),
    "{{SalarySacrificeGoalClause}}": ("salary_sacrifice", "your contribution goals outlined above"),
}


def build_inline_goal_clause(raw_goal_text, fallback):
    """'your goal of <short goal>' for an inline recommendation sentence, else `fallback`."""
    clause = _short_goal_text(raw_goal_text)
    return f"your goal of {clause}" if clause else fallback


def _flag_super_objective_clause(doc, clause_text, is_specific):
    """Yellow-highlight the objectives-list sentence and insert a Brightly Review
    note immediately before it, but ONLY when it was populated with the client's
    actual stated goal (is_specific) rather than the generic fallback wording --
    giving the paraplanner an explicit, visible prompt to check/edit/accept it,
    matching the same highlight+note convention used elsewhere (apply_ai_suggestions).
    No-op (and never raises) if the clause can't be found or isn't specific."""
    if not is_specific or not clause_text:
        return False
    try:
        from docx.enum.text import WD_COLOR_INDEX
        for para in doc.paragraphs:
            if clause_text in para.text:
                for run in para.runs:
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                review_el = build_review_note_paragraph(
                    "⚑ Brightly Review: this objective was auto-populated from the "
                    "client's stated super goal — confirm it reads naturally and "
                    "reflects their intent, then accept or edit before this SOA "
                    "goes out.")
                para._element.addprevious(review_el)
                return True
    except Exception as e:
        print(f"[super-objective-flag] skipped: {e}")
    return False


def _resolve_bracket(inner, data):
    for matcher, resolver in BRACKET_RESOLVERS:
        if matcher.match(inner):
            return resolver(data)
    return None


def _redflag_paragraph(paragraph, log, data=None):
    """Final pass for ONE paragraph. Genuine structural leftovers (conditional / scenario / row
    splice tags that earlier passes should have consumed) are STRIPPED — they're processing
    artefacts, never adviser-fill fields. Any remaining {{data code}} is logged (process_
    paragraph_text should already have resolved or [FLAG:]-marked every one of these earlier
    in the pipeline; finding one here is a safety-net catch, not the primary mechanism).
    Bracket-style placeholders ("[Monthly/ Quarterly/...]", "[adviser to insert ...]") are
    resolved via BRACKET_RESOLVERS where the input is known, else replaced with a red
    "[FLAG: ...]" marker — treated exactly like an unresolved {{code}}, never left as an
    ambiguous, unstyled bracket for someone to notice and fill in by hand."""
    full = get_full_text(paragraph)
    if "{{" not in full and "[" not in full:
        return

    # 1) strip leftover structural plumbing (conditional / scenario / row tags)
    for code in _STRUCTURAL_MARKER_RE.findall(full):
        consolidate_runs_for_code(paragraph, code)
        for run in paragraph.runs:
            if code in run.text:
                replace_code_in_run(run, code, "", use_red=False)
                break
        log.setdefault("stripped", set()).add(code)

    # 2) any remaining {{data code}} — safety-net log only (see docstring).
    full = get_full_text(paragraph)
    for code in re.findall(r'\{\{[^{}]+\}\}', full):
        log.setdefault("unresolved", set()).add(code.strip("{}").strip())

    # 3) bracket-style placeholders — resolve where possible, else [FLAG: ...].
    full = get_full_text(paragraph)
    for m in re.finditer(r'\[[^\[\]]{4,}\]', full):
        bracket = m.group()
        inner = bracket[1:-1].strip()
        if inner.upper().startswith("FLAG:"):
            continue  # our own marker from a previous pass
        if inner.lower().startswith("adviser to ") or inner.lower().startswith("adviser:"):
            continue  # our own established convention for a deliberate, resolved (if
                      # generic) prompt — e.g. "[adviser to insert nominated beneficiary]",
                      # a _MARKER_PROMPTS entry, or a safety-net string baked directly into
                      # a data[...] assignment. Already red, already specific — not a raw,
                      # un-processed template-author placeholder. Genuinely raw ones use a
                      # different shape (an option list, or "[ADVISER — ...]" with a dash),
                      # which this check does NOT exempt.
        if not (re.search(r'adviser', inner, re.I) or "insert" in inner.lower() or "/" in inner):
            continue
        resolved = _resolve_bracket(inner, data)
        if resolved is not None:
            value = resolved
            log.setdefault("bracket_resolved", set()).add(bracket)
        else:
            value = f"[FLAG: {inner[:60]}]"
            log.setdefault("bracket_flagged", set()).add(bracket)
        consolidate_runs_for_code(paragraph, bracket)
        for run in paragraph.runs:
            if bracket in run.text:
                use_red = _run_color_hex(run) != 'FFFFFF'
                replace_code_in_run(run, bracket, value, use_red=use_red)
                break


def redflag_unresolved_markers(doc, data=None):
    """Walk the whole document (body, tables, headers/footers) and neutralise every unresolved
    marker via _redflag_paragraph. Returns a log dict; caller prints a summary. `data` (the
    same dict process_paragraph_text used) feeds BRACKET_RESOLVERS."""
    log = {}
    for paragraph in doc.paragraphs:
        _redflag_paragraph(paragraph, log, data=data)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _redflag_paragraph(paragraph, log, data=data)
                for nt in cell.tables:
                    for r2 in nt.rows:
                        for c2 in r2.cells:
                            for p2 in c2.paragraphs:
                                _redflag_paragraph(p2, log, data=data)
    for section in doc.sections:
        for hdr in [section.header, section.footer,
                    section.even_page_header, section.even_page_footer,
                    section.first_page_header, section.first_page_footer]:
            if hdr:
                for paragraph in hdr.paragraphs:
                    _redflag_paragraph(paragraph, log, data=data)
    return log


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


# Default commission structure — Brightday standard. Override per-run via config keys
# "commission_upfront_rate" / "commission_ongoing_rate" / "commission_licensee_split"
# (see _run_generate), which land in data["_commission_rates"].
DEFAULT_COMMISSION_RATES = {
    # PLACEHOLDER (2026-09-01): 66% upfront / 22% ongoing is the figure this file has used
    # since before this workstream — it has NOT been confirmed against the current Banyan
    # Securities (AFSL 484139) licensee agreement. Override per-run via config
    # (commission_upfront_rate/commission_ongoing_rate/commission_licensee_split) until
    # Banyan confirms the correct rate; do not treat this default as authoritative.
    "upfront_rate": 0.66,     # of premium
    "ongoing_rate": 0.22,     # of premium
    "licensee_split": 0.10,   # of the upfront/ongoing commission; Brightday keeps the rest
}


def fill_insurance_commissions(doc, rates=None):
    """Fill the blank $ amounts in the 'Insurance Fees – Fee from Product' commission tables:
    commission = rate x premium, then split licensee/Brightday. `rates` (dict with
    upfront_rate/ongoing_rate/licensee_split) comes from config via data["_commission_rates"];
    defaults to DEFAULT_COMMISSION_RATES (the Brightday standard) when not given. The premium
    itself is whatever the quote parser (read_omnilife_quote) already populated the row's
    Premium cell with — this function only computes the commission split from it, never the
    premium. A cell reads e.g. '$0.0 p.a. (66%)', '$ p.a. (10%)', or (the "On-Going Commission"
    columns — a template inconsistency, no leading "$" at all) '0.0 p.a. (22%)'; we set the
    leading amount (adding a "$" if one isn't already there), matching the percentage already
    printed in the template (not recomputing the split from `rates` unless the printed
    percentage is exactly the upfront/ongoing rate or 10/90 — a template change to the split
    percentages needs a template edit, not just a config change)."""
    import re as _re
    rates = rates or DEFAULT_COMMISSION_RATES
    upfront_rate   = rates.get("upfront_rate",   DEFAULT_COMMISSION_RATES["upfront_rate"])
    ongoing_rate   = rates.get("ongoing_rate",   DEFAULT_COMMISSION_RATES["ongoing_rate"])
    licensee_split = rates.get("licensee_split", DEFAULT_COMMISSION_RATES["licensee_split"])
    upfront_pct = round(upfront_rate * 100)
    ongoing_pct = round(ongoing_rate * 100)
    licensee_pct = round(licensee_split * 100)
    brightday_pct = 100 - licensee_pct

    def _num(s):
        return _parse_money(s)["value"]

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
        upfront_total = upfront_rate * prem
        ongoing_total = ongoing_rate * prem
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
                # ("0.0 p.a. (22%)") never carried a leading "$" at all (unlike the
                # "Upfront Commission" cells, "$0.0 p.a. (66%)") — the old guard required
                # a literal "$" to consider a cell fillable, so every ongoing-commission
                # figure silently stayed "0.0" forever regardless of premium, on every
                # client. The "(NN%)" match plus the upfront/ongoing column
                # classification is already specific enough; don't also require "$".
                base = upfront_total if col_kind[ci] == "upfront" else ongoing_total
                pct = int(mpct.group(1))
                if pct in (upfront_pct, ongoing_pct):
                    amt = base
                elif pct in (licensee_pct, brightday_pct):
                    amt = base * pct / 100.0
                else:
                    continue
                # Anchored at the start, "$" optional, so this replaces the leading
                # amount whether or not the placeholder had a "$" to begin with —
                # the output always gets one.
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


# "Other Superannuation Strategies Considered" names an example of ANOTHER industry fund. The template
# says "(e.g., Aware Super)", which is the client's own fund when they are with Aware (found on a real
# client, 2026-11-17). Swap in the first example that isn't one of the client's current funds.
ALT_FUND_EXAMPLE = "(e.g., Aware Super)"
ALT_FUND_CHOICES = ("Aware Super", "AustralianSuper", "HESTA", "UniSuper")


def _fund_key(name):
    return re.sub(r"[^a-z]", "", str(name or "").lower().replace("super", ""))


def alternative_fund_example(current_funds):
    """The example fund for the 'another industry fund' alternative: the first of ALT_FUND_CHOICES the
    client does not already hold. `current_funds` is the {{CurrentSuperFunds}} text or a list of names."""
    names = current_funds if isinstance(current_funds, (list, tuple)) else [current_funds]
    held = " ".join(_fund_key(n) for n in names if n)
    for choice in ALT_FUND_CHOICES:
        if _fund_key(choice) and _fund_key(choice) not in held:
            return choice
    return ALT_FUND_CHOICES[-1]


def pearl_lite_model_key(model):
    """The Pearl Lite wording key for a model name ('High Growth – high conviction' -> 'High Conviction'), or ''."""
    m = (model or "").lower()
    if "conviction" in m:
        return "High Conviction"
    if "high growth" in m:
        return "High Growth"
    if "growth" in m:
        return "Growth"
    if "balanced" in m or "moderate" in m:
        return "Balanced"
    return ""


def expand_pearl_lite_alternative(doc, model):
    """Pearl Lite SOAs (block kept by DeleteIfMDA): fill the 'Investing in a <model> MDA Model Portfolio' alternative
    from shared/advice_blocks.json (pearl_lite.mda_alternative, the finalised Pearl Lite v2.3 wording).
    The first sentence gets a red prompt to personalise it. Unknown model -> a red adviser prompt, never a guess.
    Runs before the find-and-replace pass, so {{RecommendedProduct}} in the wording is filled as usual."""
    words = _advice_blocks().get("pearl_lite", {})
    entry = words.get("mda_alternative", {}).get(pearl_lite_model_key(model))
    for cell_p in list(doc.element.body.iter(qn("w:p"))):
        t = "".join(x.text or "" for x in cell_p.iter(qn("w:t"))).strip()
        if t == "{{LiteMDAAlternativeTitle}}":
            r = cell_p.findall(qn("w:r"))
            r[0].find(qn("w:t")).text = entry["title"] if entry else "Investing in an MDA Model Portfolio"
        if t != "{{LiteMDAAlternativeBody}}":
            continue
        paras = entry["paragraphs"] if entry else []
        prompt = words.get("personalise_prompt", "[ADVISER: personalise this sentence to the client]")
        if not paras:
            paras = ["[ADVISER: the Pearl Lite model could not be matched; add the MDA model portfolio alternative "
                     "from the finalised Pearl Lite template]"]
        prev = cell_p
        for k, text in enumerate(paras):
            np_ = copy.deepcopy(cell_p)
            from docx.text.paragraph import Paragraph as _P
            para = _P(np_, None)
            runs = np_.findall(qn("w:r"))
            runs[0].find(qn("w:t")).text = text
            for extra in runs[1:]:
                np_.remove(extra)
            if k == 0 and entry:
                rr = para.add_run(" " + prompt)
                rr.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
            prev.addnext(np_)
            prev = np_
        cell_p.getparent().remove(cell_p)


def swap_alternative_fund_example(doc, current_funds):
    """Replace the template's example fund when it is one the client already holds. Returns the
    number of places changed (0 when the template example is already a different fund)."""
    choice = alternative_fund_example(current_funds)
    if f"(e.g., {choice})" == ALT_FUND_EXAMPLE:
        return 0
    n = 0
    paras = list(doc.paragraphs) + [p for t in doc.tables for r in t.rows for c in r.cells for p in c.paragraphs]
    for p in paras:
        if ALT_FUND_EXAMPLE not in p.text:
            continue
        run = next((r for r in p.runs if "Aware Super" in r.text), None)
        if run is not None:
            run.text = run.text.replace("Aware Super", choice)
        else:                                   # example split across runs: keep the first run's format
            full = p.text.replace(ALT_FUND_EXAMPLE, f"(e.g., {choice})")
            for r in p.runs[1:]:
                r._r.getparent().remove(r._r)
            p.runs[0].text = full
        n += 1
    return n


def process_soa(template_bytes, data, conditionals, scenario_library=None, scenario_num=""):
    import gc
    buf = io.BytesIO(template_bytes)
    doc = Document(buf)
    del template_bytes, buf
    gc.collect()

    runtime_unmapped = UNMAPPED_CODES - {k for k, v in data.items() if v}
    missing_codes = set()  # codes with no resolver at all — see the code-registry test

    # Step 1: Splice scenario content first so every DeleteIf* marker injected
    # by scenario sub-blocks (Insurance Fees tables, trauma blocks, etc.) is
    # present in the document before the deletion pass runs.
    if scenario_num:
        insert_scenario_content(doc, scenario_library, scenario_num)
        drop_duplicate_insurance_goal(doc)

    # Step 1a: Splice in Word tables for marker codes.
    # Runs AFTER scenario insertion and BEFORE find-and-replace so marker text
    # is never touched as a string substitution.
    insert_inflation_growth_table(
        doc,
        data.get("_inflation_balance"),
        data.get("_inflation_years"),
    )
    insert_current_super_table(doc, data.get("_funds_data") or [])
    swap_alternative_fund_example(doc, data.get("{{CurrentSuperFunds}}", ""))
    expand_pearl_lite_alternative(doc, data.get("_model", ""))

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
                data.get("_inflation_balance"), data.get("_rollover_type", ""),
                fund_label=(data.get("{{CurrentSuperFunds}}") or "Your current fund"))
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

    # Safety net: if the fee tables couldn't be built, never leave the raw splice markers in
    # the client document — replace them with a red adviser prompt instead.
    for _m in ("{{PlatformFeeTable}}", "{{PlatformProductTable}}"):
        for _p in list(doc.element.body):
            if _p.tag.split('}')[-1] == 'p' and _m in _get_para_text(_p):
                for _t in _p.iter(qn('w:t')):
                    if _t.text and _m in _t.text:
                        _t.text = _t.text.replace(_m, f"[FLAG: {_m.strip('{}')}]")
                        _rpr = _t.getparent().find(qn('w:rPr')) or OxmlElement('w:rPr')
                        if _rpr.find(qn('w:color')) is None:
                            _c = OxmlElement('w:color'); _c.set(qn('w:val'), 'FF0000'); _rpr.append(_c)
                            if _rpr.getparent() is None:
                                _t.getparent().insert(0, _rpr)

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

    # Step 1b(i-b): insert the generated, dynamic platform-cost vs total-cost sentence
    # right after whichever DASH-cost boilerplate note survived the deletion pass above —
    # must run AFTER apply_conditional_deletions, since it anchors on the SURVIVING note's
    # text (only one of the two boilerplate notes exists in the document at this point).
    if _fee_int is not None:
        try:
            _fee_int.insert_platform_cost_sentence(
                doc, data.get("_fee_current_total"), data.get("_fee_recommended_total"))
        except Exception as e:
            print(f"[fee-cost-sentence] skipped: {e}")

    # Step 1b(ii): table-ROW conditionals ({{RowDeleteIf<Key>}} inside a cell).
    apply_row_conditional_deletions(doc, conditionals)
    # Step 1b(iii): renumber recommendations across the surviving set (single-source #2).
    renumber_recommendations(doc)
    # Step 1b(iv): renumber body appendix headings so a removed MDA appendix leaves no gap.
    renumber_appendices(doc)
    # Step 1b(iv-b): prune cached TOC lines for sections that were conditionally deleted (MDA,
    # salary-sacrifice, trauma, …) so the contents list matches the body, then flag the TOC dirty
    # for a page-number refresh on open.
    try:
        _nin_removed, _nin_flagged = strip_internal_instruction_notes(doc)
        if _nin_removed:
            print(f"Removed {_nin_removed} internal instruction note(s) not for the client")
        if _nin_flagged:
            print(f"Rendered {_nin_flagged} unresolved '⚑ ADVISER:' template note(s) as "
                  f"orange adviser flags — see TEMPLATE_TODO.md")
    except Exception as e:
        print(f"[internal-notes] skipped: {e}")
    # NB: we deliberately do NOT dirty the TOC field to force a page-number refresh — that makes
    # Word repaginate & re-render images on open, which breaks the headless COM conversion path
    # (and can prompt the paraplanner). Pruning already removes orphan titles; the paraplanner's
    # normal F9 / print refreshes page numbers.
    try:
        _npr = prune_orphan_toc_entries(doc)
        if _npr:
            print(f"Pruned {_npr} orphaned table-of-contents entr{'y' if _npr==1 else 'ies'}")
    except Exception as e:
        print(f"[toc-prune] skipped: {e}")
    # Step 1b(v): filter the PDS/TMD insurer appendix tables to the recommended insurer only.
    _rec_ins = data.get("{{RecommendedInsurer}}", "")
    if _rec_ins:
        _n = filter_insurer_pdstmd(doc, _rec_ins)
        if _n:
            print(f"Filtered insurer PDS/TMD appendix to '{_rec_ins}' ({_n} other rows removed)")

    for paragraph in doc.paragraphs:
        process_paragraph_text(paragraph, data, runtime_unmapped, missing=missing_codes)

    for table in doc.tables:
        process_table(table, data, runtime_unmapped, missing=missing_codes)

    for section in doc.sections:
        for hdr in [section.header, section.footer,
                    section.even_page_header, section.even_page_footer,
                    section.first_page_header, section.first_page_footer]:
            if hdr:
                for paragraph in hdr.paragraphs:
                    process_paragraph_text(paragraph, data, runtime_unmapped, missing=missing_codes)
                for table in hdr.tables:
                    process_table(table, data, runtime_unmapped, missing=missing_codes)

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

    # Fill the blank commission $ amounts in the insurance fee tables: rate x premium, then
    # licensee split. Rate/split come from config (data["_commission_rates"]), defaulting to
    # the Brightday standard (66%/22% of premium, 10%/90% Licensee/Brightday split) — see
    # DEFAULT_COMMISSION_RATES. Premium itself is whatever the quote parser already put in the
    # row. Runs after replacement so the premium is populated.
    try:
        _nfilled = fill_insurance_commissions(doc, data.get("_commission_rates"))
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

    # Final pass: strip leftover structural plumbing; resolve or [FLAG:] any bracket-style
    # placeholder; log any {{code}} that somehow survived this far (safety net — process_
    # paragraph_text should already have handled every one of these).
    try:
        _rf = redflag_unresolved_markers(doc, data=data)
        if _rf.get("unresolved"):
            print("⚑ {{code}} survived to the final pass (should not normally happen): "
                  + ", ".join("{{" + c + "}}" for c in sorted(_rf["unresolved"])))
        if _rf.get("bracket_resolved"):
            print("Resolved bracket placeholder(s): "
                  + ", ".join(sorted(_rf["bracket_resolved"])))
        if _rf.get("bracket_flagged"):
            print("⚑ Bracket placeholder(s) flagged (no resolver — see TEMPLATE_TODO.md): "
                  + ", ".join(sorted(_rf["bracket_flagged"])))
        if _rf.get("stripped"):
            print("Stripped leftover structural markers: "
                  + ", ".join(sorted(_rf["stripped"])))
    except Exception as e:
        print(f"[redflag-markers] skipped: {e}")

    # A partial rollover keeps $10,000 in the old fund for its insurance, so the SOA must
    # say where SG (and salary sacrifice) go: by default they keep going to that retained
    # fund. A 2026-11-04 SOA went out without that paragraph because it was built from an
    # outdated template, so check the finished document, not just the template.
    if conditionals.get("DeleteIfPartialRollover"):
        _body = "\n".join(p.text for p in doc.paragraphs)
        if "Contributions and your retained" not in _body:
            print("⚑ Partial rollover, but the SOA has no 'Contributions and your retained "
                  "account' paragraph (where SG goes, to keep the existing insurance). The "
                  "template or skill copy is out of date: update it, or add the paragraph "
                  "before this SOA goes out.")

    try:
        if _flag_super_objective_clause(
                doc, data.get("{{SuperObjectiveClause}}", ""),
                data.get("_super_objective_specific", False)):
            print("Flagged the super-goal objective clause for paraplanner review")
    except Exception as e:
        print(f"[super-objective-flag] skipped: {e}")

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
            return io.BytesIO(_strip_comments.strip_comments(out.getvalue())), missing_codes
        except Exception as e:
            print(f"[strip-comments] skipped: {e}")
    return out, missing_codes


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

    YELLOW      = WD_COLOR_INDEX.YELLOW

    doc         = Document(io.BytesIO(docx_bytes))
    paras       = doc.paragraphs
    annotated   = set()   # paragraph indices already annotated (avoid duplicates)
    applied     = 0

    for suggestion in suggestions:
        search_text = normalize_match_text((suggestion.get("search_text") or "").strip().lower())
        reason      = (suggestion.get("reason")      or "").strip()
        if not search_text or not reason:
            continue

        # Find first matching paragraph not already annotated. Match on normalised text —
        # Word's autocorrect routinely turns straight quotes into curly ones and inserts
        # non-breaking spaces in real template prose, which would otherwise silently
        # break a plain substring check typed with straight ASCII quotes/spaces.
        match_idx = None
        for i, para in enumerate(paras):
            if search_text in normalize_match_text(para.text.lower()) and i not in annotated:
                match_idx = i
                break
        if match_idx is None:
            continue

        annotated.add(match_idx)
        para = paras[match_idx]

        # ── 1. Yellow-highlight every run in the flagged paragraph ──────────
        for run in para.runs:
            run.font.highlight_color = YELLOW

        # ── 2. Insert the review-note paragraph immediately before it ────────
        review_el = build_review_note_paragraph(f"⚑ Brightly Review: {reason}")
        para._element.addprevious(review_el)
        applied += 1

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf, applied


def build_review_note_paragraph(text, hex_color=REVIEW_HEX):
    """Build a standalone <w:p> styled as an adviser-facing review note: bold italic
    8pt Arial in dark orange (C05000 by default), tight spacing above. Shared by
    apply_ai_review_suggestions (AI review findings) and apply_preflight_flags (WS3
    preflight flags — liquid savings conflicts, dependant mismatches, etc)."""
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
    col = OxmlElement('w:color'); col.set(qn('w:val'), hex_color); rPr.append(col)
    fnt = OxmlElement('w:rFonts')
    fnt.set(qn('w:ascii'), 'Calibri'); fnt.set(qn('w:hAnsi'), 'Calibri')
    rPr.append(fnt)
    r_el.append(rPr)

    t_el = OxmlElement('w:t')
    t_el.text = text
    t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    r_el.append(t_el)
    review_el.append(r_el)
    return review_el


# Maps a WS3 preflight flag id to a verbatim phrase (case-insensitive substring match)
# used to locate the relevant SOA paragraph to annotate. Extend this alongside any new
# flag id emitted by newsoatool.preflight_client().
FLAG_LOCATION_ANCHORS = {
    "liquid_savings_conflict":              "liquid assets, superannuation available to dependants",
    "dependant_count_mismatch":             "No. of Dependent Children:",
    "dependant_age_source_mismatch":        "No. of Dependent Children:",
    "debt_mismatch":                        "with a mortgage of approximately",
    "investment_property_debt_unverified":  "with a mortgage of approximately",
    "other_debts_override_bypass":          "with a mortgage of approximately",
    "quote_needs_mismatch_life":            "Your insurance is determined by a number of factors",
    "quote_needs_mismatch_tpd":             "Your insurance is determined by a number of factors",
    "quote_needs_mismatch_trauma":          "Your insurance is determined by a number of factors",
    "estate_beyond_scope":                  "A death benefit nomination is a written instruction",
}


def apply_preflight_flags(docx_bytes, flags, anchors=None):
    """Render WS3's report["flags"] (see newsoatool/entity_model.py's make_flag) as
    orange (C05000) adviser-flag paragraphs in the generated SOA, using each flag's
    id to pick where it belongs via FLAG_LOCATION_ANCHORS. A flag whose id has no
    known anchor, or whose anchor text isn't found in this particular document, is
    silently skipped here — it still exists in report["flags"] / data_issues for the
    paraplanner to see at preflight time, so nothing is lost, just not annotated
    in-place. Returns (io.BytesIO, int) — modified bytes and count applied."""
    anchors = FLAG_LOCATION_ANCHORS if anchors is None else anchors
    doc = Document(io.BytesIO(docx_bytes))

    def _all_paragraphs(container):
        # Anchors like "No. of Dependent Children:" live inside a table cell (the client
        # snapshot table), not a top-level body paragraph — doc.paragraphs alone misses
        # them entirely. Walk body paragraphs AND every table cell's paragraphs,
        # recursively through nested tables.
        for p in container.paragraphs:
            yield p
        for t in container.tables:
            for row in t.rows:
                for cell in row.cells:
                    yield from _all_paragraphs(cell)

    paras = list(_all_paragraphs(doc))
    annotated = set()
    applied = 0

    for flag in flags or []:
        anchor = anchors.get(flag.get("id"))
        if not anchor:
            continue
        anchor_l = normalize_match_text(anchor.lower())
        match_idx = None
        for i, para in enumerate(paras):
            if anchor_l in normalize_match_text(para.text.lower()) and i not in annotated:
                match_idx = i
                break
        if match_idx is None:
            continue
        annotated.add(match_idx)
        para = paras[match_idx]
        note_el = build_review_note_paragraph(f"⚑ Brightly Flag: {flag.get('message', '')}")
        para._element.addprevious(note_el)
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

    FLAG_FILL, FLAG_COLOR = "FFF2CC", "C05000"  # pale yellow fill, dark-orange text

    def flag_row(note):
        """A highlighted, full-width row surfacing a client-documented target note
        directly in the needs-analysis table -- otherwise a V11_DOCUMENTED_TARGET
        gate CONFIRM only ever reached the results JSON/changelog, never the SOA
        itself, so a paraplanner reading just the document (not the gate output)
        had no way to see that the figure above came with an unresolved
        discrepancy (found 2026-09-16 on Graham Milne: Strategy A returned $0 for
        both Life and TPD -- his existing super balance alone nets the DIME need
        to zero -- silently presented with no indication that he'd explicitly
        asked for cover matched to his mortgage and currently holds $200,000
        Life / $56,000 TPD that this would replace with nothing)."""
        if not note or not str(note).strip():
            return
        tr = E("tr")
        tr.append(cell(f"⚑ Brightly Review: {note}", "10204", bold=True,
                        color=FLAG_COLOR, fill=FLAG_FILL, span=2))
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
        if dime.get("d_debts") is not None:
            row("Debts (D)", money(dime["d_debts"]))
        if dime.get("i_income") is not None:
            row("Income replacement (I)", money(dime["i_income"]))
        if dime.get("m_mortgage") is not None:
            row("Mortgage (M)", money(dime["m_mortgage"]))
        if dime.get("e_expenses") is not None:
            row("Education / final expenses (E)", money(dime["e_expenses"]))
        if dime.get("less_existing"):
            row("Less: existing cover and assets available", f"({money(dime['less_existing'])})")
        _uplift = sa.get("life_linked_uplift_to_tpd") or 0
        if _uplift > 0:
            row("Assessed life insurance need", money(sa.get("life_assessed_need")))
            row("Plus: increase so Life matches the linked TPD cover", money(_uplift))
            row("Recommended life insurance cover", money(life_rec), bold=True, fill=GREY)
        else:
            row("Assessed life insurance cover", money(life_rec), bold=True, fill=GREY)
        life_c = life.get("strategy_c_self_insurance", {}) or {}
        if life_c.get("triggered") and life_c.get("cover_required") is not None:
            row("Strategy C — Self-Insurance Alternative", money(life_c["cover_required"]),
                bold=True, color="E6006E")
        flag_row(dime.get("documented_target_note"))

    tpd = ins.get("tpd", {}) or {}
    tpd_needs = tpd.get("strategy_a_needs", {}) or {}
    tpd_rec = sa.get("tpd_recommended", tpd_needs.get("cover_required"))
    if tpd_rec is not None:
        section("Total & Permanent Disability (TPD)")
        row("Assessed TPD cover (needs checklist)", money(tpd_rec), bold=True, fill=GREY)
        tpd_c = tpd.get("strategy_c_self_insurance", {}) or {}
        if tpd_c.get("triggered") and tpd_c.get("cover_required") is not None:
            row("Strategy C — Self-Insurance Alternative", money(tpd_c["cover_required"]),
                bold=True, color="E6006E")
        flag_row(tpd_needs.get("documented_target_note"))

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
            _period = str(ip["recommended_benefit_period"])
            # 2026-09-02 (Workstream 6c): a genuinely unconfirmed IP benefit period
            # (see extract_ff_inputs.py) renders as "NOT CONFIRMED" in dark orange —
            # the same adviser-review convention used elsewhere (REVIEW_HEX) —
            # requiring explicit adviser sign-off before this figure is relied on,
            # rather than silently reading as a normal, resolved "To age 65".
            if _period.upper() == "NOT CONFIRMED":
                row("Benefit period", "NOT CONFIRMED — adviser to confirm and set",
                    bold=True, color=REVIEW_HEX)
            else:
                row("Benefit period", _period)

    if not no_trauma:
        tr_ = ins.get("trauma", {}) or {}
        rec = tr_.get("strategy_a_recovery", {}) or {}
        trauma_rec = sa.get("trauma_recommended", rec.get("cover_required"))
        if trauma_rec is not None:
            section("Trauma / Critical Illness — Strategy A (Recovery Cost)")
            if rec.get("deferred"):
                row("Assessed trauma cover", "Deferred", bold=True, fill=GREY)
            else:
                row("Assessed trauma cover", money(trauma_rec), bold=True, fill=GREY)

    elements = [tbl]

    # ── Strategy B — Price-Sensitive Alternative table ──────────────────────────
    sb = ins.get("strategy_b", {}) or {}
    if sb:
        sb_life  = sb.get("life",  {}) or {}
        sb_tpd   = sb.get("tpd",   {}) or {}
        sb_ip    = sb.get("ip",    {}) or {}
        sb_tr    = sb.get("trauma",{}) or {}

        ORANGE = "E6006E"  # Brightday magenta — distinguishes the B table from the A table
        tbl_b = E("tbl"); tblPr_b = E("tblPr"); tbl_b.append(tblPr_b)
        tblPr_b.append(E("tblW", {"w": "10204", "type": "dxa"}))
        bdr_b = E("tblBorders")
        for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = E(s); b.set(f"{{{W}}}val", "single"); b.set(f"{{{W}}}sz", "4")
            b.set(f"{{{W}}}color", "CCCCCC"); bdr_b.append(b)
        tblPr_b.append(bdr_b)
        tblPr_b.append(E("tblLayout", {"type": "fixed"}))
        grid_b = E("tblGrid"); tbl_b.append(grid_b)
        grid_b.append(E("gridCol", {"w": W1})); grid_b.append(E("gridCol", {"w": W2}))

        def row_b(label, amount, *, bold=False, fill=None):
            tr_el = E("tr")
            tr_el.append(cell(label, W1, bold=bold, fill=fill))
            tr_el.append(cell(amount, W2, bold=bold, fill=fill, align="right"))
            tbl_b.append(tr_el)

        def section_b(title):
            tr_el = E("tr")
            tr_el.append(cell(title, "10204", bold=True, color="FFFFFF", fill=SECTION, span=2))
            tbl_b.append(tr_el)

        # header
        tr_hdr = E("tr"); trPr_hdr = E("trPr"); tr_hdr.append(trPr_hdr)
        trPr_hdr.append(E("tblHeader"))
        tr_hdr.append(cell("Price-Sensitive Alternative (not recommended)", W1,
                           bold=True, color="FFFFFF", fill=ORANGE))
        tr_hdr.append(cell("Amount", W2, bold=True, color="FFFFFF", fill=ORANGE, align="right"))
        tbl_b.append(tr_hdr)

        # Life
        if sb_life.get("sum_insured") is not None:
            section_b("Life Insurance (Linked)")
            row_b("Total debts", money(sb.get("total_debts", 0)))
            row_b("End-of-life buffer", money(50000))
            row_b("Sum insured (linked to TPD)", money(sb_life["sum_insured"]), bold=True, fill=GREY)
            gap = sb_life.get("gap_vs_strategy_a")
            pct = sb_life.get("gap_pct_of_need")
            if gap is not None:
                row_b(f"Gap vs comprehensive need ({pct}% of assessed need)",
                      f"({money(gap)})", fill="FFF2CC")

        # TPD
        if sb_tpd.get("sum_insured") is not None:
            section_b("TPD Insurance (Linked to Life)")
            row_b("Total debts", money(sb.get("total_debts", 0)))
            row_b("Change-of-life buffer", money(50000))
            row_b("Sum insured (linked to Life)", money(sb_tpd["sum_insured"]), bold=True, fill=GREY)
            gap = sb_tpd.get("gap_vs_strategy_a")
            pct = sb_tpd.get("gap_pct_of_need")
            if gap is not None:
                row_b(f"Gap vs comprehensive need ({pct}% of assessed need)",
                      f"({money(gap)})", fill="FFF2CC")

        # IP
        ip_b_monthly = sb_ip.get("monthly_benefit_gross")
        if ip_b_monthly is not None:
            section_b("Income Protection")
            row_b("Monthly benefit (same as comprehensive)", f"{money(ip_b_monthly)} per month",
                  bold=True, fill=GREY)
            row_b("Waiting period", sb_ip.get("waiting_period", "90 days"))
            row_b("Benefit period", sb_ip.get("benefit_period", "2 years"))
            row_b("Note", "IP disclosures apply — see below", fill="FFF2CC")

        # Trauma
        if not no_trauma:
            section_b("Trauma / Critical Illness")
            gap_tr = sb_tr.get("gap_vs_strategy_a")
            status = sb_tr.get("status", "Deferred")
            row_b("Status", status, bold=True, fill=GREY)
            if gap_tr:
                row_b("Gap vs comprehensive need (100% of assessed need)",
                      f"({money(gap_tr)})", fill="FFF2CC")

        elements.append(tbl_b)

        # ── IP self-insurance disclosure paragraphs ─────────────────────────────
        discs = (sb_ip.get("self_insurance_disclosures") or {}) if sb_ip else {}
        wait_disc = discs.get("waiting_period", (
            "No benefit is paid for the first 90 days of a claim. The client must "
            "self-fund this period from sick leave, annual leave and savings — approximately "
            "three months of living expenses. If the client could not sustain 90 days without "
            "income, a shorter waiting period should be considered."))
        period_disc = discs.get("benefit_period", (
            "Payments stop after 2 years even if the client is still unable to work. This is "
            "a deliberate affordability trade-off — it reduces the premium materially but does "
            "not provide income replacement beyond 2 years in the event of a long-term or "
            "permanent disability."))

        for heading, body_text in [
            ("Income Protection — 90-Day Waiting Period Disclosure", wait_disc),
            ("Income Protection — 2-Year Benefit Period Disclosure", period_disc),
        ]:
            for txt, bold in [(heading, True), (body_text, False)]:
                p_el = E("p"); pPr_el = E("pPr"); p_el.append(pPr_el)
                pPr_el.append(E("spacing", {"after": "80"}))
                r_el = E("r"); rPr_el = E("rPr"); r_el.append(rPr_el)
                if bold:
                    rPr_el.append(E("b"))
                rPr_el.append(E("sz", {"val": "20"}))
                rPr_el.append(E("rFonts", {"ascii": "Calibri", "hAnsi": "Calibri"}))
                t_el = E("t"); t_el.text = txt
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                r_el.append(t_el); p_el.append(r_el)
                elements.append(p_el)

    return elements


def insert_needs_analysis_table(doc, ins, no_trauma=True):
    """Replace {{NeedsAnalysisTable}} with both Strategy A + B tables and IP disclosures.
    Also replaces {{NeedsAnalysisTableB}} with the Strategy B table + disclosures only,
    for templates that place A and B in separate sections."""
    import copy as _copy

    all_els = build_needs_analysis_table_elements(ins, no_trauma)
    if not all_els:
        return 0

    # Split elements: Strategy A table is first; Strategy B elements follow.
    # all_els[0] = Strategy A tbl; all_els[1:] = Strategy B tbl + disclosure paragraphs.
    els_a   = all_els[:1]
    els_b   = all_els[1:]

    body = doc.element.body
    n = 0
    for p in list(body):
        if p.tag.split('}')[-1] != 'p':
            continue
        txt = _get_para_text(p)
        if "{{NeedsAnalysisTable}}" in txt:
            # Full combined render: Strategy A then Strategy B
            idx = list(body).index(p)
            for i, e in enumerate(all_els):
                body.insert(idx + 1 + i, _copy.deepcopy(e))
            body.remove(p)
            n += 1
        elif "{{NeedsAnalysisTableB}}" in txt:
            # Strategy B only (separate placement in template)
            idx = list(body).index(p)
            for i, e in enumerate(els_b):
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
    # Strategy A — top-cover recommended figures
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
    # Strategy B — price-sensitive alternative summary placeholders
    sb = d.get("strategy_b", {}) or {}
    sb_life = sb.get("life", {}) or {}
    sb_tpd  = sb.get("tpd",  {}) or {}
    sb_ip   = sb.get("ip",   {}) or {}
    if sb_life.get("sum_insured") is not None:
        out["{{NeedsAnalysisLifeB}}"] = f"{money(sb_life['sum_insured'])} (debts + $50k, less assets)"
    if sb_tpd.get("sum_insured") is not None:
        out["{{NeedsAnalysisTPDB}}"] = f"{money(sb_tpd['sum_insured'])} (linked to Life)"
    if sb_ip.get("monthly_benefit_gross") is not None:
        out["{{NeedsAnalysisIPB}}"] = (
            f"{money(sb_ip['monthly_benefit_gross'])} per month "
            f"({sb_ip.get('waiting_period','90 days')} wait / {sb_ip.get('benefit_period','2 years')} benefit)"
        )
    trauma_status = sb.get("trauma", {}).get("status", "Deferred") if sb else "Deferred"
    out["{{NeedsAnalysisTraumaB}}"] = trauma_status
    # Strategy C — Self-Insurance Alternative (Life/TPD only, asset-rich/low-debt
    # cohort where Strategy A has fallen to or below Strategy B). Only present
    # when triggered -- most clients never see these codes populated.
    life_c = life.get("strategy_c_self_insurance", {}) or {}
    if life_c.get("triggered") and life_c.get("cover_required") is not None:
        out["{{NeedsAnalysisLifeC}}"] = f"{money(life_c['cover_required'])} (debts + $50k, self-insurance alternative)"
    tpd_c = tpd.get("strategy_c_self_insurance", {}) or {}
    if tpd_c.get("triggered") and tpd_c.get("cover_required") is not None:
        out["{{NeedsAnalysisTPDC}}"] = f"{money(tpd_c['cover_required'])} (debts + $50k, self-insurance alternative)"
    return out


def _person_key(name):
    """(first, last) lower-case tokens of a person's name, so "Cole Eastwood Williams" (KYC)
    and "Cole Williams" (Fact Finder) are the same person. ("", "") when unknown."""
    toks = [t for t in re.split(r"[^\w'-]+", str(name or "").lower()) if t]
    return (toks[0], toks[-1]) if toks else ("", "")


def _fact_finder_person(path):
    """Whose Fact Finder is this? First + last name from FF rows 11/13 (or the newer
    "Type Here" sheet). "" when unreadable — the caller falls back to the file name."""
    try:
        from python_calamine import CalamineWorkbook
        wb = CalamineWorkbook.from_path(path)

        def _rows(name):
            try:
                return wb.get_sheet_by_name(name).to_python(skip_empty_area=False)
            except Exception:
                return []

        def _at(rows, r0, c0):
            try:
                v = rows[r0][c0]
            except IndexError:
                return ""
            return str(v).strip() if v not in (None, "") else ""
        ff = _rows("Fact Finder")
        first, last = _at(ff, 10, 1), _at(ff, 12, 1)
        if not first:
            th = _rows("Type Here")
            first, last = _at(th, 8, 2), _at(th, 10, 2)
        return " ".join(x for x in (first, last) if x)
    except Exception:
        return ""


def _kyc_note_person(path):
    """Whose KYC note is this? The "Client:" line (read_kyc_note meta), else the title line
    ("<Name> — KYC & File Note"). "" when unreadable."""
    try:
        with open(path, "rb") as f:
            k = read_kyc_note(f.read())
        name = ((k.get("meta") or {}).get("client_name") or "").strip()
        if not name:
            first_line = next((ln.strip() for ln in (k.get("raw_text") or "").splitlines() if ln.strip()), "")
            m = re.match(r"^(.+?)\s*[—–-]?\s*KYC\b", first_line, re.IGNORECASE)
            name = m.group(1).strip(" —–-") if m else ""
        return name
    except Exception:
        return ""


def identify_people(fact_finders, kyc_notes):
    """Group candidate Fact Finders and KYC notes by the person they belong to.

    Returns a list (folder order) of {"name", "key", "fact_finders": [...], "kyc_notes": [...]},
    plus a final {"name": "", ...} entry for files whose person could not be determined.
    A file whose content gives no name is matched to a known person by first name in its
    file name. Used so discovery never silently picks one partner of a couple."""
    people, unknown = [], {"name": "", "key": ("", ""), "fact_finders": [], "kyc_notes": []}

    def _bucket(name):
        key = _person_key(name)
        if key == ("", ""):
            return None
        for pp in people:
            if pp["key"] == key:
                if len(name) > len(pp["name"]):
                    pp["name"] = name          # keep the fullest form (with middle names)
                return pp
        pp = {"name": name, "key": key, "fact_finders": [], "kyc_notes": []}
        people.append(pp)
        return pp
    pending = []
    for kind, paths, reader in (("fact_finders", fact_finders, _fact_finder_person),
                                ("kyc_notes", kyc_notes, _kyc_note_person)):
        for path in paths:
            b = _bucket(reader(path))
            if b is None:
                pending.append((kind, path))
            elif path not in b[kind]:
                b[kind].append(path)
    for kind, path in pending:
        base = os.path.basename(path).lower()
        hits = [pp for pp in people if re.search(r"\b%s\b" % re.escape(pp["key"][0]), base)]
        (hits[0] if len(hits) == 1 else unknown)[kind].append(path)
    return people + ([unknown] if unknown["fact_finders"] or unknown["kyc_notes"] else [])


def match_person(people, person):
    """The entry in identify_people() output for `person` (full name, or a first name
    that only one person has). None when no single match."""
    if not person:
        return None
    named = [pp for pp in people if pp["name"]]
    key = _person_key(person)
    exact = [pp for pp in named if pp["key"] == key]
    if len(exact) == 1:
        return exact[0]
    by_first = [pp for pp in named if pp["key"][0] == key[0]]
    return by_first[0] if len(by_first) == 1 else None


def overrides_for_person(entries, person):
    """overrides.json entries that apply to this run: entries with no "person" (the
    household) plus those whose "person" names this person (full or first name). Lets one
    shared client folder hold corrections for each partner of a couple."""
    if not person:
        return list(entries or [])
    key = _person_key(person)
    out = []
    for e in entries or []:
        who = e.get("person") if isinstance(e, dict) else None
        wk = _person_key(who)
        # A first name alone on either side matches that first name ("Cole" ~ "Cole Williams").
        first_only = len(str(who).split()) == 1 or len(str(person).split()) == 1
        if not who or wk == key or (wk[0] == key[0] and first_only):
            out.append(e)
    return out


def autodiscover_client(client_folder, person=None):
    """Given a client folder, locate the standard input files and read the KYC's
    structured fields so 'run soatool on [client]' needs almost no manual config.
    Returns a partial config dict; explicit config keys always win over discovery.

    Derived: fact_finder, kyc_note, inscalc_output, inscalc_ff_inputs, insurance_quote, output_dir,
    risk_profile, platform (= KYC Pearl family), model (= risk profile unless the
    adviser named a specific model), scenario (if the KYC stated one), acclaim,
    no_insurance / no_salsac (from KYC scope).

    person: for a folder holding a couple's files, whose files to use (full name or a
    unique first name). When the folder holds more than one person's Fact Finder / KYC note
    and no person is given, NOTHING is picked: cfg["_people"] lists each person's files and
    cfg["_people_unresolved"] says why, so preflight asks and generation stops
    (newsoatool/JOINT_SOA_PLAN.md)."""
    import glob
    cfg = {}
    # Fact Finder: handle both "Fact Find" and "Fact Finder" folders and client-named files;
    # exclude the calculator / inscalc / holdings spreadsheets; when several exist prefer an
    # "UPDATED" one and avoid an "OLD" one (a common data-integrity trap).
    _xl_exclude = ("calculator", "inscalc", "insurance", "holdings", "morningstar", "productrex",
                   "fee comparison")
    _ff_cands = []
    for g in (os.path.join(client_folder, "Fact Find*", "*.xlsx"),
              os.path.join(client_folder, "**", "*[Ff]act*[Ff]ind*.xlsx"),
              os.path.join(client_folder, "*.xlsx"),
              os.path.join(client_folder, "**", "*.xlsx")):
        for h in sorted(glob.glob(g, recursive=True)):
            b = os.path.basename(h).lower()
            if not any(x in b for x in _xl_exclude) and h not in _ff_cands:
                _ff_cands.append(h)
    _kyc_cands = []
    for g in (os.path.join(client_folder, "**", "*KYC*File Note*.docx"),
              os.path.join(client_folder, "**", "*KYC*.docx"),
              os.path.join(client_folder, "**", "*File*Note*.docx")):
        for h in sorted(glob.glob(g, recursive=True)):
            if not os.path.basename(h).startswith("~$") and h not in _kyc_cands:
                _kyc_cands.append(h)
    # A couple's folder holds each partner's Fact Finder and KYC note: never silently take
    # one partner's. Names are only read when there is more than one candidate.
    if len(_ff_cands) > 1 or len(_kyc_cands) > 1 or person:
        _people = identify_people(_ff_cands, _kyc_cands)
        cfg["_people"] = [{"name": pp["name"], "fact_finders": pp["fact_finders"],
                           "kyc_notes": pp["kyc_notes"]} for pp in _people]
        _named = [pp for pp in _people if pp["name"]]
        if person:
            _sel = match_person(_people, person)
            if _sel is None:
                cfg["_people_unresolved"] = (
                    f"'{person}' does not match one person in this folder "
                    f"(found: {', '.join(pp['name'] for pp in _named) or 'no named files'}).")
                _ff_cands, _kyc_cands = [], []
            else:
                cfg["person"] = _sel["name"]
                _ff_cands, _kyc_cands = _sel["fact_finders"], _sel["kyc_notes"]
        elif len(_named) > 1:
            cfg["_people_unresolved"] = (
                "This folder holds files for more than one person (" +
                "; ".join(f"{pp['name']}: " + ", ".join(os.path.basename(x) for x in
                          pp["fact_finders"] + pp["kyc_notes"]) for pp in _named) +
                '). Set "person" for one person\'s SOA, or "joint": true for one SOA covering both.')
            _ff_cands, _kyc_cands = [], []
    _updated = [c for c in _ff_cands if "updated" in os.path.basename(c).lower()]
    _not_old = [c for c in _ff_cands if "old" not in os.path.basename(c).lower()]
    ff = (_updated or _not_old or _ff_cands or [""])[0]
    cfg["_ff_candidates"] = _ff_cands
    kyc = _kyc_cands[0] if _kyc_cands else ""
    # Per-person working files (inscalc results, ff_inputs, insurance quote) are named after the
    # client. With a couple's files in one folder, keep only the selected person's (by first
    # name), and drop files that name the other partner — never use a partner's insurance figures.
    _all_firsts = [pp["name"].split()[0].lower() for pp in cfg.get("_people", []) if pp.get("name")]
    _sel_first = (cfg.get("person") or "").split()[0].lower() if cfg.get("person") else ""

    def _mine(paths):
        if len(_all_firsts) < 2:
            return list(paths)
        def _names_in(h):
            b = os.path.basename(h).lower()
            return {f for f in _all_firsts if re.search(r"(?<![a-z])%s(?![a-z])" % re.escape(f), b)}
        if not _sel_first:
            return []
        return [h for h in paths if _names_in(h) <= {_sel_first}
                and (_sel_first in _names_in(h) or len(paths) == 1)]
    ins = (_mine(sorted(glob.glob(os.path.join(client_folder, "**", "*_inscalc.json"), recursive=True))) or [""])[0]
    ff_inputs = (_mine(sorted(glob.glob(os.path.join(client_folder, "**", "*_ff_inputs.json"), recursive=True))) or [""])[0]
    # Several quotes may exist ("recommended - …", "alt 1 - …"); rank so the recommended one
    # wins deterministically instead of taking whatever sorts/globs first.
    _quotes = _mine([h for h in glob.glob(
        os.path.join(client_folder, "**", "*[Ii]nsurance*[Ss]ummary*.doc*"), recursive=True)
        if not os.path.basename(h).startswith("~$")])
    quote = sorted(_quotes, key=_insurance_quote_rank)[0] if _quotes else ""
    if ff:    cfg["fact_finder"] = ff
    if kyc:   cfg["kyc_note"] = kyc
    if ins:   cfg["inscalc_output"] = ins
    if ff_inputs: cfg["inscalc_ff_inputs"] = ff_inputs
    if quote: cfg["insurance_quote"] = quote
    cfg["output_dir"] = os.path.join(client_folder, "Brightly")
    if kyc:
        try:
            with open(kyc, "rb") as f:
                k = read_kyc_note(f.read())
        except OSError as _kyc_err:
            import warnings
            warnings.warn(f"KYC file could not be read ({_kyc_err}); skipping KYC autodiscovery.")
            k = {}
            cfg["kyc_note"] = None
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
        elif ("cover" in n and "summary" in n) or "certificate of currency" in n:
            # 2026-09-02 (Workstream 6e): a Certificate of Currency PDF is the
            # ONLY existing-cover document some external policies ever have (the
            # Lange case) — classify it the same way a "cover summary" docx is.
            add("existing_cover_summary", path)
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
    if found.get("existing_cover_summary"):
        hints.append("Existing (standalone insurer) cover summary found — read_existing_cover_summary() "
                     "reads it for the client's current policies (insurer, policy number, sums insured, "
                     "funding method) held OUTSIDE any super fund — separate from an OMNILife quote, "
                     "which is for a NEW recommended policy.")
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

def _suggest_scenario(insurance_goal, facts, has_standalone_underwritten_policy=False):
    """Best-effort insurance-scenario suggestion from the KYC insurance narrative.
    Returns (scenario_or_None, reason).

    `has_standalone_underwritten_policy` (2026-09-02, Workstream 6f): True when the
    entity model found ANY standalone policy with a real insurer (see
    entity_model.is_known_insurer / soatool's fund-column reclassification) —
    a STRUCTURAL fact from the data itself, checked independently of how the KYC
    narrative happens to be worded. Scenario 1 ("Has group insurance, wants
    underwritten insurance") is specifically for a client with NO existing
    underwritten cover — it is never correct once one exists, regardless of
    narrative wording. This is exactly the bug that produced a wrong scenario
    suggestion for the Lange case: before the entity model correctly classified
    TAL as a standalone policy (Workstream 6e), has_underwritten_insurance read
    "No", so the narrative's "review of existing TAL cover" wording alone wasn't
    enough to keep this out of scenario 1."""
    t = (insurance_goal or "").lower()
    has_group = "group" in t or facts.get("has_current_super_insurance") == "Yes"
    has_uw    = (facts.get("has_underwritten_insurance") == "Yes"
                or has_standalone_underwritten_policy
                or ("underwritten" in t and "existing" in t))
    wants_new = any(w in t for w in ("apply", "new ", "take out", "full insurance review", "review", "increase"))
    declines  = any(w in t for w in ("do not wish", "does not want", "not in scope", "no insurance", "declined"))
    if declines and not wants_new:
        return (("6" if has_group else "5"), "narrative indicates the client is not taking new cover")
    if has_uw:
        wants_additional_new = any(w in t for w in ("apply", "new ", "take out", "additional"))
        if wants_additional_new:
            return ("2", "narrative mentions existing underwritten cover and new cover")
        return ("7", "client already holds an underwritten standalone policy (entity "
                     "model) — amend/review, never scenario 1 (that scenario assumes "
                     "no existing underwritten cover)")
    if has_group and wants_new:
        return ("1", "narrative mentions existing group cover and a move to underwritten cover")
    if not has_group and not has_uw and wants_new:
        return ("4", "narrative indicates no current cover and new underwritten cover")
    return (None, "could not infer confidently from the KYC")

def preflight_client(client_folder, person=None):
    """Pre-vetting gate. Auto-resolve what we can from the client folder + KYC + Fact
    Finder, then surface the DECISIONS a paraplanner must make and the DATA-QUALITY issues
    to sanitise BEFORE generation. Returns a structured report; the agent asks the
    decisions, the paraplanner fixes the data, then generation runs clean.

    person: for a couple's folder, whose SOA this is (see autodiscover_client)."""
    report = {"client_folder": client_folder, "resolved": {}, "decisions": [], "data_issues": []}
    cfg = autodiscover_client(client_folder, person=person)
    report["files"] = {k: cfg.get(k, "") for k in
                       ("fact_finder", "kyc_note", "inscalc_output", "insurance_quote")}
    if cfg.get("_people"):
        report["people"] = cfg["_people"]
    if cfg.get("person"):
        report["resolved"]["person"] = cfg["person"]

    # A couple's folder: never silently prepare one partner's SOA from the other's files.
    if cfg.get("_people_unresolved"):
        report["data_issues"].append(cfg["_people_unresolved"])
        _named = [pp["name"] for pp in cfg.get("_people", []) if pp.get("name")]
        _opts = [{"value": n, "label": f"{n} only (single-person SOA)"} for n in _named]
        if len(_named) == 2:
            _opts.append({"value": "joint", "label": f"One joint SOA for {_named[0]} and {_named[1]}"})
        report["decisions"].append({
            "id": "person",
            "question": "This folder holds more than one person's Fact Finder / KYC note. Whose SOA is this?",
            "options": _opts, "suggested": "joint" if len(_named) == 2 else "",
            "why": "re-run preflight with --person <name> (or config \"person\"); "
                   "for a couple, config \"joint\": true (newsoatool/JOINT_SOA_PLAN.md)"})
        report["ready_to_generate"] = False
        report["summary"] = "NEEDS DECISION — whose SOA is this? " + cfg["_people_unresolved"]
        return report

    # The Fact Finder and KYC note must be the same person's.
    if cfg.get("fact_finder") and cfg.get("kyc_note"):
        _ffp, _kp = _fact_finder_person(cfg["fact_finder"]), _kyc_note_person(cfg["kyc_note"])
        if _ffp and _kp and _person_key(_ffp) != _person_key(_kp):
            report["data_issues"].append(
                f"The Fact Finder is {_ffp}'s but the KYC note is {_kp}'s — they must be the same person's.")

    # Active adviser overrides (Brightly/overrides.json, Workstream 6d, 2026-09-02) —
    # listed here so the paraplanner sees exactly what's been hand-corrected and why,
    # every time preflight runs. A correction recorded here survives a re-run; one
    # made only by hand-editing an input file does not.
    report["overrides"] = overrides_for_person(load_overrides(client_folder), cfg.get("person"))

    # Hard refuse (2026-09-01): insurance is in scope for this client but no inscalc
    # results JSON exists — catch a skipped inscalc run HERE, at the preflight gate,
    # rather than let it silently reach generation and only surface much later as
    # soa-compliance-check's B4 "cannot verify sums insured" FLAG. Insurance-scoped-out
    # clients (KYC scope.insurance == "out") have no recommendation section to verify,
    # so they're exempt — mirrors B4's own SKIP-vs-FLAG distinction.
    if not cfg.get("no_insurance") and not (cfg.get("inscalc_output")
                                            and os.path.exists(cfg["inscalc_output"])):
        report["refuse_reason"] = (
            "insurance is in scope for this client but no inscalc results JSON was found "
            "in the client folder — run inscalc for this client before preflight can "
            "proceed (a skipped inscalc run must be caught here, not surface later as "
            "soa-compliance-check's B4 'cannot verify sums insured' FLAG)."
        )
        report["ready_to_generate"] = False
        report["summary"] = "REFUSED — " + report["refuse_reason"]
        return report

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

    # Hydrate cloud-only OneDrive inputs before reading (see onedrive_hydrate).
    try:
        from onedrive_hydrate import ensure_hydrated
        if cfg.get("kyc_note") and not ensure_hydrated(cfg["kyc_note"], min_bytes=1024):
            report["data_issues"].append(
                f"KYC File Note is cloud-only (OneDrive sync pending): "
                f"{cfg['kyc_note']} — open it once to force a download, then re-run.")
            cfg["kyc_note"] = None
        if cfg.get("fact_finder") and not ensure_hydrated(cfg["fact_finder"], min_bytes=1024):
            report["data_issues"].append(
                f"Fact Finder is cloud-only (OneDrive sync pending): "
                f"{cfg['fact_finder']} — open it once to force a download, then re-run.")
            return report
    except Exception:
        pass

    kyc = {}
    if cfg.get("kyc_note"):
        with open(cfg["kyc_note"], "rb") as f:
            kyc = read_kyc_note(f.read())
    if not cfg.get("fact_finder"):
        report["data_issues"].append("No Fact Finder (.xlsx) found in the client folder — required.")
        return report

    risk_profile = cfg.get("risk_profile", "")
    _ff_ovr = collect_ff_overrides(None, overrides_for_person(load_overrides(client_folder), cfg.get("person")))
    with open(cfg["fact_finder"], "rb") as f:
        data, cond = read_fact_finder(f.read(), risk_profile or "Balanced", False,
                                      platform=cfg.get("platform", ""), ff_overrides=_ff_ovr)
    facts = build_review_context(data, cond)
    if data.get("_ff_overrides_applied"):
        report["resolved"]["ff_overrides_applied"] = data["_ff_overrides_applied"]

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
    # Holistic modules: newsoatool builds the super/insurance advice only. Name the
    # in-scope holistic modules so the paraplanner knows those sections are written by hand.
    holistic_in = [k for k, v in (kyc.get("holistic") or {}).items() if v.get("scope") == "in"]
    if holistic_in:
        R["holistic_scope"] = holistic_in
        report["decisions"].append({
            "id": "holistic_sections",
            "question": "The KYC note scopes in holistic advice ("
                        + ", ".join(k.replace("_", " ") for k in holistic_in)
                        + "). newsoatool does not generate these sections. How will they be added to the SOA?",
            "options": [{"value": "manual", "label": "Paraplanner writes them into the generated SOA"},
                        {"value": "hold", "label": "Hold the SOA until they are drafted"}],
            "suggested": None,
            "why": "Holistic advice content needs the adviser's strategy; nothing in the template covers it.",
        })

    # ── Decisions ──
    scen = kyc.get("scenario", "")
    scen_known = scen in INSURANCE_SCENARIOS
    _sug = None
    if not scen_known:
        _sug, _why = _suggest_scenario(
            (kyc.get("goals", {}) or {}).get("insurance", ""), facts,
            has_standalone_underwritten_policy=bool(data.get("_insurer_fund_column_policies")))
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

    report["flags"] = []

    # Estate planning beyond nominations (2026-11-24): a holistic client whose KYC shows
    # estate wishes past super nominations and the will (a trust for the children,
    # succession for their trusts or companies) while Wider estate planning is not in
    # scope. The SOA keeps estate to nominations and the will; the adviser decides the
    # rest. A wish is a decision (no suggestion, so it must be answered); circumstances
    # alone are a warning. Both show as an orange note at the SOA's nomination wording.
    # Holistic = the KYC note has holistic modules, or client-docs-reader has run for this
    # client (its facts.json carries the Scope Price Check modules). Older holistic KYC
    # notes (before 2026-11-16) have no holistic section, so facts.json is the backstop.
    _holistic = kyc.get("holistic") or {}
    _cd_modules = None
    try:
        with open(os.path.join(client_folder, "Brightly", "client-docs", "facts.json"), encoding="utf-8") as _f:
            _cd_modules = (json.load(_f).get("scope") or {}).get("modules") or []
    except (OSError, ValueError):
        pass
    if ((_holistic or _cd_modules is not None)
            and not estate_scope.wider_estate_in_scope(modules=_cd_modules, holistic=_holistic)):
        _texts = [(kyc.get("goals") or {}).get("estate_planning", ""), kyc.get("raw_text", "")]
        _ehits = estate_scope.detect(_texts)
        if _ehits:
            _emsg = estate_scope.summary_line(_ehits)
            _quotes = [h["quote"] for h in _ehits if h["level"] == "flag"] or [h["quote"] for h in _ehits]
            report["flags"].append(entity_model.make_flag(
                "estate_beyond_scope", entity_model.SEVERITY_WARN, _emsg,
                source_values={"kyc_note": _quotes[:3]}))
            if any(h["level"] == "flag" for h in _ehits):
                report["decisions"].append({
                    "id": "estate_beyond_scope",
                    "question": "The client wants estate planning beyond super nominations and the will ("
                                + "; ".join(sorted({h["label"] for h in _ehits if h["level"] == "flag"}))
                                + "), and Wider estate planning is not in scope. What does the adviser want to do?",
                    "quotes": _quotes[:3],
                    "options": [{"value": "refer", "label": "Refer to a solicitor; the SOA keeps estate to nominations and the will"},
                                {"value": "widen", "label": "Widen the scope (and fee) and gather wills, trust deeds and ownership first: hold the SOA"},
                                {"value": "out_of_scope", "label": "Record it as out of scope for this advice"}],
                    "gather_if_widened": estate_scope.GATHER,
                    "suggested": None,
                    "why": "Advising past the agreed scope, or leaving out a wish the client raised, both need the adviser's decision.",
                })

    def _money(v):
        return _parse_money(v)["value"] or 0.0

    # Debt-bearing rows the Fact Finder records — mortgage, investment property, and any
    # personal loans. If inscalc's Step 1 has landed its inputs snapshot into the client
    # folder (Brightly/<client>_ff_inputs.json — always written now, independent of
    # whether recalculation/extraction later succeeds), compare the FF total against what
    # inscalc actually used and FLAG a mismatch. Otherwise (inscalc hasn't run yet for this
    # client) list every debt on record so the paraplanner can check manually.
    _debt_rows = [
        ("Primary residence mortgage", data.get("{{DebtOnPrimaryResidence}}", "")),
        ("Investment property loan",   data.get("{{DebtOnInvestmentProperty}}", "")),
        (f"Personal loan — {data.get('{{PersonalLoan1}}') or 'unnamed'}", data.get("{{PersonalLoan1Value}}", "")),
        (f"Personal loan — {data.get('{{PersonalLoan2}}') or 'unnamed'}", data.get("{{PersonalLoan2Value}}", "")),
    ]
    _named_debts = {label: val for label, val in _debt_rows if (val or "").strip() not in ("", "$0", "0")}
    if _named_debts:
        R["debts_on_record"] = _named_debts

    _inscalc_inputs = None
    if cfg.get("inscalc_ff_inputs") and os.path.exists(cfg["inscalc_ff_inputs"]):
        try:
            with open(cfg["inscalc_ff_inputs"], encoding="utf-8") as _f:
                _inscalc_inputs = (json.load(_f) or {}).get("inputs", {})
        except Exception:
            _inscalc_inputs = None

    _non_mortgage_debt_total = sum(_money(v) for label, v in _named_debts.items()
                                   if label != "Primary residence mortgage")
    if _inscalc_inputs is not None:
        # 2026-09-02 (Workstream 6b): other_debts is now ALWAYS the sum of the Fact
        # Finder's own debt rows (extract_ff_inputs.py never assumes the Insurance
        # Inputs manual cell already includes everything — that assumption is what
        # silently dropped a real client's $540,000 investment-property loan). The
        # manual cell is still recorded (manual_other_debts_cell) purely so it can
        # be reconciled here: if a paraplanner typed a figure into it AND that
        # figure disagrees with the FF sum, this is a hard REFUSE — the two must be
        # reconciled by a human before generation, never silently guessed at.
        _ff_sum_other_debts = _money(_inscalc_inputs.get("other_debts", 0))
        _manual_cell = _inscalc_inputs.get("manual_other_debts_cell")
        # 2026-09-02 (Workstream 6d/6b interaction): an active "other_debts"
        # override IS the human's explicit reconciliation of this exact
        # disagreement — the manual Insurance Inputs cell will never itself
        # change (it lives in the source Fact Finder, which this pipeline
        # doesn't edit), so refusing every run even after an adviser has
        # recorded the correct figure would defeat overrides.json's whole
        # purpose (a correction that survives re-runs). Skip the refuse once
        # overridden; still worth surfacing as a WARN via debt_mismatch (below,
        # unreachable in that case since _used_other_debts already reflects the
        # override) rather than silently invisible.
        _other_debts_overridden = any(o.get("field") == "other_debts" for o in report["overrides"])
        _debt_mismatch_would_refuse = (
            _manual_cell is not None and abs(_money(_manual_cell) - _ff_sum_other_debts) > 1)
        # 2026-09-02 (Workstream 6i, item 7): an override bypassing a refuse gate
        # must never be invisible. Added to report["flags"] (severity WARN) so it
        # flows through the SAME "preflight flags -> orange adviser note in the
        # draft" pipeline every other flag already uses (apply_preflight_flags in
        # the fill step) — no separate rendering path needed — and printed here so
        # it's visible in the CLI/JSON output too.
        if _debt_mismatch_would_refuse and _other_debts_overridden:
            _bypass_msg = (
                f"OVERRIDE BYPASSED A REFUSE GATE: the Insurance Inputs manual "
                f"'Other debts' cell (${_money(_manual_cell):,.0f}) still disagrees "
                f"with the Fact Finder's own debt sum (${_ff_sum_other_debts:,.0f}) — "
                f"preflight would normally REFUSE, but an active 'other_debts' "
                f"override in overrides.json reconciles it. This bypass is never "
                f"silent — confirm the override is still correct."
            )
            print(f"WARNING: {_bypass_msg}", file=sys.stderr)
            report["flags"].append(entity_model.make_flag(
                "other_debts_override_bypass", entity_model.SEVERITY_WARN, _bypass_msg,
                source_values={"manual_other_debts_cell": _money(_manual_cell),
                               "fact_finder_debt_sum": _ff_sum_other_debts}))
        if _debt_mismatch_would_refuse and not _other_debts_overridden:
            report["refuse_reason"] = (
                f"other-debts mismatch: the Insurance Inputs sheet's manual 'Other debts' "
                f"cell reads ${_money(_manual_cell):,.0f}, but the Fact Finder's own debt "
                f"rows (investment property + personal loans) sum to "
                f"${_ff_sum_other_debts:,.0f} — reconcile the Insurance Inputs cell "
                f"against the Fact Finder before preflight can proceed (the manual cell "
                f"is never assumed to already include the investment property debt, or "
                f"anything else)."
            )
            report["ready_to_generate"] = False
            report["summary"] = "REFUSED — " + report["refuse_reason"]
            return report

        _used_other_debts = _ff_sum_other_debts
        if abs(_non_mortgage_debt_total - _used_other_debts) > 1:
            msg = (f"Debt mismatch: the Fact Finder records ${_non_mortgage_debt_total:,.0f} in "
                   f"non-mortgage debt on record ({', '.join(l for l in _named_debts if l != 'Primary residence mortgage') or 'none named'}), "
                   f"but the needs calculator's inputs snapshot ({cfg['inscalc_ff_inputs']}) shows "
                   f"other_debts=${_used_other_debts:,.0f} — confirm before relying on the assessed "
                   f"Life/TPD cover figures.")
            D.append(msg)
            report["flags"].append(entity_model.make_flag(
                "debt_mismatch", entity_model.SEVERITY_WARN, msg,
                source_values={"fact_finder_non_mortgage_debt": _non_mortgage_debt_total,
                               "inscalc_other_debts": _used_other_debts},
                chosen_value=_used_other_debts))
    elif (data.get("{{DebtOnInvestmentProperty}}") or "").strip() not in ("", "$0", "0"):
        msg = (f"Investment property loan of {data['{{DebtOnInvestmentProperty}}']} is on record "
               f"(Fact Finder row 77) — no needs-calculator inputs snapshot found yet to verify it "
               f"reached the Insurance Needs Calculator's 'Other debts' input. Run inscalc Step 1, "
               f"then re-run preflight to verify automatically.")
        D.append(msg)
        report["flags"].append(entity_model.make_flag(
            "investment_property_debt_unverified", entity_model.SEVERITY_WARN, msg,
            source_values={"fact_finder": data["{{DebtOnInvestmentProperty}}"]}))

    # Dependant-age SOURCE disagreement, within the Fact Finder itself: the numeric "Fact
    # Finder" sheet's row 56 and the "Type Here" sheet's wide-row convention are two
    # different real-world formats for the same field. Previously only row 56 was read —
    # a Type-Here-only Fact Finder silently came back with ZERO dependants, which is what
    # produced an incorrect dependant count on a real client. read_fact_finder() now checks
    # both and falls back correctly, but still flag here whenever they actively disagree
    # (both non-empty and different, or one has data the other doesn't) — that's a genuine
    # data-quality problem in the Fact Finder itself, worth the paraplanner's attention.
    if data.get("_dependant_age_sources_disagree"):
        _dep_num = data.get("_dependant_ages_numeric_sheet") or []
        _dep_th  = data.get("_dependant_ages_type_here_sheet") or []
        msg = (f"Dependant ages disagree between the Fact Finder's two formats: the numeric "
               f"'Fact Finder' sheet (row 56) shows {_dep_num!r}, the 'Type Here' sheet shows "
               f"{_dep_th!r}. Confirm which is current — using "
               f"{data.get('_dependant_ages_numeric_sheet') or data.get('_dependant_ages_type_here_sheet')!r}.")
        D.append(msg)
        report["flags"].append(entity_model.make_flag(
            "dependant_age_source_mismatch", entity_model.SEVERITY_WARN, msg,
            source_values={"fact_finder_numeric_sheet": _dep_num, "fact_finder_type_here_sheet": _dep_th},
            chosen_value=_dep_num or _dep_th))

    # Dependant-count mismatch: the Fact Finder's own dependant list can lag behind what
    # was actually entered into the needs calculator (e.g. a second child added on the
    # call but never updated in the FF). Compare facts['child_count'] (FF-derived) against
    # inscalc's children_ages (calculator-derived, from the same inputs snapshot).
    if _inscalc_inputs is not None:
        try:
            _ff_child_count = int(facts.get("child_count") or 0)
        except (ValueError, TypeError):
            _ff_child_count = 0
        _calc_child_ages = _inscalc_inputs.get("children_ages") or []
        if _ff_child_count != len(_calc_child_ages):
            msg = (f"Dependant count mismatch: the Fact Finder records {_ff_child_count} "
                   f"child(ren), but the needs calculator was populated with {len(_calc_child_ages)} "
                   f"child age(s) ({_calc_child_ages}) — confirm the Fact Finder's dependant list is "
                   f"current before relying on the Life/TPD child-raising cost component.")
            D.append(msg)
            report["flags"].append(entity_model.make_flag(
                "dependant_count_mismatch", entity_model.SEVERITY_WARN, msg,
                source_values={"fact_finder_child_count": _ff_child_count,
                               "needs_calculator_child_ages": _calc_child_ages},
                chosen_value=_calc_child_ages))

    # Three-way liquid-savings conflict: the Fact Finder's own cell is often a non-numeric
    # "Yes" (a documented quirk), the KYC narrative states a client-reported figure, and a
    # separate SME/paraplanner override may sit directly on the needs calculator's Insurance
    # Inputs sheet. None of the three should be silently preferred without visibility — record
    # all three (where found) and the one the calculator will actually use, and flag when the
    # KYC figure and the SME override disagree.
    ff_liquid_raw, sme_override = None, None
    try:
        from python_calamine import CalamineWorkbook as _CalWb
        with open(cfg["fact_finder"], "rb") as _f:
            _cal = _CalWb.from_filelike(io.BytesIO(_f.read()))
        try:
            _ff_rows = _cal.get_sheet_by_name("Fact Finder").to_python(skip_empty_area=False)
            ff_liquid_raw = _ff_rows[70][1] if len(_ff_rows) > 70 and len(_ff_rows[70]) > 1 else None
        except Exception:
            pass
        try:
            _ii_rows = _cal.get_sheet_by_name("Insurance Inputs").to_python(skip_empty_area=False)
            _ii_val = _ii_rows[11][1] if len(_ii_rows) > 11 and len(_ii_rows[11]) > 1 else None
            if _ii_val is not None and str(_ii_val).strip().lower() not in ("", "yes", "no"):
                try:
                    sme_override = float(str(_ii_val).replace(",", "").replace("$", ""))
                except (ValueError, TypeError):
                    pass
        except Exception:
            pass
    except Exception:
        pass

    # 2026-09-02 (Workstream 6g): a real KYC states this as an ITEMISED composite —
    # "client confirmed ~$20,000 in LTR shares and ~$35,000 cash savings during
    # call... (~$55,000 total)" (the Lange case) — under a "Liquid assets" heading,
    # not "liquid savings" literally, and with TWO dollar figures, not one. The
    # previous single `\$\s*([\d,]+)` capture matched neither the trigger phrase
    # nor the itemised shape. parse_money() already knows how to sum itemised
    # figures (or prefer an explicit "$55,000 total" marker when present).
    kyc_liquid = None
    _m = re.search(r"liquid (?:savings|assets)[\s\S]{0,200}", kyc.get("raw_text", "") or "",
                   re.IGNORECASE)
    if _m:
        kyc_liquid = _parse_money(_m.group(0))["value"]

    # 2026-09-02 (Workstream 6i, item 5): an active overrides.json "liquid_savings"
    # entry (a durable, recorded adviser/SME decision, per Workstream 6d) takes
    # precedence over BOTH the Insurance Inputs sheet's own sme_override cell and
    # the KYC narrative figure for what the calculator actually uses — but the KYC
    # figure is still shown alongside it, never hidden, so a reader can see the
    # $0-vs-$55,000 disagreement being deliberately overridden, not silently
    # resolved. Applied the same way check_b4's debt block already treats an
    # other_debts override as the human's explicit reconciliation.
    override_liquid = None
    for _o in report["overrides"]:
        if _o.get("field") == "liquid_savings":
            override_liquid = _o.get("value")

    if (ff_liquid_raw is not None or kyc_liquid is not None or sme_override is not None
            or override_liquid is not None):
        if override_liquid is not None:
            chosen_source = "override"
        elif sme_override is not None:
            chosen_source = "sme_override"
        elif kyc_liquid is not None:
            chosen_source = "kyc_narrative"
        else:
            chosen_source = "fact_finder_only"
        R["liquid_savings"] = {
            "fact_finder_cell":   ff_liquid_raw,
            "kyc_stated":         kyc_liquid,
            "sme_override":       sme_override,
            "override":           override_liquid,
            "used_by_calculator": (override_liquid if override_liquid is not None else
                                   sme_override if sme_override is not None else kyc_liquid),
            "source":             chosen_source,
        }
        if kyc_liquid is not None and sme_override is not None and kyc_liquid != sme_override:
            _liq_msg = (
                f"Liquid savings conflict: KYC narrative states ${kyc_liquid:,.0f}, but a "
                f"separate SME/paraplanner override of ${sme_override:,.0f} is entered on the "
                f"needs calculator's Insurance Inputs sheet (Fact Finder cell itself: "
                f"{ff_liquid_raw!r}). The calculator will use ${sme_override:,.0f} — confirm "
                f"which figure is correct before generating.")
            D.append(_liq_msg)
            report["flags"].append(entity_model.make_flag(
                "liquid_savings_conflict", entity_model.SEVERITY_WARN, _liq_msg,
                source_values={"fact_finder_cell": ff_liquid_raw, "kyc_stated": kyc_liquid,
                               "sme_override": sme_override},
                chosen_value=sme_override))

    # Entity model (Workstream 3): super_fund, insurer, policy_owner and
    # premium_funding_method are kept as separate fields throughout — never
    # concatenated. Group cover inside a super fund is a cover item ON that fund
    # (structure='group'); a standalone insurer's policy is a wholly separate entity
    # whose premium_funding_method records the rollover/personal funding source.
    _super_fund_entities = []
    for _f in data.get("_funds_data", []):
        _cover = []
        for _cover_type, _key in (("life", "life"), ("tpd", "tpd"), ("ip", "ip_month")):
            _sv = _f.get(_key)
            if _sv:
                _cover.append(entity_model.make_cover_item(
                    _cover_type, _money(_sv), premium=_f.get("premiums") or None, structure="group"))
        _super_fund_entities.append(entity_model.make_super_fund(
            _f.get("name") or "", balance=_f.get("balance") or None,
            fund_type=_f.get("type") or None, cover=_cover))

    _standalone_policies = []
    _cover_summary_paths = docs.get("existing_cover_summary") or []
    if _cover_summary_paths:
        try:
            _prepare_file_for_read(_cover_summary_paths[0])
            with open(_cover_summary_paths[0], "rb") as _f:
                _insurer, _raw_policies = read_existing_cover_summary(_f.read(), path=_cover_summary_paths[0])
            _standalone_policies = entity_model.policies_from_cover_summary(_insurer, _raw_policies)
        except Exception as _exc:
            # Never swallow this silently — a failed read here (e.g. the file wasn't
            # yet fully synced from OneDrive/SharePoint) previously left the client's
            # existing standalone policy out of the entity model with no signal at all.
            print(f"  ⚠️  WARNING: Could not read existing cover summary "
                  f"{os.path.basename(_cover_summary_paths[0])!r}: {_exc}. CurrentInsurer and "
                  f"existing-policy figures may be missing or fall back to a [FLAG: ...] default.",
                  file=sys.stderr, flush=True)

    # 2026-09-02 (Workstream 6e): fold in any insurer named in a Fact Finder
    # fund-name slot (see _insurer_fund_column_policies above) — these are the
    # ONLY source of CurrentInsurer for a client whose external policy has no
    # cover-summary document at all. A cover-summary document just adds detail
    # (policy number, commencement date) on top of the same insurer, so skip a
    # reclassified stub entry when the cover summary already resolved that exact
    # insurer — never duplicate the same policy from two sources.
    _cover_summary_insurers = {p["insurer"].strip().lower() for p in _standalone_policies}
    for _p in data.get("_insurer_fund_column_policies", []):
        if _p["insurer"].strip().lower() not in _cover_summary_insurers:
            _standalone_policies.append(_p)

    R["entities"] = entity_model.build_entity_model(_super_fund_entities, _standalone_policies)

    # Surface the assessed insurance needs (from inscalc) so the paraplanner sees them at
    # pre-flight — helps confirm the insurance scenario and whether a quote matches the need.
    _assessed_raw = {}
    if cfg.get("inscalc_output") and os.path.exists(cfg["inscalc_output"]):
        ins = read_inscalc(cfg["inscalc_output"])
        if ins:
            R["assessed_needs"] = {k.replace("{{NeedsAnalysis", "").replace("Insurance", "")
                                    .replace("}}", ""): v for k, v in ins.items()}
        try:
            with open(cfg["inscalc_output"], encoding="utf-8") as _f:
                _inscalc_raw = json.load(_f)
            _sa = _inscalc_raw.get("strategy_a", {}) or {}
            for _k, _rec_key in (("life", "life_recommended"),
                                 ("tpd", "tpd_recommended"),
                                 ("trauma", "trauma_recommended")):
                _v = _sa.get(_rec_key)
                if _v is not None:
                    _assessed_raw[_k] = float(_v)
        except Exception:
            pass

    # 2026-09-02 (Workstream 6i, item 3): a quote-vs-assessed-need gap of 50% or
    # more is an EXTRACTION ERROR, never something for an adviser to sign off on
    # (the wrong client's quote, a badly parsed document, a stale needs figure) —
    # refuse here, before generation, rather than let soa-compliance-check's B4
    # catch it only after the draft already exists. 5-50% is a real gap requiring
    # adviser sign-off (a data_issue, not a refuse); under 5% is normal
    # underwriting variance, informational only. Mirrors automated_checks.py's
    # check_b4 tiers (B4_REFUSE_PCT / B4_FLAG_PCT) exactly — keep the two in sync.
    if cfg.get("insurance_quote") and os.path.exists(cfg["insurance_quote"]) and _assessed_raw:
        try:
            _quote_bytes = _convert_doc_to_bytes(cfg["insurance_quote"])
            _quote_subs = read_omnilife_quote(_quote_bytes)
            _quote_map = {"life": "{{r1}}", "tpd": "{{r2}}", "trauma": "{{r4}}"}
            for _cover, _code in _quote_map.items():
                if _cover not in _assessed_raw:
                    continue
                _qv = _parse_money(_quote_subs.get(_code))["value"]
                if _qv is None:
                    continue
                _expected = _assessed_raw[_cover]
                _gap = abs(_qv - _expected)
                if _gap <= 1 or not _expected:
                    continue
                _pct = _gap / _expected
                if _pct >= 0.50:
                    report["refuse_reason"] = (
                        f"{_cover.upper()} quote/needs gap is {_pct:.1%} (quoted "
                        f"${_qv:,.0f} vs assessed ${_expected:,.0f}) — 50% or more is "
                        f"treated as an extraction error, never a judgement call "
                        f"(confirm the quote belongs to this client and inscalc's "
                        f"figures are current before preflight can proceed)."
                    )
                    report["ready_to_generate"] = False
                    report["summary"] = "REFUSED — " + report["refuse_reason"]
                    return report
                elif _pct >= 0.05:
                    D.append(f"{_cover.upper()} quote/needs gap: quoted ${_qv:,.0f} vs "
                             f"assessed ${_expected:,.0f} ({_pct:.1%}) — adviser sign-off "
                             f"required before relying on the quote.")
        except Exception:
            pass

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
        return _parse_money(v)["value"] or 0.0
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

    # Best-effort: ask macOS's OneDrive file provider to materialise the file we
    # just wrote. A file just landed via os.replace() into a synced folder can
    # briefly deadlock (OSError errno 11, EDEADLK) on the very next open() —
    # anything downstream that immediately copies or reads this output back (a
    # Teams attachment step, a review pass) can hit that race. This doesn't
    # eliminate it (the deadlock is a kernel/provider timing issue outside our
    # control), but requesting hydration right away narrows the window. Never
    # raises or blocks the run — a missing/failed `brctl` is silently ignored.
    if sys.platform == "darwin":
        try:
            import subprocess as _sp
            _sp.run(["brctl", "download", dest], check=False,
                    stdout=_sp.DEVNULL, stderr=_sp.DEVNULL, timeout=5)
        except Exception:
            pass


def _run_generate_joint(config):
    """One SOA for both partners of a couple (newsoatool/JOINT_SOA_PLAN.md).

    Each partner's SOA (and OFA) is generated by the normal single-person pipeline into
    <output_dir>/joint_parts/<Person>/, then joint_soa.assemble() combines the two SOAs:
    shared household sections once, per-person sections for each partner. Top-level config
    keys are household defaults; each "people" entry overrides them for that person."""
    import glob as _glob
    import shutil as _shutil
    import joint_soa

    folder = config.get("client_folder") or ""
    people = [dict(p) if isinstance(p, dict) else {"person": str(p)} for p in (config.get("people") or [])]
    if not people and folder:
        found = [pp["name"] for pp in autodiscover_client(folder).get("_people", []) if pp.get("name")]
        people = [{"person": n} for n in found]
    if len(people) != 2:
        print(f"ERROR: a joint SOA needs exactly two people; got {len(people)} "
              f"({', '.join(p.get('person', '?') for p in people) or 'none found'}). "
              f"Set \"people\" in the config.", file=sys.stderr)
        sys.exit(1)

    base_out = config.get("output_dir") or (os.path.join(folder, "Brightly") if folder else "")
    if not base_out:
        print("ERROR: a joint SOA needs client_folder or output_dir", file=sys.stderr)
        sys.exit(1)
    parts = []
    for p in people:
        sub = {k: v for k, v in config.items() if k not in ("joint", "people")}
        sub.update(p)
        if not sub.get("person") and sub.get("fact_finder"):
            sub["person"] = _fact_finder_person(sub["fact_finder"])
        who = sub.get("person") or "Person"
        slug = re.sub(r"[^\w\-]", "_", who).strip("_") or "Person"
        sub["output_dir"] = os.path.join(base_out, "joint_parts", slug)
        os.makedirs(sub["output_dir"], exist_ok=True)
        # Output names carry today's date, so a re-run overwrites: take what this run wrote.
        _t0 = time.time() - 1
        print(f"\n=== Joint SOA: generating {who}'s part ===", flush=True)
        _run_generate(sub)
        new = [h for h in _glob.glob(os.path.join(sub["output_dir"], "*.docx")) if os.path.getmtime(h) >= _t0]
        soa = max((h for h in new if os.path.basename(h).startswith("SOA_Draft_")), key=os.path.getmtime, default="")
        ofa = max((h for h in new if os.path.basename(h).startswith("OFA_Draft_")), key=os.path.getmtime, default="")
        if not soa:
            print(f"ERROR: no SOA draft was produced for {who}", file=sys.stderr)
            sys.exit(1)
        # Label with the fullest name on record (the KYC note usually carries middle names).
        full = sub.get("person") or who
        _kp = _kyc_note_person(sub["kyc_note"]) if sub.get("kyc_note") and os.path.exists(sub["kyc_note"]) else ""
        if _kp and _person_key(_kp) == _person_key(full) and len(_kp) > len(full):
            full = _kp
        parts.append({"name": full, "soa": soa, "ofa": ofa})

    names = [p["name"] for p in parts]
    slug = "_and_".join(re.sub(r"[^\w\-]", "_", n).strip("_") for n in names)
    out_path = os.path.join(base_out, f"SOA_Draft_Joint_{slug}_{date.today().strftime('%Y%m%d')}.docx")
    report = joint_soa.assemble([p["soa"] for p in parts], names, out_path)
    print(f"OUTPUT: {out_path}", flush=True)
    for p in parts:
        if p["ofa"]:
            dest = os.path.join(base_out, os.path.basename(p["ofa"]))
            _shutil.copyfile(p["ofa"], dest)
            print(f"OUTPUT: {dest}", flush=True)
    print(f"JOINT_REPORT: {json.dumps(report)}", flush=True)
    return {"soa": out_path, "parts": parts, "report": report}


def _run_generate(config):
    # ── Joint SOA for a couple (newsoatool/JOINT_SOA_PLAN.md) ────────────────
    if config.get("joint"):
        return _run_generate_joint(config)

    # ── One-instruction mode: "run soatool on [client]" ──────────────────────
    # If a client_folder is given, auto-discover the input files and KYC-derived
    # settings. Explicit config keys still win.
    if config.get("client_folder"):
        # A couple's folder holds both partners' files: the person comes from config "person",
        # else from an explicitly given Fact Finder. Never silently pick one partner.
        _person = config.get("person") or (
            _fact_finder_person(config["fact_finder"]) if config.get("fact_finder") else "") or None
        discovered = autodiscover_client(config["client_folder"], person=_person)
        if discovered.get("_people_unresolved") and not (config.get("fact_finder") and config.get("kyc_note")):
            print(f"ERROR: {discovered['_people_unresolved']}", file=sys.stderr)
            sys.exit(1)
        discovered.pop("_people_unresolved", None)
        if discovered.get("person"):
            config["person"] = discovered["person"]   # the resolved full name (overrides, labels)
        print("Auto-discovered from client folder:", flush=True)
        for k in ("fact_finder", "kyc_note", "inscalc_output", "insurance_quote",
                  "platform", "model", "risk_profile", "scenario", "acclaim"):
            if k in discovered:
                print(f"  {k}: {discovered[k]}", flush=True)
        for k, v in discovered.items():
            config.setdefault(k, v)

    # Practice (CAR): config "practice" (default brightday) picks the SOA/OFA templates, practice name,
    # adviser details and brand colours from shared/practices.json.
    config["practice"] = _practice.key(config.get("practice"))
    _practice.apply_chart_palette(config["practice"])

    # Default to the practice's master template bundled with the skill, so "run soatool on [client]"
    # needs only the client folder (+ scenario). Explicit soa_template still wins.
    if not config.get("soa_template"):
        _bundled_master = _practice.template(config["practice"], "soa")
        if os.path.exists(_bundled_master):
            config["soa_template"] = _bundled_master

    # Default to the bundled OFA template so every SOA run also produces the Ongoing
    # Fee Agreement (new business always has an ongoing fee arrangement). Explicit
    # ofa_template still wins; drop the bundled file to opt out of automatic OFAs.
    # A practice without its own OFA template gets none (the bundled OFA is Brightday's).
    if not config.get("ofa_template"):
        _bundled_ofa = _practice.template(config["practice"], "ofa")
        if _bundled_ofa and os.path.exists(_bundled_ofa):
            config["ofa_template"] = _bundled_ofa
        elif not _bundled_ofa:
            print(f"[practice] {config['practice']}: no OFA template bundled, so no OFA is generated", flush=True)

    # ── Hydrate OneDrive inputs before any read ──────────────────────────────
    # OneDrive "Files On-Demand" leaves files as cloud-only placeholders that
    # appear in listings but whose bytes are not local; headless reads then get
    # a stub or raise EDEADLK. Force each resolved input local first, so we fail
    # loudly ("cloud-only, sync pending") rather than silently degrading.
    try:
        from onedrive_hydrate import ensure_hydrated
        for _key, _minb in (("fact_finder", 1024), ("kyc_note", 1024),
                            ("soa_template", 1024), ("ofa_template", 1024),
                            ("inscalc_output", 1), ("insurance_quote", 1),
                            ("allocation_xlsx", 1024)):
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
    no_tpd         = bool(config.get("no_tpd",         False))
    no_salsac      = bool(config.get("no_salsac",      False))
    insurance_only = bool(config.get("insurance_only", False))
    goals_cfg      = config.get("goals", {})

    output_dir = config.get("output_dir") or os.path.dirname(os.path.abspath(ff_path))
    os.makedirs(output_dir, exist_ok=True)

    # A Fact Finder and KYC note for different people (only possible via explicit paths).
    if config.get("kyc_note") and os.path.exists(config.get("kyc_note") or ""):
        _ffp, _kp = _fact_finder_person(ff_path), _kyc_note_person(config["kyc_note"])
        if _ffp and _kp and _person_key(_ffp) != _person_key(_kp):
            print(f"⚠️  The Fact Finder is {_ffp}'s but the KYC note is {_kp}'s — "
                  f"they must be the same person's. Check the config.", file=sys.stderr, flush=True)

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
    fee_current_total = None
    fee_recommended_total = None
    fee_scenario_path = config.get("fee_scenario", "")
    allow_missing_fee = bool(config.get("allow_missing_fee_comparison", False))
    if fee_scenario_path and os.path.exists(fee_scenario_path):
        # A fee scenario was supplied, so the SOA's product-replacement cost disclosure
        # (s947D) is meant to be driven by real numbers. If we CANNOT compute them, HARD
        # STOP rather than silently emit an SOA with an unresolved/again-manual cost note.
        # Re-run with "allow_missing_fee_comparison": true to proceed deliberately.
        def _fee_stop(reason):
            if allow_missing_fee:
                print(f"⚠️  Fee comparison NOT computed ({reason}). Proceeding WITHOUT it "
                      f"because allow_missing_fee_comparison=true — the s947D cost note and "
                      f"the {{{{PlatformProductTable}}}}/{{{{PlatformFeeTable}}}} will be left "
                      f"for manual completion.", file=sys.stderr, flush=True)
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
                fee_current_total = _ev["current_total"]
                fee_recommended_total = _ev["recommended_total"]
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
    _override_entries = overrides_for_person(load_overrides(config.get("client_folder")), config.get("person"))
    _ff_overrides = collect_ff_overrides(config.get("ff_overrides"), _override_entries)
    _data_overrides = collect_data_overrides(config.get("data_overrides"), _override_entries)
    data, conditionals = read_fact_finder(
        ff_bytes, risk_profile, no_insurance,
        no_trauma_flag=no_trauma,
        no_tpd_flag=no_tpd,
        no_salsac_flag=no_salsac,
        insurance_only_flag=insurance_only,
        scenario=scenario,
        goal_overrides=goal_overrides,
        rollover_type=rollover_type,
        platform=config.get("platform", ""),
        acclaim=acclaim_flag,
        dash_costs_more=dash_costs_more,
        ff_overrides=_ff_overrides,
    )
    data["_fee_result"] = fee_result
    data["_fee_current_total"] = fee_current_total
    data["_fee_recommended_total"] = fee_recommended_total

    # Adviser overrides (Brightly/overrides.json, Workstream 6d) — applied to the
    # small set of data codes with a direct 1:1 field mapping, so a hand correction
    # made once (e.g. a re-parsed income figure) survives every future re-run of
    # this exact fill step, not just inscalc's own needs-analysis figures.
    _overrides = overrides_by_field(overrides_for_person(load_overrides(config.get("client_folder")), config.get("person")))
    if "annual_gross_income" in _overrides:
        data["{{ClientSalary}}"] = f"${_overrides['annual_gross_income']['value']:,.0f}"

    # Master template context (two-axis rule): the adviser picks the MODEL; the risk
    # profile is derived elsewhere. Fall back to risk_profile as the model if no explicit
    # "model" is given (back-compat with the per-template flow).
    data["_platform"]   = config.get("platform", "")
    _model_val          = config.get("model") or risk_profile or ""
    data["_model"]      = _model_val
    data["_alloc_xlsx"] = config.get("allocation_xlsx", "")

    # Commission structure — rate x premium, then licensee split. Config-overridable
    # (commission_upfront_rate / commission_ongoing_rate / commission_licensee_split);
    # defaults to the Brightday standard (DEFAULT_COMMISSION_RATES) when not given.
    data["_commission_rates"] = {
        "upfront_rate":   config.get("commission_upfront_rate",   DEFAULT_COMMISSION_RATES["upfront_rate"]),
        "ongoing_rate":   config.get("commission_ongoing_rate",   DEFAULT_COMMISSION_RATES["ongoing_rate"]),
        "licensee_split": config.get("commission_licensee_split", DEFAULT_COMMISSION_RATES["licensee_split"]),
    }

    # Master-template two-axis codes (introduced when the prose was tokenised):
    #   {{RiskProfile}} / {{RiskProfileLower}} — the client's risk profile classification
    #   {{ModelName}}    / {{ModelNameLower}}   — the recommended Pearl model
    # Paraplanner request (#5): when the KYC's risk profile and the recommended
    # model sleeve are two DIFFERENT things (e.g. KYC profile "High Growth", model
    # "High Conviction" — the high-conviction construction of the High Growth
    # profile), show both: "High Growth – High Conviction".
    # 2026-09-02 (Workstream 6g): this must NOT fire when the KYC's own risk_profile
    # field already states the model verbatim (e.g. risk_profile IS "High
    # Conviction") — that produced "High Growth – High Conviction" for a client
    # whose KYC never said "High Growth" at all (the Lange case), when the correct,
    # unambiguous reading is simply "High Conviction". Use the KYC profile verbatim
    # and append the model only when it's genuinely a DIFFERENT term.
    _is_conviction = "conviction" in (str(_model_val) + " " + str(risk_profile or "")).lower()
    _rp_clean = (risk_profile or "").strip()
    _model_clean = (_model_val or "").strip()
    if (_model_clean and _rp_clean
            and _model_clean.lower() not in _rp_clean.lower()
            and _rp_clean.lower() not in _model_clean.lower()):
        data["{{RiskProfile}}"] = f"{_rp_clean} – {_model_clean}"
    else:
        data["{{RiskProfile}}"] = _rp_clean
    data["{{RiskProfileLower}}"] = (risk_profile or "").lower()
    data["{{ModelName}}"]        = _model_val
    data["{{ModelNameLower}}"]   = _model_val.lower()

    # Draft risk-profile justification bullet (replaces the old "⚑ set out the reasons" prompt
    # and the "Justification2" placeholder). Profile-appropriate wording the adviser can refine.
    _rp = (risk_profile or "").lower()
    if _is_conviction:
        _just = ("you are seeking to maximise long-term capital growth and indicated you are "
                 "comfortable accepting higher short-term volatility in pursuit of that objective, "
                 "consistent with your timeframe to retirement. The High Conviction approach sits "
                 "within the High Growth risk profile: it holds a more concentrated, actively-managed "
                 "set of high-conviction positions, which suits your long investment horizon and your "
                 "preference to pursue stronger long-term returns while accepting the greater "
                 "short-term variability a more concentrated portfolio can carry.")
    elif "high" in _rp or "conviction" in _rp:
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
    # the master template regardless of marital status — Brightly's own review
    # annotation flagged this as wrong for single/de facto clients on real runs
    # (found across several real single/de facto clients with no spouse, while
    # triaging the most recent SOAs). Derive the correct example (or drop it
    # entirely) from the same {{MaritalStatus}} field DeleteIfSingle/DeleteIfCouple
    # already use.
    data["{{BeneficiaryExampleClause}}"] = _beneficiary_example_clause(
        data.get("{{MaritalStatus}}", ""))

    # Current-holdings data Brightly reads from a super statement / screenshot flows in here:
    #   current_option     -> the current fund's investment option (performance table)
    #   current_5yr_return -> its 5-year annualised net return (performance table)
    # Left blank (red for the adviser) if not supplied.
    if config.get("current_option"):
        data["{{CurrentInvestmentOption}}"] = str(config["current_option"])
    else:
        # 2026-09-02 (Workstream 6i, item 6): no super statement/screenshot was
        # auto-parsed for the current investment option — before falling to the
        # generic "[FLAG: CurrentInvestmentOption]" safety net, try the KYC note's
        # own prose (a real KYC frequently states this directly, e.g. "holding a
        # balance of $359,073.66 in the Mercer SmartPath (Born 1984-1988)
        # investment option"). Only the safety net's FLAG fires if the KYC has
        # nothing either.
        _opt_m = re.search(
            r"in the [\w\s]*?([A-Z][\w\s()–-]{3,60}?) investment option",
            kyc_data.get("raw_text", "") or "")
        if _opt_m:
            data["{{CurrentInvestmentOption}}"] = _opt_m.group(1).strip()
    if config.get("current_5yr_return"):
        data["{{Current5yrReturn}}"] = str(config["current_5yr_return"])

    # Platform/product display names (fixes wrong-platform wording in the master, which is
    # cut from a Pearl X base). Client documents use ONLY "Pearl Lite", "Pearl X" and
    # "Pearl Plus" — never the SAA/DAA labels that DASH and the fact-sheet filenames use
    # (Brightday, 2026-11-06; qacheck E4 flags them). Input may still say SAA/DAA (e.g. a
    # config or KYC copied from DASH), so map it. The non-MDA comparator is Pearl Lite.
    _disp = pearl_display_name(config.get("platform", ""))
    _model_val = re.sub(r'\s*\((?:SAA|DAA)\)\s*', ' ', str(_model_val or "")).strip()
    data["{{PlatformName}}"]       = _disp
    data["{{RecommendedProduct}}"] = f"{_disp} {_model_val}".strip()
    data["{{NonMDAComparator}}"]   = f"Pearl Lite {_model_val}".strip()
    # Pearl Lite (non-MDA) Recommendation 2 wording (paraplanner request, 1 Dec 2026): the finalised Pearl Lite v2.3
    # templates' sentences; High Conviction describes the concentrated, high-conviction portfolio.
    _lite = _advice_blocks().get("pearl_lite", {})
    _lite_key = pearl_lite_model_key(_model_val or risk_profile)
    data["{{LitePortfolioSentence}}"] = (_lite.get("rec2_sentence", {}).get(_lite_key)
                                         or _lite.get("rec2_sentence", {}).get("default", ""))
    data["{{LiteLowTurnoverSentence}}"] = _lite.get("rec2_low_turnover", "")
    data["{{ATPDocumentsTail}}"]   = atp_documents_tail(config.get("platform", ""))

    # Pearl Performance Fee insert: the profile and benchmark named in "How it is calculated", and the line on when the
    # fee starts. Wording lives in shared/pearl_performance_fee.json; config `performance_fee_start` overrides the
    # start sentence. A profile Pearl has no benchmark for is left as a red adviser prompt rather than guessed.
    from risk_profiles import performance_fee_profile as _pf_profile
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "shared", "pearl_performance_fee.json"), encoding="utf-8") as _f:
        _pfw = json.load(_f)
    _pf_name, _pf_key = _pf_profile(risk_profile, _model_val)
    data["{{PerformanceFeeProfile}}"]   = _pf_name or "[adviser: risk profile]"
    data["{{PerformanceFeeBenchmark}}"] = (_pfw["benchmarks"][_pf_key] if _pf_key
                                           else "[adviser: S&P Blended Equity and Bond index for this risk profile]")
    data["{{PerformanceFeeStart}}"]     = str(config.get("performance_fee_start") or _pfw["start_sentence"])

    # ── Auto-derive the fee comparison when no fee_scenario was supplied ──────────
    # A plain "run newsoatool on [client]" (no hand-built fee_scenario) must still fill the
    # {{PlatformFeeTable}} / {{PlatformProductTable}} tables — otherwise those markers leak into
    # the client document. The RECOMMENDED side (DASH + Pearl model + 1.1% adviser fee) is fully
    # derivable; the CURRENT side uses the client's fund + balance and an ICR (from config
    # "current_icr", else a default the paraplanner verifies — it renders in red).
    # _matched_key/_cur_name are surfaced via REVIEW_CONTEXT below (even when this block never
    # runs, e.g. an explicit fee_scenario was supplied) so Step 5.5's standalone fee-comparison
    # invocation can reuse the SAME resolved fund identity instead of re-identifying it from the
    # Fact Finder independently — two separate lookups for one fund risk silently disagreeing.
    _matched_key, _cur_name = None, None
    if fee_result is None and _fee_int is not None:
        try:
            _bal = float(str(data.get("_inflation_balance") or 0) or 0)
            # Fee data is keyed WITHOUT any (SAA)/(DAA) suffix ("Pearl Lite Balanced",
            # "Pearl X Growth"). {{RecommendedProduct}} no longer carries one (client documents
            # use Pearl Lite / X / Plus only); the strip stays as a guard for a hand-set value.
            _rec_portfolio = re.sub(r'\s*\((?:SAA|DAA)\)\s*', ' ',
                                    (data.get("{{RecommendedProduct}}", "") or "")).strip()
            _rec_portfolio = re.sub(r'\s{2,}', ' ', _rec_portfolio)
            _cur_name = (data.get("{{CurrentSuperFunds}}", "") or "").strip() or "Current fund"
            # Try to match the current fund to its REAL, verified platform_fees.json entry
            # (e.g. "REST" / "AustralianSuper" -> rest_super_accum / australiansuper_accum)
            # before ever falling back to a guess. This used to always build a bare
            # custom_fees block with fixed_fee_pa=0 and no admin_tiers for EVERY current
            # fund — silently dropping the entire administration fee (both the sliding %
            # and the flat $) even for funds already fully configured in platform_fees.json,
            # and using a flat 0.85% ICR guess instead of the fund's own real default —
            # reported live: a Rest Super current-side table showing $0.00 admin and an
            # inflated 0.85% investment fee instead of the real ~$363 admin (0.19% + $78)
            # and 0.47% ICR. Resolving the real product fixes both at once.
            _matched_key = _fee_int.resolve_current_product(_cur_name)
            if _bal > 0 and _rec_portfolio and _matched_key:
                _cur_account = {"product": _matched_key, "balance": _bal}
                _icr_note = f"verified {_matched_key} fee schedule"
                # Only override the matched product's own (accurate) default ICR if the
                # paraplanner explicitly supplied one — never with the old blanket guess.
                if "current_icr" in config:
                    _cur_icr = float(config["current_icr"])
                    _cur_account["investments"] = [
                        {"name": "current option", "weight": 1.0, "icr_pct": _cur_icr}]
                    _icr_note += f", ICR overridden to {_cur_icr*100:.2f}%"
                _auto = {"client": data.get("{{ClientFullName}}", ""), "columns": [
                    {"label": f"Current — {_cur_name}", "accounts": [_cur_account]},
                    {"label": "Recommended — DASH Super Simplifier",
                     "accounts": [{"product": "dash_super_simplifier", "balance": _bal,
                        "pearl_portfolio": _rec_portfolio, "adviser_fees": {"ongoing_pct": 0.011}}]}]}
                # Partial rollover: the client keeps a residual in the current fund to preserve
                # existing insurance cover, so the fee comparison must include that fund's ongoing
                # fees on the retained balance (the recommended platform only holds the remainder).
                # The retention floor matches the holdings table's split so the two reconcile.
                if rollover_type == "Partial":
                    _floor = float(getattr(_holdings, "DEFAULT_RETENTION", 10000.0)
                                   if _holdings is not None else 10000.0)
                    _auto["partial_rollover"] = {"retention_floor": _floor}
                _ev = _fee_int.evaluate_scenario(_auto)
                if _ev:
                    fee_result = _ev["result"]
                    dash_costs_more = _ev["dash_costs_more"]
                    fee_current_total = _ev["current_total"]
                    fee_recommended_total = _ev["recommended_total"]
                    data["_fee_result"] = fee_result
                    data["_fee_current_total"] = fee_current_total
                    data["_fee_recommended_total"] = fee_recommended_total
                    conditionals["DeleteIfDashCostsMore"] = (dash_costs_more is True)
                    conditionals["DeleteIfDashCheaper"]   = (dash_costs_more is False)
                    print(f"Fee comparison (auto-derived): current ${_ev['current_total']:,.0f} vs "
                          f"recommended ${_ev['recommended_total']:,.0f} p.a. "
                          f"({_icr_note}) → dash_costs_more={dash_costs_more}", flush=True)
            elif _bal > 0 and _rec_portfolio and not _matched_key:
                # No confident match — do NOT guess an admin fee for an unrecognised fund.
                # Leave fee_result as None; the existing safety net below replaces the
                # {{PlatformFeeTable}}/{{PlatformProductTable}} markers with a red adviser
                # prompt instead of a raw leaked marker or (worse) confidently wrong numbers.
                print(f"[fee-comparison-auto] no confident product match for current fund "
                      f"'{_cur_name}' in platform_fees.json — leaving the fee table for manual "
                      f"completion rather than assume its admin fee.", file=sys.stderr, flush=True)
        except Exception as e:
            print(f"[fee-comparison-auto] skipped: {e}", file=sys.stderr)

    # Recommended-performance figure = factsheet 5-year gross return NET of the managed-account
    # fee (factsheet returns are before fees). Shown as a single net figure — the paraplanner
    # does not want the "gross - fee" arithmetic left on the page.
    # 2026-11-16: this block read `_pl` after the Pearl-names change (#50) removed the line that set
    # it, so it raised NameError on every run and the bare except left {{ModelPerformance}} blank in
    # every SOA. The platform is now read here, and a failure is reported instead of swallowed.
    try:
        _pl = str(config.get("platform", "") or "").strip().lower()
        _plat_key = ("Pearl Lite" if ("lite" in _pl or "saa" in _pl)
                     else "Pearl Plus" if "plus" in _pl else "Pearl X")
        _pr_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pearl_returns.json")
        with open(_pr_path, encoding="utf-8") as _prf:
            _pe = json.load(_prf).get(f"{_plat_key}|{_model_val}")
        if _pe and _pe.get("return_5yr") is not None:
            _mg = _pe.get("mgt_fee")
            _net = _pe["return_5yr"] - _mg if _mg is not None else _pe["return_5yr"]
            data["{{ModelPerformance}}"] = f"{_net:.2f}% p.a."
        else:
            print(f"⚠️  [model-performance] no 5-year return in pearl_returns.json for "
                  f"'{_plat_key}|{_model_val}' — {{{{ModelPerformance}}}} left for the adviser.",
                  file=sys.stderr, flush=True)
    except Exception as _mp_err:
        print(f"⚠️  [model-performance] could not fill {{{{ModelPerformance}}}}: {_mp_err!r}",
              file=sys.stderr, flush=True)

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
            # Validate the .doc conversion actually yields a complete OMNILife quote; a degraded
            # conversion (mangled tables) is the cause of quotes parsing to only 1 insurer.
            quote_bytes = _convert_doc_to_bytes(ins_quote_path, validate=_omnilife_quote_complete)
            _rec_insurer_override = get_override_value(
                overrides_for_person(load_overrides(config.get("client_folder")), config.get("person")), "recommended_insurer")
            quote_subs  = read_omnilife_quote(quote_bytes, recommended_override=_rec_insurer_override)
            if quote_subs.get("_recommended_insurer_ambiguous"):
                # 2026-09-02 (Workstream 6f): more than one insurer in the comparison,
                # no in-document "recommended" marker, and no overrides.json entry
                # naming one — never guess from row order or price (the Lange
                # incident: a 3-insurer table with no marker silently took row 1,
                # the cheapest, not the one actually chosen). Leave every
                # recommended-insurer code unresolved (falls to its normal
                # "[FLAG: ...]" safety net) and say exactly what's needed.
                print(
                    f"  ⚠️  RECOMMENDED INSURER AMBIGUOUS: the quote compares "
                    f"{len(quote_subs.get('_recommended_insurer_candidates', []))} insurers "
                    f"({', '.join(quote_subs.get('_recommended_insurer_candidates', []))}) with no "
                    f"'recommended' marker in the document. Add a \"recommended_insurer\" entry "
                    f"to {config.get('client_folder', '<ClientFolder>')}/Brightly/overrides.json "
                    f"naming the adviser's actual choice, then re-run.",
                    file=sys.stderr, flush=True,
                )
                quote_subs = {}
            meta        = quote_subs.pop("_quote_meta", {}) if quote_subs else {}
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
                if quote_subs.get("_recommended_insurer_defaulted_cheapest"):
                    print(
                        f"  ⚠️  RECOMMENDED INSURER = CHEAPEST (no 'recommended' marker, no override): "
                        f"{quote_subs['_recommended_insurer_defaulted_cheapest']}. Tell the paraplanner; "
                        f"if the adviser wants a different insurer, they record it in "
                        f"Brightly/overrides.json \"recommended_insurer\" and re-run. Do NOT choose "
                        f"an insurer yourself.", flush=True)
                _nc = quote_subs.get("_recommended_not_cheapest")
                if _nc:
                    _diff = _nc["recommended_premium"] - _nc["cheapest_premium"]
                    data["_insurer_choice_note"] = {
                        "search_text": "is cheaper than the two listed insurers we have compared against",
                        "reason": (f"{_nc['recommended']} was recommended but is not the cheapest quoted "
                                   f"insurer: {_nc['cheapest']} is ${_diff:,.2f} a year cheaper "
                                   f"(${_nc['cheapest_premium']:,.2f} vs ${_nc['recommended_premium']:,.2f} "
                                   f"after rebate). This paragraph says the recommended insurer is cheaper "
                                   f"— the adviser must give the actual reason for the choice."),
                    }
                    print(f"  ⚠️  {data['_insurer_choice_note']['reason']}", flush=True)
                # Loud warning if the parse looks INCOMPLETE — the .doc conversion likely
                # degraded, so the insurer comparison may be missing alternatives / scores.
                n_sum = meta.get("insurers_in_summary", 0)
                n_pop = meta.get("insurers_populated", 0)
                issues = []
                if not meta.get("recommended_score"):
                    issues.append("recommended feature score missing")
                if n_sum and n_pop < n_sum:
                    issues.append(f"only {n_pop} of {n_sum} insurers populated")
                if n_sum <= 1:
                    issues.append("only 1 insurer parsed from the comparison")
                if issues:
                    print("  ⚠️  INSURANCE QUOTE READ INCOMPLETELY (" + "; ".join(issues) + "). "
                          "The .doc→.docx conversion likely degraded — the insurer comparison "
                          "table may show fewer insurers than the quote. Verify LibreOffice is "
                          "installed/working, or re-save the OMNILife quote as .docx, then re-run.",
                          file=sys.stderr, flush=True)
            else:
                print("  ⚠️  WARNING: Insurance quote found but NO fields extracted — the .doc "
                      "conversion failed or the format is unrecognised. The insurer comparison "
                      "will be blank/prompts. Install/verify LibreOffice or re-save as .docx.",
                      file=sys.stderr, flush=True)
        except Exception as exc:
            print(f"  ⚠️  WARNING: Could not process insurance quote: {exc}", file=sys.stderr, flush=True)
    elif ins_quote_path:
        print(f"WARNING: Insurance quote not found at {ins_quote_path!r} — skipping",
              file=sys.stderr)

    # {{CurrentInsurer}} resolves from the entity model's existing-cover-summary document —
    # a standalone insurer's EXISTING policy (read_existing_cover_summary(), Workstream 3),
    # entirely separate from the OMNILife quote above (a NEW recommended policy). Never a
    # template default or a hand-typed guess — that produced a wrong insurer name on a real
    # client's draft.
    # 2026-09-02 (Workstream 6e): a cover-summary document only ADDS detail (policy
    # number, commencement date) — it is not the only source. When no such document
    # exists at all (e.g. only a PDF Certificate of Currency that isn't found, or no
    # document whatsoever), fall back to the entity model's own insurer-fund-column
    # reclassification (read_fact_finder()'s _insurer_fund_column_policies — the
    # SAME insurer name a paraplanner recorded in a second fund-name slot on the
    # Fact Finder itself, per KNOWN_INSURERS). Only the "[FLAG: CurrentInsurer]"
    # default remains when NEITHER source names an insurer.
    _quote_needs_mismatch_flags = []
    try:
        _cur_root = _find_client_root(ff_path, data.get("{{ClientFirstName}}", ""),
                                       data.get("{{ClientLastName}}", ""))
        _cur_docs, _ = scan_client_documents(_cur_root) if _cur_root else ({}, [])
        _cover_paths = _cur_docs.get("existing_cover_summary") or []
        _cur_insurer, _cur_raw_policies = "", []
        # Config override wins over both auto-detection paths — for a client whose
        # insurer is named only in the KYC/conversation-notes narrative (no cover-
        # summary document, no fund-column entry to reclassify), neither auto-path
        # can ever find it. Found on a real client whose external insurer's name
        # only appeared in her KYC, never in the Fact Finder itself.
        if config.get("current_insurer"):
            _cur_insurer = str(config["current_insurer"])
            print(f"Current insurer (from config override): {_cur_insurer}", flush=True)
        if not _cur_insurer and _cover_paths:
            _prepare_file_for_read(_cover_paths[0])
            with open(_cover_paths[0], "rb") as _f:
                _cur_insurer, _cur_raw_policies = read_existing_cover_summary(
                    _f.read(), path=_cover_paths[0])
            if _cur_insurer:
                print(f"Current insurer (from {os.path.basename(_cover_paths[0])}): "
                      f"{_cur_insurer}", flush=True)
        if not _cur_insurer:
            _fund_col_policies = data.get("_insurer_fund_column_policies") or []
            if _fund_col_policies:
                _cur_insurer = _fund_col_policies[0]["insurer"]
                print(f"Current insurer (from Fact Finder fund-name column, no "
                      f"cover-summary document found): {_cur_insurer}", flush=True)
        if _cur_insurer:
            data["{{CurrentInsurer}}"] = _cur_insurer
        # Feeds the "[Monthly/ Quarterly/Six Monthly/Annually]" bracket-placeholder
        # resolver below (premium frequency) — a rollover-funded policy's premium is
        # deducted annually alongside the rollover, everything else defaults to monthly.
        data["_policy_funding_methods"] = [
            rp.get("funding", "") for rp in (_cur_raw_policies or [])]
        # 2026-09-02 (Workstream 6i, item 4): the cover-summary/certificate reader
        # doesn't always yield a funding method (a PDF Certificate of Currency,
        # unlike a structured docx cover summary, has no "Funding" field at all —
        # see _read_cover_summary_pdf). When it's empty, fall back to the KYC's own
        # insurance narrative, which frequently states this in prose (e.g. "funded
        # via rollover from your Mercer super") — the entity model's real source
        # for this fact when no structured document has it.
        data["_kyc_insurance_narrative"] = (kyc_data.get("goals", {}) or {}).get("insurance", "")
    except Exception as e:
        print(f"[current-insurer] skipped: {e}", flush=True)

    # Cross-check the OMNILife quote's recommended sums insured against inscalc's assessed
    # needs (both now sitting in `data`, from the two blocks above) — flag, don't silently
    # trust, a quote whose sums insured don't match what was actually assessed as needed.
    def _dollarnum(v):
        return _parse_money(v)["value"]

    _QUOTE_VS_NEEDS = [
        ("Life",   "{{r1}}", "{{NeedsAnalysisLifeInsurance}}"),
        ("TPD",    "{{r2}}", "{{NeedsAnalysisTPD}}"),
        ("Trauma", "{{r4}}", "{{NeedsAnalysisTrauma}}"),
    ]
    for _label, _quote_code, _needs_code in _QUOTE_VS_NEEDS:
        _q = _dollarnum(data.get(_quote_code))
        _n = _dollarnum(data.get(_needs_code))
        if _q is None or _n is None:
            continue
        # Sums insured are commonly rounded to the nearest underwriting band, so tolerate
        # a small gap; flag anything beyond that as worth the paraplanner's attention.
        if abs(_q - _n) > max(5000, _n * 0.05):
            _msg = (f"Quote/needs mismatch: the recommended quote's {_label} sum insured "
                    f"is ${_q:,.0f}, but inscalc's assessed {_label} need is ${_n:,.0f} — "
                    f"confirm the quote matches the recommended cover before relying on it.")
            print(f"  ⚠️  {_msg}", file=sys.stderr, flush=True)
            _quote_needs_mismatch_flags.append(entity_model.make_flag(
                f"quote_needs_mismatch_{_label.lower()}", entity_model.SEVERITY_WARN, _msg,
                source_values={"quote_sum_insured": _q, "inscalc_assessed_need": _n},
                chosen_value=_q))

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
        return _parse_money(s)["value"] or 0.0
    # When inscalc lifted Life to match TPD, compare against the need before the uplift.
    _sa_raw = (data.get("_inscalc_raw") or {}).get("strategy_a", {}) or {}
    _life = (((_sa_raw.get("life_assessed_need") or 0) if _sa_raw.get("life_linked_uplift_to_tpd") else 0)
             or _num(data.get("{{NeedsAnalysisLifeInsurance}}")) or _num(data.get("{{r1}}")))
    _tpd  = _num(data.get("{{NeedsAnalysisTPD}}"))          or _num(data.get("{{r2}}"))
    conditionals["DeleteIfTPDNotAboveLife"] = not (_tpd > _life > 0)

    # Intra-platform investment switch: the client is already on the platform (e.g. DASH)
    # and only the investment/sleeve changes. Strip the rollover recommendation and the
    # platform feature-comparison; the fee comparison (via fee_scenario) shows current-vs-new
    # sleeve. {{CurrentPortfolio}} names the sleeve being switched FROM.
    conditionals["DeleteIfInvestmentSwitchOnly"] = bool(config.get("investment_switch", False))
    conditionals["DeleteIfNotInvestmentSwitch"]  = not bool(config.get("investment_switch", False))

    # Partial rollover: SG stays with the retained fund unless the adviser/KYC says it goes
    # to DASH (config "sg_destination": "dash"). See the SKILL.md config table.
    _sg_to_dash = str(config.get("sg_destination") or "").strip().lower() in ("dash", "new", "platform")
    conditionals["DeleteIfSGToDash"]     = _sg_to_dash          # removes the SG-to-retained wording
    conditionals["DeleteIfSGToRetained"] = not _sg_to_dash      # removes the SG-to-DASH wording

    # Advice blocks (shared/advice_blocks.json; applied to the template by tools/apply_advice_blocks.py).
    # Disclaimers: how long the advice stays current (practice setting, 30 days until the licensee decision on
    # 30 vs 90) and the licensee named in the approved-products line and the privacy consent.
    data["{{AdviceCurrencyDays}}"] = str(config.get("advice_currency_days", 30))
    data["{{LicenseeName}}"]       = str(config.get("licensee_name", "") or "Banyan Securities Pty Ltd")
    # Adviser details (practice templates other than Brightday's carry these codes instead of a named adviser).
    for _k, _v in _practice.adviser_values(config.get("practice"), config).items():
        data["{{%s}}" % _k] = str(_v)
    # Further Advice and Service: ongoing (default: every SOA carries an ongoing fee today), fixed_term or none.
    _fs = str(config.get("further_service", "") or "ongoing").strip().lower().replace("-", "_").replace(" ", "_")
    if _fs not in ("ongoing", "fixed_term", "none"):
        _fs = "ongoing"
    conditionals["DeleteIfNotOngoingService"]    = (_fs != "ongoing")
    conditionals["DeleteIfNotFixedTermService"]  = (_fs != "fixed_term")
    conditionals["DeleteIfNotNoFurtherService"]  = (_fs != "none")
    data["{{FixedTermMonths}}"] = str(config.get("fixed_term_months", "") or "[adviser: term in months]") if _fs == "fixed_term" else ""
    data["{{CurrentPortfolio}}"] = str(config.get("current_portfolio", "") or "[adviser: current portfolio]")

    # {{ClientQuote}} — "the client's own words" for why they sought advice. Best-effort:
    # a KYC goals narrative often already carries a direct quote (paraplanners frequently
    # write it as "...you said 'in their own words here'..."). 2026-09-02 (Workstream 6g):
    # this used to check ONLY the insurance goal section — a real client's own words about
    # why they engaged are just as likely (more likely, for a super-review engagement) to
    # sit in the super/retirement goals section instead (the Lange case: "I seen my 2026
    # statement and was not too happy" sits under the super goals, not insurance). Fall
    # back across every goals section, not just one.
    if not (data.get("{{ClientQuote}}") or "").strip():
        _goal_sections = kyc_data.get("goals", {}) or {}
        _quote = None
        for _section_key in ("super", "insurance", "retirement", "estate_planning",
                              "salary_sacrifice"):
            _narrative = _goal_sections.get(_section_key, "")
            # 2026-09-02 (Workstream 6g): a real KYC almost always quotes the
            # client with single quotes ('...'), not double — the previous
            # double-quote-only pattern never matched a single real KYC's quotes.
            _qm = (re.search(r'["“]([^"”]{10,200})["”]', _narrative or "")
                   or re.search(r"['‘]([^'’]{10,200})['’]", _narrative or ""))
            if _qm:
                _quote = _qm.group(1)
                break
        data["{{ClientQuote}}"] = _quote or "[FLAG: ClientQuote]"

    # Adviser-completion prompts for fields with no data source — render as red flags, not
    # raw {{ }} that would reach the client (QA: unresolved merge fields).
    if not (data.get("{{Current5yrReturn}}") or "").strip():
        data["{{Current5yrReturn}}"] = "[FLAG: Current5yrReturn]"

    # data_overrides last, so a confirmed substitution isn't recomputed away by the steps above.
    apply_data_overrides(data, _data_overrides)

    print("Populating SOA template...", flush=True)
    with open(soa_path, "rb") as f:
        template_bytes = f.read()

    soa_out, soa_missing_codes = process_soa(
        template_bytes, data, conditionals,
        scenario_library=DEFAULT_SCENARIO_LIBRARY,
        scenario_num=scenario,
    )
    soa_bytes = soa_out.getvalue()

    # Render WS3's preflight flags (report["flags"] from soatool.preflight_client) — plus
    # any quote-vs-needs mismatch flags found just above — as orange adviser-flag
    # paragraphs in the draft. Pass WS3's flags through via the generation config's
    # "preflight_flags" key (the same list preflight_client() returned).
    _preflight_flags = (config.get("preflight_flags") or []) + _quote_needs_mismatch_flags
    if _preflight_flags:
        try:
            _soa_flagged, _n_applied = apply_preflight_flags(soa_bytes, _preflight_flags)
            soa_bytes = _soa_flagged.getvalue()
            print(f"Applied {_n_applied}/{len(_preflight_flags)} preflight flag(s) as "
                  f"adviser notes in the SOA", flush=True)
        except Exception as e:
            print(f"[preflight-flags] skipped: {e}", flush=True)

    # Recommended insurer is not the cheapest → annotate the "is cheaper than…" paragraph
    # (orange ⚑ Brightly Review note, the same annotate-only mechanism as Step 5) so the
    # adviser supplies the reason. Never rewritten automatically.
    if data.get("_insurer_choice_note"):
        try:
            _buf, _n = apply_ai_suggestions(soa_bytes, [data["_insurer_choice_note"]])
            soa_bytes = _buf.getvalue()
            print(f"Annotated {_n} insurer-choice note(s) in the SOA", flush=True)
        except Exception as e:
            print(f"[insurer-choice-note] skipped: {e}", flush=True)

    soa_out_path = os.path.join(output_dir, soa_name)
    # Advice documents (SOA/ROA) are always Calibri -- shared/house_font.py. The OFA keeps its own fonts.
    from house_font import calibri_bytes
    # Practice branding: Brightday text the code or scenario library inserted (fee tables, adviser blocks) becomes the
    # practice's, and tables the builders draw in Brightday navy/magenta take the practice palette.
    soa_bytes = _practice.rebrand_bytes(soa_bytes, config.get("practice"),
                                        _practice.adviser_values(config.get("practice"), config))
    soa_bytes = _practice.recolour_bytes(soa_bytes, config.get("practice"))
    _atomic_write_bytes(calibri_bytes(soa_bytes, soa_out_path), soa_out_path)
    print(f"OUTPUT: {soa_out_path}", flush=True)

    # Swap the template's hardcoded *Balanced* allocation chart + Pearl fact-sheet
    # images for the recommended model's versions (post-save, on the docx media). The
    # risk-allocation table/narrative were already model-aware; this fixes the pictures.
    if _model_assets is not None and data.get("_model"):
        try:
            _swap = _model_assets.swap_model_assets(
                soa_out_path, data.get("_platform", ""), data.get("_model", ""),
                alloc_xlsx=(data.get("_alloc_xlsx") or None),
                factsheets_dir=(config.get("factsheets_dir") or None))
            print(f"Model assets: chart={_swap.get('chart')}; "
                  f"factsheet={_swap.get('factsheet')}", flush=True)
        except Exception as e:
            print(f"[model-assets] skipped: {e}", flush=True)

    ofa_missing_codes = set()
    if ofa_bytes is not None:
        print("Populating OFA template...", flush=True)
        ofa_out, ofa_missing_codes = process_soa(ofa_bytes, data, conditionals)
        ofa_out_path = os.path.join(output_dir, ofa_name)
        _atomic_write_bytes(ofa_out.getvalue(), ofa_out_path)
        print(f"OUTPUT: {ofa_out_path}", flush=True)

    # Every {{code}} without a resolver — in either document — is a genuine gap
    # (a template code with no data-flow behind it), not something the paraplanner
    # should discover only by proofreading. It was already replaced with a red
    # "[FLAG: code]" marker in the draft itself; flags.json is the machine-readable
    # record for tooling (e.g. the code-registry test, or a QA pass) to pick up.
    # Always (re)write flags.json, even when there are zero unresolved codes — this
    # file is written unconditionally so that a SUCCESSFUL run always overwrites
    # whatever an earlier, failed/partial attempt in the same client folder left
    # behind. A run that failed part-way (e.g. a transient read of a not-yet-synced
    # upload) could leave a stale flags.json claiming codes are unresolved that the
    # eventual successful run actually resolved — that discrepancy is exactly what
    # was found in the Logan Marlow client folder (flags.json listing 10 "unresolved"
    # codes that were all correctly filled in the final delivered SOA).
    _all_missing_codes = soa_missing_codes | ofa_missing_codes
    flags_path = os.path.join(output_dir, "flags.json")
    with open(flags_path, "w", encoding="utf-8") as f:
        json.dump({
            "unresolved_codes": sorted(_all_missing_codes),
            "soa_unresolved_codes": sorted(soa_missing_codes),
            "ofa_unresolved_codes": sorted(ofa_missing_codes),
        }, f, indent=2)
    if _all_missing_codes:
        print(f"⚠ {len(_all_missing_codes)} template code(s) had no resolver — see {flags_path}",
              file=sys.stderr, flush=True)

    # ── Emit review context for the OpenClaw AI review pass ──────────────────
    # Brightly reads the REVIEW_CONTEXT line from stdout, then runs --extract-text
    # on the generated SOA, reasons about factual contradictions, and calls
    # --apply-review to annotate the document.
    review_ctx = build_review_context(data, conditionals, scenario=scenario)
    review_ctx["soa_path"] = soa_out_path
    # Surface the fund identity already resolved by the auto-derive fee comparison (if it ran)
    # so Step 5.5's standalone client-fee-comparison invocation can reuse the SAME real product
    # key for BOTH the fee AND features lookups — platform_features.json is keyed identically
    # to platform_fees.json, so a fund resolved here already carries any banked feature data.
    # None if an explicit fee_scenario was supplied, or no confident match was found (Step 5.5
    # should identify the fund itself in that case, same as before this field existed).
    review_ctx["resolved_current_product"] = {
        "product_key": _matched_key, "fund_name": _cur_name,
    } if _matched_key else None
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
    parser.add_argument(
        "--person", metavar="NAME",
        help="With --preflight: whose files to use when the client folder holds a couple's "
             "Fact Finders / KYC notes (full name or a unique first name).",
    )

    args = parser.parse_args()

    if args.preflight:
        if not os.path.isdir(args.preflight):
            print(f"ERROR: Client folder not found: {args.preflight!r}", file=sys.stderr)
            sys.exit(1)
        _preflight_report = preflight_client(args.preflight, person=args.person)
        print(json.dumps(_preflight_report, indent=2, default=str))
        if _preflight_report.get("refuse_reason"):
            print(f"REFUSED: {_preflight_report['refuse_reason']}", file=sys.stderr)
            sys.exit(2)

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
        # 2026-09-07 (feature/skill-run-queue): _run_generate spawns
        # LibreOffice/Word and writes large files into the OneDrive-synced
        # tree — exactly the kind of concurrent run that cross-kills another
        # skill's converter process or races an OneDrive write (see
        # REMEDIATION_2026-08-24.md F-02/F-05/F-13). Serialise it through the
        # shared cross-skill queue; the first thing this prints (before any
        # real work starts) is either "starting now" or a queue position +
        # rough ETA, using the same flush=True print mechanism this script
        # already relies on for every other progress line.
        with _skill_queue.acquire("newsoatool"):
            _run_generate(config)

    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()
