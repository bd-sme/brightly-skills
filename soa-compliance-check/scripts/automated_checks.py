#!/usr/bin/env python3
"""
automated_checks.py — mechanical, deterministic checks for soa-compliance-check.

Extends the skill (does not replace it): the existing check registry
(references/prevet_checks.json, the gate/layer model) and the domain checklists
(references/*.md) are for judgement calls a human/LLM makes while reading the
document. These checks are the opposite — pure text/number verification with one
correct answer — so they run automatically instead. Same severity model
(critical | material | minor | info — see references/prevet_checks.json and
scripts/changelog.py) and the same finding shape the rest of the skill uses,
so results merge into one report.

Check IDs (2026-09-01):
  A1  No unresolved template artifact anywhere: {{code}}, a bracket placeholder,
      a "[FLAG: ...]" marker, or literal "⚑ ADVISER:" body text — in the body,
      headers, footers, or any table cell.
  A2  Every table cell is non-empty or an allowed placeholder token (N/A, Nil,
      Not confirmed, Subject to quote), with an explanatory note paragraph
      within 3 paragraphs after the table when a cell uses one of those tokens.
  B4  Every named location stating a recommended sum insured (header tiles,
      bullet lists, the needs-analysis/risk summary table, the alternatives
      paragraph) agrees with inscalc's assessed figures. Skipped (not a FLAG)
      when no inscalc results are available at all — there is nothing to
      compare against, which is a separate, already-surfaced gap.
  C1  The SOA's ongoing-fee figure equals the OFA's annual figure, and the
      OFA's monthly figure equals annual / 12.
  C3  Every commission dollar figure equals rate x premium, and the licensee/
      Brightday split of it — read straight from the document's own numbers,
      not from soatool's internal config.
  C5  The risk-profile label is used consistently (one term) throughout the
      document, and appears in the risk-profile summary table.
  C7  Every dollar figure matches the standard $#,###.## format — auto-FIXED
      in place when the correct figure is unambiguous from another occurrence
      of the same figure elsewhere in the document, else FLAGged.
  D1  Boilerplate-contradiction pairs: if a trigger phrase is present, a
      specific contradicting sentence must be ABSENT.
  D2  Any cited PDS/product-guide date, or an index/allocation table's "as at"
      date, older than 24 months is FLAGged.

Usage:
    python3 automated_checks.py <SOA.docx> [--ofa <OFA.docx>] [--inscalc <results.json>]
        [--fix] [--out <report.json>]

Without --fix, C7 reports what it WOULD fix (status "would_fix") without writing
to the document. With --fix, the SOA is corrected in place and C7 findings report
status "fixed".
"""
import argparse
import datetime
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent.parent / "shared"))
from risk_profiles import RISK_PROFILE_TERMS  # noqa: E402


# ── Severity model (matches scripts/changelog.py) ───────────────────────────
SEV_CRITICAL = "critical"
SEV_MATERIAL = "material"
SEV_MINOR = "minor"
SEV_INFO = "info"

# ── Status values a finding can carry ────────────────────────────────────────
STATUS_PASS = "PASS"
STATUS_FLAG = "FLAG"
STATUS_FIXED = "FIXED"
STATUS_WOULD_FIX = "WOULD_FIX"
STATUS_SKIP = "SKIP"
STATUS_INFO = "INFO"


def finding(check_id, severity, status, location, message):
    return {"id": check_id, "severity": severity, "status": status,
            "location": location, "message": message}


# ── Document walking helpers ─────────────────────────────────────────────────

def _iter_table_cells(table, table_label):
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            yield f"{table_label}, row {ri + 1}, cell {ci + 1}", cell
            for nested in cell.tables:
                yield from _iter_table_cells(nested, f"{table_label} > nested table")


def iter_locations(doc):
    """Yield (location, paragraph_or_cell_text, kind, ref) across the whole document:
    body paragraphs, table cells (recursively), and every header/footer."""
    for i, p in enumerate(doc.paragraphs):
        yield (f"Body paragraph {i + 1}", p.text, "paragraph", p)
    for ti, t in enumerate(doc.tables):
        for loc, cell in _iter_table_cells(t, f"Table {ti + 1}"):
            yield (loc, cell.text, "cell", cell)
    for si, section in enumerate(doc.sections):
        for part_name, part in (
            ("Header", section.header), ("Footer", section.footer),
            ("Even-page header", section.even_page_header), ("Even-page footer", section.even_page_footer),
            ("First-page header", section.first_page_header), ("First-page footer", section.first_page_footer),
        ):
            if part is None:
                continue
            for i, p in enumerate(part.paragraphs):
                if p.text.strip():
                    yield (f"Section {si + 1} {part_name} paragraph {i + 1}", p.text, "paragraph", p)


def full_text(doc):
    return "\n".join(loc_text for _loc, loc_text, _kind, _ref in iter_locations(doc))


# ── A1 — no unresolved template artifact anywhere ────────────────────────────

_A1_PATTERNS = [
    (re.compile(r"\{\{[^{}]+\}\}"), "unresolved {{code}}"),
    (re.compile(r"\[FLAG:[^\]]*\]"), "unresolved [FLAG:] marker"),
    (re.compile(r"⚑\s*adviser:", re.IGNORECASE), "literal '⚑ ADVISER:' body text"),
]
# A bracket placeholder that ISN'T already a [FLAG:] marker (checked separately above,
# since [FLAG: ...] itself matches this shape too).
_A1_BRACKET_RE = re.compile(r"\[[^\[\]]{4,}\]")


def check_a1(doc):
    findings = []
    for loc, text, _kind, _ref in iter_locations(doc):
        if not text:
            continue
        for pat, label in _A1_PATTERNS:
            for m in pat.finditer(text):
                findings.append(finding("A1", SEV_CRITICAL, STATUS_FLAG, loc,
                                        f"{label}: {m.group(0)!r}"))
        for m in _A1_BRACKET_RE.finditer(text):
            if m.group(0).startswith("[FLAG:"):
                continue
            findings.append(finding("A1", SEV_CRITICAL, STATUS_FLAG, loc,
                                    f"unresolved bracket placeholder: {m.group(0)!r}"))
    if not findings:
        findings.append(finding("A1", SEV_CRITICAL, STATUS_PASS, "(whole document)",
                                "no unresolved {{code}}, bracket, [FLAG:], or ⚑ ADVISER: found"))
    return findings


# ── A2 — every table cell non-empty or an allowed token, with a note nearby ──

_A2_ALLOWED_TOKENS = {"n/a", "nil", "not confirmed", "subject to quote"}


def check_a2(doc):
    findings = []
    paragraphs = doc.paragraphs
    # Map each table to the index of the body paragraph immediately following it (for
    # the "note within 3 paragraphs after the table" requirement) — python-docx doesn't
    # expose table position among body paragraphs directly, so walk the body XML once.
    from docx.oxml.ns import qn
    body = doc.element.body
    children = list(body)
    para_els = [p._p for p in paragraphs]

    def paragraphs_after(tbl_el, n=3):
        try:
            idx = children.index(tbl_el)
        except ValueError:
            return []
        texts = []
        for el in children[idx + 1:]:
            if el.tag == qn("w:p"):
                if el in para_els:
                    texts.append(paragraphs[para_els.index(el)].text)
                if len(texts) >= n:
                    break
            elif el.tag == qn("w:tbl"):
                break
        return texts

    classifications = []  # (table_label, class, reason) — every table, always logged,
                          # so a misfire on a real SOA is visible without re-investigating.
    for ti, t in enumerate(doc.tables):
        table_label = f"Table {ti + 1}"
        # Scope to label/value-style CLIENT-DATA tables (2-3 columns) — a wide reference
        # table (PDS/TMD appendix, feature comparison, holdings breakdown) legitimately
        # has sparse cells (a fund not investing in an asset class, an unused column) and
        # isn't the kind of "every field must be filled in" form this check is for.
        n_cols = len(t.columns)
        if n_cols < 2 or n_cols > 3:
            classifications.append((table_label, "SKIPPED (wide reference table)",
                                    f"{n_cols} columns — outside the 2-3 column scope"))
            continue
        all_rows = [[c.text.strip() for c in row.cells] for row in t.rows]
        # Columns that are structural, not a data field, for the WHOLE table:
        #  - entirely blank in every row (a checkbox column, or a spacer column between
        #    two prose columns like a "modest vs comfortable retirement" comparison)
        #  - contains the word "signature" or "date" anywhere in the column (a
        #    to-be-signed field, blank by design in a draft — the label may sit in a
        #    different row than the blank cell, e.g. a header row below the data row)
        structural_cols = set()
        for ci in range(n_cols):
            col_vals = [r[ci] if ci < len(r) else "" for r in all_rows]
            if not any(col_vals):
                structural_cols.add(ci)
            elif any(re.search(r"\b(signature|date)\b", v, re.IGNORECASE) for v in col_vals if v):
                structural_cols.add(ci)
        classifications.append((
            table_label, "CHECKED (client-data table)",
            f"{n_cols} columns, {len(t.rows)} rows"
            + (f"; structural column(s) excluded: {sorted(structural_cols)}" if structural_cols else "")))

        has_allowed_token = False
        for ri, row in enumerate(t.rows):
            cells_txt = all_rows[ri]
            # Skip rows that are structural, not data:
            #  - both cells empty (a blank spacer row)
            #  - both cells hold the SAME text (a section-label row rendered across both
            #    columns, e.g. "Other assets:" / "Other assets:" — not a label/value pair)
            #  - a bare cover-type sub-heading ("Life"/"TPD"/"IP"/"Trauma") with no value —
            #    these introduce a block of attribute rows below them, they aren't
            #    themselves a field the adviser fills in
            if all(not c for c in cells_txt):
                continue
            if len(set(cells_txt)) == 1 and cells_txt[0]:
                continue
            if len(cells_txt) >= 2 and not cells_txt[1] and cells_txt[0] in ("Life", "TPD", "IP", "Trauma"):
                continue
            # A blank top-left corner cell (row 0, col 0) with a header in col 1 — the
            # standard convention for a label/value table's corner cell.
            if ri == 0 and not cells_txt[0] and any(cells_txt[1:]):
                continue
            # A sub-section header row ("Policy Information", "Other assets:", ...) —
            # col 0 names a group of rows below it; it isn't itself a field with a value.
            if len(cells_txt) >= 2 and not cells_txt[1] and (
                    cells_txt[0].rstrip(":").strip().lower().endswith("information")):
                continue
            for ci, txt in enumerate(cells_txt):
                if ci in structural_cols:
                    continue
                loc = f"{table_label}, row {ri + 1}, cell {ci + 1}"
                if not txt:
                    findings.append(finding("A2", SEV_MATERIAL, STATUS_FLAG, loc,
                                            "empty table cell — use an allowed token "
                                            "(N/A, Nil, Not confirmed, Subject to quote) "
                                            "or populate it"))
                elif txt.lower() in _A2_ALLOWED_TOKENS:
                    has_allowed_token = True
        if has_allowed_token:
            nearby = " ".join(paragraphs_after(t._tbl, 3)).lower()
            has_note = bool(nearby.strip())
            if not has_note:
                findings.append(finding("A2", SEV_MINOR, STATUS_FLAG, table_label,
                                        "table has an allowed placeholder token (N/A/Nil/"
                                        "Not confirmed/Subject to quote) but no explanatory "
                                        "note paragraph within 3 paragraphs after it"))
    if not findings:
        findings.append(finding("A2", SEV_MATERIAL, STATUS_PASS, "(all tables)",
                                "every table cell is populated or uses an allowed, "
                                "explained token"))
    for table_label, cls, reason in classifications:
        findings.append(finding("A2", SEV_INFO, STATUS_INFO, table_label,
                                f"table classification: {cls} — {reason}"))
    return findings


# ── B4 — recommended sums insured match inscalc everywhere they're stated ────

_MONEY_RE = re.compile(r"\$\s*([\d,]+(?:\.\d{1,2})?)")


def _money(s):
    m = _MONEY_RE.search(s or "")
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


_B4_LOCATIONS = {
    "life": ["life cover", "life sum insured", "recommended life"],
    "tpd": ["tpd cover", "tpd sum insured", "recommended tpd"],
    "trauma": ["trauma cover", "trauma sum insured", "recommended trauma"],
}

# 2026-09-02 (Workstream 6i, item 3): configurable severity tiers for a B4
# sum-insured gap, as a fraction of the assessed need. A quote's underwritten
# sum insured is never expected to match a theoretical needs calculation to
# the dollar — the question is how far apart they are:
#   >= B4_REFUSE_PCT   an extraction error, never a judgement call (wrong
#                       client's quote, a badly parsed document, a stale
#                       needs figure) — never something an adviser should be
#                       asked to simply "sign off" on.
#   >= B4_FLAG_PCT      a real, material gap the adviser must confirm before
#                       relying on the recommendation.
#   below B4_FLAG_PCT  normal underwriting variance — informational only,
#                       "confirm at requote", not a compliance flag.
B4_REFUSE_PCT = 0.50
B4_FLAG_PCT = 0.05


def _has_insurance_recommendation_section(doc):
    """True if the document states a recommended sum insured anywhere (a dollar figure
    next to one of the B4_LOCATIONS keywords) — i.e. there IS an insurance
    recommendation to verify, regardless of whether inscalc results are available to
    check it against."""
    for _loc, text, _kind, _ref in iter_locations(doc):
        low = text.lower()
        for keywords in _B4_LOCATIONS.values():
            if any(kw in low for kw in keywords) and _money(text) is not None:
                return True
    return False


def check_b4(doc, inscalc_results):
    if not inscalc_results:
        # SKIP is only correct when there is genuinely nothing to verify (no insurance
        # recommendation section at all). A production draft that DOES recommend sums
        # insured but has no inscalc results to check them against must not pass this
        # check silently — that's a missing-evidence gap, not an absence of the thing
        # being checked, and needs to be visible as a FLAG.
        if _has_insurance_recommendation_section(doc):
            return [finding(
                "B4", SEV_CRITICAL, STATUS_FLAG, "(whole document)",
                "cannot verify sums insured — the SOA states a recommended sum insured "
                "but no inscalc results were supplied to check it against (pass "
                "--inscalc, or run inscalc for this client first)")]
        return [finding("B4", SEV_CRITICAL, STATUS_SKIP, "(whole document)",
                        "no insurance recommendation section found — nothing to "
                        "reconcile")]

    assessed = {}
    _sa = inscalc_results.get("strategy_a", {}) or {}
    _fallback_key = {"life": "strategy_a_dime", "tpd": "strategy_a_needs", "trauma": "strategy_a_recovery"}
    for key, rec_key in (("life", "life_recommended"), ("tpd", "tpd_recommended"), ("trauma", "trauma_recommended")):
        v = _sa.get(rec_key)
        if v is None:
            v = (inscalc_results.get(key, {}) or {}).get(_fallback_key[key], {}).get("cover_required")
        if v is not None:
            assessed[key] = float(v)
    if not assessed:
        return [finding("B4", SEV_CRITICAL, STATUS_SKIP, "(whole document)",
                        "inscalc results present but no strategy_a recommended figures found")]

    findings = []
    for loc, text, kind, _ref in iter_locations(doc):
        low = text.lower()
        for cover_type, keywords in _B4_LOCATIONS.items():
            if cover_type not in assessed:
                continue
            if not any(kw in low for kw in keywords):
                continue
            amt = _money(text)
            if amt is None:
                continue
            expected = assessed[cover_type]
            gap = abs(amt - expected)
            if gap <= 1:
                continue
            pct = gap / expected if expected else float("inf")
            base_msg = (f"{cover_type.upper()} sum insured here is ${amt:,.0f}, but "
                        f"inscalc's assessed recommended cover is ${expected:,.0f} "
                        f"({pct:.1%} gap)")
            if pct >= B4_REFUSE_PCT:
                findings.append(finding(
                    "B4", SEV_CRITICAL, STATUS_FLAG, loc,
                    f"EXTRACTION ERROR (>= {B4_REFUSE_PCT:.0%} gap, never a judgement "
                    f"call — refuse at preflight before this stage is reached): {base_msg}"))
            elif pct >= B4_FLAG_PCT:
                findings.append(finding(
                    "B4", SEV_CRITICAL, STATUS_FLAG, loc,
                    f"{base_msg} — adviser sign-off required"))
            else:
                findings.append(finding(
                    "B4", SEV_INFO, STATUS_INFO, loc,
                    f"{base_msg} — normal underwriting variance, confirm at requote"))
    if not findings:
        findings.append(finding("B4", SEV_CRITICAL, STATUS_PASS, "(all named locations)",
                                "every stated recommended sum insured matches inscalc"))
    return findings


# ── C1 — SOA ongoing fee == OFA annual, OFA monthly == annual / 12 ──────────

_ONGOING_FEE_CONTEXT_RE = re.compile(
    r"ongoing\s+(?:advice|service)?\s*fee", re.IGNORECASE)


def _ongoing_fee_amounts(doc, window=120):
    """Dollar amounts found within `window` characters of an "ongoing fee" phrase —
    deliberately keyword-scoped, not "any dollar figure that happens to match between
    the two documents" (a super balance or a fee cap can coincidentally match too).
    Also excludes a "capped at $X" / "cap of $X" figure right next to the keyword —
    that's the disclosed CAP, not the client's actual fee (which is typically well
    under the cap and stated separately, e.g. "...capped at $10,000 per annum)
    $3,769.15 based on your current balance")."""
    text = full_text(doc)
    amounts = set()
    for km in _ONGOING_FEE_CONTEXT_RE.finditer(text):
        s = max(0, km.start() - window)
        e = min(len(text), km.end() + window)
        window_text = text[s:e]
        for m in _MONEY_RE.finditer(window_text):
            preceding = window_text[max(0, m.start() - 20):m.start()].lower()
            if "capped at" in preceding or "cap of" in preceding:
                continue
            # "...1.1% of your super balance ($342,650) p.a...." — the balance the %
            # is calculated FROM, not the fee itself.
            if "balance (" in preceding or "balance ($" in preceding:
                continue
            v = _money(m.group(0))
            if v:
                amounts.add(round(v, 2))
    return amounts


def _newsoatool_ground_truth_ongoing_fee(fact_finder_path):
    """Ground truth for the ongoing fee, straight from newsoatool's own computation
    (1.1% p.a. of the Fact Finder's super balance, capped $10,000 — see
    newsoatool.soatool.read_fact_finder, {{zzz}}/{{zzzMonthly}}). Cross-skill import,
    same pattern newsoatool/fee_integration.py uses for client-fee-comparison. Returns
    (annual, monthly) or (None, None) if unavailable."""
    here = Path(__file__).resolve().parent
    for cand in (here / ".." / ".." / "newsoatool", here / ".." / "newsoatool"):
        cand = cand.resolve()
        if (cand / "soatool.py").exists():
            if str(cand) not in sys.path:
                sys.path.insert(0, str(cand))
            try:
                import soatool as _soatool
                with open(fact_finder_path, "rb") as f:
                    data, _cond = _soatool.read_fact_finder(f.read(), "Balanced", False)
                # {{zzz}}/{{zzzMonthly}} are bare numeric strings ("3,769.15", no "$"
                # prefix — the template supplies the "$") so parse directly, not via
                # _money() (which requires a leading "$").
                def _bare_num(s):
                    try:
                        return float(str(s).replace(",", "")) if s else None
                    except ValueError:
                        return None
                annual = _bare_num(data.get("{{zzz}}", ""))
                monthly = _bare_num(data.get("{{zzzMonthly}}", ""))
                return annual, monthly
            except Exception:
                return None, None
    return None, None


def check_c1(soa_doc, ofa_doc, fact_finder_path=None):
    if ofa_doc is None:
        return [finding("C1", SEV_CRITICAL, STATUS_SKIP, "(whole document)",
                        "no OFA supplied — cannot cross-check")]

    soa_text, ofa_text = full_text(soa_doc), full_text(ofa_doc)
    annual = monthly = None
    if fact_finder_path:
        annual, monthly = _newsoatool_ground_truth_ongoing_fee(fact_finder_path)

    if annual is not None:
        # Ground truth available — check both documents state it EXACTLY, rather than
        # guessing which nearby dollar figure is "the" fee from prose alone.
        findings = []
        annual_str_variants = (f"${annual:,.2f}", f"${annual:,.0f}")
        if not any(v in soa_text for v in annual_str_variants):
            findings.append(finding("C1", SEV_CRITICAL, STATUS_FLAG, "SOA",
                                    f"expected the ongoing fee ${annual:,.2f} somewhere "
                                    f"in the SOA — not found"))
        if not any(v in ofa_text for v in annual_str_variants):
            findings.append(finding("C1", SEV_CRITICAL, STATUS_FLAG, "OFA",
                                    f"expected the annual ongoing fee ${annual:,.2f} "
                                    f"somewhere in the OFA — not found"))
        if monthly is not None:
            monthly_variants = (f"${monthly:,.2f}", f"${monthly:,.0f}")
            if not any(v in ofa_text for v in monthly_variants):
                findings.append(finding("C1", SEV_CRITICAL, STATUS_FLAG, "OFA",
                                        f"expected the monthly ongoing fee ${monthly:,.2f} "
                                        f"(annual / 12) somewhere in the OFA — not found"))
        if not findings:
            findings.append(finding(
                "C1", SEV_CRITICAL, STATUS_PASS, "SOA vs OFA",
                f"ongoing fee ${annual:,.2f} p.a. (${monthly:,.2f}/month) appears "
                f"correctly in both the SOA and the OFA"))
        return findings

    # No Fact Finder supplied — fall back to a keyword-proximity heuristic. Weaker: can
    # miscount when the real figure sits outside the text window (a longer table row),
    # so prefer passing --inscalc/--xlsx (fact_finder_path) whenever available.
    soa_amounts = _ongoing_fee_amounts(soa_doc)
    ofa_amounts = _ongoing_fee_amounts(ofa_doc)
    if not soa_amounts:
        return [finding("C1", SEV_CRITICAL, STATUS_SKIP, "(whole document)",
                        "could not find a dollar figure near an \"ongoing fee\" phrase "
                        "in the SOA, and no Fact Finder was supplied for ground truth")]
    if not ofa_amounts:
        return [finding("C1", SEV_CRITICAL, STATUS_FLAG, "OFA",
                        "no dollar figure found near an \"ongoing fee\" phrase in the OFA")]
    matches = [a for a in soa_amounts if any(abs(a - o) < 0.005 for o in ofa_amounts)]
    if not matches:
        return [finding("C1", SEV_CRITICAL, STATUS_FLAG, "SOA vs OFA",
                        f"SOA's ongoing-fee figure(s) {sorted(soa_amounts)} do not match "
                        f"the OFA's {sorted(ofa_amounts)}")]
    findings = []
    for a in matches:
        monthly_expected = round(a / 12, 2)
        if not any(abs(o - monthly_expected) < 0.01 for o in ofa_amounts):
            findings.append(finding(
                "C1", SEV_CRITICAL, STATUS_FLAG, "OFA",
                f"OFA does not show ${monthly_expected:,.2f}/month for the "
                f"${a:,.2f} annual ongoing fee"))
    if not findings:
        findings.append(finding("C1", SEV_CRITICAL, STATUS_PASS, "SOA vs OFA",
                                "SOA ongoing fee matches the OFA's annual figure, and the "
                                "OFA's monthly figure is annual / 12"))
    return findings


# ── C3 — commission == rate x premium, and the licensee/Brightday split ─────

_PCT_RE = re.compile(r"\((\d{1,3})%\)")


def check_c3(doc):
    """Mirrors newsoatool.soatool.fill_insurance_commissions()'s own table layout: row 1
    (0-indexed, first data row) is Upfront/On-Going commission = % of the premium (column
    1); row 2 is the Licensee/Brightday split = % of the SAME COLUMN's value one row
    above, not of the premium directly. Column-aligned, not "any $ figure nearby"."""
    findings = []
    for ti, t in enumerate(doc.tables):
        rows_cells = [[c.text.strip() for c in row.cells] for row in t.rows]
        if not rows_cells or not any("commission" in h.lower() for h in rows_cells[0]):
            continue
        premium = None
        for row in rows_cells[1:]:
            if len(row) > 1:
                premium = _money(row[1])
                if premium:
                    break
        if not premium:
            continue
        for ri in range(1, len(rows_cells)):
            row = rows_cells[ri]
            row_above = rows_cells[ri - 1]
            for ci, cell in enumerate(row):
                pm = _PCT_RE.search(cell)
                amt = _money(cell)
                if not pm or amt is None:
                    continue
                pct = int(pm.group(1))
                if ri == 1:
                    base = premium
                else:
                    base = _money(row_above[ci]) if ci < len(row_above) else None
                if base is None:
                    continue
                expected = round(base * pct / 100.0, 2)
                if abs(amt - expected) > 0.5:
                    findings.append(finding(
                        "C3", SEV_MATERIAL, STATUS_FLAG,
                        f"Table {ti + 1}, row {ri + 1}, col {ci + 1}",
                        f"{cell!r}: {pct}% of ${base:,.2f} should be "
                        f"${expected:,.2f}, not ${amt:,.2f}"))
    if not findings:
        findings.append(finding("C3", SEV_MATERIAL, STATUS_PASS, "(all commission tables)",
                                "every commission figure equals its stated % of the premium"))
    return findings


# ── C5 — risk-profile label is one term, consistently used ──────────────────

# 2026-09-02 (Workstream 6i): derived from the shared, single-sourced
# shared/risk_profiles.py — NOT a locally hardcoded list — so this can never
# again silently drift out of sync with the risk-profile terms newsoatool
# actually generates (e.g. "High Conviction" was missing here for months
# after newsoatool started using it, so a correctly-worded draft still
# FLAGged "no risk-profile statement found").
_RISK_PROFILE_TERMS = RISK_PROFILE_TERMS

# Patterns that specifically claim THIS IS THE CLIENT'S risk profile — deliberately
# narrower than "any risk-tier word anywhere", which would also match a generic
# risk-spectrum diagram or an unrelated fund name (e.g. "Vanguard Diversified Balanced
# ETF") that says nothing about which profile the client was actually assessed as.
_C5_CLAIM_PATTERNS = [
    re.compile(r"assessed\s+(?:your\s+risk\s+profile\s+)?as\s+([A-Za-z ]{4,30}?)(?:[.,)]|\s+to\b|\s+profile\b)", re.IGNORECASE),
    re.compile(r"risk\s+profile\s+(?:is|of)\s+([A-Za-z ]{4,30}?)(?:[.,)]|\s+to\b)", re.IGNORECASE),
    re.compile(r"recommended\s+risk\s+profile[:\s]+([A-Za-z ]{4,30}?)(?:[.,)]|\s+to\b)", re.IGNORECASE),
]


def _matched_term(candidate):
    c = candidate.strip().lower()
    for term in _RISK_PROFILE_TERMS:
        if term.lower() == c:
            return term
    return None


def check_c5(doc):
    found = set()
    claim_locations = []
    for loc, text, _kind, _ref in iter_locations(doc):
        if not text:
            continue
        for pat in _C5_CLAIM_PATTERNS:
            for m in pat.finditer(text):
                term = _matched_term(m.group(1))
                if term:
                    found.add(term)
                    claim_locations.append((loc, term))
    if len(found) > 1:
        return [finding("C5", SEV_MATERIAL, STATUS_FLAG, "(whole document)",
                        f"more than one risk-profile term used for the client's own "
                        f"profile: {sorted(found)} — see {claim_locations}")]
    if not found:
        return [finding("C5", SEV_MATERIAL, STATUS_FLAG, "(whole document)",
                        "no statement of the client's assessed/recommended risk profile "
                        "found (expected e.g. \"assessed as <profile>\")")]
    label = next(iter(found))
    in_table = any(label.lower() in cell.text.lower()
                   for t in doc.tables for row in t.rows for cell in row.cells)
    if not in_table:
        return [finding("C5", SEV_MATERIAL, STATUS_FLAG, "(risk-profile table)",
                        f"'{label}' is used in the body but not found in any table "
                        f"(expected the risk-profile summary table to state it)")]
    return [finding("C5", SEV_MATERIAL, STATUS_PASS, "(whole document)",
                    f"risk-profile label '{label}' is used consistently and appears "
                    f"in a table")]


# ── C7 — dollar-figure format; auto-fix when unambiguous ────────────────────

_DOLLAR_TOKEN_RE = re.compile(r"\$\s*\d(?:[\d,]*\d)?(?:\.\d+)?")
_DOLLAR_VALID_RE = re.compile(r"^\$\d{1,3}(,\d{3})*(\.\d{2})?$")


def _canonical_amount(token):
    """Best-effort numeric value of a (possibly malformed) dollar token, by
    stripping every non-digit/dot character and parsing what's left."""
    digits = re.sub(r"[^\d.]", "", token)
    if not digits:
        return None
    try:
        return float(digits)
    except ValueError:
        return None


def check_c7(doc, apply_fix):
    # First pass: collect every valid dollar token's canonical amount, so a malformed
    # token elsewhere can be checked against it for an unambiguous match.
    valid_amounts = {}
    for _loc, text, _kind, _ref in iter_locations(doc):
        for m in _DOLLAR_TOKEN_RE.finditer(text or ""):
            tok = m.group(0)
            if _DOLLAR_VALID_RE.match(tok):
                amt = _canonical_amount(tok)
                if amt is not None:
                    valid_amounts.setdefault(round(amt, 2), []).append(tok)

    findings = []
    for loc, text, kind, ref in iter_locations(doc):
        if not text or "$" not in text:
            continue
        for m in list(_DOLLAR_TOKEN_RE.finditer(text)):
            tok = m.group(0)
            if _DOLLAR_VALID_RE.match(tok):
                continue
            amt = _canonical_amount(tok)
            candidates = [a for a in valid_amounts if amt is not None and abs(a - amt) < 0.005]
            if len(candidates) == 1 and valid_amounts[candidates[0]]:
                correct_tok = f"${candidates[0]:,.0f}" if candidates[0] == int(candidates[0]) \
                    else f"${candidates[0]:,.2f}"
                if apply_fix and kind in ("paragraph", "cell"):
                    _replace_text_in_runs(ref, tok, correct_tok)
                    status = STATUS_FIXED
                else:
                    status = STATUS_WOULD_FIX
                findings.append(finding(
                    "C7", SEV_MATERIAL, status, loc,
                    f"{tok!r} does not match the standard $ format; {correct_tok!r} is "
                    f"unambiguous from another location in the document"))
            else:
                findings.append(finding(
                    "C7", SEV_MATERIAL, STATUS_FLAG, loc,
                    f"{tok!r} does not match the standard $ format and the intended "
                    f"figure isn't unambiguous elsewhere in the document — confirm "
                    f"manually"))
    if not findings:
        findings.append(finding("C7", SEV_MATERIAL, STATUS_PASS, "(all dollar figures)",
                                "every dollar figure matches the standard format"))
    return findings


def _replace_text_in_runs(paragraph_or_cell, old, new):
    """Replace `old` with `new` in a paragraph's (or a cell's first paragraph's) runs,
    handling the common case where the token sits entirely within one run."""
    paragraphs = [paragraph_or_cell] if hasattr(paragraph_or_cell, "runs") \
        else paragraph_or_cell.paragraphs
    for p in paragraphs:
        for run in p.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)
                return True
        # Fall back to a whole-paragraph replace (token split across runs) — rewrite
        # the first run with the full corrected text and blank the rest, matching the
        # convention newsoatool's own consolidate_runs_for_code() uses.
        full = "".join(r.text for r in p.runs)
        if old in full:
            fixed = full.replace(old, new)
            if p.runs:
                p.runs[0].text = fixed
                for r in p.runs[1:]:
                    r.text = ""
            return True
    return False


# ── D1 — boilerplate-contradiction pairs ─────────────────────────────────────

D1_PAIRS = [
    {
        "id": "ongoing-cost-vs-performance-fee",
        "trigger": "Ongoing Cost Incl. Performance Fees",
        "trigger_ci": True,
        "must_be_absent": re.compile(r"no performance fee", re.IGNORECASE),
        "explanation": "\"Ongoing Cost Incl. Performance Fees\" implies a performance fee "
                       "applies — a sentence saying no performance fee applies contradicts it",
    },
    {
        "id": "more-cost-effective-vs-higher-total-cost",
        "trigger": "more cost-effective",
        "trigger_ci": True,
        "must_be_absent": re.compile(
            r"(?:total cost is higher|higher cost than your current|costs more than your current)",
            re.IGNORECASE),
        "explanation": "\"more cost-effective\" contradicts a statement that the total "
                       "cost is actually higher than the client's current arrangement",
    },
]


def check_d1(doc, extra_pairs=None):
    text = full_text(doc)
    findings = []
    for pair in D1_PAIRS + (extra_pairs or []):
        trigger_present = pair["trigger"].lower() in text.lower() if pair.get("trigger_ci") \
            else pair["trigger"] in text
        if not trigger_present:
            continue
        if pair["must_be_absent"].search(text):
            findings.append(finding(
                "D1", SEV_MATERIAL, STATUS_FLAG, "(whole document)",
                f"boilerplate contradiction ({pair['id']}): trigger {pair['trigger']!r} is "
                f"present, but a contradicting sentence is ALSO present — {pair['explanation']}"))
    if not findings:
        findings.append(finding("D1", SEV_MATERIAL, STATUS_PASS, "(whole document)",
                                "no boilerplate-contradiction pair triggered"))
    return findings


# ── D2 — stale PDS/index citation (older than 24 months) ────────────────────

_DATE_RE = re.compile(
    r"\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\b|"
    r"\bas\s+at\s+(\d{1,2})\s+(\w+)\s+(\d{4})\b", re.IGNORECASE)
_MONTHS = {m.lower(): i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June", "July",
     "August", "September", "October", "November", "December"], start=1)}


def _parse_date(m):
    if m.group(1):
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        d, mo_name, y = int(m.group(4)), m.group(5).lower(), int(m.group(6))
        mo = _MONTHS.get(mo_name)
        if not mo:
            return None
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def check_d2(doc, today=None):
    today = today or datetime.date.today()
    cutoff = today - datetime.timedelta(days=int(365.25 * 2))
    findings = []
    for loc, text, _kind, _ref in iter_locations(doc):
        low = text.lower()
        if not ("pds" in low or "product disclosure" in low or "as at" in low
                or "index" in low or "allocation" in low):
            continue
        for m in _DATE_RE.finditer(text):
            d = _parse_date(m)
            if d and d < cutoff:
                findings.append(finding(
                    "D2", SEV_MINOR, STATUS_FLAG, loc,
                    f"citation date {d.isoformat()} is older than 24 months "
                    f"(cutoff {cutoff.isoformat()})"))
    if not findings:
        findings.append(finding("D2", SEV_MINOR, STATUS_PASS, "(all cited dates)",
                                "no PDS/index citation older than 24 months found"))
    return findings


# ── E1 — the shared advice blocks are in the document (shared/advice_blocks.json) ──────────────

_BLOCKS_PATH = Path(__file__).resolve().parents[2] / "shared" / "advice_blocks.json"


def _norm_block(s):
    return re.sub(r"\s+", " ", (s or "").replace("\u2019", "'").replace("\u2018", "'")).strip()


def _block_regex(text):
    """A shared block's wording as a regex: {{fields}} match any text, the rest must match as written."""
    parts = re.split(r"(\{\{\w+\}\})", _norm_block(text))
    return re.compile("".join(".{1,200}?" if re.fullmatch(r"\{\{\w+\}\}", x) else re.escape(x) for x in parts), re.S)


def check_e1(doc):
    """Required advice wording is present: accuracy warning, disclaimers, further advice and service (SOA), the Authority
    to Proceed choices and consent (SOA), and the supplements / circumstances / costs statements (ROA). Wording comes from
    shared/advice_blocks.json, so editing it there updates this check."""
    out = []
    try:
        B = json.loads(_BLOCKS_PATH.read_text(encoding="utf-8"))
    except Exception as e:  # the check can't run without its wording file: say so instead of passing silently
        return [finding("E1", SEV_INFO, STATUS_SKIP, "(shared/advice_blocks.json)", f"advice blocks file not readable: {e}")]
    text = _norm_block(full_text(doc))
    is_roa = bool(re.search(r"record of advice", text[:600], re.I)) and not re.search(r"statement of advice\s*\n?\s*for", text[:600], re.I)

    def need(label, block_text, sev=SEV_MATERIAL, any_of=None):
        cands = any_of or [block_text]
        ok = any(_block_regex(c).search(text) for c in cands)
        out.append(finding("E1", sev, STATUS_PASS if ok else STATUS_FLAG, f"(whole document) {label}",
                           f"{label}: present" if ok else f"{label}: required wording not found (see shared/advice_blocks.json)"))
        return ok

    need("incomplete / inaccurate information warning", B["accuracy"]["text"])
    for it in B["disclaimers"]["items"]:
        need("disclaimer - " + it["lead"].rstrip(":").lower(), it["text"])
    m = re.search(r"current for (\S+) days from the date", text)
    if m and not m.group(1).isdigit():
        out.append(finding("E1", SEV_MATERIAL, STATUS_FLAG, "(whole document) disclaimers", f"advice currency period is not a number: {m.group(1)!r}"))
    if is_roa:
        need("ROA: supplements previous advice", B["roa"]["supplements"])
        need("ROA: circumstances statement", "", any_of=[B["roa"]["circumstances_same"], B["roa"]["circumstances_changed"]])
        need("ROA: costs and relationships statement", "", any_of=[B["roa"]["costs_same"], B["roa"]["costs_changed"]])
        need("ROA: cooling-off", B["roa"]["cooling_off"])
    else:
        fs = B["further_service"]
        n = sum(1 for k in ("ongoing", "fixed_term", "none") if _block_regex(fs[k]).search(text))
        out.append(finding("E1", SEV_MATERIAL, STATUS_PASS if n == 1 else STATUS_FLAG, "(whole document) further advice and service",
                           "further advice and service: one variant present" if n == 1 else
                           f"further advice and service: expected exactly one of the ongoing / fixed-term / none variants, found {n}"))
        need("authority to proceed: accuracy confirmation", B["atp"]["accuracy_ack"])
        # The "Please tick one option" choice and variation acknowledgement were removed from the
        # ATP by owner decision (2026-11-17) — no longer required.
        need("authority to proceed: privacy consent", B["atp"]["privacy_consent"])
    return out


# ── E2 — Pearl SOAs carry the Pearl Performance Fee insert ───────────────────

def check_e2(doc):
    """An SOA that recommends a Pearl model (Lite, X or Plus) must carry the one-page Pearl Performance Fee insert
    (wording: shared/pearl_performance_fee.json). A missing insert is a material FLAG; a non-Pearl SOA is not checked."""
    wording_path = Path(__file__).resolve().parent.parent.parent / "shared" / "pearl_performance_fee.json"
    if not wording_path.exists():
        return []
    pf = json.loads(wording_path.read_text(encoding="utf-8"))
    norm = lambda t: re.sub(r"\s+", " ", (t or "").replace(" ", " ")).strip().lower()
    text = norm(full_text(doc))
    if not re.search(r"\bpearl (lite|x|plus)\b", text):
        return []
    heads = {norm(p.text) for p in doc.paragraphs if p.style is not None and p.style.name.lower().startswith("heading")}
    how = pf["sections"][1]
    paid = pf["sections"][2]["paragraphs"][0]
    hint = "shared/pearl_performance_fee.json"
    out = []
    for label, ok in (
        ("Pearl Performance Fee insert", norm(pf["title"]) in heads),
        ("Pearl Performance Fee insert: how the fee is calculated", all(norm(x) in text for x in how["list"])),
        ("Pearl Performance Fee insert: when it is paid", norm(paid) in text),
    ):
        out.append(finding("E2", SEV_MATERIAL, STATUS_PASS if ok else STATUS_FLAG, label,
                           "present" if ok else f"missing from this Pearl SOA (wording: {hint})"))
    return out


# ── E3 — a partial rollover says where SG contributions go ──────────────────

_E3_PARTIAL_RE = re.compile(r"\bpartial rollover\b", re.IGNORECASE)
# One sentence naming employer / SG contributions AND where they are paid. Generic
# insurance boilerplate ("premiums can be paid from pre-tax employer contributions",
# "up to 70% of your employer super contributions may also be covered") has no
# destination verb, so it doesn't count.
_E3_SG_RE = re.compile(
    r"(employer|superannuation guarantee|\bSG\b)[^.]{0,200}\bcontributions?\b[^.]{0,200}"
    r"\b(continue|paid into|pay (?:them |it )?into|be paid to|directed to|choice form|nominat)"
    r"|(continue|paid into|pay (?:them |it )?into|be paid to|directed to)[^.]{0,200}"
    r"\b(superannuation guarantee|employer)[^.]{0,60}\bcontributions?\b",
    re.IGNORECASE)


def check_e3(doc):
    """A partial rollover keeps ~$10,000 in the old fund so its insurance stays in place.
    The SOA must then say where the client's SG (and salary sacrifice) contributions go:
    by default they keep going to that retained fund, which is what keeps the cover
    active. newsoatool's template carries this as the "Contributions and your retained
    … account" block; an SOA built from an outdated template went out without it
    (2026-11-04), keeping only the "opt in to your insurance" line."""
    text = full_text(doc)
    if not _E3_PARTIAL_RE.search(text):
        return [finding("E3", SEV_MATERIAL, STATUS_SKIP, "(whole document)",
                        "no partial rollover recommended")]
    if "Contributions and your retained" in text or _E3_SG_RE.search(text):
        return [finding("E3", SEV_MATERIAL, STATUS_PASS, "(rollover recommendation)",
                        "partial rollover states where SG contributions go")]
    return [finding("E3", SEV_MATERIAL, STATUS_FLAG, "(rollover recommendation)",
                    "Partial rollover recommended, but the SOA doesn't say where the client's "
                    "employer SG contributions go. Add the standard 'Contributions and your "
                    "retained … account' paragraph: SG (and any salary sacrifice) keep going to "
                    "the retained fund so the existing insurance stays in place, the excess is "
                    "rolled to DASH yearly, and the concessional-cap position. If SG goes to "
                    "DASH instead, say so and cover how the retained account's premiums are funded.")]
# ── E4 — Pearl models are named Pearl Lite / Pearl X / Pearl Plus only ──────

_E4_RE = re.compile(r"\b(SAA|DAA)\b")
_E4_NAME = [  # most specific first
    (re.compile(r"Pearl X\s*\(?SAA\)?", re.I), "Pearl Lite"),
    (re.compile(r"Pearl Lite\s*\(SAA\)", re.I), "Pearl Lite"),
    (re.compile(r"Pearl X\s*\(?DAA\)?", re.I), "Pearl X"),
]


def check_e4(doc):
    """Client documents name the Pearl models ONLY as Pearl Lite, Pearl X and Pearl Plus.
    The SAA/DAA labels come from DASH fee lines and the fact-sheet filenames ("Pearl X
    (SAA)" is Pearl Lite; "Pearl X (DAA)" is Pearl X) and must not reach the client
    (Brightday, 2026-11-06). Text only: the embedded Pearl fact-sheet image is Pearl's
    own document and isn't checked."""
    out = []
    for loc, text, _kind, _ref in iter_locations(doc):
        if not _E4_RE.search(text or ""):
            continue
        fixed = text
        for rx, name in _E4_NAME:
            fixed = rx.sub(name, fixed)
        m = _E4_RE.search(text)
        snippet = text[max(0, m.start() - 40):m.end() + 40].strip()
        out.append(finding("E4", SEV_MATERIAL, STATUS_FLAG, loc,
                           f"'{snippet}' uses an SAA/DAA label. Name the model only as "
                           f"Pearl Lite, Pearl X or Pearl Plus (Pearl X (SAA) = Pearl Lite; "
                           f"Pearl X (DAA) = Pearl X)."
                           + (f" Suggested: '{fixed[max(0, m.start() - 40):m.start() + 60].strip()}'"
                              if fixed != text else "")))
    if not out:
        out.append(finding("E4", SEV_MATERIAL, STATUS_PASS, "(whole document)",
                           "Pearl models named Pearl Lite / Pearl X / Pearl Plus only"))
    return out


# ── Orchestration ─────────────────────────────────────────────────────────────

def run_all_checks(soa_path, ofa_path=None, inscalc_path=None, apply_fix=False,
                    extra_d1_pairs=None, fact_finder_path=None):
    from docx import Document
    soa_doc = Document(soa_path)
    ofa_doc = Document(ofa_path) if ofa_path else None
    inscalc_results = None
    if inscalc_path and Path(inscalc_path).exists():
        inscalc_results = json.loads(Path(inscalc_path).read_text(encoding="utf-8"))

    results = []
    results += check_a1(soa_doc)
    results += check_a2(soa_doc)
    results += check_b4(soa_doc, inscalc_results)
    results += check_c1(soa_doc, ofa_doc, fact_finder_path)
    results += check_c3(soa_doc)
    results += check_c5(soa_doc)
    results += check_c7(soa_doc, apply_fix)
    results += check_d1(soa_doc, extra_d1_pairs)
    results += check_d2(soa_doc)
    results += check_e1(soa_doc)
    results += check_e3(soa_doc)
    results += check_e2(soa_doc)
    results += check_e4(soa_doc)

    if apply_fix:
        soa_doc.save(soa_path)
        from house_font import calibri_file  # shared/ is on sys.path (top of file)
        calibri_file(soa_path)

    return results


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("soa")
    ap.add_argument("--ofa")
    ap.add_argument("--inscalc")
    ap.add_argument("--xlsx", help="Fact Finder .xlsx — ground truth for C1 (ongoing fee)")
    ap.add_argument("--fix", action="store_true")
    ap.add_argument("--out")
    args = ap.parse_args()

    results = run_all_checks(args.soa, args.ofa, args.inscalc, apply_fix=args.fix,
                             fact_finder_path=args.xlsx)
    out_json = json.dumps(results, indent=2, ensure_ascii=False)
    if args.out:
        Path(args.out).write_text(out_json, encoding="utf-8")
        print(f"wrote {args.out}")
    else:
        print(out_json)

    by_id = {}
    for r in results:
        by_id.setdefault(r["id"], []).append(r)
    print("\n=== Summary ===", file=sys.stderr)
    for cid in sorted(by_id):
        statuses = [r["status"] for r in by_id[cid]]
        print(f"  {cid}: {len(statuses)} finding(s) — "
              f"{ {s: statuses.count(s) for s in set(statuses)} }", file=sys.stderr)


if __name__ == "__main__":
    main()
