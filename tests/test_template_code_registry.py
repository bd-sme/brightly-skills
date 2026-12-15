#!/usr/bin/env python3
"""
Code-registry regression test (Workstream 4a). Walks every active newsoatool
template and asserts every {{code}} it contains is known to soatool.py — i.e.
it appears somewhere in soatool.py's own source (as a data-dict key, an
UNMAPPED_CODES entry, a CONDITIONAL_PAIRS/SCENARIO_PAIRS/row-conditional
marker, or any other reference). A code found in a template but nowhere in
soatool.py's source has no resolver at all: at generation time it would fall
through process_paragraph_text's `missing` path and render as a red
"[FLAG: code]" marker — this test catches that BEFORE a draft is generated,
by scanning the templates directly.

This is deliberately a static text scan, not an execution of soatool.py —
it makes no claim about whether a given code ends up populated for any
particular client (that depends on runtime data), only about whether the
code is a *known* one the fill engine has ever been told about.

Run: python3 tests/test_template_code_registry.py
"""
import re
import sys
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
NEWSOATOOL_DIR = REPO_ROOT / "newsoatool"
SOATOOL_PY = NEWSOATOOL_DIR / "soatool.py"

ACTIVE_TEMPLATES = [
    NEWSOATOOL_DIR / "Master_SOA_Template.docx",
    NEWSOATOOL_DIR / "Ongoing Fee Agreement and Consent Form BDA.docx",
    NEWSOATOOL_DIR / "scenario_library.docx",
]

CODE_RE = re.compile(r"\{\{[^{}]+\}\}")

# Some codes are resolved by a REGEX pattern matching a whole family, not a literal
# string appearing anywhere in source — a plain source-text scan can never "see" these.
# Keep this list in sync with the actual regexes in soatool.py (SCENARIO_MARKER_RE,
# _ROW_COND_RE) — each entry here documents which soatool.py regex resolves it.
REGEX_RESOLVED_PATTERNS = [
    # SCENARIO_MARKER_RE: {{Scenario<1-7><a-z|optIn|AdviceLimitation>}}
    re.compile(r"^\{\{Scenario[1-7](?:[a-zA-Z]|optIn|AdviceLimitation)\}\}$"),
    # _ROW_COND_RE: {{RowDeleteIf<anything>}}
    re.compile(r"^\{\{RowDeleteIf\w+\}\}$"),
]


# {{code}}s with a real, documented gap — the paraplanner must supply the deciding
# logic/wording before these can be wired up (see the 2026-09-01 decision: authoring new
# compliance-sensitive SOA conditional text is not something to invent unsupervised).
# Each entry here is an explicit, auditable admission of the gap, not a silent pass.
KNOWN_DEFERRED_CODES = {
    # scenario_library.docx: a bare {{DeleteIfNoUnderwrittenCover}} marker with no
    # matching {{EndDeleteIfNoUnderwrittenCover}} anywhere — an incomplete conditional
    # block (deciding logic + closing tag never finished). Currently harmless (the
    # structural-marker safety net strips the stray tag; the sentence after it always
    # shows), but it never actually gates anything.
    "{{DeleteIfNoUnderwrittenCover}}",
}


def known_codes_from_source():
    """Every {{code}} literal appearing anywhere in newsoatool's own .py source — a
    resolver can live in soatool.py itself or in a module it calls into (e.g.
    platform_library.py's insert_pdstmd splices {{ModelPDSTable}}/{{ModelTMDTable}}
    directly), so scan the whole package, not just soatool.py. Also include
    soatool._MARKER_PROMPTS's keys (bare names, wrapped here in braces) — a second,
    later-stage resolver tier for fields that can legitimately go unfilled.
    """
    codes = set()
    for py_file in NEWSOATOOL_DIR.glob("*.py"):
        codes |= set(CODE_RE.findall(py_file.read_text(encoding="utf-8", errors="ignore")))
    try:
        sys.path.insert(0, str(NEWSOATOOL_DIR))
        import soatool
        codes |= {"{{" + k + "}}" for k in soatool._MARKER_PROMPTS}
    except Exception as e:
        print(f"WARNING: could not import soatool to read _MARKER_PROMPTS: {e}", file=sys.stderr)
    return codes


def is_known(code, known_literal):
    if code in known_literal or code in KNOWN_DEFERRED_CODES:
        return True
    return any(pat.match(code) for pat in REGEX_RESOLVED_PATTERNS)


def codes_in_docx(path):
    codes = set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("word/") and name.endswith(".xml"):
                try:
                    xml = z.read(name).decode("utf-8", errors="ignore")
                except Exception:
                    continue
                text = re.sub(r"<[^>]+>", "", xml)
                codes |= set(CODE_RE.findall(text))
    return codes


# The OMNILife recommended-insurer quote family, plus {{CurrentInsurer}} (entity-model
# sourced, not the quote), must NEVER be exempted from the "no resolver -> [FLAG: code]"
# path — that exemption was the actual root cause of the Lange draft shipping with
# unfilled quote codes for the paraplanner to resolve by hand, and CurrentInsurer being
# hand-filled with the wrong insurer (removed 2026-09-01; see ADVISER_RAW_FIELD_CODES'
# docstring in soatool.py). Guard against it silently reappearing.
MUST_NOT_BE_EXEMPT = {
    "{{RecommendedInsurer}}", "{{r1}}", "{{r2}}", "{{r3}}", "{{r4}}", "{{p1}}", "{{p2}}",
    "{{f1}}", "{{waitingperiod}}", "{{benefitperiod}}", "{{CurrentInsurer}}",
}


def main():
    if not SOATOOL_PY.exists():
        print(f"FAIL: {SOATOOL_PY} not found", file=sys.stderr)
        return 1

    known = known_codes_from_source()
    failures = []

    try:
        sys.path.insert(0, str(NEWSOATOOL_DIR))
        import soatool
        if soatool.UNMAPPED_CODES:
            failures.append(
                f"UNMAPPED_CODES must stay empty (2026-09-01: 'no raw codes in any "
                f"output' — every code either resolves or becomes [FLAG: code]), but "
                f"found: {sorted(soatool.UNMAPPED_CODES)}")
        else:
            print("OK: UNMAPPED_CODES is empty (no blanket raw-code exemption)")
        exempt_now = MUST_NOT_BE_EXEMPT & (soatool.ADVISER_RAW_FIELD_CODES | soatool.UNMAPPED_CODES)
        if exempt_now:
            failures.append(
                f"OMNILife recommended-insurer / CurrentInsurer codes must never be exempted "
                f"from flagging (2026-09-01 fix — Lange draft root cause), but found exempted: "
                f"{sorted(exempt_now)}")
        else:
            print("OK: recommended-insurer/CurrentInsurer family is not exempted from flagging")
    except Exception as e:
        failures.append(f"could not import soatool to check exemption sets: {e}")

    for tpl in ACTIVE_TEMPLATES:
        if not tpl.exists():
            failures.append(f"template not found: {tpl}")
            continue
        tpl_codes = codes_in_docx(tpl)
        deferred = sorted(c for c in tpl_codes if c in KNOWN_DEFERRED_CODES)
        orphaned = sorted(c for c in tpl_codes if not is_known(c, known))
        if orphaned:
            failures.append(
                f"{tpl.name}: {len(orphaned)} code(s) with no resolver in soatool.py: {orphaned}")
        else:
            print(f"OK: {tpl.name} — {len(tpl_codes)} code(s), all known")
        if deferred:
            print(f"  (of which {len(deferred)} deliberately deferred — see KNOWN_DEFERRED_CODES: {deferred})")

    if failures:
        print("FAIL: template code registry", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: every {{code}} in every active template has a resolver "
          "(or an explicit, documented deferral)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
