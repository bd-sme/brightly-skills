#!/usr/bin/env python3
"""
Definitive master-template builder — ONE deterministic pass from the Pearl X (DAA)
Balanced base, combining Phase 1 (MDA collapse + injection markers + prose tokenise +
defect fixes) and Phase 3 (conditional markers + red adviser prompts at former comment
anchors), then stripping all Word comments.

Element-reference based (not block indices): compute refs[] once from the base, do all
in-place edits first (they don't move other elements), then apply insertions bottom-up.

Output: working/Master_SOA_Template.docx  (comment-free, marker-complete)
"""
import os, sys, re, zipfile
from lxml import etree
import phase0_diff as p0
sys.path.insert(0, os.path.join("..", ".."))  # not needed; strip_comments bundled in skill
SKILL = r"C:/Users/<you>/OneDrive/Desktop/GBX/Claude Outputs/Brightly/Skills/soatool"
sys.path.insert(0, SKILL)
import strip_comments

W = p0.W
XMLSPACE = "{http://www.w3.org/XML/1998/namespace}space"
BASE = os.path.join(p0.SRC, p0.MATRIX[("X", "Balanced")])
OUT  = os.path.join(os.path.dirname(__file__), "Master_SOA_Template.docx")

# ---- Phase 1 operations (from phase1_cut_v2) ----
# MDA-only regions to wrap in {{DeleteIfNonMDA}}. NOTE the TOC region is split so the
# GENERAL appendix TOC entries (App 4-8: Portfolio Risk, Platform Fee, PDS/TMD, Insurance,
# Needs Analysis — blocks 71-75) are NOT removed for non-MDA (Lite) clients; only the MDA
# appendix entry (70) and the MDA Service Agreement entries (76-86) are. Body region ends
# at 702 so "Appendix 4: Portfolio Risk & Return" (703, general) survives for Lite.
MDA_REGIONS = [(70, 70), (76, 86), (435, 465), (655, 702), (931, 1146)]
TABLE_REPLACE = {334:"{{PlatformFeeTable}}", 474:"{{PlatformProductTable}}",
                 484:"{{RiskAllocationTable}}", 764:"{{ModelPDSTable}}", 765:"{{ModelTMDTable}}",
                 468:"{{ModelHoldingsTable}}"}   # hardcoded holdings table (stale $646,433) -> generated
PARA_REPLACE  = {271:"{{ModelStrategyNarrative}}",
                 285:"{{Scenario1optIn}}"}   # fix lowercase 'optin' typo so it injects
TOKENISE = {
    121:("assessed as Balanced)", "assessed as {{RiskProfile}})"),
    266:("class you as a Balanced investor", "class you as a {{RiskProfile}} investor"),
    424:("classified as balanced)", "classified as {{RiskProfileLower}})"),
    134:("diversified balanced portfolio", "diversified {{ModelNameLower}} portfolio"),
    290:("diversified balanced portfolio", "diversified {{ModelNameLower}} portfolio"),
}
# ---- Phase 3 operations (placed at former comment anchors) ----
WRAP_CONDITIONAL = {              # single block index -> (start_marker, end_marker)
    592:("{{DeleteIfCouple}}",        "{{EndDeleteIfCouple}}"),      # single-only spouse disclaimer
    413:("{{DeleteIfNotAcclaim}}",    "{{EndDeleteIfNotAcclaim}}"),  # Acclaim back-test footnote
    287:("{{DeleteIfDashCostsMore}}", "{{EndDeleteIfDashCostsMore}}"), # "DASH is more cost-effective" note
    475:("{{DeleteIfDashCheaper}}",   "{{EndDeleteIfDashCheaper}}"),   # "MDA incurs higher costs" note
    517:("{{DeleteIfNonMDA}}",        "{{EndDeleteIfNonMDA}}"),         # "investing WITHOUT an MDA" comparison — MDA clients only
}
WRAP_RANGE = {                    # (start_block, end_block) -> (start_marker, end_marker)
    (478, 481):("{{DeleteIfDashCheaper}}", "{{EndDeleteIfDashCheaper}}"),  # "Further note: DASH more expensive…" caveat
}
ACCLAIM_NOTE = ("Typically, this advice would incur an upfront fee of 3.3% capped at "
                "$4,950; however, as you are already in a Managed Discretionary Account, "
                "there will be no upfront fee for this advice.")
INSERT_AFTER = {                  # block index -> list of paragraphs to insert after it
    320: [("{{DeleteIfNotAcclaim}}", None), (ACCLAIM_NOTE, None), ("{{EndDeleteIfNotAcclaim}}", None)],
}
RED_PROMPT = {                    # block index -> red adviser-prompt text (replaces content)
    269: "\u2691 ADVISER ACTION: Set out the reasons for the client's choice of risk profile "
         "\u2014 why it suits their goals, timeframe and tolerance for risk.",
    # Leaked adviser meta-instructions that were sitting in the document body (would read
    # as client content / confuse an LLM reviewer) \u2192 visible red prompts instead.
    238: "\u2691 ADVISER: If the client is unemployed, retain the trauma paragraph above; otherwise remove it.",
    239: "\u2691 ADVISER: If the client can afford trauma cover but does not want it, add the agreed note here.",
    241: "\u2691 ADVISER: If trauma cover is being recommended, add the recommendation statement here.",
    244: "\u2691 ADVISER: The insurance needs analysis is inserted automatically from the calculator \u2014 confirm it appears here.",
    247: "\u2691 ADVISER: If the assessed Life need is below the TPD sum, retain the linked-structure statement below.",
    253: "\u2691 ADVISER: If the assessed Life need is below the TPD (or Trauma) sum, retain the linked-structure statement below.",
}
RED = "FF0000"
# Soft rewrites (applied only if the text is present — no assert): honest wording fixes.
_LIFE_TPD_FIX = ("exceeds your current Life cover, we have also recommended an increase to your "
                 "Life cover to accommodate this structure",
                 "exceeds your assessed Life insurance need, your Life cover has been set to match "
                 "the TPD sum so the two can be held as a single linked policy (which generally "
                 "lowers the premium) — this reflects the linked-policy structure, not a separate "
                 "increase to your assessed Life need")
SOFT_REWRITE = {
    # #4/#5 — honest, unambiguous linked-structure wording (embedded para + footnote)
    248: [_LIFE_TPD_FIX],
    249: [_LIFE_TPD_FIX],
    # #11 — neutral singular beneficiary phrasing (was "passed to them")
    138: [("get passed to them", "be paid to your nominated beneficiary")],
    306: [("get passed to them", "be paid to your nominated beneficiary")],
    373: [("get passed to them", "be paid to your nominated beneficiary")],
}
# Phase 3 table-ROW conditionals: block index -> (row indices to mark, RowDeleteIf marker)
ROW_MARK = {
    221: ([1, 2, 3], "{{RowDeleteIfSingle}}"),   # Partner DOB/Income/Super rows — drop for singles
}
# Platform-name phrases inside the "investing without an MDA" table (block 517) → codes.
# Ordered: longer (with model) first. Fixes the wrong-platform naming for non-X clients.
PLATFORM_PHRASE = {
    517: [
        ("Pearl X (DAA) Growth",   "{{RecommendedProduct}}"),
        ("Pearl Lite (SAA) Growth","{{NonMDAComparator}}"),
        ("Pearl X (DAA)",          "{{RecommendedProduct}}"),
        ("Pearl Lite (SAA)",       "{{NonMDAComparator}}"),
    ],
}

def make_p(text, color=None):
    p = etree.Element(f"{W}p")
    r = etree.SubElement(p, f"{W}r")
    if color:
        rpr = etree.SubElement(r, f"{W}rPr")
        etree.SubElement(rpr, f"{W}color").set(f"{W}val", color)
        etree.SubElement(rpr, f"{W}b")
    t = etree.SubElement(r, f"{W}t"); t.set(XMLSPACE, "preserve"); t.text = text
    return p

def filtered(body):
    refs = []
    for el in body:
        if etree.QName(el).localname in ("p","tbl"):
            if "".join(t.text or "" for t in el.iter(f"{W}t")).strip():
                refs.append(el)
    return refs

def set_para_text(p, new_text, color=None):
    runs = p.findall(f"{W}r")
    if not runs:
        p.append(make_p(new_text, color).find(f"{W}r")); return
    first = runs[0]
    for t in first.findall(f"{W}t"): first.remove(t)
    if color:
        rpr = first.find(f"{W}rPr")
        if rpr is None:
            rpr = etree.SubElement(first, f"{W}rPr"); first.insert(0, rpr)
        if rpr.find(f"{W}color") is None:
            etree.SubElement(rpr, f"{W}color").set(f"{W}val", color)
        else:
            rpr.find(f"{W}color").set(f"{W}val", color)
    t = etree.SubElement(first, f"{W}t"); t.set(XMLSPACE,"preserve"); t.text = new_text
    for extra in runs[1:]: p.remove(extra)

def main():
    with zipfile.ZipFile(BASE) as z:
        names = z.namelist(); contents = {n:z.read(n) for n in names}
    root = etree.fromstring(contents["word/document.xml"])
    body = root.find(f"{W}body")
    refs = filtered(body)
    assert len(refs) == 1147, f"expected 1147 blocks, got {len(refs)}"

    # ---- in-place edits (no element moves) ----
    for i,mk in TABLE_REPLACE.items():
        el=refs[i]; assert etree.QName(el).localname=="tbl", f"[{i}] not a tbl"
        el.getparent().replace(el, make_p(mk))
    for i,mk in PARA_REPLACE.items():
        refs[i].getparent().replace(refs[i], make_p(mk))
    for i,(find,repl) in TOKENISE.items():
        full="".join(t.text or "" for t in refs[i].iter(f"{W}t")).replace("\xa0"," ")
        assert find in full, f"[{i}] token {find!r} not found"
        set_para_text(refs[i], full.replace(find,repl))
    for i,txt in RED_PROMPT.items():
        set_para_text(refs[i], txt, color=RED)
    # soft rewrites (honest wording fixes; applied only if the phrase is present)
    for i, repls in SOFT_REWRITE.items():
        p = refs[i]
        full = "".join(t.text or "" for t in p.iter(f"{W}t")).replace("\xa0", " ")
        new = full
        for f_, r_ in repls:
            new = new.replace(f_, r_)
        if new != full:
            set_para_text(p, new)
    # Performance table (block 411): route current-fund data into codes so figures Brightly
    # reads from a super statement/screenshot (current option + 5-year return) flow in.
    def _set_cell(tc, text):
        p = tc.find(f"{W}p")
        if p is None:
            p = etree.SubElement(tc, f"{W}p")
        set_para_text(p, text)
    perf_tbl = refs[411]
    if etree.QName(perf_tbl).localname == "tbl":
        for tr in perf_tbl.findall(f"{W}tr"):
            cells = tr.findall(f"{W}tc")
            row_txt = "".join(t.text or "" for t in tr.iter(f"{W}t"))
            if "{{CurrentSuperFunds}}" in row_txt and len(cells) >= 4:
                if not "".join(t.text or "" for t in cells[1].iter(f"{W}t")).strip():
                    _set_cell(cells[1], "{{CurrentInvestmentOption}}")
                perf = "".join(t.text or "" for t in cells[3].iter(f"{W}t"))
                if perf.strip().startswith("%"):
                    _set_cell(cells[3], perf.replace("%", "{{Current5yrReturn}}", 1))
            elif "DASH Super Simplifier" in row_txt and len(cells) >= 4:
                # recommended row: model name + performance (factsheet 5yr return - MDA fee)
                _set_cell(cells[2], "{{ModelName}}")
                perf = "".join(t.text or "" for t in cells[3].iter(f"{W}t"))
                perf2 = re.sub(r"^\s*[\d.]+%\s*-\s*[\d.]+%", "{{ModelPerformance}}", perf)
                if perf2 != perf:
                    _set_cell(cells[3], perf2)

    # platform-name phrase replacement inside a table's cell paragraphs
    for i, repls in PLATFORM_PHRASE.items():
        tbl = refs[i]
        for p in tbl.iter(f"{W}p"):
            full = "".join(t.text or "" for t in p.iter(f"{W}t")).replace("\xa0", " ")
            new = full
            for find, repl in repls:
                new = new.replace(find, repl)
            if new != full:
                set_para_text(p, new)

    # table-ROW markers: prepend a marker run to the first cell of each target row
    for i,(rows,marker) in ROW_MARK.items():
        tbl = refs[i]
        assert etree.QName(tbl).localname == "tbl", f"[{i}] ROW_MARK target not a tbl"
        trs = tbl.findall(f"{W}tr")
        for ri in rows:
            first_cell = trs[ri].find(f"{W}tc")
            p = first_cell.find(f"{W}p")
            if p is None:
                p = etree.SubElement(first_cell, f"{W}p")
            r = etree.Element(f"{W}r")
            t = etree.SubElement(r, f"{W}t"); t.set(XMLSPACE,"preserve"); t.text = marker
            p.insert(0, r)   # prepend marker run

    # ---- insertions (bottom-up by body position) ----
    inserts = []  # (position, element)
    for a,b in MDA_REGIONS:
        inserts.append((list(body).index(refs[a]),   make_p("{{DeleteIfNonMDA}}")))
        inserts.append((list(body).index(refs[b])+1, make_p("{{EndDeleteIfNonMDA}}")))
    for i,(start,end) in WRAP_CONDITIONAL.items():
        inserts.append((list(body).index(refs[i]),   make_p(start)))
        inserts.append((list(body).index(refs[i])+1, make_p(end)))
    for (a,b),(start,end) in WRAP_RANGE.items():
        inserts.append((list(body).index(refs[a]),   make_p(start)))
        inserts.append((list(body).index(refs[b])+1, make_p(end)))
    for i,paras in INSERT_AFTER.items():
        pos = list(body).index(refs[i]) + 1
        # insert in order → push each at same pos reversed so order preserved
        for text,color in reversed(paras):
            inserts.append((pos, make_p(text, color)))
    for pos, mk in sorted(inserts, key=lambda x:-x[0]):
        body.insert(pos, mk)

    contents["word/document.xml"] = etree.tostring(root, xml_declaration=True,
                                                    encoding="UTF-8", standalone=True)
    tmp = OUT + ".tmp"
    with zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED) as z:
        for n in names: z.writestr(n, contents[n])
    # strip comments
    clean = strip_comments.strip_comments(open(tmp,"rb").read())
    open(OUT,"wb").write(clean); os.remove(tmp)
    print(f"WROTE {OUT}")
    print(f"  comments: {strip_comments.count_comments(clean)} (expect 0)")
    print(f"  Phase1: {len(TABLE_REPLACE)} tables, {len(PARA_REPLACE)} para, {len(TOKENISE)} tokens, {len(MDA_REGIONS)} MDA wraps")
    print(f"  Phase3: {len(WRAP_CONDITIONAL)} conditional wraps, {len(INSERT_AFTER)} inserts, {len(RED_PROMPT)} red prompts, {sum(len(r) for r,_ in ROW_MARK.values())} row markers")

if __name__ == "__main__":
    main()
