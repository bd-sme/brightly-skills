#!/usr/bin/env python3
"""
Phase 0 — structural diff of the finalised SOA templates.

Goal: PROVE the 11 full-advice templates vary only on two axes (platform, risk),
extract the exact blocks that vary on each axis, and surface any RESIDUAL variation
that isn't cleanly attributable (candidate manual drift / template defects).

Method:
  1. Walk each .docx body in document order, capturing paragraphs AND tables as
     normalised text "blocks".
  2. Shared core = blocks present in ALL 11 templates → becomes the master body.
  3. Platform axis: hold risk fixed, align across platforms → platform-specific blocks.
  4. Risk axis: hold platform fixed (Pearl X, has all 4 risks), align across risk
     profiles → risk-specific blocks.
  5. Residual = blocks that vary but recur nowhere predictable → flag for review.
"""
import os, re, zipfile, difflib
from collections import defaultdict
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SRC = os.path.join(os.path.dirname(__file__), "..", "source_templates")
OUT = os.path.join(os.path.dirname(__file__), "PHASE0_REPORT.md")

# The 11 full-advice matrix templates (exclude Insurance Only / OFA / scenario lib)
MATRIX = {
    ("Lite", "Balanced"):        "Pearl Lite (SAA) Balanced Template v2.3 20260602.docx",
    ("Lite", "Growth"):          "Pearl Lite (SAA) Growth Template v2.3 20260521.docx",
    ("Lite", "HighConviction"):  "Pearl Lite (SAA) High Conviction Template v2.3 20260521.docx",
    ("Lite", "HighGrowth"):      "Pearl Lite (SAA) High Growth Template v2.3 20260521.docx",
    ("Plus", "Balanced"):        "Pearl Plus Balanced Template v2.3 20260519.docx",
    ("Plus", "Growth"):          "Pearl Plus Growth Template v2.3 20260519.docx",
    ("Plus", "HighGrowth"):      "Pearl Plus High Growth Template v2.3 20260519.docx",
    ("X",    "Balanced"):        "Pearl X (DAA) Balanced Template v2.3 20260519.docx",
    ("X",    "Growth"):          "Pearl X (DAA) Growth Template v2.3 20260519.docx",
    ("X",    "HighConviction"):  "Pearl X (DAA) High Conviction Template v2.3 20260519.docx",
    ("X",    "HighGrowth"):      "Pearl X (DAA) High Growth Template v2.3 20260519.docx",
}

def norm(s):
    return re.sub(r"\s+", " ", s or "").strip()

def denoise(b):
    """Strip a trailing TOC page number so 'Ongoing Fees22' == 'Ongoing Fees21'.
    Only applied to short heading-like blocks that end in 1-4 digits."""
    if b.startswith("TABLE::"):
        return b
    m = re.match(r"^(.*?)(\d{1,4})$", b)
    if m and len(b) < 120 and not m.group(1).rstrip().endswith(("$", "%", ".")):
        return m.group(1).rstrip()
    return b

def para_text(p):
    return norm("".join(t.text or "" for t in p.iter(f"{W}t")))

def table_text(tbl):
    rows = []
    for tr in tbl.iter(f"{W}tr"):
        cells = [norm("".join(t.text or "" for t in tc.iter(f"{W}t")))
                 for tc in tr.findall(f"{W}tc")]
        rows.append(" | ".join(cells))
    return "TABLE:: " + " || ".join(r for r in rows if r.strip())

def blocks(path):
    """Ordered list of normalised blocks (paragraphs + tables) in document order."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = etree.fromstring(xml)
    body = root.find(f"{W}body")
    out = []
    for el in body:
        tag = etree.QName(el).localname
        if tag == "p":
            t = para_text(el)
            if t:
                out.append(t)
        elif tag == "tbl":
            t = table_text(el)
            if t != "TABLE:: ":
                out.append(t)
    return out

def load_all():
    data = {}
    for key, fn in MATRIX.items():
        p = os.path.join(SRC, fn)
        data[key] = blocks(p)
    return data

def axis_diffs(seqs):
    """Given {label: block_list}, return blocks that differ across the group.
    Uses the first as reference; collects any block that isn't shared by all."""
    sets = {lab: set(bl) for lab, bl in seqs.items()}
    common = set.intersection(*sets.values()) if sets else set()
    varying = defaultdict(list)  # label -> blocks unique-ish to it
    for lab, s in sets.items():
        for b in seqs[lab]:
            if b not in common:
                varying[lab].append(b)
    return common, varying

def classify(b):
    bl = b.lower()
    if b.startswith("TABLE::"):
        if any(w in bl for w in ["management fee", "icr", "admin", "%", "$"]):
            return "fee/alloc-table"
        return "table"
    for kw, cat in [
        ("management fee", "fee"), ("icr", "fee"), ("mda", "platform"),
        ("schedule 2", "platform"), ("indirect cost", "fee"),
        ("growth asset", "risk-alloc"), ("defensive", "risk-alloc"),
        ("target return", "risk-return"), ("expected return", "risk-return"),
        ("high conviction", "risk-name"), ("balanced", "risk-name"),
        ("growth", "risk-name"), ("volatility", "risk-return"),
        ("pearl lite", "platform"), ("pearl plus", "platform"), ("pearl x", "platform"),
    ]:
        if kw in bl:
            return cat
    return "other"

def main():
    data = load_all()
    lines = []
    def w(s=""): lines.append(s)

    counts = {k: len(v) for k, v in data.items()}
    all_sets = {k: set(v) for k, v in data.items()}
    shared_all = set.intersection(*all_sets.values())

    w("# Phase 0 — Structural diff of the finalised SOA templates")
    w()
    w(f"Analysed **{len(data)}** full-advice matrix templates "
      f"(3 platforms x risk profiles; Pearl Plus has no High Conviction).")
    w()
    w("## Block counts per template")
    w()
    w("| Platform | Risk | Blocks |")
    w("|---|---|---|")
    for (plat, risk), n in sorted(counts.items()):
        w(f"| {plat} | {risk} | {n} |")
    w()
    avg = sum(counts.values()) / len(counts)
    w(f"- **Shared by ALL {len(data)} templates:** {len(shared_all)} blocks "
      f"(~{len(shared_all)/avg*100:.0f}% of an average template) → the master body.")
    w()

    # ── De-noised sets (TOC page numbers collapsed) for honest sizing ──
    dn = {k: [denoise(b) for b in v] for k, v in data.items()}
    dn_sets = {k: set(v) for k, v in dn.items()}
    dn_shared = set.intersection(*dn_sets.values())

    # Platform structural buckets (hold risk = Balanced, present in all 3 platforms)
    lite_b, plus_b, x_b = dn_sets[("Lite","Balanced")], dn_sets[("Plus","Balanced")], dn_sets[("X","Balanced")]
    mda_module = (plus_b & x_b) - lite_b          # in both MDA platforms, absent from Lite
    plus_vs_x  = (plus_b ^ x_b)                    # genuine Plus-vs-X differences
    lite_only  = lite_b - (plus_b | x_b)          # Lite-only content

    w("## Platform axis — de-noised structural buckets (risk held = Balanced)")
    w()
    w("After collapsing TOC page-number noise, the platform axis is not 443 scattered "
      "blocks — it is a **module toggle plus a small fee/product delta**:")
    w()
    w("| Bucket | Blocks | Meaning |")
    w("|---|---|---|")
    w(f"| MDA module (Plus & X, absent in Lite) | {len(mda_module)} | One conditional module: `{{{{DeleteIfNonMDA}}}}` |")
    w(f"| Genuine Plus-vs-X difference | {len(plus_vs_x)} | Fee / ICR / factsheet — the real platform library |")
    w(f"| Lite-only content | {len(lite_only)} | Non-MDA product wording |")
    w()
    w("Samples — MDA module (toggle on for Plus/X, off for Lite):")
    for b in list(mda_module)[:5]:
        w(f"    - `{b[:130]}`")
    w()
    w("Samples — genuine Plus-vs-X platform difference:")
    for b in list(plus_vs_x)[:6]:
        w(f"    - `{b[:130]}`")
    w()

    # ── Platform axis: hold each risk fixed, diff across platforms ──
    w("## Platform axis — raw per-risk diff (pre-denoise, for completeness)")
    w()
    plat_varying_blocks = set()
    for risk in ["Balanced", "Growth", "HighGrowth"]:  # risks common to >=2 platforms
        group = {plat: data[(plat, risk)] for (plat, r) in data if r == risk for plat in [ [k for k in [ (plat) ]][0] ] } if False else {
            plat: data[(plat, risk)] for (plat, r) in data if r == risk
        }
        if len(group) < 2:
            continue
        common, varying = axis_diffs(group)
        blk = set()
        for lab, bs in varying.items():
            blk.update(bs)
        plat_varying_blocks.update(blk)
        w(f"### Risk = {risk} — {len(group)} platforms, {len(blk)} blocks differ")
        cats = defaultdict(int)
        for b in blk:
            cats[classify(b)] += 1
        w("Category breakdown: " + ", ".join(f"{k}={v}" for k, v in sorted(cats.items())))
        w()
        for lab in sorted(group):
            uniq = varying.get(lab, [])
            if uniq:
                w(f"- **{lab}** ({len(uniq)} distinct blocks). Samples:")
                for b in uniq[:4]:
                    w(f"    - `{b[:140]}`")
        w()

    # ── Risk axis: hold platform = Pearl X (all 4 risks), diff across risks ──
    w("## Risk axis — what changes when only the risk profile changes")
    w()
    xgroup = {risk: data[("X", risk)] for (plat, risk) in data if plat == "X"}
    common, varying = axis_diffs(xgroup)
    risk_varying_blocks = set()
    for bs in varying.values():
        risk_varying_blocks.update(bs)
    w(f"Platform fixed = Pearl X (DAA), {len(xgroup)} risk profiles. "
      f"{len(risk_varying_blocks)} blocks differ across risk.")
    cats = defaultdict(int)
    for b in risk_varying_blocks:
        cats[classify(b)] += 1
    w("Category breakdown: " + ", ".join(f"{k}={v}" for k, v in sorted(cats.items())))
    w()
    for risk in sorted(xgroup):
        uniq = varying.get(risk, [])
        if uniq:
            w(f"- **{risk}** ({len(uniq)} distinct blocks). Samples:")
            for b in uniq[:4]:
                w(f"    - `{b[:140]}`")
    w()

    # ── Residual: blocks that vary but aren't attributable to either axis ──
    w("## Residual variation (candidate drift / template defects)")
    w()
    attributable = shared_all | plat_varying_blocks | risk_varying_blocks
    residual = defaultdict(list)
    for key, bl in data.items():
        for b in bl:
            if b not in attributable:
                residual["|".join(key)].append(b)
    total_residual = sum(len(v) for v in residual.values())
    if total_residual == 0:
        w("**None.** Every varying block is attributable to the platform or risk axis. "
          "The matrix is cleanly two-dimensional — a master template + platform library "
          "+ generated risk content reproduces all 11 templates.")
    else:
        w(f"**{total_residual} blocks** vary without clean attribution to platform or risk. "
          "These are exactly the hand-drift / defect candidates worth inspecting:")
        for lab, bs in sorted(residual.items()):
            w(f"- **{lab}**: {len(bs)} blocks. Samples:")
            for b in bs[:5]:
                w(f"    - `{b[:140]}`")
    w()

    w("## Interpretation — what the master template actually needs")
    w()
    w("De-noised (TOC page numbers collapsed), the 11-template matrix decomposes cleanly:")
    w()
    w(f"1. **Shared master body — {len(dn_shared)} blocks.** Present in every template. "
      "This is the single `Master_SOA_Template.docx`.")
    w(f"2. **MDA module — {len(mda_module)} blocks.** One conditional block "
      "(`{{DeleteIfNonMDA}}` / `{{EndDeleteIfNonMDA}}`) wrapping the MDA contract + "
      "Schedule 2 boilerplate. ON for Pearl Plus & Pearl X, OFF for Pearl Lite. "
      "Not 310 things to maintain — one toggle.")
    w(f"3. **Platform library — ~{len(plus_vs_x) + len(lite_only)} blocks.** The genuine "
      f"per-platform content: Plus-vs-X fee/ICR/TMD/PDS tables ({len(plus_vs_x)}) + "
      f"Lite-only non-MDA wording ({len(lite_only)}). Small; keyed by `{{PlatformBlock}}`.")
    w(f"4. **Risk content — {len(risk_varying_blocks)} blocks, GENERATED.** Risk-profile "
      "name woven into prose (Rec 2 portfolio name, 'assessed as X investor') + the "
      "allocation/variance table. Built at runtime from the allocation spreadsheet so "
      "the table and the prose can never disagree (kills QA defect #1).")
    w(f"5. **Residual defects — {total_residual} blocks.** MUST be fixed before collapsing "
      "(see below), or the drift is baked into the master.")
    w()
    w("**Bottom line:** 11 heavyweight Word files -> 1 master body + 1 module toggle + "
      f"~{len(plus_vs_x) + len(lite_only)}-block platform library + spreadsheet-generated "
      "risk content. The platform axis is NOT 443 blocks of maintenance — that number is "
      "TOC page-number noise plus one MDA module counted 310 times.")
    w()
    w("## Model vs risk profile — a two-axis rule (adviser-confirmed)")
    w()
    w("**'High Conviction' is a MODEL name, not a risk profile.** It is a more intense High "
      "Growth model (higher growth-asset %) and its clients sit in the **High Growth** risk "
      "profile. Confirmed by soatool Step 3, which lists only five risk profiles (High "
      "Growth / Growth / Balanced / Moderately Conservative / Conservative) — no 'High "
      "Conviction'. So the master template must separate two axes:")
    w()
    w("| Pearl MODEL (portfolio / PDS / allocation table) | RISK PROFILE (client classification prose) |")
    w("|---|---|")
    w("| Balanced | Balanced |")
    w("| Growth | Growth |")
    w("| High Growth | High Growth |")
    w("| **High Conviction** | **High Growth** (more intense) |")
    w()
    w("Consequence for generation: use the MODEL name in Rec 2 / portfolio / PDS lines "
      "('high conviction portfolio'), but the RISK PROFILE name in 'assessed as a X "
      "investor'. The HighConviction template saying 'High Growth investor' is CORRECT — "
      "NOT a defect (earlier finding retracted).")
    w()
    w("## Defects surfaced by Phase 0 (fix during the collapse)")
    w()
    w("- **Allocation variance needs model-appropriate commentary (reframed QA #1).** "
      "The Lite|HighConviction table headed 'High Growth High Conviction' shows a large "
      "target-vs-recommended variance (e.g. Cash 2.00% -> 3.96%). This is NOT simply "
      "wrong: **higher-growth / high-conviction models legitimately show larger variance, "
      "because bigger tactical moves are needed to manage volatility.** The fix is to "
      "GENERATE honest, model-appropriate commentary that explains the larger variance — "
      "not a blanket 'within expectations' claim (which is what QA flags) and not a false "
      "'exceeds tolerance' error. Commentary scales with the model's growth intensity.")
    w("- **Allocation table must be generated from actual composition.** The variance / "
      "allocation table should be built from which assets belong in the chosen model and "
      "their percentage splits (from the Pearl Models spreadsheet) against the client's "
      "balance — not hardcoded. This also removes the stray literal balance '$237,900' "
      "seen on both Current and Recommended sides of a product table (should be a `{{code}}`).")
    w("- **Grammar drift across risk variants.** 'contributions ... is close to' (Growth) "
      "vs '... are close to' (others) — same sentence, hand-edited inconsistently. Comes "
      "from generated prose = fixed once.")

    with open(OUT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("WROTE", OUT)
    print(f"shared_all={len(shared_all)} platform_varying={len(plat_varying_blocks)} "
          f"risk_varying={len(risk_varying_blocks)} residual={total_residual}")

if __name__ == "__main__":
    main()
