#!/usr/bin/env python3
"""
Pearl Performance Fee insert (2026-10-26).

Every SOA for a Pearl model (Lite, X or Plus) carries a "Pearl Performance Fee" section (first added by hand to the
125 client packs on 15 October 2026). Since 2026-11-19 it sits at the end of Appendix 2 with a worked $100,000
example, and "Our investment strategy" points to it. This pins:
  - the insert is in Master_SOA_Template.docx, after the fact sheet and its page break, inside its own
    {{DeleteIfNoPearlPerformanceFee}} block, and its text is the wording in shared/advice/pearl_performance_fee.json;
  - the profile -> benchmark rule follows the Pearl IPS (Moderate -> Balanced, High Conviction -> High Growth);
  - the block is kept for every Pearl platform and dropped for a named non-Pearl platform;
  - a built SOA has the codes filled (no stray {{...}}) and, for a non-Pearl platform, no trace of the insert.

Run: python3 -m pytest tests/test_pearl_performance_fee_insert.py
"""
import io
import json
import re
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
sys.path.insert(0, str(ROOT / "shared"))
import risk_profiles  # noqa: E402
import soatool  # noqa: E402

TEMPLATE = ROOT / "newsoatool" / "Master_SOA_Template.docx"
PF = json.loads((ROOT / "shared" / "pearl_performance_fee.json").read_text(encoding="utf-8"))


def _body_texts(doc):
    return ["".join(t.text or "" for t in el.iter(qn("w:t"))) for el in doc.element.body.iterchildren()]


def _insert_wording():
    out = [PF["title"], PF["intro"]]
    for s in PF["sections"]:
        out.append(s["heading"])
        paras = list(s["paragraphs"])
        if s.get("table"):                       # worked example: heading, intro, the table (its cells' text), one line per year
            tb = s["table"]
            paras[1:1] = [tb["heading"], tb["intro"], "".join(tb["head"] + [c for r in tb["rows"] for c in r])] + tb.get("after", [])
        out += paras
        out += [f"{n}.  {x}" for n, x in enumerate(s.get("list", []), start=1)]
        out += s.get("after", [])
    return out


def _heading1(doc, el):
    ppr = el.find(qn("w:pPr"))
    sty = ppr.find(qn("w:pStyle")) if ppr is not None else None
    return sty is not None and sty.get(qn("w:val")) in ("Heading1", "Heading 1")


def test_template_has_the_insert_in_appendix_2():
    doc = Document(str(TEMPLATE))
    texts = _body_texts(doc)
    els = list(doc.element.body.iterchildren())
    title = texts.index(PF["title"])
    start = max(i for i in range(title) if texts[i] == "{{DeleteIfNoPearlPerformanceFee}}")
    end = texts.index("{{EndDeleteIfNoPearlPerformanceFee}}", title)
    block = [t for t in texts[start + 1:end] if t.strip()]
    assert block == _insert_wording(), "template insert text differs from pearl_performance_fee.json"
    # at the end of Appendix 2 (owner decision 2026-11-19), on its own page, before the page break that ends it
    heads = [i for i, el in enumerate(els) if el.tag == qn("w:p") and _heading1(doc, el)]
    a2 = next(i for i in heads if texts[i].startswith("Appendix 2:"))
    a3 = next(i for i in heads if texts[i].startswith("Appendix 3:"))
    assert a2 < start < end < a3
    assert any(b.get(qn("w:type")) == "page" for b in els[start + 1].iter(qn("w:br"))), "starts on its own page"
    assert any(b.get(qn("w:type")) == "page" for b in els[end + 1].iter(qn("w:br"))), "Appendix 2's closing page break follows"
    # no longer straight after the fact sheet: that page is followed by the next section
    rels = {rid: rel.target_ref for rid, rel in doc.part.rels.items() if "image" in rel.reltype}
    fs = next(i for i, el in enumerate(els) if any(rels.get(b.get(qn("r:embed")), "").endswith("image4.png") for b in el.iter(qn("a:blip"))))
    assert texts[fs + 2].startswith("Why we believe it is in your best interest")


def test_investment_strategy_points_to_appendix_2():
    doc = Document(str(TEMPLATE))
    texts = _body_texts(doc)
    i = texts.index(PF["strategy_reference"])
    assert "Appendix 2: Background to Strategy Recommendations" in PF["strategy_reference"]
    assert texts[i - 1] == "{{DeleteIfNoPearlPerformanceFee}}" and texts[i + 1] == "{{EndDeleteIfNoPearlPerformanceFee}}"
    strat = max(j for j in range(i) if texts[j] == "Our investment strategy")
    assert i - strat < 40, "the reference sits on the Our investment strategy page"
    allt = "\n".join(texts)
    assert PF["cost_reference"]["new"] in allt and PF["cost_reference"]["old"] not in allt


@pytest.mark.parametrize("profile,model,shown,bench", [
    ("High Growth", "High Conviction", "High Growth", "High Growth"),
    ("High Conviction", "", "High Growth", "High Growth"),
    ("High Growth", "", "High Growth", "High Growth"),
    ("Growth", "", "Growth", "Growth"),
    ("Balanced", "Balanced", "Balanced", "Balanced"),
    ("Moderate", "", "Moderate", "Balanced"),
    ("Conservative", "", "Conservative", "Conservative"),
    ("", "Growth", "Growth", "Growth"),
])
def test_profile_and_benchmark_follow_the_ips(profile, model, shown, bench):
    assert risk_profiles.performance_fee_profile(profile, model) == (shown, bench)
    assert bench in PF["benchmarks"]


@pytest.mark.parametrize("profile", ["Moderately Conservative", ""])
def test_unknown_profile_is_not_guessed(profile):
    assert risk_profiles.performance_fee_profile(profile)[1] is None


def _conditionals(platform):
    from openpyxl import Workbook
    import tempfile
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])
    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "ff.xlsx"
        wb.save(p)
        _, cond = soatool.read_fact_finder(p.read_bytes(), "Balanced", False, platform=platform)
    return cond


@pytest.mark.parametrize("platform,deleted", [
    ("Pearl X (DAA)", False), ("Pearl Plus", False), ("Pearl Lite (SAA)", False), ("Pearl Lite", False), ("", False),
    ("Netwealth Super Accelerator", True),
])
def test_insert_kept_for_pearl_only(platform, deleted):
    assert _conditionals(platform)["DeleteIfNoPearlPerformanceFee"] is deleted


def _build(delete):
    data = {
        "{{PlatformName}}": "Pearl X",
        "{{PerformanceFeeProfile}}": "High Growth",
        "{{PerformanceFeeBenchmark}}": PF["benchmarks"]["High Growth"],
        "{{PerformanceFeeStart}}": PF["start_sentence"],
    }
    out, _missing = soatool.process_soa(TEMPLATE.read_bytes(), data, {"DeleteIfNoPearlPerformanceFee": delete})
    return "\n".join(p.text for p in Document(io.BytesIO(out.getvalue())).paragraphs)


@pytest.fixture(scope="module")
def built_with_insert():
    return _build(False)


def test_built_soa_has_the_filled_insert(built_with_insert):
    t = built_with_insert
    assert "Your recommended model portfolio is Pearl X. In addition to the ongoing model management fees" in t
    assert "The benchmark for your High Growth risk profile is the S&P Blended High Growth index." in t
    assert "1.  the dollar amount by which your portfolio value is above the benchmark value; and" in t
    assert "Pearl has advised that the performance fee applies from no later than 1 October 2026." in t
    for stray in ("{{PerformanceFee", "{{PlatformName}}", "DeleteIfNoPearlPerformanceFee"):
        assert stray not in t.split("Pearl Performance Fee", 1)[1].split("Why we believe", 1)[0], stray


def test_built_soa_for_non_pearl_platform_has_no_insert():
    t = _build(True)
    assert "Your recommended model portfolio is" not in t
    assert "the dollar amount by which your portfolio value is above the high water mark" not in t
    assert "DeleteIfNoPearlPerformanceFee" not in t


# ---- soa-compliance-check E2 -----------------------------------------------------------------------------------------
sys.path.insert(0, str(ROOT / "soa-compliance-check" / "scripts"))
import automated_checks as ac  # noqa: E402


def _filled_pearl_soa():
    """The master template as soatool leaves it for a Pearl X High Growth client (insert kept, codes filled)."""
    data = {
        "{{PlatformName}}": "Pearl X",
        "{{PerformanceFeeProfile}}": "High Growth",
        "{{PerformanceFeeBenchmark}}": PF["benchmarks"]["High Growth"],
        "{{PerformanceFeeStart}}": PF["start_sentence"],
    }
    out, _missing = soatool.process_soa(TEMPLATE.read_bytes(), data, {"DeleteIfNoPearlPerformanceFee": False})
    return Document(io.BytesIO(out.getvalue()))


def _pf_findings(doc):
    return [r for r in ac.check_e2(doc) if "Pearl Performance Fee" in r["location"]]


def test_e1_passes_an_soa_that_carries_the_insert():
    d = _filled_pearl_soa()
    d.add_paragraph("We recommend the Pearl X High Growth portfolio.")
    r = _pf_findings(d)
    assert len(r) == 3 and all(x["status"] == "PASS" for x in r), r


def test_e1_flags_a_pearl_soa_without_the_insert():
    d = _filled_pearl_soa()
    els = list(d.element.body.iterchildren())
    texts = ["".join(t.text or "" for t in e.iter(qn("w:t"))) for e in els]
    start = texts.index(PF["title"])
    end = next(i for i in range(start, len(texts)) if texts[i].startswith("The performance fee depends on future investment performance"))
    for e in els[start:end + 1]:
        e.getparent().remove(e)
    d.add_paragraph("We recommend the Pearl X High Growth portfolio.")
    r = _pf_findings(d)
    assert len(r) == 3 and all(x["status"] == "FLAG" and x["severity"] == "material" for x in r), r


def test_e1_ignores_a_non_pearl_soa():
    d = Document()
    d.add_paragraph("We recommend the Netwealth Super Accelerator.")
    assert ac.check_e2(d) == []


def _money(x):
    return 0.0 if x.startswith("Nil") or not x else float(x.replace("$", "").replace(",", "").replace("%", ""))


def test_worked_example_adds_up():
    """The $100,000 worked example over four quarters (benchmark 1.5% a quarter, portfolio 2.25%, Quarter 2 below the
    benchmark, no negative returns) is internally consistent: fee = 20% of the lesser of the amount above the benchmark
    value and above the high water mark, GST 10%; after a fee the high water mark and the benchmark starting value reset
    to the value after the fee; with no fee the benchmark value carries forward."""
    tb = next(s["table"] for s in PF["sections"] if s.get("table"))
    rows = {r[0]: r[1:] for r in tb["rows"]}
    assert tb["head"][1:] == ["Quarter 1", "Quarter 2", "Quarter 3", "Quarter 4"]
    assert rows["Portfolio value at start of quarter"][0] == "$100,000"
    assert all(_money(x) >= 0 for x in rows["Portfolio return"] + rows["Benchmark return"]), "no negative returns"
    fee_row = "Performance fee (20% of the lesser amount)"
    for q in range(4):
        v = {k: _money(r[q]) for k, r in rows.items()}
        start, bstart = v["Portfolio value at start of quarter"], v["Benchmark value at start of quarter"]
        end = v["Portfolio value at end of quarter, before the fee"]
        bench = v["Benchmark value at end of quarter"]
        assert end == round(start * (1 + v["Portfolio return"] / 100))
        assert bench == round(bstart * (1 + v["Benchmark return"] / 100))
        hwm = v["High water mark"]
        assert v["Amount above the benchmark value"] == end - bench
        assert v["Amount above the high water mark"] == end - hwm
        lesser = max(0.0, min(end - bench, end - hwm))
        assert v["Lesser of the two amounts"] == lesser
        assert v[fee_row] == pytest.approx(round(lesser * 0.2, 2))
        assert v["GST (10%)"] == pytest.approx(round(v[fee_row] * 0.1, 2))
        after = round(end - v[fee_row] - v["GST (10%)"])
        assert v["Portfolio value after the fee"] == after
        if q < 3:
            nxt = {k: _money(r[q + 1]) for k, r in rows.items()}
            assert nxt["Portfolio value at start of quarter"] == after
            assert nxt["High water mark"] == (after if lesser else hwm)
            assert nxt["Benchmark value at start of quarter"] == (after if lesser else bench)
    q2 = {k: _money(r[1]) for k, r in rows.items()}
    assert q2["Portfolio return"] < q2["Benchmark return"] and q2[fee_row] == 0 and q2["Amount above the high water mark"] > 0, \
        "Quarter 2 shows the benchmark test stopping a fee"

def test_worked_example_highlights_the_portfolio_value_rows():
    """The portfolio value before the fee and after the fee are shaded and bold (owner request 2026-11-19); no other row is."""
    tb = next(s["table"] for s in PF["sections"] if s.get("table"))
    assert tb["highlight_rows"] == ["Portfolio value at end of quarter, before the fee", "Portfolio value after the fee"]
    doc = Document(str(TEMPLATE))
    tbl = next(t for t in doc.tables if len(t.rows) > 1 and t.rows[1].cells[0].text.strip() == tb["rows"][0][0])
    shaded = []
    for row in tbl.rows:
        fills = {(c._tc.tcPr.find(qn("w:shd")).get(qn("w:fill")) if c._tc.tcPr is not None and c._tc.tcPr.find(qn("w:shd")) is not None else None)
                 for c in row.cells}
        if fills == {tb["highlight_fill"]}:
            shaded.append(row.cells[0].text.strip())
            assert all(r.bold for c in row.cells for p in c.paragraphs for r in p.runs), row.cells[0].text
        else:
            assert tb["highlight_fill"] not in fills, row.cells[0].text
    assert shaded == tb["highlight_rows"]
