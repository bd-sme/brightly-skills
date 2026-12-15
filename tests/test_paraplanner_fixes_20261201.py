"""Paraplanner requests, 1 Dec 2026.

1. The linked TPD paragraph ('We recommend that your TPD insurance be structured as an extension of your Life cover...')
   is in every SOA that recommends TPD; the '*... your Life cover has been set to match the TPD sum' sentence appears
   only when TPD exceeds the assessed Life need. The TPD-and-Trauma version replaces it when trauma is in scope.
2. Pearl Lite (non-MDA) SOAs: Recommendation 2 uses the finalised Pearl Lite wording (no MDA sentence); High Conviction
   gets the 'manager's high-conviction ideas' sentence.
3. Pearl Lite SOAs keep the 'Investing in a <model> MDA Model Portfolio' alternative, naming the recommended portfolio
   from the SOA (never 'SAA', never the wrong model) with a red prompt to personalise the first sentence.
Run: python -m pytest tests/test_paraplanner_fixes_20261201.py"""
import io
import json
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
import soatool  # noqa: E402

TEMPLATE = ROOT / "newsoatool" / "Master_SOA_Template.docx"
LINKED = "We recommend that your TPD insurance be structured as an extension of your Life cover"
LINKED_TRAUMA = "We recommend that your TPD and Trauma insurance be structured as an extension of your Life cover"
UPLIFT = "*As your recommended TPD cover exceeds your assessed Life insurance need"
MDA_SENTENCE = "managed discretionary account (MDA) setup"
HC_SENTENCE = "This portfolio concentrates your super investments in the manager's high-conviction ideas"
LITE = json.loads((ROOT / "shared" / "advice_blocks.json").read_text(encoding="utf-8"))["pearl_lite"]


def _texts(doc):
    return ["".join(x.text or "" for x in e.iter(qn("w:t"))).replace("\xa0", " ").strip() for e in doc.element.body]


def _build(data=None, conditionals=None):
    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), dict(data or {}), dict(conditionals or {}))
    return Document(io.BytesIO(out.getvalue()))


def _all_text(doc):
    paras = [p.text for p in doc.paragraphs]
    cells = [c.text for t in doc.tables for c in t._cells]
    return "\n".join(paras + cells).replace("\xa0", " ")


# --------------------------------------------------------------------------------------------- 1. linked TPD
def test_template_structure_for_linked_tpd():
    t = _texts(Document(str(TEMPLATE)))
    i = next(k for k, x in enumerate(t) if x.startswith(LINKED))
    u = next(k for k, x in enumerate(t) if x.startswith(UPLIFT))
    # the paragraph is NOT inside the TPD-above-Life block; the uplift sentence is
    opens = [k for k, x in enumerate(t) if x == "{{DeleteIfTPDNotAboveLife}}"]
    closes = [k for k, x in enumerate(t) if x == "{{EndDeleteIfTPDNotAboveLife}}"]
    assert len(opens) == len(closes) == 1
    assert not (opens[0] < i < closes[0]) and opens[0] < u < closes[0]
    assert t[i - 1] == "{{DeleteIfScopedTrauma}}" and t[i + 1] == "{{EndDeleteIfScopedTrauma}}"
    assert not any(x.startswith("⚑ ADVISER: If the assessed Life need is below the TPD") for x in t)


# A True switch deletes its block: DeleteIfScopedTrauma removes the TPD-only paragraph (trauma is scoped),
# DeleteIfNoScopedTrauma removes the TPD-and-Trauma paragraph (trauma is not scoped).
NO_TRAUMA = {"DeleteIfScopedTrauma": False, "DeleteIfNoScopedTrauma": True}
TRAUMA = {"DeleteIfScopedTrauma": True, "DeleteIfNoScopedTrauma": False}


@pytest.mark.parametrize("cond,linked,linked_trauma,uplift", [
    ({**NO_TRAUMA, "DeleteIfTPDNotAboveLife": True}, True, False, False),     # TPD <= Life
    ({**NO_TRAUMA, "DeleteIfTPDNotAboveLife": False}, True, False, True),     # TPD > Life: Life raised
    ({**TRAUMA, "DeleteIfTPDNotAboveLife": True}, False, True, False),        # trauma scoped
    ({**NO_TRAUMA, "DeleteIfTPDNotAboveLife": False, "DeleteIfNoScopedTPD": True}, False, False, False),  # no TPD
])
def test_linked_tpd_paragraph_in_every_tpd_soa(cond, linked, linked_trauma, uplift):
    text = _all_text(_build({}, cond))
    assert (LINKED in text) == linked
    assert (LINKED_TRAUMA in text) == linked_trauma
    assert (UPLIFT in text) == uplift


# --------------------------------------------------------------------------------------------- 2 and 3. Pearl Lite
def _lite_data(model="High Conviction"):
    return {"_model": model, "{{RecommendedProduct}}": f"Pearl Lite {model}", "{{ModelNameLower}}": model.lower(),
            "{{LitePortfolioSentence}}": (LITE["rec2_sentence"].get(model) or LITE["rec2_sentence"]["default"]),
            "{{LiteLowTurnoverSentence}}": LITE["rec2_low_turnover"]}


LITE_COND = {"DeleteIfMDA": False, "DeleteIfNonMDA": True}        # Pearl Lite: keep DeleteIfMDA blocks
MDA_COND = {"DeleteIfMDA": True, "DeleteIfNonMDA": False}         # Pearl X / Plus


def test_pearl_lite_recommendation_2_wording():
    text = _all_text(_build(_lite_data("High Conviction"), LITE_COND))
    assert HC_SENTENCE in text and "periodic (typically annual) rebalancing" in text
    assert MDA_SENTENCE not in text
    g = _all_text(_build(_lite_data("Growth"), LITE_COND))
    assert HC_SENTENCE not in g and "spread your investments across a broad range of asset classes" in g


def test_mda_recommendation_2_unchanged():
    text = _all_text(_build(_lite_data("High Conviction") | {"{{RecommendedProduct}}": "Pearl X High Conviction"}, MDA_COND))
    assert MDA_SENTENCE in text and "periodic (typically annual) rebalancing" not in text


@pytest.mark.parametrize("model,growth", [("High Conviction", "98%"), ("High Growth", "90%"), ("Growth", "90%"), ("Balanced", "60%")])
def test_pearl_lite_mda_alternative(model, growth):
    d = _build(_lite_data(model), LITE_COND)
    text = _all_text(d)
    assert f"Investing in a {model} MDA Model Portfolio" in text
    assert growth in text and f"Pearl Lite {model}" in text
    assert "(SAA)" not in text and "{{Lite" not in text
    assert "Pearl Lite High Growth portfolio" not in text or model == "High Growth"
    # the personalise prompt is red, straight after the first sentence
    red = [r.text for t in d.tables for c in t._cells for p in c.paragraphs for r in p.runs
           if r.font.color and r.font.color.type and str(r.font.color.rgb) == "FF0000"]
    assert any("personalise this sentence" in x for x in red)


def test_mda_soa_has_no_pearl_lite_alternative():
    text = _all_text(_build(_lite_data("High Conviction") | {"{{RecommendedProduct}}": "Pearl X High Conviction"}, MDA_COND))
    assert "MDA Model Portfolio" not in text.replace("Investing in a Portfolio without", "")
    assert "Investing in a Portfolio without a Managed Discretionary Account" in text


def test_model_key():
    assert soatool.pearl_lite_model_key("High Growth – high conviction") == "High Conviction"
    assert soatool.pearl_lite_model_key("High Growth") == "High Growth"
    assert soatool.pearl_lite_model_key("Growth") == "Growth"
    assert soatool.pearl_lite_model_key("Moderate") == "Balanced"
    assert soatool.pearl_lite_model_key("") == ""
