"""Practice (Corporate Authorised Representative) details, templates and brand colours for advice documents.

Brightday is the default. Another practice (e.g. "prosperum") picks its own SOA/ROA templates from
shared/practices.json, fills the practice and adviser fields, and recolours the generated tables and charts
(the builders draw them in Brightday navy/magenta) into its own palette.
"""
import io
import json
import os
import re
import zipfile

from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
NEWSOATOOL = os.path.join(HERE, "..", "newsoatool")
DEFAULT = "brightday"


def _all():
    with open(os.path.join(HERE, "practices.json"), encoding="utf-8") as f:
        return {k: v for k, v in json.load(f).items() if not k.startswith("_")}


def key(practice):
    k = str(practice or DEFAULT).strip().lower()
    for name in _all():
        if k == name or k.startswith(name):          # "Prosperum Wealth" -> prosperum
            return name
    raise ValueError(f"Unknown practice {practice!r}; add it to shared/practices.json")


def detect(text):
    """Which practice the client notes point to (house rule in CLAUDE.md): returns the practice key when exactly one
    practice's "detect" words appear in `text` (whole words, case-insensitive), otherwise None -> ASK, never guess.
    'Prosperum' / Scott Brouwer / David Jennings -> prosperum; 'Brightday Australia' / Thomas or Tom Strmecki -> brightday."""
    t = str(text or "")
    hits = [name for name, rec in _all().items()
            if any(re.search(r"(?<![\w])" + re.escape(w) + r"(?![\w])", t, re.I) for w in rec.get("detect") or [])]
    return hits[0] if len(hits) == 1 else None


def load(practice=None):
    return dict(_all()[key(practice)], key=key(practice))


def template(practice, kind):
    """Absolute path of the practice's 'soa' / 'roa' / 'ofa' template, or None if it has none."""
    rel = load(practice).get(f"{kind}_template")
    return os.path.normpath(os.path.join(NEWSOATOOL, rel)) if rel else None


def adviser(practice, name):
    """Adviser details from the practice record ({} if unknown); matched on full name, case-insensitive."""
    for n, d in (load(practice).get("advisers") or {}).items():
        if n.lower() == str(name or "").strip().lower():
            return dict(d, name=n)
    return {}


def adviser_values(practice, config):
    """AdviserName / AdviserARN / AdviserEmail for a run: config first, then the practice's adviser record, then a
    visible [adviser: ...] prompt (practice templates other than Brightday's name no adviser)."""
    adv = adviser(practice, config.get("adviser_name"))
    return {"AdviserName": config.get("adviser_name") or "[adviser: adviser name]",
            "AdviserARN": config.get("adviser_arn") or adv.get("arn") or "[adviser: ASIC adviser number]",
            "AdviserEmail": config.get("adviser_email") or adv.get("email") or "[adviser: adviser email]"}


def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def has_field(p):
    return any(True for _ in p.iter(qn("w:fldChar"))) or any(True for _ in p.iter(qn("w:fldSimple")))


def set_text(p, text):
    ts = list(p.iter(qn("w:t")))
    ts[0].text = text
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for t in ts[1:]:
        t.text = ""


def replace_in(p, pairs):
    for t in p.iter(qn("w:t")):                     # run-local first (keeps formatting and fields intact)
        for a, b in pairs:
            if t.text and a in t.text:
                t.text = t.text.replace(a, b)
    full = ptext(p)
    if any(a in full for a, _ in pairs) and not has_field(p):
        for a, b in pairs:                          # split across runs: rewrite the paragraph's text
            full = full.replace(a, b)
        set_text(p, full)


def all_paragraphs(doc):
    yield from doc.element.body.iter(qn("w:p"))
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header,
                   s.even_page_footer):
            if not hf.is_linked_to_previous:
                yield from hf._element.iter(qn("w:p"))


def rebrand_bytes(docx_bytes, practice, values=None):
    """Swap any Brightday text left in a finished document (scenario library blocks, fee tables) for the practice's,
    using its "replace" pairs; {{codes}} in the replacements are filled from `values` (e.g. {"AdviserName": ...})."""
    pairs = load(practice).get("replace") or []
    if not pairs:
        return docx_bytes
    from docx import Document
    values = values or {}
    filled = [(a, re.sub(r"\{\{(\w+)\}\}", lambda m: str(values.get(m.group(1)) or m.group(0)), b)) for a, b in pairs]
    doc = Document(io.BytesIO(docx_bytes))
    for p in list(all_paragraphs(doc)):
        replace_in(p, filled)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


_HEX = re.compile(r'((?:w:val|w:fill|w:color|val)=")([0-9A-Fa-f]{6})(")')


def recolour_xml(xml, mapping):
    m = {k.upper(): v for k, v in mapping.items()}
    return _HEX.sub(lambda g: g.group(1) + m.get(g.group(2).upper(), g.group(2)) + g.group(3), xml)


def recolour_bytes(docx_bytes, practice):
    """Swap Brightday colours for the practice's in every Word part (body, headers, footers, styles, charts).
    Returns the input unchanged for Brightday or a practice without a recolour map."""
    mapping = load(practice).get("recolour") or {}
    if not mapping:
        return docx_bytes
    src = zipfile.ZipFile(io.BytesIO(docx_bytes))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.endswith(".xml") and item.filename.startswith("word/"):
                data = recolour_xml(data.decode("utf-8"), mapping).encode("utf-8")
            dst.writestr(item, data)
    return out.getvalue()


def apply_chart_palette(practice):
    """Point the matplotlib allocation chart (model_assets) at the practice's colours."""
    chart = load(practice).get("chart") or {}
    if not chart:
        return
    import model_assets
    model_assets._NAVY = chart.get("navy", model_assets._NAVY)
    model_assets._PINK = chart.get("accent", model_assets._PINK)
