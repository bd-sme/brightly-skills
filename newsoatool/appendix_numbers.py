"""Appendix numbering helpers shared by soatool (single SOA) and joint_soa (couples).

The template cites appendices by number in body text ("see Appendix 5", "Appendix 6 of this document"). When an
appendix is removed (the MDA appendix for a Pearl Lite client) or a joint SOA combines two partners' appendices,
the headings are renumbered, and those references must follow. Edits keep the paragraph's runs (only the digits
change), so formatting survives run-splitting."""
import re

from docx.oxml.ns import qn

HEAD_RE = re.compile(r"^\s*Appendix\s+(\d+)\b")
REF_RE = re.compile(r"\bAppendix\s+(\d+)\b")
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def strip_number(title):
    """'Appendix 6: Background to Insurance Recommendations' -> 'Background to Insurance Recommendations'."""
    return re.sub(r"^\s*Appendix\s+\d+\s*[:.\-–]?\s*", "", title or "", flags=re.I)


def _replace_span(p, start, end, new):
    """Replace characters [start, end) of the paragraph's text with `new`, keeping every run."""
    pos, first = 0, True
    for t in list(p.iter(qn("w:t"))):
        s = t.text or ""
        a, b = pos, pos + len(s)
        pos = b
        if b <= start or a >= end:
            continue
        lo, hi = max(start, a) - a, min(end, b) - a
        t.text = s[:lo] + (new if first else "") + s[hi:]
        t.set(_XML_SPACE, "preserve")
        first = False


def heading_number(p):
    m = HEAD_RE.match(ptext(p))
    return int(m.group(1)) if m else None


def set_heading_number(p, new):
    m = HEAD_RE.match(ptext(p))
    if m and int(m.group(1)) != new:
        _replace_span(p, m.start(1), m.end(1), str(new))


def rewrite_refs(p, mapping):
    """Rewrite 'Appendix <old>' as 'Appendix <new>' in one paragraph for every old -> new in `mapping`.
    Right to left, so earlier offsets stay valid. Returns the number of references changed."""
    n = 0
    for m in reversed(list(REF_RE.finditer(ptext(p)))):
        old = int(m.group(1))
        new = mapping.get(old)
        if new is not None and new != old:
            _replace_span(p, m.start(1), m.end(1), str(new))
            n += 1
    return n
