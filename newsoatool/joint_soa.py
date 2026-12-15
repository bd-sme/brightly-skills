#!/opt/homebrew/bin/python3
"""
Assemble one joint SOA from two partners' single-person SOA drafts (newsoatool/JOINT_SOA_PLAN.md).

Both drafts come from the same template, so they split into the same Heading 1 sections.
joint_sections.json says which are household-level ("shared": kept once, from partner A)
and which are personal advice ("per_person": A's copy then B's, each under a label that is
just the person's name). No template wording is changed or added; everything the assembler
cannot settle itself becomes a "⚑ Brightly Review:" note for the paraplanner.

Word mechanics for content copied from B's draft into A's document:
  images re-added to A's package (de-duplicated), external links re-related, header/footer
  references in copied section breaks dropped (they inherit A's), drawing ids renumbered
  (duplicates make Word report unreadable content), B's bookmarks renamed/renumbered.
"""
import copy
import io
import json
import os
import re

from docx import Document
from docx.oxml import OxmlElement
from lxml import etree
from docx.oxml.ns import qn

import appendix_numbers as _an

HERE = os.path.dirname(os.path.abspath(__file__))
SECTIONS_JSON = os.path.join(HERE, "joint_sections.json")
REVIEW_HEX = "C05000"          # same dark orange as soatool's adviser-review notes
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
PREFACE = "__preface__"


def norm_title(text):
    """Section key: lower case, punctuation runs -> one space, and no appendix number, so the same appendix
    matches across partners even when one partner's appendices are renumbered (a Pearl Lite partner has no
    MDA appendix, so their 'Appendix 6' is the MDA partner's 'Appendix 7')."""
    return re.sub(r"[^a-z0-9]+", " ", _an.strip_number(text or "").lower()).strip()


def load_section_map(path=None):
    with open(path or SECTIONS_JSON, encoding="utf-8") as f:
        m = json.load(f)
    out = {PREFACE: m.get("preface", "shared")}
    for kind in ("shared", "per_person"):
        for t in m.get(kind, []):
            out[norm_title(t)] = kind
    return out


def _style_names(doc):
    return {s.style_id: s.name for s in doc.styles if getattr(s, "style_id", None)}


def _para_style(el, names):
    ps = el.find(qn("w:pPr") + "/" + qn("w:pStyle")) if el.tag == qn("w:p") else None
    return names.get(ps.get(qn("w:val")), "") if ps is not None else ""


def _text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def split_sections(doc):
    """[(key, title, [elements])] in body order, split at Heading 1 paragraphs with text.
    Keys repeat-safe: a second section with the same title gets "#2". The body's final
    sectPr is excluded (it stays where it is)."""
    names = _style_names(doc)
    body = doc.element.body
    sections, seen = [[PREFACE, "", []]], {}
    for el in list(body):
        if el.tag == qn("w:sectPr"):
            continue
        if _para_style(el, names).startswith("Heading 1") and _text(el).strip():
            title = _text(el).strip()
            key = norm_title(title)
            seen[key] = seen.get(key, 0) + 1
            if seen[key] > 1:
                key = f"{key}#{seen[key]}"
            sections.append([key, title, []])
        sections[-1][2].append(el)
    return [tuple(s) for s in sections if s[2] or s[0] == PREFACE]


def _review_note(text):
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "40")
    ppr.append(sp)
    p.append(ppr)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rpr.append(OxmlElement("w:b"))
    rpr.append(OxmlElement("w:i"))
    for tag in ("w:sz", "w:szCs"):
        e = OxmlElement(tag)
        e.set(qn("w:val"), "16")
        rpr.append(e)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), REVIEW_HEX)
    rpr.append(col)
    fnt = OxmlElement("w:rFonts")
    fnt.set(qn("w:ascii"), "Calibri")
    fnt.set(qn("w:hAnsi"), "Calibri")
    rpr.append(fnt)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = "⚑ Brightly Review: " + text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    p.append(r)
    return p


def _label(doc, name):
    """The per-person label: the person's name in Heading 2, nothing else (no new prose)."""
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    try:
        sid = doc.styles["Heading 2"].style_id
    except KeyError:
        sid = "Heading2"
    ps.set(qn("w:val"), sid)
    ppr.append(ps)
    ind = OxmlElement("w:ind")              # flush left: the template's Heading 2 has a 0.8" hanging indent
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:firstLine"), "0")
    ppr.append(ind)
    p.append(ppr)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = name
    r.append(t)
    p.append(r)
    return p


class _Importer:
    """Deep-copies elements from document B into document A, fixing relationship ids."""

    def __init__(self, doc_a, doc_b):
        self.a, self.b = doc_a.part, doc_b.part
        self.cache, self.warnings = {}, []
        self.bm_names = {e.get(qn("w:name")) for e in doc_a.element.body.iter(qn("w:bookmarkStart"))}
        ids = [int(e.get(qn("w:id"))) for e in doc_a.element.body.iter()
               if e.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")) and (e.get(qn("w:id")) or "").isdigit()]
        self.bm_offset = (max(ids) + 1) if ids else 0
        # Numbered lists: B's paragraphs carry B's list ids, which (same template) collide with A's,
        # so B's lists would continue A's numbering (B's objectives numbered 3, 4 after A's 1, 2).
        self.num_map = {}
        try:
            self.a_num = doc_a.part.numbering_part.element
            self.b_num = doc_b.part.numbering_part.element
        except (KeyError, NotImplementedError, AttributeError):
            self.a_num = self.b_num = None

    def _remap_num(self, b_id):
        """A new list in A's numbering for B's list `b_id`: the same definition (B's abstract list,
        imported if A lacks an identical one, plus B's own overrides), restarting at 1. Every B
        paragraph of that list maps to the same new id, so B's list stays continuous within B."""
        if b_id in self.num_map or self.a_num is None or b_id == "0":
            return self.num_map.get(b_id, b_id)
        b_nums = {n.get(qn("w:numId")): n for n in self.b_num.findall(qn("w:num"))}
        b_num = b_nums.get(b_id)
        if b_num is None:
            self.warnings.append(f"list {b_id} missing in partner B's numbering")
            self.num_map[b_id] = b_id
            return b_id
        b_abs_id = b_num.find(qn("w:abstractNumId")).get(qn("w:val"))
        b_abs = next((a for a in self.b_num.findall(qn("w:abstractNum"))
                      if a.get(qn("w:abstractNumId")) == b_abs_id), None)
        a_abs = {a.get(qn("w:abstractNumId")): a for a in self.a_num.findall(qn("w:abstractNum"))}
        abs_id = b_abs_id

        def _sig(a):
            """The list definition without its id and Word's random nsid/tmpl stamps."""
            a = copy.deepcopy(a)
            a.attrib.pop(qn("w:abstractNumId"), None)
            for x in list(a.iter(qn("w:nsid"), qn("w:tmpl"))):
                x.getparent().remove(x)
            return etree.tostring(a)
        if b_abs is not None and (abs_id not in a_abs or _sig(a_abs[abs_id]) != _sig(b_abs)):
            abs_id = str(max([int(k) for k in a_abs] + [-1]) + 1)
            new_abs = copy.deepcopy(b_abs)
            new_abs.set(qn("w:abstractNumId"), abs_id)
            first_num = self.a_num.find(qn("w:num"))
            (first_num.addprevious(new_abs) if first_num is not None else self.a_num.append(new_abs))
        new_id = str(max(int(n.get(qn("w:numId"))) for n in self.a_num.findall(qn("w:num"))) + 1)
        new = copy.deepcopy(b_num)
        new.set(qn("w:numId"), new_id)
        new.find(qn("w:abstractNumId")).set(qn("w:val"), abs_id)
        have = {o.get(qn("w:ilvl")) for o in new.findall(qn("w:lvlOverride"))}
        for lvl in range(9):
            if str(lvl) in have:
                o = next(o for o in new.findall(qn("w:lvlOverride")) if o.get(qn("w:ilvl")) == str(lvl))
                if o.find(qn("w:startOverride")) is None and o.find(qn("w:lvl")) is None:
                    o.insert(0, o.makeelement(qn("w:startOverride"), {qn("w:val"): "1"}))
                continue
            o = new.makeelement(qn("w:lvlOverride"), {qn("w:ilvl"): str(lvl)})
            o.append(o.makeelement(qn("w:startOverride"), {qn("w:val"): "1"}))
            new.append(o)
        self.a_num.append(new)
        self.num_map[b_id] = new_id
        return new_id

    def _remap(self, rid):
        if rid in self.cache:
            return self.cache[rid]
        rel = self.b.rels.get(rid)
        new = None
        if rel is None:
            self.warnings.append(f"relationship {rid} missing in partner B's draft")
        elif rel.is_external:
            new = self.a.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif rel.reltype.endswith("/image"):
            new, _ = self.a.get_or_add_image(io.BytesIO(rel.target_part.blob))
        else:
            self.warnings.append(f"unsupported relationship type copied from partner B: {rel.reltype}")
        self.cache[rid] = new
        return new

    def copy(self, el):
        el = copy.deepcopy(el)
        for ref in list(el.iter(qn("w:headerReference"), qn("w:footerReference"))):
            ref.getparent().remove(ref)
        for node in el.iter():
            for attr in list(node.attrib):
                if attr.startswith("{%s}" % R_NS):
                    new = self._remap(node.get(attr))
                    if new:
                        node.set(attr, new)
                elif attr in ("{%s}paraId" % W14_NS, "{%s}textId" % W14_NS):
                    del node.attrib[attr]          # Word regenerates these. Other w14 attributes
                                                   # (e.g. checkbox w14:val) are required: keep them.
            if node.tag == qn("w:numId") and node.getparent() is not None \
                    and node.getparent().tag == qn("w:numPr"):
                node.set(qn("w:val"), self._remap_num(node.get(qn("w:val"))))
            if node.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
                bid = node.get(qn("w:id"))
                if bid and bid.isdigit():
                    node.set(qn("w:id"), str(int(bid) + self.bm_offset))
                name = node.get(qn("w:name"))
                if name and name in self.bm_names:
                    node.set(qn("w:name"), name + "_p2")
        return el


def _renumber_drawings(doc):
    n = 0
    for tag in ("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr",):
        for e in doc.element.body.iter(tag):
            n += 1
            e.set("id", str(n))
    return n


def _same_text(els_a, els_b, names):
    """Shared-section comparison with each partner's name tokens neutralised."""
    def flat(els):
        t = " ".join(_text(e) for e in els)
        for tok in {tok for nm in names for tok in nm.split() if len(tok) > 1}:
            t = re.sub(r"\b%s\b" % re.escape(tok), "§", t)
        t = re.sub(r"\b(Mr|Mrs|Ms|Miss|Mx|Dr)\b\.?", "§", t)   # honorifics differ by person
        t = re.sub(r"\bAppendix\s+\d+", "Appendix #", t)   # numbering differs when one partner has no MDA appendix
        t = re.sub(r"§(\s*§)+", "§", t)          # "Marcus Whitfield" and "Elena Whitfield" both → "§"
        return re.sub(r"\s+", " ", t).strip()
    return flat(els_a) == flat(els_b)


def _signature(els, part):
    """Exact content of a section body: its text plus every image, chart and link it references, so two
    sections with the same caption but different charts are never treated as the same."""
    refs = []
    for e in els:
        for node in e.iter():
            for attr, rid in node.attrib.items():
                if not attr.startswith("{%s}" % R_NS):
                    continue
                rel = part.rels.get(rid)
                if rel is None:
                    refs.append(("missing", rid))
                elif rel.is_external:
                    refs.append(("ext", rel.target_ref))
                else:
                    import hashlib
                    refs.append(("part", hashlib.sha1(rel.target_part.blob).hexdigest()))
    text = re.sub(r"\s+", " ", " ".join(_text(e) for e in els)).strip()
    return text, refs


def _appendix_numbers(sections):
    """{appendix number: section key} for one partner's draft."""
    out = {}
    for key, title, _ in sections:
        m = _an.HEAD_RE.match(title or "")
        if m:
            out[int(m.group(1))] = key.split("#")[0]
    return out


def assemble(soa_paths, names, out_path, sections_path=None):
    """Combine two partners' SOA drafts into one. Returns a report dict."""
    if len(soa_paths) != 2 or len(names) != 2:
        raise ValueError("a joint SOA needs exactly two drafts and two names")
    doc_a, doc_b = Document(soa_paths[0]), Document(soa_paths[1])
    smap = load_section_map(sections_path)
    sec_a, sec_b = split_sections(doc_a), split_sections(doc_b)
    b_by_key = {k: els for k, _, els in sec_b}
    a_keys = [k for k, _, _ in sec_a]
    imp = _Importer(doc_a, doc_b)
    style_names = _style_names(doc_a)
    report = {"shared": [], "per_person": [], "only_a": [], "only_b": [], "unmapped": [],
              "shared_differs": [], "identical_once": [], "review_notes": 0}
    from_b = set()                     # id() of top-level output elements copied from partner B

    def kind_of(key):
        base = key.split("#")[0]
        return smap.get(base) or smap.get(key)

    out = []

    def note(text):
        out.append(_review_note(text))
        report["review_notes"] += 1

    def per_person_block(title_el, body_a, body_b):
        """A's heading, A's label + content, B's label + content (B's own heading dropped)."""
        if title_el is not None:
            out.append(title_el)
        if body_a is not None:
            out.append(_label(doc_a, names[0]))
            out.extend(body_a)
        if body_b is not None:
            out.append(_label(doc_a, names[1]))
            for e in body_b:
                c = imp.copy(e)
                from_b.add(id(c))
                out.append(c)

    def split_head(els):
        if els and _para_style(els[0], style_names).startswith("Heading 1"):
            return els[0], els[1:]
        return None, els

    # B-only sections go after the nearest preceding section both drafts have.
    b_only_after = {}
    prev = PREFACE
    for k, title, els in sec_b:
        if k in a_keys:
            prev = k
        else:
            b_only_after.setdefault(prev, []).append((k, title, els))

    for key, title, els_a in sec_a:
        kind = kind_of(key)
        if kind is None:
            kind = "per_person"
            report["unmapped"].append(title)
        els_b = b_by_key.get(key)
        if kind == "shared":
            report["shared"].append(title or PREFACE)
            head, rest = split_head(els_a)
            if head is not None:
                out.append(head)
            if key == PREFACE:
                note(f"joint SOA for {names[0]} and {names[1]}. The cover and opening pages come from "
                     f"{names[0]}'s draft — confirm both names appear where they should.")
            if els_b is not None and not _same_text(els_a, els_b, names):
                report["shared_differs"].append(title or PREFACE)
                note(f"this section is shared in the joint SOA (kept once, from {names[0]}'s draft), but "
                     f"{names[1]}'s draft differs — check nothing of {names[1]}'s is lost.")
            out.extend(rest)
        else:
            head, rest_a = split_head(els_a)
            rest_b = split_head(els_b)[1] if els_b is not None else None
            if els_b is None:
                report["only_a"].append(title)
            report["per_person"].append(title)
            if title in report["unmapped"]:
                if head is not None:
                    out.append(head)
                note(f"section '{title}' is not in joint_sections.json, so it is shown for each person. "
                     f"Add it to the map as shared or per_person.")
                head = None
            if rest_b is not None and title not in report["unmapped"] and _an.HEAD_RE.match(title or "")                     and _signature(rest_a, doc_a.part) == _signature(rest_b, doc_b.part):
                # An appendix that is word for word the same for both partners (same images too): show it once,
                # unlabelled. Body sections always stay per person (each partner's advice in its own block).
                report["identical_once"].append(title)
                if head is not None:
                    out.append(head)
                out.extend(rest_a)
            else:
                per_person_block(head, rest_a, rest_b)
        for bkey, btitle, bels in b_only_after.get(key, []):
            report["only_b"].append(btitle)
            bhead, brest = split_head(bels)
            if bhead is not None:
                c = imp.copy(bhead)
                from_b.add(id(c))
                out.append(c)
            per_person_block(None, None, brest)

    # Renumber the appendices 1..n in their joint order, and move each partner's references with them
    # (each partner's text cites its own numbering).
    final, n = {}, 0
    for el in out:
        if el.tag == qn("w:p") and _para_style(el, style_names).startswith("Heading 1"):
            m = _an.HEAD_RE.match(_text(el))
            if m:
                n += 1
                final.setdefault(norm_title(_text(el)), n)
                _an.set_heading_number(el, final[norm_title(_text(el))])
    maps = {}
    for who, secs in (("a", sec_a), ("b", sec_b)):
        maps[who] = {old: final[k] for old, k in _appendix_numbers(secs).items() if k in final}
    refs = 0
    for el in out:
        if el.tag == qn("w:p") and _para_style(el, style_names).startswith("Heading 1") and _an.HEAD_RE.match(_text(el)):
            continue
        mp = maps["b" if id(el) in from_b else "a"]
        for p in ([el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))):
            refs += _an.rewrite_refs(p, mp)
    report["appendices"] = n
    report["appendix_refs_renumbered"] = refs

    body = doc_a.element.body
    final_sectpr = body.find(qn("w:sectPr"))
    for el in list(body):
        if el is not final_sectpr:
            body.remove(el)
    for el in out:
        if final_sectpr is not None:
            final_sectpr.addprevious(el)
        else:
            body.append(el)
    report["drawings"] = _renumber_drawings(doc_a)
    report["warnings"] = imp.warnings
    for w in imp.warnings:
        body_note = _review_note("joint assembly: " + w)
        (final_sectpr.addprevious(body_note) if final_sectpr is not None else body.append(body_note))
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc_a.save(out_path)
    return report
