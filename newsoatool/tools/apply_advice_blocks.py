"""Apply the shared advice blocks (shared/advice_blocks.json) to newsoatool/Master_SOA_Template.docx.

Adds, idempotently (a block already present is skipped):
  C1  accuracy / completeness warning        end of "Scope of Your Advice"/"Advice Limitations"
  C2  Disclaimers (H2)                       under Further Information, after the PDS/TMD paragraph
  C5  Further Advice and Service (H1)        before "Next Steps", three variants behind conditional markers
  C7  Authority to Proceed additions         accuracy confirmation, proceed / proceed-with-changes choice,
                                             variation acknowledgement, privacy consent (client signature only — owner decision 2026-10-30)

Usage:  python tools/apply_advice_blocks.py [--template Master_SOA_Template.docx] [--check]
        --check   report what is present / missing and exit non-zero if anything is missing (no writes)
"""
import argparse, copy, json, os, sys
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
BLOCKS = os.path.join(HERE, '..', '..', 'shared', 'advice_blocks.json')
TEMPLATE = os.path.join(HERE, '..', 'Master_SOA_Template.docx')


def load_blocks():
    with open(BLOCKS, encoding='utf-8') as f:
        return json.load(f)


def para_text(p):
    return ''.join(t.text or '' for t in p._p.iter(qn('w:t'))).strip()


def find(doc, pred, style=None):
    for p in doc.paragraphs:
        if (style is None or p.style.name == style) and pred(para_text(p)):
            return p
    return None


def has(doc, snippet):
    return any(snippet in para_text(p) for p in doc.paragraphs)


def clone(ref, parts, parent=None, after=None):
    """A new paragraph with ref's paragraph properties and the given runs: [(text, bold)]."""
    el = copy.deepcopy(ref._p)
    for child in list(el):
        if child.tag != qn('w:pPr'):
            el.remove(child)
    ppr = el.find(qn('w:pPr'))
    if ppr is not None:   # never inherit list numbering / bullets from the reference paragraph
        for n in ppr.findall(qn('w:numPr')):
            ppr.remove(n)
    para = Paragraph(el, parent if parent is not None else ref._parent)
    ref_run = next((r for r in ref.runs if r.font.size or r.font.name), None)
    for text, bold in parts:
        r = para.add_run(text)
        if bold:
            r.bold = True
        if ref_run is not None:   # match the surrounding body text (size / font)
            r.font.size = ref_run.font.size
            r.font.name = ref_run.font.name
    if after is not None:
        para.paragraph_format.space_after = Pt(after)
    return para


def insert_after(anchor_el, paras):
    cur = anchor_el
    for p in paras:
        el = p._p if hasattr(p, '_p') else p
        cur.addnext(el)
        cur = el
    return cur


def blank_like(ref):
    return clone(ref, [])


def apply(doc, B, dry=False):
    log = []
    body_ref = find(doc, lambda t: t.startswith('Links to the investment documents'), 'Normal')   # plain body text, not a list item
    marker_ref = find(doc, lambda t: t == '{{DeleteIfNoDebts}}')
    if body_ref is None or marker_ref is None:
        raise SystemExit('Template anchors not found (plain body paragraph / DeleteIf marker). Has the template been restructured?')

    # ---- C1 accuracy warning -------------------------------------------------
    a = B['accuracy']
    if has(doc, a['lead']):
        log.append('C1 present')
    else:
        anchor = find(doc, lambda t: t.startswith('Should you change your mind and wish to receive further advice'))
        if anchor is None:
            raise SystemExit('C1 anchor ("Should you change your mind...") not found')
        if not dry:
            insert_after(anchor._p, [blank_like(anchor), clone(anchor, [(a['lead'] + ' ', True), (a['text'], False)], after=6)])
        log.append('C1 added')

    # ---- C2 disclaimers ------------------------------------------------------
    d = B['disclaimers']
    if find(doc, lambda t: t == d['heading'], 'Heading 2'):
        log.append('C2 present')
    else:
        pds_h = find(doc, lambda t: t.startswith('Product Disclosure Statements and Target Market Determinations'), 'Heading 2')
        if pds_h is None:
            raise SystemExit('C2 anchor (PDS/TMD heading) not found')
        # the PDS/TMD heading is followed by one body paragraph; the Disclaimers go after it
        nxt = pds_h._p.getnext()
        while nxt is not None and not (nxt.tag == qn('w:p') and ''.join(t.text or '' for t in nxt.iter(qn('w:t'))).strip()):
            nxt = nxt.getnext()
        if nxt is None:
            raise SystemExit('C2 anchor body paragraph not found')
        paras = [clone(pds_h, [(d['heading'], False)]), clone(body_ref, [(d['intro'], False)], after=6)]
        for it in d['items']:
            paras.append(clone(body_ref, [(it['lead'] + ' ', True), (it['text'], False)], after=6))
        if not dry:
            insert_after(nxt, paras)
        log.append('C2 added')

    # ---- C5 further advice and service ---------------------------------------
    f = B['further_service']
    if find(doc, lambda t: t == f['heading'], 'Heading 1'):
        log.append('C5 present')
    else:
        nxt_h = find(doc, lambda t: t == 'Next Steps', 'Heading 1')
        if nxt_h is None:
            raise SystemExit('C5 anchor ("Next Steps" heading) not found')
        paras = [clone(nxt_h, [(f['heading'], False)])]
        for key, cond in (('ongoing', 'NotOngoingService'), ('fixed_term', 'NotFixedTermService'), ('none', 'NotNoFurtherService')):
            paras += [clone(marker_ref, [('{{DeleteIf%s}}' % cond, False)]), clone(body_ref, [(f[key], False)], after=14), clone(marker_ref, [('{{EndDeleteIf%s}}' % cond, False)])]
        if not dry:
            nxt_h._p.addprevious(copy.deepcopy(blank_like(body_ref)._p))
            for p in paras:
                nxt_h._p.addprevious(p._p)
        log.append('C5 added')

    # ---- C7 authority to proceed ---------------------------------------------
    t = B['atp']
    # No "Please tick one option" choice and no variation acknowledgement (owner decision
    # 2026-11-17). Removed if present so a re-run can't bring them back.
    _choice = ('Please tick one option:', 'I wish to proceed with all of the recommendations',
               'I wish to proceed with the recommendations in this Statement of Advice with the following changes',
               'If I change or leave out any recommendation')
    _old = [p for p in doc.paragraphs if any(para_text(p).lstrip('☐ ').startswith(c) for c in _choice)]
    if _old:
        if not dry:
            for p in _old:
                nxt = p._p.getnext()
                if nxt is not None and nxt.tag == qn('w:p') and not ''.join(x.text or '' for x in nxt.iter(qn('w:t'))).strip():
                    nxt.getparent().remove(nxt)
                p._p.getparent().remove(p._p)
        log.append('C7 proceed-choice removed')
    if has(doc, t['accuracy_ack']):
        log.append('C7 present')
    else:
        auth = find(doc, lambda x: x.startswith('I authorise') and 'to proceed with the implementation' in x)
        if auth is None:
            raise SystemExit('C7 anchor ("I authorise ... to proceed with the implementation") not found')
        paras = [blank_like(auth), clone(auth, [(t['accuracy_ack'], False)]),
                 blank_like(auth), clone(auth, [(t['privacy_consent'], False)])]
        if not dry:
            insert_after(auth._p, paras)
        log.append('C7 text added')
    # No adviser signature on the ATP (owner decision 2026-10-30: Brightday SOAs do not require
    # the adviser's signature — only the client signs). This step used to ADD an "Adviser"
    # Name/Signature/Date block; it now removes one if present, so a re-run can't bring it back.
    def _t(e):
        return ''.join(x.text or '' for x in e.iter(qn('w:t')))
    body_el = doc.element.body
    kids = list(body_el)
    adv = [i for i, e in enumerate(kids[:-1])
           if e.tag == qn('w:p') and _t(e).strip() == 'Adviser' and kids[i + 1].tag == qn('w:tbl')
           and 'Signature' in _t(kids[i + 1]) and '{{ClientFullName}}' not in _t(kids[i + 1])]
    if not adv:
        log.append('C7 no adviser signature (correct)')
    else:
        for i in reversed(adv):
            drop = [kids[i], kids[i + 1]]
            if kids[i - 1].tag == qn('w:p') and not _t(kids[i - 1]).strip():
                drop.insert(0, kids[i - 1])
            for e in drop:
                body_el.remove(e)
        log.append('C7 adviser signature removed')
    return log


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', default=TEMPLATE)
    ap.add_argument('--check', action='store_true')
    a = ap.parse_args()
    B = load_blocks()
    doc = Document(a.template)
    log = apply(doc, B, dry=a.check)
    print('; '.join(log))
    if a.check:
        sys.exit(1 if any(x.endswith('added') for x in log) else 0)
    doc.save(a.template)
    print('saved', os.path.abspath(a.template))


if __name__ == '__main__':
    main()
