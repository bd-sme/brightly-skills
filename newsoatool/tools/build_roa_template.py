"""Build newsoatool/ROA_No_Change_Template.docx (C9 + C10) from the shared advice blocks.

One template covers the "No Change" ROA and the "Review - No Change" ROA (a goals-progress section that is kept
only for reviews). Styles and page set-up come from Master_SOA_Template.docx so the ROA matches the SOA; the body
is built fresh. All shared wording comes from shared/advice_blocks.json.

Switches (see tools/roa_fill.py): review, circumstances_changed, costs_changed.
Usage: python tools/build_roa_template.py
"""
import copy
import json
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
MASTER = os.path.join(HERE, '..', 'Master_SOA_Template.docx')
OUT = os.path.join(HERE, '..', 'ROA_No_Change_Template.docx')
BLOCKS = os.path.join(HERE, '..', '..', 'shared', 'advice_blocks.json')


def clear_body(doc):
    body = doc.element.body
    for el in list(body):
        if el.tag != qn('w:sectPr'):
            body.remove(el)
    # keep the final section only (page size / margins); drop header/footer references that point at removed sections
    sect = body.find(qn('w:sectPr'))
    for ref in list(sect):
        if ref.tag in (qn('w:headerReference'), qn('w:footerReference')):
            sect.remove(ref)
    for t in sect.findall(qn('w:titlePg')):
        sect.remove(t)


def drop_unused_media(doc):
    xml = doc.element.xml
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype.endswith('/image') and ('"%s"' % rid) not in xml:
            doc.part.rels.pop(rid)


def main():
    B = json.load(open(BLOCKS, encoding='utf-8'))
    doc = Document(MASTER)
    clear_body(doc)

    def P(text='', style='Normal', bold_lead=None):
        p = doc.add_paragraph(style=style)
        if bold_lead:
            p.add_run(bold_lead + ' ').bold = True
        if text:
            p.add_run(text)
        p.paragraph_format.space_after = Pt(6)
        return p

    def block(key, *paras):
        P('{{DeleteIf%s}}' % key)
        for t in paras:
            P(t)
        P('{{EndDeleteIf%s}}' % key)

    R = B['roa']
    # ---- letter ----
    P('{{CurrentDate}}')
    P()
    P('{{ClientFullName}}')
    P('{{ClientAddress}}')
    P()
    P('Dear {{ClientFirstNames}},')
    doc.add_paragraph('Record of Advice', style='Heading 1')
    P('This Record of Advice (ROA) records the advice we gave you in our meeting on {{MeetingDate}}.')
    P(R['supplements'])
    block('CircumstancesChanged', R['circumstances_same'])
    block('CircumstancesSame', R['circumstances_changed'])
    P(B['accuracy']['text'], bold_lead=B['accuracy']['lead'])
    P('Unless we say otherwise, all amounts for fees and charges in this ROA include GST.')
    P('If you have any questions, or would like to fine-tune any part of our advice, please contact us.')
    P()
    P('Yours sincerely,')
    P()
    P('{{AdviserName}}')
    P('An authorised representative (No. {{AdviserARN}}) of Brightday Australia Pty Ltd (CAR: {{CARNumber}})')
    P('authorised under {{LicenseeName}} (AFSL: {{AFSLNumber}})')
    P('P: {{PracticePhone}}')
    P('A: {{PracticeAddress}}')
    P('E: {{PracticeEmail}}')
    P('ABN {{PracticeABN}}')

    # ---- advice ----
    doc.add_paragraph('Our Advice', style='Heading 1').paragraph_format.page_break_before = True
    P(R['recommendation_no_change'])
    P('{{AdviceSummary}}')
    doc.add_paragraph('Your Current Portfolio', style='Heading 2')
    P('{{PortfolioSummary}}')
    doc.add_paragraph('Asset Allocation', style='Heading 2')
    P('{{AssetAllocationSummary}}')

    # ---- review (C10) ----
    P('{{DeleteIfNotReview}}')
    doc.add_paragraph('Review of Your Goals', style='Heading 1')
    P(R['review_intro'])
    heads = R['goals_headers']
    tbl = doc.add_table(rows=2, cols=len(heads))
    try:
        tbl.style = 'Table Grid'
    except Exception:
        pass
    for i, h in enumerate(heads):
        tbl.rows[0].cells[i].text = ''
        tbl.rows[0].cells[i].paragraphs[0].add_run(h).bold = True
    for i, code in enumerate(('{{GoalName}}', '{{GoalTarget}}', '{{GoalNow}}', '{{GoalStatus}}')):
        tbl.rows[1].cells[i].text = code
    for row in tbl.rows:
        for c in row.cells:
            for cp in c.paragraphs:
                cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    P()
    P('{{ReviewSummary}}')
    P('{{EndDeleteIfNotReview}}')

    # ---- reasons, alternatives ----
    doc.add_paragraph('Reasons for Our Advice', style='Heading 1')
    P(R['reasons_intro'])
    for r in R['reasons']:
        P(r)
    block('CircumstancesChanged', R['reasons_circumstances'])
    doc.add_paragraph('Alternatives Considered', style='Heading 1')
    P(R['alternatives'])

    # ---- costs and relationships ----
    doc.add_paragraph('Costs and Relationships', style='Heading 1')
    block('CostsChanged', R['costs_same'])
    block('CostsSame', R['costs_changed'])
    P('{{PreparationFeeStatement}}', bold_lead='Advice preparation fee:')

    # ---- further information, cooling-off, disclaimers ----
    doc.add_paragraph('Further Information', style='Heading 1')
    P(R['fsg_copy'])
    P(R['cooling_off'])
    d = B['disclaimers']
    doc.add_paragraph(d['heading'], style='Heading 2')
    P(d['intro'])
    for it in d['items']:
        P(it['text'], bold_lead=it['lead'])

    drop_unused_media(doc)
    doc.save(OUT)
    print('saved', os.path.abspath(OUT), round(os.path.getsize(OUT) / 1024), 'KB')


if __name__ == '__main__':
    main()
