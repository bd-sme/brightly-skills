"""
build_kyc_python.py - Generate KYC File Note using python-docx
Usage: python build_kyc_python.py content.json output.docx
"""
import sys, json, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import estate_scope  # vendored copy of shared/estate_scope.py (tests/test_estate_scope.py keeps it in sync)
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = doc.styles[f'Heading {level}']
    run = p.add_run(text)
    run.font.name = 'Calibri'
    if level == 1:
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0x1D, 0x29, 0x51)
    elif level == 2:
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x1D, 0x29, 0x51)
    elif level == 3:
        run.font.size = Pt(11)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    return p

def add_label_value(doc, label, value):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(label + ': ')
    r.bold = True
    r.font.name = 'Calibri'
    r.font.size = Pt(11)
    r2 = p.add_run(value or '—')
    r2.font.name = 'Calibri'
    r2.font.size = Pt(11)
    return p

def add_prose(doc, text):
    p = doc.add_paragraph(text or '')
    p.paragraph_format.space_after = Pt(6)
    for run in p.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
    return p

def add_bullets(doc, items):
    """Render a list of strings as bullet points."""
    for item in items:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Inches(0.25)
        run = p.add_run(item or '')
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def render_narrative(doc, narrative):
    """Render a narrative that may be a prose string or a list of bullet strings."""
    if isinstance(narrative, list):
        add_bullets(doc, narrative)
    else:
        add_prose(doc, narrative)

def add_qa(doc, question, answer, num=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    label = f'Q{num}: ' if num else 'Q: '
    r = p.add_run(label)
    r.bold = True; r.font.name = 'Calibri'; r.font.size = Pt(11)
    r2 = p.add_run(question)
    r2.italic = True; r2.font.name = 'Calibri'; r2.font.size = Pt(11)
    
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(8)
    r3 = p2.add_run('A: ')
    r3.bold = True; r3.font.name = 'Calibri'; r3.font.size = Pt(11)
    r4 = p2.add_run(answer or 'Not discussed in transcript.')
    r4.font.name = 'Calibri'; r4.font.size = Pt(11)

# Estate planning is ALWAYS scoped in, limited to super beneficiary nominations and
# the client's will (Brightday policy). The model has emitted "Not in Scope — not
# discussed ..." here when estate planning wasn't raised on the call, which flows
# into the SOA as an advice limitation. Fixed in code so it can't recur; newsoatool
# reads "scoped in" in this heading as in scope.
ESTATE_SCOPE_LABEL = "Scoped in — limited to superannuation beneficiary nominations and will"

# Holistic advice extension (2026-11-16). Holistic clients buy advice on modules beyond
# super and insurance (the Scope Price Check tool). These render only when the content
# JSON has section1.holistic / section2.holistic_discussion, so a super-and-insurance
# note is unchanged. Headings deliberately avoid the word "Goals": newsoatool finds the
# standard goal sections by phrases like "estate planning goals", and a holistic
# heading containing them would be read in their place.
HOLISTIC_HEADING = 'Holistic Advice — Client Objectives and Paraplanning'
HOLISTIC_DISCUSSION_HEADING = 'Holistic Advice Discussion'
HOLISTIC_MODULES = [
    ('cash_flow', 'Cash Flow & Budgeting'),
    ('mortgage_debt', 'Mortgage & Debt'),
    ('investment_property', 'Investment Property'),
    ('investments_outside_super', 'Investments Outside Super'),
    ('tax_planning', 'Tax Planning'),
    ('education_funding', 'Education Funding'),
    ('wider_estate', 'Wider Estate Planning'),
]


def add_holistic_goals(doc, holistic):
    """Per module: '<Label> — <scope>', the client's objectives as bullets, then the facts
    the paraplanner needs (with sources) and anything still open."""
    modules = (holistic or {}).get('modules') or {}
    present = [(k, label) for k, label in HOLISTIC_MODULES if modules.get(k)]
    if not present:
        return
    add_heading(doc, HOLISTIC_HEADING, 2)
    if holistic.get('note'):
        add_prose(doc, holistic['note'])
    for key, label in present:
        m = modules[key]
        add_heading(doc, f"{label} — {m.get('scope') or 'In Scope'}", 3)
        if m.get('narrative'):
            render_narrative(doc, m['narrative'])
        for field, title in (('paraplanning', 'For the paraplanner'), ('open_items', 'Still to confirm')):
            if m.get(field):
                p = doc.add_paragraph()
                r = p.add_run(title + ':'); r.bold = True; r.font.name = 'Calibri'; r.font.size = Pt(11)
                add_bullets(doc, m[field])


# Estate scope check (2026-11-24). A holistic client who wants estate work beyond super
# nominations and the will (a trust for the children, succession for their entities)
# while "Wider estate planning" is not in scope is flagged for the adviser and
# paraplanner, never advised on and never dropped. The heading avoids "Goals" so
# newsoatool doesn't read it as a goal section, and the narrative above is unchanged.
ESTATE_CHECK_HEADING = 'Adviser Scope Check — Estate Planning Beyond Nominations'


def _strings(node):
    if isinstance(node, str):
        yield node
    elif isinstance(node, dict):
        for v in node.values():
            yield from _strings(v)
    elif isinstance(node, list):
        for v in node:
            yield from _strings(v)


def estate_scope_hits(content):
    """Hits for the estate scope check, or [] when it doesn't apply: not a holistic
    note, or Wider estate planning is in scope. The model can also list the client's
    own words in section1.goals.estate_planning.scope_flags; those always count."""
    s1 = content.get('section1') or {}
    holistic = s1.get('holistic') or {}
    if not holistic.get('modules'):
        return []
    if estate_scope.wider_estate_in_scope(holistic=holistic.get('modules')):
        return []
    estate = (s1.get('goals') or {}).get('estate_planning') or {}
    stated = [q for q in (estate.get('scope_flags') or []) if q]
    hits = [{"level": "flag", "topic": "adviser_noted", "label": "Raised by the client", "quote": q} for q in stated]
    seen = {h["quote"] for h in hits}
    texts = list(_strings({k: v for k, v in content.items() if k != 'meta'}))
    hits += [h for h in estate_scope.detect(texts) if h["quote"] not in seen]
    return hits


def add_estate_scope_check(doc, hits):
    if not hits:
        return
    add_heading(doc, ESTATE_CHECK_HEADING, 2)
    flags = [h for h in hits if h["level"] == "flag"]
    checks = [h for h in hits if h["level"] == "check"]
    add_prose(doc, "For the adviser and paraplanner, not the client. Estate planning in this advice "
                   "is limited to super beneficiary nominations and the will, and Wider estate planning "
                   "was not scoped. " + ("The client raised more than that:" if flags else
                   "Nothing beyond that was asked for, but these circumstances usually need it:"))
    add_bullets(doc, [f"{h['label']}: \"{h['quote']}\"" for h in (flags or checks)])
    if flags and checks:
        add_prose(doc, "Circumstances that may also need it:")
        add_bullets(doc, [f"{h['label']}: \"{h['quote']}\"" for h in checks])
    add_prose(doc, estate_scope.DECISION)
    add_prose(doc, "If the scope is widened, gather:")
    add_bullets(doc, estate_scope.GATHER)


def build(content, output_path):
    estate = content['section1']['goals']['estate_planning']
    if estate.get('scope') != ESTATE_SCOPE_LABEL:
        print(f"NOTE: estate planning scope {estate.get('scope')!r} replaced with "
              f"{ESTATE_SCOPE_LABEL!r} — estate planning is always scoped in.", file=sys.stderr)
        estate['scope'] = ESTATE_SCOPE_LABEL
    doc = Document()
    
    # Page setup
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    
    meta = content['meta']
    s1 = content['section1']
    s2 = content['section2']
    
    # Title
    title_p = doc.add_paragraph()
    title_run = title_p.add_run(f"{meta['client_full_name']} — KYC & File Note")
    title_run.bold = True
    title_run.font.name = 'Calibri'
    title_run.font.size = Pt(18)
    title_run.font.color.rgb = RGBColor(0x1D, 0x29, 0x51)
    title_p.paragraph_format.space_after = Pt(12)
    
    # === SECTION 1 ===
    add_heading(doc, 'Paraplanning Request & Client Goals', 1)
    
    add_heading(doc, 'Paraplanning Request', 2)
    pp = s1['paraplanning']
    add_label_value(doc, 'Platform', pp['platform'])
    add_label_value(doc, 'Risk Profile', pp['risk_profile'])
    add_label_value(doc, 'Model', pp['model'])
    add_label_value(doc, 'Insurance', pp['insurance'])
    if pp.get('further_notes'):
        add_label_value(doc, 'Further notes from the conversation', pp['further_notes'])
    doc.add_paragraph()
    
    add_heading(doc, 'Client Goals Summary', 2)
    goals = s1['goals']
    
    for key, label in [
        ('super', f"Superannuation Goals — {goals['super']['scope']}"),
        ('insurance', f"Insurance Goals — {goals['insurance']['scope']}"),
        ('contributions', f"Super Contribution Goals — {goals['contributions']['scope']}"),
        ('estate_planning', f"Estate Planning Goals — {goals['estate_planning']['scope']}"),
        ('retirement', 'Future Considerations — Retirement Goal'),
    ]:
        add_heading(doc, label, 3)
        render_narrative(doc, goals[key]['narrative'])

    add_holistic_goals(doc, s1.get('holistic'))
    _estate_hits = estate_scope_hits(content)
    if _estate_hits:
        print("FLAG: " + estate_scope.summary_line(_estate_hits), file=sys.stderr)
    add_estate_scope_check(doc, _estate_hits)

    add_heading(doc, 'Risk Profile Questions & Client Responses', 2)
    if s1.get('risk_profile_note'):
        p = doc.add_paragraph(s1['risk_profile_note'])
        p.runs[0].italic = True
        p.runs[0].font.name = 'Calibri'
        p.runs[0].font.size = Pt(11)
    
    rp = s1['risk_profile']
    questions = [
        ("What did you do with your super during the last big market downturn (such as COVID-19) or other past market crashes? i.e. did you change the way your super was invested?", rp['q1']),
        ("Why did you respond to the market crash the way you did?", rp['q2']),
        ("Moving forward, how comfortable and confident are you that you wouldn't sell growth assets at possibly temporarily reduced prices, in the event of a significant market crash?", rp['q3']),
        ("How much experience do you have with investing?", rp['q4']),
        ("Many of the biggest super funds traditionally used a default growth asset allocation of around 70% growth assets but haven't checked with you about what you're trying to achieve nor what your understanding of investing or markets is. Now that you understand more about this, you can choose to have 70% growth assets, less growth assets than this, more growth assets than this (for example 80%, 90% or more than 90% growth assets). What are you most comfortable with?", rp['q5']),
        ("A default strategy of 70% growth assets would usually require remaining invested for about 7+ years whereas a strategy of 90% growth assets would require approximately 10+ years. In light of this, how long do you think you could maintain your discipline and successfully follow through with this kind of strategy?", rp['q6']),
    ]
    for i, (q, a) in enumerate(questions, 1):
        add_qa(doc, q, a, num=i)
    
    # recommendation_label / client_confirmed default to the standard wording; set them
    # when the call doesn't support it (e.g. the questionnaire wasn't completed).
    p = doc.add_paragraph()
    r = p.add_run(rp.get('recommendation_label', "Tom's final recommendation") + ': ')
    r.bold = True; r.font.name = 'Calibri'; r.font.size = Pt(11)
    r2 = p.add_run(rp['recommendation']); r2.font.name = 'Calibri'; r2.font.size = Pt(11)
    p2 = doc.add_paragraph()
    r3 = p2.add_run("Client confirmed comfortable: "); r3.bold = True; r3.font.name = 'Calibri'; r3.font.size = Pt(11)
    r4 = p2.add_run(rp.get('client_confirmed', "Yes")); r4.font.name = 'Calibri'; r4.font.size = Pt(11)
    
    # === SECTION 2 ===
    doc.add_page_break()
    add_heading(doc, 'File Note — Meeting Record', 1)
    
    hdr = s2['header']
    add_label_value(doc, 'Client', hdr['client'])
    add_label_value(doc, 'Adviser', hdr.get('adviser', 'Thomas Strmecki'))
    add_label_value(doc, 'Date', hdr['date'])
    add_label_value(doc, 'Method', hdr.get('method', 'Telephone'))
    add_label_value(doc, 'Purpose', hdr['purpose'])
    if hdr.get('kyc_researcher'):
        add_label_value(doc, 'KYC Research', hdr['kyc_researcher'])
    p = doc.add_paragraph()
    r = p.add_run('Companion document: '); r.bold = True; r.font.name = 'Calibri'; r.font.size = Pt(11)
    r2 = p.add_run(f"KYC — {hdr['client']}. That document records client goals, scope, risk profile Q&A, and insurance needs Q&A. This document records the meeting discussion.")
    r2.font.name = 'Calibri'; r2.font.size = Pt(11)
    doc.add_paragraph()
    
    for section_name, key in [
        ('Scope Discussion', 'scope_discussion'),
        ('General Discussion', 'general_discussion'),
        ('Client Goals', 'client_goals'),
        ('Personal Insurance Discussion', 'personal_insurance'),
        ('Risk Profile Discussion', 'risk_profile_discussion'),
        ('Recommended Risk Profile', 'recommended_risk_profile'),
        ('Super Product Discussion', 'super_product_discussion'),
        ('Estate Planning Discussion', 'estate_planning_discussion'),
    ]:
        if s2.get(key):
            add_heading(doc, section_name, 2)
            add_prose(doc, s2[key])

    discussion = s2.get('holistic_discussion') or {}
    present = [(k, label) for k, label in HOLISTIC_MODULES if discussion.get(k)]
    if present:
        add_heading(doc, HOLISTIC_DISCUSSION_HEADING, 2)
        for key, label in present:
            add_heading(doc, label, 3)
            add_prose(doc, discussion[key])

    if s2.get('advice_fees'):
        add_heading(doc, 'Advice Fees', 2)
        add_prose(doc, s2['advice_fees'])

    doc.add_paragraph()
    p = doc.add_paragraph()
    r = p.add_run('File note prepared by: '); r.bold = True; r.font.name = 'Calibri'; r.font.size = Pt(11)
    r2 = p.add_run(hdr.get('prepared_by', 'Thomas Strmecki')); r2.font.name = 'Calibri'; r2.font.size = Pt(11)
    p2 = doc.add_paragraph()
    r3 = p2.add_run('Date: '); r3.bold = True; r3.font.name = 'Calibri'; r3.font.size = Pt(11)
    r4 = p2.add_run(hdr['date']); r4.font.name = 'Calibri'; r4.font.size = Pt(11)
    
    doc.save(output_path)
    print(f"Saved: {output_path}")

if __name__ == '__main__':
    content = json.loads(open(sys.argv[1], encoding='utf-8').read())
    build(content, sys.argv[2])
