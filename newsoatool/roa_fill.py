"""Fill ROA_No_Change_Template.docx for one client (C9 No Change ROA, C10 Review - No Change ROA).

    python roa_fill.py inputs.json output.docx

inputs.json (see roa_inputs.example.json): client and practice details, the previous advice, the meeting, and the switches
  review (bool)                 keep the "Review of Your Goals" section and fill the goals table from `goals`
  circumstances_changed (bool)  say what changed (CircumstancesChanges) instead of "not changed significantly"
  costs_changed (bool)          say what changed (CostChanges) instead of "not changed"
  practice (str)                brightday (default) or prosperum: the practice's template and details (PracticeName,
                                CARNumber, PracticePhone, PracticeAddress, PracticeEmail, PracticeABN) and, from
                                AdviserName, the adviser's ARN; anything in inputs.json still wins
Anything the inputs don't supply stays as a visible {{Code}} and is listed at the end, so nothing is silently blank.
Shared wording comes from the template (built from shared/advice_blocks.json). advice_currency_days defaults to 30.
"""
import io
import json
import os
import re
import sys

from docx import Document
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'shared'))
import practice as PR  # noqa: E402
TEMPLATE = os.path.join(HERE, 'ROA_No_Change_Template.docx')
CODE = re.compile(r'\{\{(\w+)\}\}')
DEFAULTS = {
    'LicenseeName': 'Banyan Securities Pty Ltd',
    'AdviceCurrencyDays': '30',
    'PreparationFeeStatement': 'There is no fee payable for preparing this Record of Advice.',
}


def el_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))


def apply_conditionals(doc, delete):
    """Remove every {{DeleteIfX}} ... {{EndDeleteIfX}} block whose key X is True in `delete`; always remove the marker paragraphs."""
    body = doc.element.body
    drop, stack = [], []
    for el in list(body):
        txt = el_text(el).strip()
        m = re.fullmatch(r'\{\{DeleteIf(\w+)\}\}', txt)
        e = re.fullmatch(r'\{\{EndDeleteIf(\w+)\}\}', txt)
        if m:
            stack.append(bool(delete.get(m.group(1))))
            drop.append(el)
        elif e:
            stack.pop()
            drop.append(el)
        elif any(stack):
            drop.append(el)
    for el in drop:
        body.remove(el)


def replace_in_paragraph(p, values, missing):
    for run in p.runs:
        if '{{' in run.text:
            def sub(m):
                k = m.group(1)
                if k in values and values[k] not in (None, ''):
                    return str(values[k])
                missing.add(k)
                return m.group(0)
            run.text = CODE.sub(sub, run.text)


def all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for c in t._cells:
            for p in c.paragraphs:
                yield p


def fill_goals(doc, goals):
    for t in doc.tables:
        if len(t.rows) == 2 and '{{GoalName}}' in t.rows[1].cells[0].text:
            tmpl = t.rows[1]
            if not goals:
                return
            import copy
            for g in goals:
                new = copy.deepcopy(tmpl._tr)
                tmpl._tr.addprevious(new)
                row = t.rows[len(t.rows) - 2]
                for cell, key in zip(row.cells, ('goal', 'target', 'now', 'status')):
                    cell.paragraphs[0].runs[0].text = str(g.get(key, ''))
            t._tbl.remove(tmpl._tr)
            return


def practice_values(inputs):
    """Practice and adviser details from shared/practices.json, under anything inputs.json gives."""
    rec = PR.load(inputs.get('practice'))
    vals = dict(DEFAULTS, PracticeName=rec['name'])
    for code, field in (('CARNumber', 'car_number'), ('PracticePhone', 'phone'), ('PracticeAddress', 'address'),
                        ('PracticeEmail', 'email'), ('PracticeABN', 'abn')):
        if rec.get(field):
            vals[code] = rec[field]
    adv = PR.adviser(rec['key'], inputs.get('AdviserName'))
    if adv.get('arn'):
        vals['AdviserARN'] = adv['arn']
    if adv.get('email') and not rec.get('email'):
        vals['PracticeEmail'] = adv['email']
    return rec, vals


def build(inputs):
    rec, vals = practice_values(inputs)
    d = Document(PR.template(rec['key'], 'roa') if inputs.get('practice') else TEMPLATE)
    review = bool(inputs.get('review'))
    delete = {'NotReview': not review, 'CircumstancesChanged': bool(inputs.get('circumstances_changed')), 'CircumstancesSame': not inputs.get('circumstances_changed'),
              'CostsChanged': bool(inputs.get('costs_changed')), 'CostsSame': not inputs.get('costs_changed')}
    apply_conditionals(d, delete)
    if review:
        fill_goals(d, inputs.get('goals') or [])
    vals.update({k: v for k, v in inputs.items() if isinstance(v, (str, int, float))})
    if inputs.get('advice_currency_days') is not None:
        vals['AdviceCurrencyDays'] = str(inputs['advice_currency_days'])
    missing = set()
    for p in all_paragraphs(d):
        replace_in_paragraph(p, vals, missing)
    return d, sorted(missing)


def main():
    if len(sys.argv) != 3:
        raise SystemExit(__doc__)
    inputs = json.load(open(sys.argv[1], encoding='utf-8'))
    doc, missing = build(inputs)
    buf = io.BytesIO()
    doc.save(buf)
    with open(sys.argv[2], 'wb') as f:
        f.write(PR.recolour_bytes(buf.getvalue(), inputs.get('practice')))
    print('saved', sys.argv[2])
    if missing:
        print('NOT FILLED (left as {{Code}} for the adviser):', ', '.join(missing))


if __name__ == '__main__':
    main()
