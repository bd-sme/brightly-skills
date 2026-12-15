"""ROA template (C9/C10) fills correctly, and soa-compliance-check's E1 check finds the shared advice blocks in a filled
SOA and ROA and flags documents without them."""
import copy
import io
import json
import os
import subprocess
import sys

import pytest
from docx import Document

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, os.path.join(ROOT, 'newsoatool'))
sys.path.insert(0, os.path.join(ROOT, 'soa-compliance-check', 'scripts'))

import automated_checks as ac  # noqa: E402
import roa_fill  # noqa: E402
import soatool  # noqa: E402

EXAMPLE = os.path.join(ROOT, 'newsoatool', 'roa_inputs.example.json')


def flags(results):
    return [r for r in results if r['id'] == 'E1' and r['status'] == 'FLAG']


def filled_soa(variant='ongoing', days='30'):
    d = Document(os.path.join(ROOT, 'newsoatool', 'Master_SOA_Template.docx'))
    soatool.apply_conditional_deletions(d, {'DeleteIfNotOngoingService': variant != 'ongoing', 'DeleteIfNotFixedTermService': variant != 'fixed_term',
                                            'DeleteIfNotNoFurtherService': variant != 'none'})
    missing = set()
    vals = {'AdviceCurrencyDays': days, 'LicenseeName': 'Banyan Securities Pty Ltd', 'FixedTermMonths': '12'}
    for p in roa_fill.all_paragraphs(d):
        roa_fill.replace_in_paragraph(p, vals, missing)
    return d


@pytest.mark.parametrize('variant', ['ongoing', 'fixed_term', 'none'])
def test_filled_soa_passes_e1(variant):
    assert not flags(ac.check_e1(filled_soa(variant)))


def test_soa_without_the_blocks_is_flagged():
    # an SOA that has none of the new wording: the template with the blocks' paragraphs removed
    d = filled_soa()
    body = d.element.body
    for p in list(d.paragraphs):
        t = p.text
        if any(k in t for k in ('Accuracy and completeness', 'Disclaimers', 'Use of this advice', 'How long this advice', 'Projections and estimates', 'Past performance:',
                                'Approved products', 'Changes in the law', 'Please read these important points', 'ongoing service', 'fixed-term service',
                                'We are not providing an ongoing service', 'Please tick one option', 'I confirm that the information I gave you', 'If I change or leave out',
                                'I consent to Brightday')):
            p._p.getparent().remove(p._p)
    assert len(flags(ac.check_e1(d))) >= 10


def test_currency_period_must_be_a_number():
    d = filled_soa(days='soon')
    assert any('not a number' in r['message'] for r in flags(ac.check_e1(d)))


def test_roa_fills_and_passes_e1(tmp_path):
    inputs = json.load(open(EXAMPLE, encoding='utf-8'))
    doc, missing = roa_fill.build(inputs)
    assert missing == [], missing
    text = '\n'.join(p.text for p in doc.paragraphs)
    assert 'Review of Your Goals' in text and '{{' not in text
    assert len(doc.tables[0].rows) == 3 and doc.tables[0].rows[1].cells[0].text == 'Retire at 65'
    assert not flags(ac.check_e1(doc))


def test_roa_variants_switch():
    base = json.load(open(EXAMPLE, encoding='utf-8'))
    ch = dict(base, review=False, circumstances_changed=True, costs_changed=True, CircumstancesChanges='a new job', CostChanges='a new fee')
    doc, missing = roa_fill.build(ch)
    text = '\n'.join(p.text for p in doc.paragraphs)
    assert 'Review of Your Goals' not in text and not doc.tables
    assert 'a new job' in text and 'a new fee' in text
    assert 'have not changed significantly' not in text.split('Reasons for Our Advice')[0]
    assert not flags(ac.check_e1(doc))


def test_roa_reports_what_it_could_not_fill():
    doc, missing = roa_fill.build({'review': False})
    assert 'ClientFullName' in missing and 'MeetingDate' in missing


def test_roa_default_currency_is_30_days():
    doc, _ = roa_fill.build({'review': False})
    assert 'current for 30 days' in '\n'.join(p.text for p in doc.paragraphs)
