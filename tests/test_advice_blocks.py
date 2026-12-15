"""The shared advice blocks (shared/advice_blocks.json) are present in the master SOA template, the
further-service variants switch correctly, and the template stays in step with the wording file."""
import json
import os
import re
import subprocess
import sys

import pytest
from docx import Document

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
TEMPLATE = os.path.join(ROOT, 'newsoatool', 'Master_SOA_Template.docx')
BLOCKS = os.path.join(ROOT, 'shared', 'advice_blocks.json')
sys.path.insert(0, os.path.join(ROOT, 'newsoatool'))


@pytest.fixture(scope='module')
def blocks():
    with open(BLOCKS, encoding='utf-8') as f:
        return json.load(f)


@pytest.fixture(scope='module')
def text():
    d = Document(TEMPLATE)
    return '\n'.join(p.text for p in d.paragraphs)


def norm(s):
    return re.sub(r'\s+', ' ', s.replace('’', "'")).strip()


def test_every_block_is_in_the_template(blocks, text):
    t = norm(text)
    need = [blocks['accuracy']['text'], blocks['further_service']['ongoing'], blocks['further_service']['fixed_term'], blocks['further_service']['none'],
            blocks['atp']['accuracy_ack'], blocks['atp']['privacy_consent']]
    need += [i['text'] for i in blocks['disclaimers']['items']] + [blocks['disclaimers']['intro']]
    # Owner decision 2026-11-17: no 'Please tick one option' choice / variation acknowledgement.
    assert 'please tick one option' not in t.lower(), 'ATP proceed-choice should be removed'
    missing = [n[:60] for n in need if norm(n) not in t]
    assert not missing, 'template is out of step with shared/advice_blocks.json (run newsoatool/tools/apply_advice_blocks.py): %s' % missing


def test_disclaimers_section_exists_for_the_atp_acknowledgement(text):
    # The Authority to Proceed acknowledges "the ... Disclaimers sections of this SoA": that section must exist.
    d = Document(TEMPLATE)
    heads = [p.text.strip() for p in d.paragraphs if p.style.name.startswith('Heading')]
    assert 'Disclaimers' in heads
    assert 'Disclaimers sections' in ' '.join(c.text for t in d.tables for c in t._cells)


def test_applying_blocks_again_changes_nothing():
    r = subprocess.run([sys.executable, os.path.join(ROOT, 'newsoatool', 'tools', 'apply_advice_blocks.py'), '--check'], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr


@pytest.mark.parametrize('variant', ['ongoing', 'fixed_term', 'none'])
def test_further_service_variants(blocks, variant):
    import soatool
    d = Document(TEMPLATE)
    cond = {'DeleteIfNotOngoingService': variant != 'ongoing', 'DeleteIfNotFixedTermService': variant != 'fixed_term', 'DeleteIfNotNoFurtherService': variant != 'none'}
    soatool.apply_conditional_deletions(d, cond)
    out = norm('\n'.join(p.text for p in d.paragraphs))
    for v in ('ongoing', 'fixed_term', 'none'):
        present = norm(blocks['further_service'][v]) in out
        assert present == (v == variant), (variant, v)
    assert '{{DeleteIfNot' not in out and '{{EndDeleteIfNot' not in out


def test_new_codes_are_resolved_in_soatool():
    src = open(os.path.join(ROOT, 'newsoatool', 'soatool.py'), encoding='utf-8').read()
    for code in ('{{AdviceCurrencyDays}}', '{{LicenseeName}}', '{{FixedTermMonths}}'):
        assert 'data["%s"]' % code in src, code
    assert '"advice_currency_days", 30' in src   # 30 days until the licensee decision


def test_no_adviser_signature_block():
    # Owner decision 2026-10-30: client signature only — no adviser signature on SOAs.
    d = Document(TEMPLATE)
    sig = [t for t in d.tables if len(t.rows) == 2 and t.rows[1].cells[0].text.strip() == 'Name' and t.rows[1].cells[1].text.strip() == 'Signature']
    assert len(sig) == 1, 'expected the client signature table only'
    assert '{{ClientFullName}}' in sig[0].rows[0].cells[0].text
