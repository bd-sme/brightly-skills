#!/usr/bin/env python3
"""
Builds the synthetic KYC File Note by driving the REAL kycnote/scripts/build_kyc.py
from a content JSON derived from case.py — guarantees the output is in the exact
format kycnote actually produces (not a hand-rolled approximation).
"""
import json
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from case import CASE

REPO_ROOT = Path(__file__).resolve().parents[3]
BUILD_KYC = REPO_ROOT / "kycnote" / "scripts" / "build_kyc.py"


def build_content_json():
    c, sp, a, f1, ext = CASE["client"], CASE["spouse"], CASE["assets"], CASE["super_fund_1"], CASE["external_insurance"]
    full_name = f"{c['first_name']} {c['last_name']}"

    content = {
        "meta": {"client_full_name": full_name},
        "section1": {
            "paraplanning": {
                "platform": "DASH",
                "risk_profile": CASE["risk_profile"],
                "model": CASE["platform_recommendation"],
                "insurance": (
                    "In line with insurance SOP. Income protection and Life/TPD in scope. "
                    "Trauma insurance: not in scope for this engagement. Existing TAL "
                    "policies (two stacked Life/TPD, total $1.8M) flagged for over-"
                    "insurance review before any new cover is quoted — see further notes."
                ),
                "further_notes": (
                    f"Two stacked TAL Life/TPD policies on file (policy "
                    f"{ext['policies'][0]['policy_number']} and "
                    f"{ext['policies'][1]['policy_number']}) — combined exposure "
                    f"${sum(p['life_sum_insured'] for p in ext['policies']):,} against a "
                    f"client-stated target far lower. Needs review before any new "
                    f"underwritten cover is added. Salary sacrifice not included in this "
                    f"advice, per client instruction."
                ),
            },
            "goals": {
                "super": {"scope": "In Scope", "narrative": [
                    f"You mentioned you'd been meaning to review your super \"now that "
                    f"the balance has actually grown into something worth paying "
                    f"attention to.\" Your goal is to make sure {sp['name'].split()[0]}'s "
                    f"super is on track too, given you're both contributing.",
                ]},
                "insurance": {"scope": "In Scope", "narrative": [
                    "Your main concern was making sure the kids are looked after if "
                    "anything happens to you — you said \"that's really the whole "
                    "point, isn't it.\" You'd also like the two TAL policies looked "
                    "at properly rather than just adding more cover on top.",
                ]},
                "contributions": {"scope": "Not in Scope", "narrative": [
                    "Salary sacrifice was explicitly excluded from this advice, per "
                    "your instruction — you'd prefer to review it separately once the "
                    "super consolidation and insurance review are settled.",
                ]},
                "estate_planning": {"scope": "Scoped in limited to beneficiaries", "narrative": [
                    f"You and {sp['name'].split()[0]} haven't yet finalised a will, "
                    f"though you've discussed it. Your goal is to establish a binding "
                    f"non-lapsing nomination on your super so it goes to "
                    f"{sp['name'].split()[0]} without question.",
                ]},
                "retirement": {"narrative": [
                    f"You're aiming to retire at {c['retirement_age']}, and you said "
                    f"you'd \"rather sort the insurance and the super fund out now "
                    f"than leave it and regret it later.\"",
                ]},
            },
            "risk_profile_note": "Assessed over the phone; client comfortable with a "
                                  "growth-oriented strategy given the 20+ year horizon.",
            "risk_profile": {
                "q1": "Stayed invested through the 2020 downturn — didn't change anything.",
                "q2": "Figured it would recover eventually and didn't want to lock in a loss.",
                "q3": "Comfortable — wouldn't sell growth assets after a crash.",
                "q4": "Moderate — has held shares personally for about 8 years.",
                "q5": "Comfortable with more growth assets than the 70% default, closer to 90%.",
                "q6": "Confident he could hold that strategy for 10+ years without wavering.",
                "recommendation": CASE["risk_profile"],
            },
        },
        "section2": {
            "header": {
                "client": full_name,
                "adviser": CASE["meta"]["adviser"],
                "date": "14 August 2026",
                "method": "Telephone",
                "purpose": "Initial KYC consultation",
                "kyc_researcher": f"KYC research conducted by {CASE['meta']['adviser']}.",
            },
            "scope_discussion": (
                f"{full_name} confirmed super, insurance, retirement planning and "
                f"limited estate planning (beneficiaries) are in scope for this "
                f"engagement. Salary sacrifice was explicitly excluded, and trauma "
                f"insurance was not raised as a priority."
            ),
            "general_discussion": (
                f"{c['first_name']} works as a {c['job_title']} for {c['employer']}, "
                f"based in {c['suburb']}, WA. Income is a base-plus-bonus structure. "
                f"{c['first_name']} estimated liquid savings (cash and shares held "
                f"outside superannuation) at approximately "
                f"${a['liquid_savings_kyc_stated']:,} during the call."
            ),
            "client_goals": (
                f"{c['first_name']}'s primary goal is protecting his family's financial "
                f"position — reviewing and consolidating existing insurance rather than "
                f"layering on more, and making sure super is working as hard as it can "
                f"for both him and {sp['name']}."
            ),
            "personal_insurance": (
                f"{c['first_name']} currently holds default group cover through "
                f"{f1['name']} (Life ${f1['insurance']['life_sum_insured']:,} / TPD "
                f"${f1['insurance']['tpd_sum_insured']:,}) plus two separate, stacked "
                f"TAL policies obtained at different times — the second rollover-funded. "
                f"Tom flagged the combined TAL exposure as likely over-insurance and "
                f"recommended a proper review before any new cover is added. No income "
                f"protection or trauma cover currently in place; IP is being scoped in "
                f"for this engagement, trauma is not."
            ),
            "risk_profile_discussion": (
                f"{c['first_name']} described staying invested through past downturns "
                f"and expressed comfort with a growth-weighted allocation given his "
                f"time horizon to retirement."
            ),
            "recommended_risk_profile": CASE["risk_profile"],
            "super_product_discussion": (
                f"Current balance of ${f1['balance']:,} held in {f1['name']}'s "
                f"{f1['investment_option']} option. {CASE['platform_recommendation']} "
                f"on DASH was discussed as the recommended platform going forward."
            ),
            "estate_planning_discussion": (
                f"No will currently signed. {c['first_name']} would like to establish "
                f"a binding non-lapsing nomination on his super in favour of "
                f"{sp['name']}."
            ),
            "advice_fees": "Standard fee structure discussed and understood.",
        },
    }
    return content


def build(out_dir):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    content = build_content_json()
    content_json_path = out_dir / "_kyc_content.json"
    content_json_path.write_text(json.dumps(content, indent=2, ensure_ascii=False), encoding="utf-8")

    full_name = content["meta"]["client_full_name"]
    out_docx = out_dir / f"{full_name} KYC File Note.docx"
    subprocess.run(
        [sys.executable, str(BUILD_KYC), str(content_json_path), str(out_docx)],
        check=True,
    )
    return out_docx


if __name__ == "__main__":
    dest_dir = sys.argv[1] if len(sys.argv) > 1 else "tests/fixtures/synthetic/whitfield"
    p = build(dest_dir)
    print(f"KYC File Note written: {p}")
