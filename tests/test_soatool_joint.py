#!/usr/bin/env python3
"""
newsoatool: couples — discovery never silently picks one partner, and joint SOA assembly
(newsoatool/JOINT_SOA_PLAN.md).

A synthetic second partner is built at run time from the Whitfield fixture: the Fact
Finder and KYC note are copied with the spouse's name swapped in, so both partners' files
sit in one temporary client folder. Entirely fictional (tests/fixtures/synthetic/case.py).

  1. Two people, no "person": autodiscover picks nothing, preflight asks (with a joint
     option) and is not ready, _run_generate refuses.
  2. "person" picks that person's Fact Finder AND KYC note (and their inscalc file).
  3. Per-person overrides.json entries apply only to that person.
  4. A Fact Finder / KYC note for different people is reported.
  5. Joint mode: one SOA + one OFA per person; per-person sections twice (labelled A then B),
     shared sections once; unique drawing ids; the docx re-opens.

Run: python3 tests/test_soatool_joint.py
"""
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402
import joint_soa  # noqa: E402

FIX = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
FF_A = FIX / "Fact_Finder_Whitfield.xlsx"
KYC_A = FIX / "Marcus Whitfield KYC File Note.docx"
TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
A, B = "Marcus Whitfield", "Elena Whitfield"


def _make_partner(dest):
    """Elena's Fact Finder and KYC note: Marcus's with the names swapped."""
    import openpyxl
    from docx import Document
    wb = openpyxl.load_workbook(FF_A)
    ws = wb["Fact Finder"]
    ws.cell(11, 2).value = "Elena"
    ws.cell(46, 2).value = A
    ff_b = dest / "Fact_Finder_Elena_Whitfield.xlsx"
    wb.save(ff_b)
    doc = Document(str(KYC_A))
    for p in doc.paragraphs:
        for r in p.runs:
            if "Marcus" in r.text:
                r.text = r.text.replace("Marcus", "Elena")
    kyc_b = dest / "Elena Whitfield KYC File Note.docx"
    doc.save(str(kyc_b))
    return ff_b, kyc_b


def _couple_folder(tmp):
    folder = Path(tmp) / "Synthetic Couple"
    folder.mkdir()
    shutil.copy(FF_A, folder / "Fact_Finder_Marcus_Whitfield.xlsx")
    shutil.copy(KYC_A, folder / KYC_A.name)
    ff_b, kyc_b = _make_partner(folder)
    (folder / "Brightly").mkdir()
    for who in ("Marcus_Whitfield", "Elena_Whitfield"):
        (folder / "Brightly" / f"{who}_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
    return folder, ff_b, kyc_b


def test_no_silent_pick(failures):
    with tempfile.TemporaryDirectory() as tmp:
        folder, _, _ = _couple_folder(tmp)
        cfg = soatool.autodiscover_client(str(folder))
        if not cfg.get("_people_unresolved"):
            failures.append("two people's files but discovery did not flag it")
        if cfg.get("fact_finder") or cfg.get("kyc_note") or cfg.get("inscalc_output"):
            failures.append(f"discovery silently picked files: {cfg.get('fact_finder')!r} {cfg.get('kyc_note')!r}")
        names = sorted(pp["name"] for pp in cfg.get("_people", []))
        if names != sorted([A, B]):
            failures.append(f"people found {names!r}")
        rep = soatool.preflight_client(str(folder))
        dec = [d for d in rep.get("decisions", []) if d.get("id") == "person"]
        if rep.get("ready_to_generate") is not False or not dec:
            failures.append("preflight did not stop with a 'person' decision")
        elif "joint" not in [o["value"] for o in dec[0]["options"]]:
            failures.append("person decision has no joint option for a couple")
        try:
            soatool._run_generate({"client_folder": str(folder), "soa_template": str(TEMPLATE),
                                   "risk_profile": "High Growth", "scenario": "2"})
            failures.append("_run_generate went ahead without knowing whose SOA it is")
        except SystemExit:
            pass


def test_person_selects_files(failures):
    with tempfile.TemporaryDirectory() as tmp:
        folder, ff_b, kyc_b = _couple_folder(tmp)
        cfg = soatool.autodiscover_client(str(folder), person="Elena")
        if Path(cfg.get("fact_finder", "")).name != ff_b.name or Path(cfg.get("kyc_note", "")).name != kyc_b.name:
            failures.append(f"person=Elena picked {cfg.get('fact_finder')!r} / {cfg.get('kyc_note')!r}")
        if "Elena" not in Path(cfg.get("inscalc_output", "")).name:
            failures.append(f"person=Elena picked inscalc {cfg.get('inscalc_output')!r}")
        if cfg.get("person") != B:
            failures.append(f"resolved person {cfg.get('person')!r}")
        bad = soatool.autodiscover_client(str(folder), person="Nobody")
        if not bad.get("_people_unresolved") or bad.get("fact_finder"):
            failures.append("an unknown person should resolve nothing")
        rep = soatool.preflight_client(str(folder), person="Marcus")
        if Path(rep["files"]["fact_finder"]).name != "Fact_Finder_Marcus_Whitfield.xlsx":
            failures.append(f"preflight --person Marcus used {rep['files']['fact_finder']!r}")


def test_single_person_folder_unchanged(failures):
    cfg = soatool.autodiscover_client(str(FIX))
    if Path(cfg.get("fact_finder", "")).name != FF_A.name or cfg.get("_people_unresolved"):
        failures.append(f"single-person folder discovery changed: {cfg.get('fact_finder')!r}")


def test_overrides_for_person(failures):
    entries = [{"field": "ff:9,2", "value": 60}, {"field": "ff:9,2", "value": 61, "person": "Elena"},
               {"field": "ff:73,2", "value": 1, "person": "Marcus Whitfield"}]
    if soatool.collect_ff_overrides(None, soatool.overrides_for_person(entries, B)) != {(9, 2): 61}:
        failures.append("Elena's overrides wrong")
    if soatool.collect_ff_overrides(None, soatool.overrides_for_person(entries, A)) != {(9, 2): 60, (73, 2): 1}:
        failures.append("Marcus's overrides wrong")
    # A config may name the person by first name only ("person": "Marcus").
    if soatool.collect_ff_overrides(None, soatool.overrides_for_person(entries, "Marcus")) != {(9, 2): 60, (73, 2): 1}:
        failures.append("first-name-only person did not match the full-name override")


def test_mismatched_pair_reported(failures):
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp) / "Mismatch"
        folder.mkdir()
        shutil.copy(FF_A, folder / FF_A.name)
        _, kyc_b = _make_partner(Path(tmp))
        shutil.copy(kyc_b, folder / kyc_b.name)
        (folder / "Brightly").mkdir()
        (folder / "Brightly" / "x_inscalc.json").write_text("{}", encoding="utf-8")
        rep = soatool.preflight_client(str(folder))
        if not any("must be the same person" in i for i in rep.get("data_issues", [])):
            failures.append("Marcus's Fact Finder with Elena's KYC note was not reported")


def _h1_titles(path):
    from docx import Document
    d = Document(str(path))
    return [p.text.strip() for p in d.paragraphs if p.style.name.startswith("Heading 1") and p.text.strip()], d


def test_joint_generation(failures):
    with tempfile.TemporaryDirectory() as tmp:
        folder, ff_b, kyc_b = _couple_folder(tmp)
        out = Path(tmp) / "out"
        base = {"soa_template": str(TEMPLATE), "risk_profile": "High Growth", "model": "High Growth",
                "platform": "Pearl X", "scenario": "5", "no_insurance": True, "output_dir": str(out)}
        res = soatool._run_generate(dict(base, joint=True, people=[
            {"person": A, "fact_finder": str(folder / "Fact_Finder_Marcus_Whitfield.xlsx"), "kyc_note": str(folder / KYC_A.name)},
            {"person": B, "fact_finder": str(ff_b), "kyc_note": str(kyc_b)}]))
        joint = Path(res["soa"])
        if not joint.exists():
            failures.append("no joint SOA written")
            return
        ofas = list(out.glob("OFA_Draft_*.docx"))
        if len(ofas) != 2:
            failures.append(f"expected one OFA per person, got {[o.name for o in ofas]}")
        titles, doc = _h1_titles(joint)
        part_titles, _ = _h1_titles(res["parts"][0]["soa"])
        smap = joint_soa.load_section_map()
        for t in part_titles:
            n = titles.count(t)
            if n != 1:
                failures.append(f"Heading 1 '{t}' appears {n} times in the joint SOA (expected once)")
        h2 = [p.text.strip() for p in doc.paragraphs if p.style.name.startswith("Heading 2")]
        if h2.count(A) < 3 or h2.count(B) < 3:
            failures.append(f"per-person labels missing: {A} x{h2.count(A)}, {B} x{h2.count(B)}")
        text = "\n".join(p.text for p in doc.paragraphs)
        # The executive summary is per person: both labels between it and the next H1.
        paras = doc.paragraphs
        idx = next((i for i, p in enumerate(paras) if p.text.strip() == "Executive Summary"), None)
        if idx is None:
            failures.append("no Executive Summary")
        else:
            nxt = next((i for i in range(idx + 1, len(paras)) if paras[i].style.name.startswith("Heading 1")
                        and paras[i].text.strip()), len(paras))
            block = [p.text.strip() for p in paras[idx:nxt]]
            if A not in block or B not in block or block.index(A) > block.index(B):
                failures.append("Executive Summary is not A-then-B per person")
        if smap.get("further information") != "shared" or titles.count("Further Information") != 1:
            failures.append("shared section 'Further Information' not kept once")
        with zipfile.ZipFile(joint) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        ids = re.findall(r'<wp:docPr [^>]*\bid="(\d+)"', xml)
        if len(ids) != len(set(ids)):
            failures.append("duplicate drawing ids in the joint SOA")
        # Partner B's numbered lists must not continue partner A's (B's objectives were numbered 3, 4).
        from docx.oxml.ns import qn
        who, nums = None, {A: set(), B: set()}
        for p in doc.paragraphs:
            if p.style.name.startswith("Heading 2") and p.text.strip() in (A, B):
                who = p.text.strip()
            elif p.style.name.startswith("Heading 1") and p.text.strip():
                who = None
            nid = p._p.find(qn("w:pPr") + "/" + qn("w:numPr") + "/" + qn("w:numId"))
            if who and nid is not None and nid.get(qn("w:val")) != "0":
                nums[who].add(nid.get(qn("w:val")))
        shared = nums[A] & nums[B]
        if not nums[B]:
            failures.append("no numbered lists found in partner B's sections")
        elif shared:
            failures.append(f"partner B's lists share list ids with partner A's (numbering continues): {sorted(shared)}")
        numbering = doc.part.numbering_part.element
        defined = {n.get(qn("w:numId")) for n in numbering.findall(qn("w:num"))}
        if nums[B] - defined:
            failures.append(f"partner B's list ids are not defined in the numbering part: {sorted(nums[B] - defined)}")
        # Stripping every w14 attribute (e.g. the checkbox w14:val) made Word reject the file.
        bare = re.findall(r"<w14:(?:checked|checkedState|uncheckedState)(?![^>]*w14:val)[^>]*>", xml)
        if bare:
            failures.append(f"{len(bare)} w14 checkbox element(s) lost their required w14:val")
        before = sum(len(re.findall(r"\{\{", Path(p["soa"]).read_bytes().decode("latin-1"))) for p in res["parts"])
        if xml.count("{{") > before:
            failures.append("assembly introduced template codes")
        if "⚑ Brightly Review: joint SOA for" not in text:
            failures.append("no cover review note for the joint SOA")
        if res["report"].get("shared_differs"):
            failures.append(f"shared sections differ only by name but were flagged: {res['report']['shared_differs']}")
        if res["report"].get("unmapped"):
            failures.append(f"sections missing from joint_sections.json: {res['report']['unmapped']}")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += [f"{name}: {m}" for m in f]
    for m in fails:
        print("FAIL", m, file=sys.stderr)
    print("PASS: newsoatool couples / joint SOA" if not fails else f"{len(fails)} failure(s)")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
