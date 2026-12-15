# -*- coding: utf-8 -*-
"""Generate references/prevet_checks.json — the locked committee-approved
QA pre-vet check set (gates x standards layers). Single source of truth."""
import json, io, os

# (id, gate, layer, enabled, auto, evidence_required, reference, title, description)
C = [
("R1","REQ","report",1,0,0,"Licensee QA policy","Evidence link on every check","Every check links to the SharePoint file relied upon as evidence the item is present and complete; missing evidence is flagged for upload."),
("R2","REQ","report",1,0,0,"Licensee QA policy","Confirmation date per gate","Each gate records the date it was checked and confirmed (dd/mm/yyyy) and by whom before the next gate proceeds."),
("R3","REQ","report",1,0,0,"Licensee QA policy","Overall result & RM sign-off","The report shows an overall PASS / QUERY / FAIL and a Responsible Manager sign-off before presentation."),

("G1.1","G1","legal",1,0,1,"Corps s941A-941D","Financial Services Guide provided before advice","Client received the current FSG before any financial service; version and date recorded."),
("G1.8","G1","legal",1,0,1,"Privacy Act 1988 APP 1.3, APP 5","Privacy policy and collection notice given","APP privacy policy + collection notice provided (via the FSG)."),
("G1.9","G1","legal",1,0,1,"Corps s961H","Information gaps identified and warned about","Missing/incomplete information identified; incomplete-information warning given where it could affect the advice."),
("G1.10","G1","legal",1,0,1,"Code of Ethics Std 2","Client screened for vulnerability or special needs","Screened for vulnerability/special-needs indicators so the process can be adapted where required."),
("G1.6","G1","legal",0,1,1,"AML/CTF Act 2006; Banyan CM s17.4","AML/CTF identity verification and screening","Identity verified and PEP/sanctions screening completed. Disabled: performed post-SOA."),
("G1.7","G1","legal",0,0,1,"Privacy (TFN) Rule; Banyan CM s12.2.3(e)","Tax File Number collected and handled correctly","TFN collected, masked and stored per policy; TFN declaration signed. Disabled: collected post-SOA."),
("G1.4","G1","banyan",1,0,1,"RG 175; Banyan CM s14.8","Risk profile assessed using the licensee questionnaire","Risk profile assessed with Banyan's approved method; internally consistent; anomalies resolved."),
("G1.2","G1","bright",1,0,1,"Corps s961B; RG 175","Fact-find data completeness (scored)","Completeness across the 8 data categories; key values corroborated by source documents; data current."),
("G1.3","G1","bright",1,0,1,"Brightday VMV","Quality of recorded client goals (scored)","Goals in the client's words, restated as specific and measurable (intent, timeframe, measure); verbatims captured."),
("G1.5","G1","bright",1,0,1,"Licensee policy","Completeness of insurance information (scored)","Existing cover (type, sum insured, ownership, premiums); health, smoker, occupation class; terms sourced from documents."),

("G2.9","G2","legal",1,0,1,"Corps s992A; Banyan CM s16.10.1","Anti-hawking - advice given at the client's request","Meeting/call not unsolicited: a positive, clear and informed request from the client, within the scope of that request."),
("G2.2","G2","legal",1,0,1,"Corps s961B(2)(b)","Subject matter and scope of advice agreed","In/out-of-scope agreed and documented, including implications of anything excluded."),
("G2.3","G2","legal",1,0,1,"Corps s961B(2)(a)","Objectives and needs confirmed against the fact find","Objectives, situation and needs reconciled with the fact find; discrepancies resolved."),
("G2.5","G2","legal",1,0,1,"Corps Pt 7.7A Div 3","Fees and engagement terms disclosed and agreed","All advice fees and engagement terms disclosed and agreed; fee policy applied."),
("G2.6","G2","legal",1,0,1,"Corps s961J; RG 246","Conflicts of interest identified and managed","Conflicts (incl. related-party) identified and disclosed; client-priority rule applied."),
("G2.7","G2","legal",1,0,1,"Corps s961B(2)(c)","Reasonable further inquiries made where needed","Where circumstances called for it, reasonable further inquiries were made before advising."),
("G2.4","G2","banyan",1,0,1,"Banyan CM s14.8; licensee policy","Risk profile discussed, agreed, and any override justified","Assessed profile discussed and agreed; any override of the questionnaire carries a documented rationale."),
("G2.1","G2","banyan",1,0,1,"Banyan CM s12.2.2 (file notes)","KYC file note meets the licensee standard","Contemporaneous KYC note meets Banyan's standard for structure, attendees, substance and verbatims; created promptly."),
("G2.8","G2","bright",0,0,1,"Code of Ethics Std 2","Special-needs accommodations planned and delivered (scored)","Preferences/special needs captured; accommodation plan actioned; communications adapted. Disabled by committee."),

("G3.B","G3","legal",1,0,1,"Corps s961B(2)(e)","Adequate product research conducted","Research into existing and recommended products; product knowledge demonstrable and recorded. (APL checked under Banyan Standards.)"),
("G3.1","G3","banyan",1,0,1,"Corps s961B(2)(c), s961H","All information needed to advise is on file","Readiness gate: every input reasonably required is present; any gap flagged for upload before drafting."),
("G3.2","G3","banyan",1,0,1,"Corps s961B(2)(a)","Inputs cross-checked for internal consistency","Readiness gate: risk profile vs goals; fact find vs KYC vs statement; scope vs intended recommendations."),
("G3.3","G3","banyan",1,0,1,"Corps s961B, s961G","Current product details sufficient to compare","Readiness gate: fund, balance, fees, in-fund insurance sufficient for a fair switch comparison."),
("G3.4","G3","banyan",1,0,1,"RG 97","Current-vs-proposed fee comparison prepared","Readiness gate: complete fee comparison (current vs proposed, $ and % across every fee layer)."),
("G3.5","G3","banyan",1,0,1,"Licensee policy","Insurance quotes obtained where in scope","Readiness gate: quotes obtained where insurance is in scope, or scoped out with a recorded reason."),
("G3.F","G3","banyan",1,0,1,"Banyan CM s14.7 & s14.9 (audit & remediation)","Judgement calls escalated to a human reviewer","Matters requiring judgement escalated to and signed off by a human reviewer under the human-in-the-loop control."),
("G3.P","G3","banyan",1,0,1,"Banyan CM s12.3.1","Approved paraplanning service used","Where a paraplanner prepared the SOA, the service is Compliance-Committee approved and client records handled per the agreement."),
("G3.G","G3","banyan",1,0,1,"Banyan CM s14.6 (APL / Investment Committee)","Products on the Approved Product List (scored)","Recommended products drawn from / tested against Banyan's APL (selected by the Investment Committee); non-APL approved by the RM; deviations documented."),
("G3.H","G3","bright",1,0,1,"Banyan CM s14.8 (fee KRI); Code Std 7","Total cost weighed against value delivered (scored)","Total cost vs value; fee efficiency for the balance band; multi-year cost trajectory modelled."),

("G4.1","G4","legal",1,1,1,"Corps s947B-947D","SOA contains all legally required content","All required SOA content incl. s947D replacement disclosure where switching. Auto-checked by soatool."),
("G4.2","G4","legal",1,0,1,"Corps s961B(2)(a)-(g)","Best-interests reasoning evidenced in the SOA","Safe-harbour steps evidenced in the SOA; reasoning specific to this client."),
("G4.3","G4","legal",1,0,1,"Corps s961G; Code Std 5","Advice shown to be appropriate and client-led","SOA explains why the advice is appropriate for the client, framed around their objectives not product features."),
("G4.4","G4","legal",1,0,1,"Corps s961B(2)(e)-(f)","Alternatives, including doing nothing, explained","SOA sets out alternatives considered (incl. retaining current arrangements) and why not recommended."),
("G4.5","G4","legal",1,0,1,"RG 175","Scope and limitations clearly stated","SOA states what the advice covers, its limitations, and the implications of anything excluded."),
("G4.6","G4","legal",1,1,1,"Corps s947B(2)(d)-(e); RG 246","All fees and benefits disclosed in dollar terms","Every fee layer (SOA + OFA), MDA fee, commissions and related-party benefits disclosed in dollars. Auto-checked by soatool."),
("G4.7","G4","legal",1,0,1,"Corps s961G","Recommendations consistent with inputs and mapped to goals","Each recommendation follows from the information gathered and is linked to a client goal."),
("C3","G4","legal",1,1,1,"Corps Reg 7.9.07D (LIF); RG 246","Insurance commission within the LIF caps","Commission within LIF caps - GST-inclusive display converts to <=60% upfront / <=20% ongoing ex-GST. Auto-checked by soatool."),
("C5","G4","legal",1,1,1,"Corps s1012; s994B (DDO); Banyan CM s18","PDS and Target Market Determination provided","Current PDS and TMD provided for each recommended product (product-disclosure + DDO). Auto-checked by soatool."),
("G4.J","G4","banyan",1,0,1,"RG 175; licensee standards","Projections and assumptions reasonable and disclosed","Projections/modelling accurate; assumptions stated and reasonable, per licensee standards."),
("G4.K","G4","banyan",1,0,1,"Banyan CM s12.2.2 (approved templates)","Current law cited and current templates used","Current law cited; SOA on the current approved template version (template control)."),
("G4.L","G4","banyan",1,0,1,"Banyan CM s14.7 (Pre-Vet / Audit Program)","Independent pre-vet sign-off recorded","Pre-vet performed and signed off by someone independent of the adviser who prepared the advice."),
("C2","G4","bright",1,1,1,"soatool","Insurance needs analysis completed (auto)","Life/TPD/IP/Trauma cover required calculated with a stated methodology. Auto-checked by soatool."),
("G4.8","G4","bright",1,0,1,"Brightday VMV","Goals restated and mapped to recommendations (scored)","SOA restates goals clearly with verbatims and maps each recommendation to a specific goal."),
("G4.9","G4","bright",1,0,1,"Corps s947B(6); RG 90","Clear, concise and readable advice (scored)","Reading grade, length vs template band, jargon density, structure, active voice."),
("G4.10","G4","bright",1,0,1,"Brightday VMV","Client-first tone and brand (VMV) alignment (scored)","Leads with client benefits, avoids overclaiming, reads in Brightday's warm, transparent voice."),
("G4.11","G4","bright",1,0,1,"Pearl VMV / IC; s961G","Investment solution appropriateness - Pearl (scored)","Philosophy fit, liquidity, security-level tests, transparency, fee efficiency; supports the s961G conclusion."),
]

TAG = {"legal":"Legal Requirement","banyan":"Banyan Standards","bright":"The Brightday Way","report":"Report requirement"}
GATES = {"REQ":"Report output requirements","G1":"Gate 1 - Fact Find & Identification","G2":"Gate 2 - Know Your Client & Scope","G3":"Gate 3 - Advice Readiness & Best Interests (strategy)","G4":"Gate 4 - Advice Document (SOA + OFA)"}

checks = [dict(id=i,gate=g,gate_name=GATES[g],layer=l,layer_name=TAG[l],enabled=bool(en),auto=bool(au),
               evidence_required=bool(ev),reference=ref,title=t,description=d)
          for (i,g,l,en,au,ev,ref,t,d) in C]

schema = {
 "schema":"brightday-qa-prevet","version":"1.0",
 "source":"Committee sign-off 24/08/2026; Banyan Compliance Manual v2.5",
 "layers":[
   {"key":"legal","name":"Legal Requirement","meaning":"Minimum required by law to give personal advice (Corporations Act, Privacy Act, Code of Ethics)."},
   {"key":"banyan","name":"Banyan Standards","meaning":"Banyan Securities (AFSL 484139) licensee standards above the law, per the Banyan Compliance Manual v2.5."},
   {"key":"bright","name":"The Brightday Way","meaning":"Brightday's higher, scored best-practice standard - how good the advice is."}],
 "gates":[{"key":k,"name":v} for k,v in GATES.items()],
 "checks":checks}

here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
out = os.path.join(here,"references","prevet_checks.json")
io.open(out,"w",encoding="utf-8").write(json.dumps(schema,indent=2,ensure_ascii=False))
en=[c for c in checks if c["enabled"]]
print("wrote",out)
print("total",len(checks),"| enabled",len(en),"| disabled",[c["id"] for c in checks if not c["enabled"]])
