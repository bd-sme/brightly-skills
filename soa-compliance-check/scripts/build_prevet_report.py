# -*- coding: utf-8 -*-
"""
Build the Brightday QA Pre-Vet Report (gates x standards layers) as a self-contained
HTML file, from the locked check schema + a per-client results file.

Usage:
  python3 build_prevet_report.py --results /tmp/prevet_results.json \
      --out "<client>/Compliance/QA_PreVet_<Client>_<YYYYMMDD>.html"

  --schema  path to references/prevet_checks.json  (default: alongside this script)
  --results JSON produced by the skill (see structure below)
  --out     output .html path  (convert to PDF/DOCX with libreoffice/pandoc if wanted)

results JSON structure:
{
  "meta": {"client":"", "age":"", "file_ref":"", "adviser":"", "car":"",
           "scope":"", "documents":""},
  "overall": "PASS" | "QUERY" | "FAIL",
  "gate_dates": {"G1":"dd/mm/yyyy","G2":"","G3":"","G4":""},
  "signoff": {"adviser":"", "rm":"", "date":""},
  "results": {
     "<checkId>": {"result":"PASS|QUERY|FAIL|CONFIRMED|N/A", "evidence":"link/path", "note":"",
        "disposition": {                       # OPTIONAL — set once an adviser/RM has responded
           "status":"fixed|justified|waived|upheld|open",
           "by":"Name (adviser|RM)", "date":"dd/mm/yyyy",
           "response":"their words (from the Teams reply)",
           "detail":"what changed / where the justification now lives / why waived or upheld",
           "skill_fix":"optional — ticket/ref when a waive triggers a skill correction"}},
     ...
  }
}
Any enabled check with no entry in results renders as "PENDING".

Dispositions (the adviser/RM response loop): a QUERY that has been fixed, justified
in the SOA, or waived by the RM no longer blocks; a QUERY that is open or upheld still
blocks. A FAIL (Critical / legal gate) can ONLY be cleared by "fixed" — "justified"
or "waived" on a FAIL is invalid, is flagged, and keeps blocking. When any disposition
is present the banner shows a disposition-adjusted "effective" result and a response
ledger; with no dispositions anywhere the report behaves exactly as before.
"""
import argparse, base64, html, io, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)

NAVY="#16274D"; PINK="#E6006E"; GOLD="#B86E00"; GREEN="#2E7D32"; AMBER="#B8860B"; RED="#C62828"; GREY="#5c636b"
LAYER_ORDER=[("legal","Legal Requirement",NAVY),("banyan","Banyan Standards",GOLD),("bright","The Brightday Way",PINK)]
RESULT_STYLE={
 "PASS":("#e8f5e9",GREEN),"CONFIRMED":("#e8f5e9",GREEN),
 "QUERY":("#fff3d6",AMBER),"FAIL":("#fde7e7",RED),
 "N/A":("#eceef1",GREY),"PENDING":("#eceef1",GREY),
}
# adviser/RM response dispositions (status -> bg, fg, label)
DISPOSITION_STYLE={
 "fixed":("#e8f5e9",GREEN,"Fixed"),
 "justified":("#e7eefc",NAVY,"Justified in SOA"),
 "waived":("#eef0f3",GREY,"Waived (RM)"),
 "upheld":("#fde7e7",RED,"Upheld"),
 "open":("#fff3d6",AMBER,"Open"),
}
CLEARED={"fixed","justified","waived"}   # dispositions that stop a QUERY blocking

def esc(s): return html.escape(str(s if s is not None else ""))

def logo_data_uri():
    p=os.path.join(SKILL,"assets","brightday-logo.jpg")
    if not os.path.exists(p): return None
    try:
        from PIL import Image
        im=Image.open(p).convert("RGB"); h=150; w=int(im.width*h/im.height); im=im.resize((w,h))
        b=io.BytesIO(); im.save(b,"JPEG",quality=90)
        return "data:image/jpeg;base64,"+base64.b64encode(b.getvalue()).decode()
    except Exception:
        return "data:image/jpeg;base64,"+base64.b64encode(open(p,"rb").read()).decode()

def build(schema, res, out):
    checks=[c for c in schema["checks"] if c["enabled"]]
    gates=[g for g in schema["gates"] if g["key"]!="REQ"]
    reqs=[c for c in checks if c["gate"]=="REQ"]
    meta=res.get("meta",{}); results=res.get("results",{}); gate_dates=res.get("gate_dates",{})
    signoff=res.get("signoff",{}); overall=(res.get("overall") or "PENDING").upper()
    logo=logo_data_uri()

    def rget(cid):
        r=results.get(cid) or {}
        rr=(r.get("result") or "PENDING").upper()
        return rr, r.get("evidence",""), r.get("note","")

    # summary matrix counts
    def cell_counts(gk, lk):
        cs=[c for c in checks if c["gate"]==gk and c["layer"]==lk]
        tot=len(cs); ok=0; bad=0
        for c in cs:
            rr,_,_=rget(c["id"])
            if rr in ("PASS","CONFIRMED"): ok+=1
            elif rr in ("QUERY","FAIL"): bad+=1
        return tot, ok, bad

    # ---- adviser/RM dispositions -> effective result + response ledger ----
    def disp(cid):
        d=(results.get(cid) or {}).get("disposition") or {}
        return d, (d.get("status") or "").lower().strip()
    raised=[]; ledger={"fixed":0,"justified":0,"waived":0,"upheld":0,"open":0}
    any_disp=False; block_fail=False; block_query=False; invalid=[]
    for c in checks:
        rr,_,_=rget(c["id"]); d,st=disp(c["id"])
        if d: any_disp=True
        if rr not in ("QUERY","FAIL"): continue
        raised.append(c["id"])
        ledger[st if st in ledger else "open"]+=1
        if rr=="FAIL" and st in ("justified","waived"): invalid.append(c["id"])
        if rr=="FAIL" and st!="fixed": block_fail=True
        if rr=="QUERY" and st not in CLEARED: block_query=True
    if any_disp:
        effective="FAIL" if block_fail else ("QUERY" if block_query else "PASS")
        remediated=(effective=="PASS" and len(raised)>0)
    else:
        effective=overall; remediated=False
    release_ok = (effective=="PASS")

    P=[]
    P.append('<!doctype html><html lang="en"><head><meta charset="utf-8">')
    P.append('<title>QA Pre-Vet Report</title><style>')
    P.append(f"""
    *{{box-sizing:border-box}} html,body{{margin:0}}
    body{{font-family:"Segoe UI",system-ui,Arial,sans-serif; color:#1f2a44; background:#eef1f5; font-size:13px; line-height:1.4}}
    .wrap{{max-width:1240px;margin:0 auto;padding:16px}}
    .logo{{height:44px;border-radius:6px;display:block;margin:0 0 10px}}
    .h1{{font-size:20px;font-weight:800;color:{NAVY};margin:0}}
    .sub{{font-size:11px;color:{GREY};margin:2px 0 12px}}
    table.meta{{width:100%;border-collapse:collapse;margin:0 0 14px;background:#fff;border:1px solid #d9dde3;border-radius:8px;overflow:hidden}}
    table.meta td{{border:1px solid #eef1f5;padding:6px 10px;font-size:12px;vertical-align:top}}
    table.meta td.k{{background:#f2f5f9;font-weight:700;width:150px;color:{NAVY}}}
    .banner{{text-align:center;font-weight:800;font-size:15px;color:#fff;padding:10px;border-radius:8px;margin:0 0 16px;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    .smx{{width:100%;border-collapse:collapse;margin:0 0 18px;background:#fff;border:1px solid #d9dde3;border-radius:8px;overflow:hidden}}
    .smx th,.smx td{{border:1px solid #d9dde3;padding:6px 10px;font-size:12px;text-align:center}}
    .smx td.gate{{text-align:left;font-weight:700;color:{NAVY};background:#eaf0f8}}
    .req{{background:#fff;border:1px solid #d9dde3;border-left:4px solid {GREY};border-radius:8px;padding:8px 12px;margin:0 0 7px}}
    .gatehd{{display:flex;align-items:center;gap:12px;margin:20px 0 8px;padding-bottom:5px;border-bottom:2px solid {NAVY}}}
    .gatehd .gt{{font-size:14px;font-weight:800;color:{NAVY}}}
    .gatehd .gd{{margin-left:auto;font-size:11px;color:{GREY}}}
    .cols{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px}}
    .col{{border:1px solid #d9dde3;border-radius:8px;background:#fff;overflow:hidden}}
    .colhd{{color:#fff;font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:.4px;padding:6px 10px;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    .colbody{{padding:8px;display:flex;flex-direction:column;gap:7px}}
    .card{{border:1px solid #e2e5ea;border-left:3px solid #ccc;border-radius:7px;padding:8px 9px;break-inside:avoid}}
    .card .top{{display:flex;align-items:center;gap:7px;flex-wrap:wrap;margin-bottom:3px}}
    .cid{{font-weight:800;color:{NAVY};font-size:11px}}
    .badge{{font-size:9px;font-weight:800;letter-spacing:.3px;padding:1px 7px;border-radius:20px;text-transform:uppercase;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    .auto{{font-size:8px;font-weight:800;padding:1px 5px;border-radius:10px;background:#fce4ef;color:{PINK};text-transform:uppercase}}
    .cl{{font-weight:700;font-size:11.5px}} .cd{{font-size:10.5px;color:#4a515a;margin-top:2px}}
    .cr{{font-size:9.5px;color:{GREY};margin-top:2px}}
    .ev{{font-size:10px;margin-top:4px}} .ev b{{color:{NAVY}}} .ev .miss{{color:{RED};font-style:italic}}
    .nt{{font-size:10px;margin-top:3px;border-left:2px solid {PINK};padding-left:7px;color:#333}}
    .ledger{{background:#fff;border:1px solid #d9dde3;border-radius:8px;padding:8px 12px;margin:0 0 16px;font-size:12px;display:flex;flex-wrap:wrap;gap:6px 12px;align-items:center}}
    .ledger .lt{{font-weight:800;color:{NAVY}}}
    .lchip{{font-size:10px;font-weight:800;padding:2px 9px;border-radius:20px;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    .disp{{font-size:8px;font-weight:800;letter-spacing:.3px;padding:1px 6px;border-radius:20px;text-transform:uppercase;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
    .dresp{{font-size:10px;margin-top:3px;border-left:2px solid {NAVY};padding-left:7px;color:#333}} .dresp b{{color:{NAVY}}}
    .dbad{{color:{RED};font-weight:800;font-style:italic;font-size:9.5px;margin-top:3px}}
    .signoff{{margin-top:18px;border:1px solid #d9dde3;border-radius:8px;background:#fff;padding:12px 14px}}
    .signoff .row{{display:flex;gap:8px;font-size:12px;margin:3px 0}} .signoff .k{{color:{GREY};min-width:150px}} .signoff .v{{font-weight:600}}
    .foot{{margin-top:12px;font-size:9.5px;color:{GREY};line-height:1.5}}
    @media print{{@page{{size:A4 landscape;margin:9mm}} body{{background:#fff}} .wrap{{max-width:none;padding:0}}
      .gatehd{{break-after:avoid}} .col,.card,.req{{break-inside:avoid}}}}
    """)
    P.append('</style></head><body><div class="wrap">')
    if logo: P.append(f'<img class="logo" src="{logo}" alt="brightday">')
    P.append('<div class="h1">QA Pre-Vet Report</div>')
    P.append(f'<div class="sub">Gates &times; standards layers &middot; Legal Requirement &rarr; Banyan Standards &rarr; The Brightday Way &middot; Banyan Securities Pty Ltd (AFSL 484139)</div>')

    # meta
    P.append('<table class="meta">')
    rows=[("Client",f'{esc(meta.get("client",""))} {("("+esc(meta.get("age",""))+")") if meta.get("age") else ""}'),
          ("File reference",esc(meta.get("file_ref",""))),("Adviser",esc(meta.get("adviser",""))),
          ("CAR entity",esc(meta.get("car","Brightday Australia Pty Ltd (CAR 1313063)"))),
          ("Advice scope",esc(meta.get("scope",""))),("Documents assessed",esc(meta.get("documents","")))]
    for k,v in rows: P.append(f'<tr><td class="k">{k}</td><td>{v}</td></tr>')
    P.append('</table>')

    # banner (disposition-adjusted "effective" result when responses are present)
    bbg,bfg={"PASS":(GREEN,"#fff"),"QUERY":(AMBER,"#fff"),"FAIL":(RED,"#fff")}.get(effective,("#9aa1a8","#fff"))
    otext={"PASS":"PASS — cleared for presentation, pending Responsible Manager sign-off",
           "QUERY":"QUERY — remediate flagged items, then re-check",
           "FAIL":"FAIL — blocks presentation until remediated"}.get(effective,"PENDING")
    if remediated:
        otext="PASS — all raised items remediated (fixed / justified / RM-waived); cleared for Responsible Manager sign-off"
    P.append(f'<div class="banner" style="background:{bbg};color:{bfg}">{esc(otext)}</div>')

    # response ledger (only once an adviser/RM has dispositioned at least one finding)
    if any_disp:
        chips=[("fixed",GREEN,"#e8f5e9","fixed"),("justified",NAVY,"#e7eefc","justified in SOA"),
               ("waived",GREY,"#eef0f3","waived (RM)"),("upheld",RED,"#fde7e7","upheld"),
               ("open",AMBER,"#fff3d6","open")]
        P.append('<div class="ledger"><span class="lt">Response ledger</span>')
        P.append(f'<span style="color:{GREY}">{len(raised)} finding(s) raised &rarr;</span>')
        for k,fg,bg,lbl in chips:
            if ledger[k]:
                P.append(f'<span class="lchip" style="background:{bg};color:{fg}">{ledger[k]} {lbl}</span>')
        relc=GREEN if release_ok else RED
        rel="Sign-off can release" if release_ok else "Sign-off blocked — items still open / upheld / unfixed"
        P.append(f'<span style="margin-left:auto;font-weight:800;color:{relc}">{esc(rel)}</span>')
        if invalid:
            P.append(f'<div class="dbad" style="width:100%">&#9888; {", ".join(esc(x) for x in invalid)}: '
                     f'a FAIL / legal-gate finding cannot be justified or waived — it must be fixed. Still blocking.</div>')
        P.append('</div>')

    # summary matrix
    P.append('<table class="smx"><thead><tr><th style="text-align:left">Gate \\ Layer</th>')
    for lk,ln,col in LAYER_ORDER:
        P.append(f'<th style="background:{col};color:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact">{ln}</th>')
    P.append('</tr></thead><tbody>')
    for g in gates:
        P.append(f'<tr><td class="gate">{esc(g["name"])}</td>')
        for lk,ln,col in LAYER_ORDER:
            tot,ok,bad=cell_counts(g["key"],lk)
            if tot==0: P.append('<td>—</td>'); continue
            colr=RED if bad else (NAVY if ok else GREY)
            flag=f' <span style="color:{RED};font-weight:800">&#9888;{bad}</span>' if bad else ""
            P.append(f'<td><span style="font-weight:800;color:{colr}">{ok}</span><span style="color:{GREY}"> / {tot} pass</span>{flag}</td>')
        P.append('</tr>')
    P.append('</tbody></table>')

    # report requirements
    if reqs:
        P.append(f'<div class="gatehd"><span class="gt">Report output requirements</span></div>')
        for c in reqs:
            rr,ev,nt=rget(c["id"]); bg,fg=RESULT_STYLE.get(rr,RESULT_STYLE["PENDING"])
            P.append('<div class="req"><div class="top">')
            P.append(f'<span class="cid">{esc(c["id"])}</span>')
            P.append(f'<span class="badge" style="background:{bg};color:{fg}">{esc(rr)}</span>')
            P.append(f'<span class="cl">{esc(c["title"])}</span></div>')
            P.append(f'<div class="cd">{esc(c["description"])}</div>')
            if nt: P.append(f'<div class="nt">{esc(nt)}</div>')
            P.append('</div>')

    # gate x layer detail
    for g in gates:
        gd=esc(gate_dates.get(g["key"],""))
        P.append(f'<div class="gatehd"><span class="gt">{esc(g["name"])}</span>'
                 f'<span class="gd">Checked &amp; confirmed: {gd or "________"}</span></div>')
        P.append('<div class="cols">')
        for lk,ln,col in LAYER_ORDER:
            P.append(f'<div class="col"><div class="colhd" style="background:{col}">{ln}</div><div class="colbody">')
            cs=[c for c in checks if c["gate"]==g["key"] and c["layer"]==lk]
            if not cs: P.append(f'<div style="font-size:10px;color:{GREY};font-style:italic">— no checks at this layer —</div>')
            for c in cs:
                rr,ev,nt=rget(c["id"]); bg,fg=RESULT_STYLE.get(rr,RESULT_STYLE["PENDING"])
                dd,st=disp(c["id"])
                P.append(f'<div class="card" style="border-left-color:{col}"><div class="top">')
                P.append(f'<span class="cid">{esc(c["id"])}</span>')
                P.append(f'<span class="badge" style="background:{bg};color:{fg}">{esc(rr)}</span>')
                if dd:
                    dbg,dfg,dlbl=DISPOSITION_STYLE.get(st,DISPOSITION_STYLE["open"])
                    P.append(f'<span class="disp" style="background:{dbg};color:{dfg}">&rarr; {esc(dlbl)}</span>')
                if c.get("auto"): P.append('<span class="auto">Auto</span>')
                P.append('</div>')
                P.append(f'<div class="cl">{esc(c["title"])}</div>')
                P.append(f'<div class="cd">{esc(c["description"])}</div>')
                P.append(f'<div class="cr">Ref: {esc(c["reference"])}</div>')
                if c.get("evidence_required"):
                    if ev: P.append(f'<div class="ev"><b>Evidence:</b> {esc(ev)}</div>')
                    else:  P.append('<div class="ev"><b>Evidence:</b> <span class="miss">not linked — flag for upload</span></div>')
                if nt: P.append(f'<div class="nt">{esc(nt)}</div>')
                if dd:
                    who=esc(dd.get("by","")); dt=esc(dd.get("date","")); resp=dd.get("response",""); det=dd.get("detail","")
                    meta_bits=" &middot; ".join(x for x in [who,dt] if x)
                    parts=[]
                    if resp: parts.append(f'&ldquo;{esc(resp)}&rdquo;')
                    if det:  parts.append(f'<b>&mdash;</b> {esc(det)}')
                    tail=f' <span style="color:{GREY}">({meta_bits})</span>' if meta_bits else ""
                    P.append(f'<div class="dresp"><b>Response:</b> {" ".join(parts)}{tail}</div>')
                    if rr=="FAIL" and st in ("justified","waived"):
                        P.append('<div class="dbad">&#9888; A FAIL cannot be cleared this way — it must be fixed. Still blocking.</div>')
                    if dd.get("skill_fix"): P.append(f'<div class="cr">Skill-fix: {esc(dd.get("skill_fix"))}</div>')
                P.append('</div>')
            P.append('</div></div>')
        P.append('</div>')

    # sign-off
    P.append('<div class="signoff">')
    P.append('<div style="font-weight:800;color:%s;margin-bottom:6px">Sign-off</div>'%NAVY)
    P.append(f'<div class="row"><span class="k">Prepared / checked by</span><span class="v">{esc(signoff.get("adviser","")) or "________"}</span></div>')
    P.append(f'<div class="row"><span class="k">Reviewed &amp; approved by (RM)</span><span class="v">{esc(signoff.get("rm","")) or "________"}</span></div>')
    P.append(f'<div class="row"><span class="k">Date</span><span class="v">{esc(signoff.get("date","")) or "________"}</span></div>')
    _relc=GREEN if release_ok else RED
    _relt=("Cleared for sign-off" if release_ok else "Blocked — remediate remaining items before sign-off")
    P.append(f'<div class="row"><span class="k">Release status</span><span class="v" style="color:{_relc}">{esc(_relt)}</span></div>')
    P.append('</div>')

    P.append('<div class="foot">Generated by Brightly under human supervision. A single compliance FAIL blocks the gate; QUERY items require remediation. '
             'Checks map to the Corporations Act 2001 (Cth), ASIC guidance and the Banyan Compliance Manual v2.5. '
             'Regulatory references to be verified against current law (DBFO reforms). Brightday Australia Pty Ltd &middot; ABN 45 674 252 905 &middot; Internal Use Only.</div>')
    P.append('</div></body></html>')

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    io.open(out,"w",encoding="utf-8").write("".join(P))
    return out

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--schema", default=os.path.join(SKILL,"references","prevet_checks.json"))
    ap.add_argument("--results", required=True)
    ap.add_argument("--out", required=True)
    a=ap.parse_args()
    schema=json.load(io.open(a.schema,encoding="utf-8"))
    res=json.load(io.open(a.results,encoding="utf-8"))
    out=build(schema,res,a.out)
    en=[c for c in schema["checks"] if c["enabled"]]
    print("wrote",out,"(",len(en),"enabled checks )")

if __name__=="__main__":
    main()
