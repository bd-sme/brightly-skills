#!/usr/bin/env python3
"""
Generate interactive "growth of $1,000,000" line charts for the Pearl models
from the monthly source workbook.

Two sets of charts:
  Set A - one chart per RISK PROFILE (Conservative ... High Growth);
          solid lines = the variants (Pearl Lite / ESG / X / Plus),
          dashed dark line = that profile's S&P Blended benchmark (asterisked,
          with the full benchmark name footnoted under the chart).
  Set B - one chart per VARIANT (Pearl Lite / Pearl X / Pearl Plus);
          solid lines = the five risk profiles (no benchmark).

The HTML output is interactive (rendered client-side in JavaScript):
  * click any legend item to show/hide that line (axes rescale to what's shown),
  * quick 1Y / 3Y / 5Y buttons, plus two date boxes for a custom window; each
    line is rebased to $1,000,000 at the start of the range,
  * each line's end-of-range value shows in its own right-aligned legend column,
  * a Download PNG button per chart,
  * every chart carries the gross-returns note and (Set A) the benchmark footnote.

Model series come from "Models Monthly Perf"; benchmark series (XJOEB*.INDX)
from "Inst Monthly Perf.". Both are chain-linked from monthly returns.

An Excel workbook with native (static, full-range) line charts is also written.

USAGE
-----
    python3 generate_pearl_charts.py "SOURCE.xlsx" [--month "August 2026"] [--outdir DIR]

High Conviction models are classified as High Growth risk but are shown in their own
Set A chart (benchmarked to the High Growth index).
"""

import argparse
import json
import os
import re
import sys
from collections import defaultdict

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generate_pearl_tables import (  # noqa: E402
    model_display_and_risk, RISK_ORDER, RISK_TO_INDX, derive_month)

VARIANT_ORDER = ["Pearl Lite", "Pearl ESG", "Pearl X", "Pearl Plus"]
SETB_VARIANTS = ["Pearl Lite", "Pearl ESG", "Pearl X", "Pearl Plus"]

# Pearl brand palette (sampled from the Pearl collateral)
PEARL_INK = "#271346"     # deep aubergine — headings, benchmark line, dark chrome
PEARL_CREAM = "#FAF7F5"   # warm off-white — page background
PEARL_TAUPE = "#CCB4A8"   # dusty taupe — accent / gradient rule
PEARL_MAUVE = "#76637D"   # muted mauve — axis labels, secondary text

# Distinct, accessible categorical line palette (kept for legibility on white cards).
VARIANT_COLOR = {"Pearl Lite": "#0072B2", "Pearl ESG": "#E69F00",
                 "Pearl X": "#009E73", "Pearl Plus": "#D55E00"}
RISK_COLOR = {"Conservative": "#0072B2", "Moderate": "#E69F00", "Balanced": "#009E73",
              "Growth": "#D55E00", "High Growth": "#CC79A7",
              "High Conviction": PEARL_INK}
BENCH_COLOR = PEARL_INK
INDX_PROFILE = {"XJOEBC.INDX": "Conservative", "XJOEBB.INDX": "Balanced",
                "XJOEBG.INDX": "Growth", "XJOEBHG.INDX": "High Growth"}
# Set B line order includes High Conviction as an extra tier above High Growth.
SETB_RISK_ORDER = RISK_ORDER + ["High Conviction"]

START_VALUE = 1_000_000.0
GROSS_NOTE = ("These returns are gross and adjustments for tax, platform and "
              "management fees have not been applied.")


# ---------------------------------------------------------------------------
# Read + build growth series (cumulative index from inception, base = START_VALUE)
# ---------------------------------------------------------------------------

def _chain(rows):
    dates, growth, v = [], [], START_VALUE
    for d, mret in sorted(rows):
        v *= (1.0 + mret)
        dates.append(d)
        growth.append(round(v, 2))
    return dates, growth


def read_models(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if "Models Monthly Perf" not in wb.sheetnames:
        sys.exit("ERROR: workbook has no 'Models Monthly Perf' sheet.")
    ws = wb["Models Monthly Perf"]
    by_code, names = defaultdict(list), {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        name, code, ver, date, mret = r[0], r[1], r[2], r[3], r[4]
        if code and date is not None and mret is not None:
            by_code[code].append((str(date)[:10], float(mret)))
            names[code] = name
    wb.close()
    return by_code, names


def read_benchmarks(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["Inst Monthly Perf."]
    by_code = defaultdict(list)
    for r in ws.iter_rows(min_row=2, values_only=True):
        code, date, mret = r[1], r[4], r[5]
        if code and str(code).endswith(".INDX") and date is not None and mret is not None:
            by_code[str(code)].append((str(date)[:10], float(mret)))
    wb.close()
    return {c: _chain(rows) for c, rows in by_code.items()}


def build_models(by_code, names):
    models = []
    for code, rows in by_code.items():
        display, risk, variant = model_display_and_risk(names[code])
        dates, growth = _chain(rows)
        models.append({"code": code, "display": display, "risk": risk,
                       "variant": variant, "dates": dates, "growth": growth,
                       "is_hc": "High Conviction" in display})
    return models


# ---------------------------------------------------------------------------
# Assemble the two chart sets as plain dicts (rendered client-side)
# ---------------------------------------------------------------------------

def _bench_series(bench, indx):
    if indx not in bench:
        return None
    _, bg = bench[indx]
    return {"label": f"S&P Blended {INDX_PROFILE.get(indx, '')}".strip(),
            "legendLabel": "Benchmark *", "color": BENCH_COLOR,
            "dashed": True, "values": bg}


def set_a_charts(models, bench):
    charts = []
    # The five standard risk-profile charts (exclude High Conviction).
    for risk in RISK_ORDER:
        grp = [m for m in models if m["risk"] == risk and not m["is_hc"]
               and m["variant"] in VARIANT_ORDER]
        grp.sort(key=lambda m: VARIANT_ORDER.index(m["variant"]))
        if not grp:
            continue
        series = [{"label": m["variant"], "color": VARIANT_COLOR[m["variant"]],
                   "dashed": False, "values": m["growth"]} for m in grp]
        b = _bench_series(bench, RISK_TO_INDX.get(risk))
        if b:
            series.append(b)
        charts.append({"title": f"{risk} — variants vs benchmark", "series": series})

    # Dedicated High Conviction chart (classified as High Growth risk → High Growth benchmark).
    hc = [m for m in models if m["is_hc"] and m["variant"] in VARIANT_ORDER]
    hc.sort(key=lambda m: VARIANT_ORDER.index(m["variant"]))
    if hc:
        series = [{"label": m["variant"], "color": VARIANT_COLOR[m["variant"]],
                   "dashed": False, "values": m["growth"]} for m in hc]
        b = _bench_series(bench, RISK_TO_INDX.get("High Growth"))
        if b:
            series.append(b)
        charts.append({"title": "High Conviction — variants vs benchmark", "series": series})
    return charts


def set_b_charts(models):
    charts = []
    for variant in SETB_VARIANTS:
        grp = [m for m in models if m["variant"] == variant
               and (m["risk"] in RISK_ORDER or m["is_hc"])]

        def tier(m):
            return "High Conviction" if m["is_hc"] else m["risk"]
        grp.sort(key=lambda m: SETB_RISK_ORDER.index(tier(m)))
        if not grp:
            continue
        series = [{"label": tier(m), "color": RISK_COLOR[tier(m)],
                   "dashed": False, "values": m["growth"]} for m in grp]
        charts.append({"title": f"{variant} — risk profiles", "series": series})
    return charts


# ---------------------------------------------------------------------------
# HTML (interactive, client-side rendered)
# ---------------------------------------------------------------------------

PAGE = r"""<!doctype html><html><head><meta charset="utf-8">
<title>Pearl Model Performance — __MONTH__</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Ubuntu:wght@400;500;700&display=swap" rel="stylesheet">
<style>
 :root{--ink:#271346;--cream:#FAF7F5;--taupe:#CCB4A8;--mauve:#76637D;--card:#FFFFFF;--border:#EAE2DC;}
 body{font-family:Ubuntu,'Segoe UI',Arial,sans-serif;margin:0;color:var(--ink);background:var(--cream);}
 .wrap{max-width:1640px;margin:0 auto;padding:28px 32px 40px;}
 .hero{display:flex;align-items:center;gap:26px;background:var(--ink);border-radius:12px;
       padding:24px 30px;margin:2px 0 14px;box-shadow:0 3px 14px rgba(39,19,70,.18);}
 .hero img.logo{height:58px;width:auto;}
 .hero .htext{border-left:2px solid rgba(204,180,168,.45);padding-left:24px;}
 h1{font-size:26px;font-weight:700;margin:0;letter-spacing:.2px;}
 .hero h1{color:var(--cream);}
 .sub{color:var(--mauve);margin:3px 0 0;font-size:13.5px;}
 .hero .sub{color:var(--taupe);}
 .rule{height:4px;border-radius:3px;margin:0 0 18px;
       background:linear-gradient(90deg,var(--taupe) 0%,var(--mauve) 55%,var(--ink) 100%);}
 h2{font-size:18px;font-weight:700;margin:26px 0 10px;color:var(--ink);padding-bottom:6px;
    border-bottom:2px solid transparent;
    border-image:linear-gradient(90deg,var(--taupe),var(--mauve)) 1;}
 .grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px;align-items:start;}
 .card{border:1px solid var(--border);border-radius:10px;padding:12px 14px;background:var(--card);
       box-shadow:0 2px 8px rgba(39,19,70,.06);}
 .cardbar{display:flex;justify-content:flex-end;margin-top:6px;}
 .dlbtn{font-size:12px;padding:5px 12px;border:1px solid var(--ink);background:#fff;color:var(--ink);
        border-radius:6px;cursor:pointer;font-family:inherit;}
 .dlbtn:hover{background:var(--ink);color:var(--cream);}
 .controls{display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:#fff;
           border:1px solid var(--border);border-radius:10px;padding:12px 16px;margin-bottom:8px;
           box-shadow:0 2px 8px rgba(39,19,70,.05);}
 .controls label{font-size:13px;color:var(--ink);font-weight:500;}
 .controls input{font-size:13px;padding:5px 7px;border:1px solid var(--border);border-radius:6px;
                 font-family:inherit;color:var(--ink);}
 .controls button{font-size:12.5px;padding:6px 13px;border:1px solid var(--ink);background:var(--ink);
                  color:var(--cream);border-radius:6px;cursor:pointer;font-family:inherit;}
 .controls button.sec{background:#fff;color:var(--ink);}
 .controls button:hover{background:var(--mauve);border-color:var(--mauve);color:#fff;}
 .controls .divider{width:1px;height:22px;background:var(--border);}
 .tip{color:var(--mauve);font-size:12.5px;margin:8px 0 0;}
 .leg{cursor:pointer;} .leg:hover{opacity:.7;}
 .note{color:var(--mauve);font-size:12px;margin-top:18px;line-height:1.5;}
 .disclosures{margin-top:24px;border-top:2px solid var(--border);padding-top:14px;}
 .disclosures h3{font-size:14px;color:var(--ink);margin:0 0 8px;font-weight:700;}
 .disclosures ul{margin:0;padding-left:18px;color:var(--mauve);font-size:12px;line-height:1.55;}
 .disclosures li{margin-bottom:6px;}
 .disclosures strong{color:var(--ink);}
 .methnote{color:var(--mauve);font-size:11.5px;margin-top:10px;line-height:1.5;}
</style></head><body>
<div class="wrap">
<header class="hero">__LOGOTAG__<div class="htext">
  <h1>Model Performance</h1>
  <p class="sub">Growth of $1,000,000 · monthly, chain-linked · rebased to $1,000,000 at the start of the selected range</p>
</div></header>
<div class="rule"></div>
<div class="controls">
  <button id="y1" class="sec">1 Yr</button>
  <button id="y3" class="sec">3 Yr</button>
  <button id="y5" class="sec">5 Yr</button>
  <span class="divider"></span>
  <label>From <input type="date" id="from"></label>
  <label>To <input type="date" id="to"></label>
  <button id="apply">Apply range</button>
  <button id="reset" class="sec">Full history</button>
</div>
<p class="tip">Tip: click any legend item to show or hide that line. Use 1/3/5 Yr or the date boxes to change the window (each line rebases to $1,000,000 at the start date). Each chart has a Download PNG button.</p>
<div id="setA"></div>
<div id="setB"></div>
<div class="disclosures">
<h3>Important information</h3>
<ul>
<li><strong>Past performance is not an indication of future performance.</strong></li>
<li><strong>Back-tested performance.</strong> The Pearl model portfolios were established on the DASH
platform in December 2024. Performance shown before that date is back-tested: it uses a hypothetical
portfolio and retroactively applies market data from periods when the strategy was not actually in use.
The charts above begin in January 2019, so the majority of each line is back-tested.</li>
<li><strong>Gross returns.</strong> Figures are model returns and assume reinvestment of all
distributions. They are gross &mdash; before management fees, platform fees and taxes. Returns for
periods longer than one year are annualised. A client's actual return depends on the timing of
transactions implemented under the model weightings.</li>
<li><strong>Benchmarks.</strong> Dashed lines (Set A) are the S&amp;P Blended Equity &amp; Bond index for
the relevant risk profile. Moderate has no dedicated index and is benchmarked to the Balanced index;
High Conviction is benchmarked to the High Growth index.</li>
<li><strong>Issued by</strong> Pearl Structured Investments Pty Ltd (ABN 89 680 681 252), Authorised
Representative of Bayan Securities Pty Ltd (AFSL 484139).</li>
</ul>
<p class="methnote">Chart construction: lines are chain-linked from monthly model returns (Models Monthly
Perf); Set A benchmark lines from Inst Monthly Perf. Set B shows the Pearl models only (no benchmark).
High Conviction models are classified as High Growth risk and shown in their own Set A chart.</p>
</div>
</div>
<script>
const DATES = __DATES__;
const SETA = __SETA__;
const SETB = __SETB__;
const MONTH = __MONTHJSON__;
const GROSS_NOTE = __NOTEJSON__;
const BASE = 1000000;
let startIdx = 0, endIdx = DATES.length - 1;
const CHARTS = [];

function money(v){
  return v >= 1e6 ? '$' + (v/1e6).toFixed(2) + 'M' : '$' + Math.round(v).toLocaleString();
}
function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;'); }
function safe(s){ return String(s).replace(/[^A-Za-z0-9]+/g,'_').replace(/^_|_$/g,''); }

function buildCharts(hostGrid, charts, prefix){
  charts.forEach((chart, ci) => {
    const cid = prefix + ci;
    const card = document.createElement('div');
    card.className = 'card';
    const wrap = document.createElement('div');
    const bar = document.createElement('div');
    bar.className = 'cardbar';
    const btn = document.createElement('button');
    btn.className = 'dlbtn'; btn.textContent = 'Download PNG';
    btn.setAttribute('data-cid', cid);
    bar.appendChild(btn);
    card.appendChild(wrap); card.appendChild(bar);
    hostGrid.appendChild(card);
    CHARTS.push({cid, chart, wrap, hidden: {}});
  });
}

function renderChart(entry){
  const {cid, chart, hidden} = entry;
  const W=760, ml=78,mr=175,mt=46,mb=40, PLOT_H=400, pw=W-ml-mr, ph=PLOT_H-mt-mb;
  const i0=startIdx, i1=endIdx, n=i1-i0+1;
  const valX = ml + pw + mr - 8;

  const series = chart.series.map((s, idx) => {
    const g0 = s.values[i0] || 1;
    const vals = [];
    for (let t=i0; t<=i1; t++){ vals.push(BASE * s.values[t] / g0); }
    return {label:s.label, legendLabel:s.legendLabel||s.label, color:s.color,
            dashed:s.dashed, vals, idx, hidden:!!hidden[idx]};
  });
  const vis = series.filter(s=>!s.hidden);
  let allv = []; vis.forEach(s=>{ allv = allv.concat(s.vals); });
  let vmin = allv.length ? Math.min(...allv) : BASE*0.9;
  let vmax = allv.length ? Math.max(...allv) : BASE*1.1;
  const pad = (vmax - vmin) * 0.06 || 1; vmin -= pad; vmax += pad;

  const x = i => ml + (n>1 ? pw*i/(n-1) : 0);
  const y = v => mt + ph * (1 - (v - vmin)/(vmax - vmin));

  // footer lines (rendered inside the SVG so they are captured in the PNG)
  const footer = [];
  const benchS = series.find(s=>s.dashed);
  if (benchS) footer.push('* Benchmark: ' + benchS.label);
  footer.push(GROSS_NOTE);
  const Htot = PLOT_H + 8 + footer.length*15;

  let p = ['<svg viewBox="0 0 '+W+' '+Htot+'" xmlns="http://www.w3.org/2000/svg" '
           +'font-family="Ubuntu, Segoe UI, Arial, sans-serif" width="100%" style="width:100%;display:block">'];
  p.push('<rect x="0" y="0" width="'+W+'" height="'+Htot+'" fill="#ffffff"/>');
  p.push('<text x="'+ml+'" y="24" font-size="17" font-weight="700" fill="#271346">'+esc(chart.title)+'</text>');

  for (let k=0;k<5;k++){
    const val = vmin + (vmax-vmin)*k/4, yy = y(val);
    p.push('<line x1="'+ml+'" y1="'+yy.toFixed(1)+'" x2="'+(ml+pw)+'" y2="'+yy.toFixed(1)+'" stroke="#ECE6E1" stroke-width="1"/>');
    p.push('<text x="'+(ml-8)+'" y="'+(yy+4).toFixed(1)+'" font-size="11" text-anchor="end" fill="#76637D">'+money(val)+'</text>');
  }

  const ticks = Math.min(6, n);
  for (let k=0;k<ticks;k++){
    const li = ticks>1 ? Math.round(k*(n-1)/(ticks-1)) : 0;
    const lab = DATES[i0+li].slice(0,7);
    p.push('<text x="'+x(li).toFixed(1)+'" y="'+(mt+ph+22)+'" font-size="11" text-anchor="middle" fill="#76637D">'+lab+'</text>');
    p.push('<line x1="'+x(li).toFixed(1)+'" y1="'+mt+'" x2="'+x(li).toFixed(1)+'" y2="'+(mt+ph)+'" stroke="#F3EEEA" stroke-width="1"/>');
  }
  p.push('<line x1="'+ml+'" y1="'+(mt+ph)+'" x2="'+(ml+pw)+'" y2="'+(mt+ph)+'" stroke="#C9BEB6" stroke-width="1"/>');

  series.forEach(s=>{
    if (s.hidden) return;
    let pts=''; for (let t=0;t<s.vals.length;t++){ pts += x(t).toFixed(1)+','+y(s.vals[t]).toFixed(1)+' '; }
    const dash = s.dashed ? ' stroke-dasharray="7 5"' : '';
    const w = s.dashed ? 2.8 : 3.5;
    p.push('<polyline points="'+pts.trim()+'" fill="none" stroke="'+s.color+'" stroke-width="'+w+'"'+dash+' stroke-linejoin="round" stroke-linecap="round"/>');
  });

  let ly = mt + 8;
  series.forEach(s=>{
    const dash = s.dashed ? ' stroke-dasharray="7 5"' : '';
    const op = s.hidden ? '0.32' : '1';
    p.push('<g class="leg" data-cid="'+cid+'" data-idx="'+s.idx+'" opacity="'+op+'">');
    p.push('<rect x="'+(ml+pw+12)+'" y="'+(ly-11)+'" width="'+(mr-16)+'" height="20" fill="transparent"/>');
    p.push('<line x1="'+(ml+pw+16)+'" y1="'+ly+'" x2="'+(ml+pw+40)+'" y2="'+ly+'" stroke="'+s.color+'" stroke-width="3.5"'+dash+'/>');
    p.push('<text x="'+(ml+pw+46)+'" y="'+(ly+4)+'" font-size="11.5" fill="#271346">'+esc(s.legendLabel)+'</text>');
    const end = s.hidden ? '' : money(s.vals[s.vals.length-1]);
    p.push('<text x="'+valX+'" y="'+(ly+4)+'" font-size="11" fill="#6E6473" text-anchor="end">'+end+'</text>');
    p.push('</g>');
    ly += 22;
  });

  footer.forEach((line, k) => {
    const italic = (line === GROSS_NOTE) ? ' font-style="italic"' : '';
    p.push('<text x="'+ml+'" y="'+(PLOT_H + 6 + (k+1)*14)+'" font-size="10.5" fill="#9A8FA3"'+italic+'>'+esc(line)+'</text>');
  });

  p.push('</svg>');
  entry.wrap.innerHTML = p.join('');
}

function renderAll(){ CHARTS.forEach(renderChart); }

function syncInputs(){
  document.getElementById('from').value = DATES[startIdx];
  document.getElementById('to').value = DATES[endIdx];
}
function setTrailing(years){
  endIdx = DATES.length - 1;
  startIdx = Math.max(0, endIdx - 12*years);
  syncInputs(); renderAll();
}

document.getElementById('y1').addEventListener('click', ()=>setTrailing(1));
document.getElementById('y3').addEventListener('click', ()=>setTrailing(3));
document.getElementById('y5').addEventListener('click', ()=>setTrailing(5));

document.getElementById('apply').addEventListener('click', function(){
  const fv=document.getElementById('from').value, tv=document.getElementById('to').value;
  let a=0; for (let i=0;i<DATES.length;i++){ if (DATES[i] >= fv){ a=i; break; } }
  let b=DATES.length-1; for (let i=0;i<DATES.length;i++){ if (DATES[i] <= tv) b=i; }
  if (a >= b){ alert('The "From" date must be before the "To" date.'); return; }
  startIdx=a; endIdx=b; renderAll();
});
document.getElementById('reset').addEventListener('click', function(){
  startIdx=0; endIdx=DATES.length-1; syncInputs(); renderAll();
});

// legend toggle (event delegation)
document.addEventListener('click', function(e){
  const g = e.target.closest ? e.target.closest('.leg') : null;
  if(!g) return;
  const cid=g.getAttribute('data-cid'), idx=+g.getAttribute('data-idx');
  const entry=CHARTS.find(c=>c.cid===cid); if(!entry) return;
  entry.hidden[idx]=!entry.hidden[idx];
  renderChart(entry);
});

// download PNG (event delegation)
document.addEventListener('click', function(e){
  const b = e.target.closest ? e.target.closest('.dlbtn') : null;
  if(!b) return;
  const entry = CHARTS.find(c=>c.cid===b.getAttribute('data-cid')); if(!entry) return;
  const svg = entry.wrap.querySelector('svg');
  const xml = new XMLSerializer().serializeToString(svg);
  const url = 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(xml)));
  const img = new Image();
  img.onload = function(){
    const vb = svg.viewBox.baseVal, scale = 2;
    const cv = document.createElement('canvas');
    cv.width = vb.width*scale; cv.height = vb.height*scale;
    const ctx = cv.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0,0,cv.width,cv.height);
    ctx.setTransform(scale,0,0,scale,0,0);
    ctx.drawImage(img,0,0,vb.width,vb.height);
    cv.toBlob(function(blob){
      const a=document.createElement('a');
      a.href=URL.createObjectURL(blob);
      a.download='Pearl_'+safe(entry.chart.title)+'_'+safe(MONTH)+'.png';
      a.click(); URL.revokeObjectURL(a.href);
    });
  };
  img.src = url;
});

(function init(){
  const f=document.getElementById('from'), t=document.getElementById('to');
  f.min=DATES[0]; f.max=DATES[DATES.length-1]; f.value=DATES[0];
  t.min=DATES[0]; t.max=DATES[DATES.length-1]; t.value=DATES[DATES.length-1];

  const hA=document.createElement('h2');
  hA.textContent='Pearl Models cover 5 different client risk profiles';
  const gA=document.createElement('div'); gA.className='grid';
  document.getElementById('setA').appendChild(hA);
  document.getElementById('setA').appendChild(gA);
  buildCharts(gA, SETA, 'A');

  const hB=document.createElement('h2');
  hB.textContent='Pearl Models cover 4 different client sophistication levels';
  const gB=document.createElement('div'); gB.className='grid';
  document.getElementById('setB').appendChild(hB);
  document.getElementById('setB').appendChild(gB);
  buildCharts(gB, SETB, 'B');

  renderAll();
})();
</script>
</body></html>"""


def _logo_tag():
    here = os.path.dirname(os.path.abspath(__file__))
    logo = os.path.join(here, "..", "references", "pearl_logo_light.png")
    if not os.path.exists(logo):
        return ""
    import base64
    with open(logo, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f'<img class="logo" src="data:image/png;base64,{b64}" alt="Pearl">'


def write_html(path, month, dates, set_a, set_b):
    html = (PAGE
            .replace("__LOGOTAG__", _logo_tag())
            .replace("__MONTH__", month)
            .replace("__DATES__", json.dumps(dates))
            .replace("__SETA__", json.dumps(set_a))
            .replace("__SETB__", json.dumps(set_b))
            .replace("__MONTHJSON__", json.dumps(month))
            .replace("__NOTEJSON__", json.dumps(GROSS_NOTE)))
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


# ---------------------------------------------------------------------------
# Excel (static, full-range native line charts)
# ---------------------------------------------------------------------------

def write_xlsx(path, dates, set_a, set_b):
    from openpyxl.chart import LineChart, Reference

    wb = openpyxl.Workbook()
    data_ws = wb.active
    data_ws.title = "Data"
    data_ws.cell(row=1, column=1, value="Date")
    for i, d in enumerate(dates, start=2):
        data_ws.cell(row=i, column=1, value=d)

    charts_ws = wb.create_sheet("Charts")
    col, anchor = 2, 1
    for chart in list(set_a) + list(set_b):
        first = col
        for s in chart["series"]:
            data_ws.cell(row=1, column=col, value=f"{chart['title']} | {s['label']}")
            for i, v in enumerate(s["values"], start=2):
                data_ws.cell(row=i, column=col, value=v)
            col += 1
        lc = LineChart()
        lc.title = chart["title"]
        lc.height, lc.width = 8, 16
        lc.y_axis.title = "Growth of $1,000,000"
        ref = Reference(data_ws, min_col=first, max_col=col - 1, min_row=1, max_row=len(dates) + 1)
        cats = Reference(data_ws, min_col=1, min_row=2, max_row=len(dates) + 1)
        lc.add_data(ref, titles_from_data=True)
        lc.set_categories(cats)
        for i, s in enumerate(lc.series):
            s.graphicalProperties.line.width = 28000
            if chart["series"][i]["dashed"]:
                s.graphicalProperties.line.dashStyle = "dash"
        charts_ws.add_chart(lc, f"A{anchor}")
        anchor += 16
    # gross-returns note on the charts sheet
    charts_ws.cell(row=anchor + 1, column=1, value=GROSS_NOTE)
    wb.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("source")
    ap.add_argument("--month", default=None)
    ap.add_argument("--outdir", default=None)
    args = ap.parse_args()

    if not os.path.exists(args.source):
        sys.exit(f"ERROR: source not found: {args.source}")
    month = args.month or derive_month(args.source)
    outdir = args.outdir or os.path.dirname(os.path.abspath(args.source))
    os.makedirs(outdir, exist_ok=True)

    by_code, names = read_models(args.source)
    bench = read_benchmarks(args.source)
    models = build_models(by_code, names)
    dates = max((m["dates"] for m in models), key=len)
    print(f"Built {len(models)} model series + {len(bench)} benchmark series; "
          f"{len(dates)} months to {dates[-1]}.")

    set_a = set_a_charts(models, bench)
    set_b = set_b_charts(models)
    tag = re.sub(r"\s+", "_", month)
    html_out = os.path.join(outdir, f"Pearl_Model_Charts_{tag}.html")
    xlsx_out = os.path.join(outdir, f"Pearl_Model_Charts_{tag}.xlsx")
    write_html(html_out, month, dates, set_a, set_b)
    write_xlsx(xlsx_out, dates, set_a, set_b)
    print(f"Wrote:\n  {html_out}\n  {xlsx_out}")


if __name__ == "__main__":
    main()
