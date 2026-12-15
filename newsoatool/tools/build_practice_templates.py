#!/usr/bin/env python3
"""Build a practice's SOA and ROA templates from the Brightday masters.

    python newsoatool/tools/build_practice_templates.py prosperum

Writes newsoatool/practices/<practice>/Master_SOA_Template.docx and ROA_No_Change_Template.docx. The masters stay
the single source of the advice wording and {{codes}}: this only swaps the practice details, logos, colours and
footer, and adds ⚑ ADVISER notes where the practice's own facts must be confirmed. Re-run it whenever
Master_SOA_Template.docx or ROA_No_Change_Template.docx changes (tests/test_practice_templates.py checks the
{{codes}} and conditional markers still match).
"""
import copy
import io
import os
import re
import sys
import zipfile

import numpy as np
from docx import Document
from docx.oxml.ns import qn
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
NEWSOATOOL = os.path.join(HERE, "..")
SHARED = os.path.join(NEWSOATOOL, "..", "shared")
sys.path.insert(0, SHARED)
import practice as P  # noqa: E402
from practice import all_paragraphs, ptext, replace_in, set_text  # noqa: E402

BRIGHTDAY_TERMS = re.compile(r"Brightday|brightday|Strmecki|Torcello|Nathan Martin|Charlotte Gu|1313063|1314745|"
                             r"1300 640 891|350 Collins|clientservices@")

# ── Prosperum ─────────────────────────────────────────────────────────────────────────────────────
# Whole-paragraph rewrites (matched on the start of the paragraph's text).
PROSPERUM_PARAGRAPHS = {
    "All fees, charges and commissions payable in relation to the preparation, presentation, and implementation of "
    "this Statement of Advice will be paid to Banyan":
        "All fees, charges and commissions payable in relation to the preparation, presentation, and implementation "
        "of this Statement of Advice are collected by Banyan Securities Pty Ltd as the licence holder, which "
        "distributes them in full to Prosperum Wealth Pty Ltd, as illustrated in the Advice fees and Ongoing advice "
        "fee tables below. Your adviser pays Banyan Securities Pty Ltd a fixed annual licence fee as an Authorised "
        "Representative of the licence.",
    "Pearl Structured Investments Pty Ltd (“Pearl”) is a related body corporate of Banyan.":
        "Pearl Structured Investments Pty Ltd (“Pearl”) is a related body corporate of Banyan. Pearl constructs and "
        "maintains the Pearl model portfolios.",
    "Brightday Australia Pty Ltd Authorised Persons include:":
        "Prosperum Wealth Pty Ltd Authorised Persons include: Scott Brouwer, David Jennings.",
}
# ⚑ ADVISER notes added after the paragraph that starts with the key.
PROSPERUM_NOTES = {
    "All fees, charges and commissions payable in relation to the preparation":
        "⚑ ADVISER: Say how {{AdviserName}} is paid. Scott Brouwer receives director fees and profit share as a "
        "director of Prosperum Wealth; David Jennings receives a salary and bonus from Prosperum Wealth (Adviser "
        "Profiles, 1 December 2025).",
    "Pearl Structured Investments Pty Ltd (“Pearl”) is a related body corporate of Banyan.":
        "⚑ ADVISER: Confirm whether Prosperum Wealth or its directors have any ownership interest in Pearl. If they "
        "do, disclose it here.",
    "Prosperum Wealth Pty Ltd Authorised Persons include:":
        "⚑ ADVISER: Confirm the Prosperum Wealth staff who may collect information on the client's behalf.",
}
# In-text replacements, longest first (shared/practices.json, also applied to each finished SOA/ROA).
PROSPERUM_TEXT = [tuple(x) for x in P.load("prosperum")["replace"]]


def add_note_after(p, text):
    note = copy.deepcopy(p)
    for r in list(note.iter(qn("w:r")))[1:]:
        r.getparent().remove(r)
    set_text(note, text)
    p.addnext(note)


def footer_label(doc, label):
    for s in doc.sections:
        for t in s.footer._element.iter(qn("w:t")):
            if t.text and t.text.strip() in ("Statement of Advice", "Record of Advice"):
                t.text = t.text.replace(t.text.strip(), label)


# ── images ────────────────────────────────────────────────────────────────────────────────────────
def _png(im, fmt="PNG"):
    b = io.BytesIO()
    im.save(b, fmt, quality=95)
    return b.getvalue()


def logo_panel(size, logo, width_share):
    """White panel the size of the Brightday logo block, with the practice logo centred."""
    w, h = size
    canvas = Image.new("RGB", (w, h), "white")
    lw = int(w * width_share)
    lh = int(logo.height * lw / logo.width)
    lg = logo.resize((lw, lh), Image.LANCZOS)
    canvas.paste(lg, ((w - lw) // 2, (h - lh) // 2), lg)
    return canvas


def square_mark(size, mark):
    w, h = size
    canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    m = mark.resize((min(w, h), min(w, h)), Image.LANCZOS)
    canvas.paste(m, ((w - m.width) // 2, (h - m.height) // 2), m)
    return canvas


def recolour_chart(im, chart):
    """Brightday navy/magenta bars -> practice chart colours (the template's sample allocation chart)."""
    a = np.asarray(im.convert("RGBA")).astype(int)
    rgb = a[..., :3]

    def near(hexc, tol=60):
        c = np.array([int(hexc[i:i + 2], 16) for i in (0, 2, 4)])
        return np.abs(rgb - c).sum(axis=2) < tol

    for src, dst in (("1D2951", chart["navy"]), ("123559", chart["navy"]), ("16274D", chart["navy"]),
                     ("960145", chart["accent"]), ("E6006E", chart["accent"]), ("EC1C79", chart["accent"])):
        mask = near(src)
        a[mask, 0:3] = [int(dst.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return Image.fromarray(a.astype(np.uint8), "RGBA")


def classify(img):
    """Which Brightday image is this? cover/letter logo block, header logomark, sample chart, or content."""
    im = img.convert("RGB")
    small = np.asarray(im.resize((64, 64)))
    navy = (np.abs(small - [18, 53, 89]).sum(axis=2) < 60).mean()
    pink = ((small[..., 0] > 180) & (small[..., 1] < 90) & (small[..., 2] > 70)).mean()
    if navy > 0.6:
        return "cover" if img.width > 1000 else "letter"
    if pink > 0.15 and abs(img.width - img.height) < 50:
        return "logomark"
    if pink > 0.01 and navy > 0.02 and img.width > img.height:
        return "chart"
    return "content"


def swap_media(docx_bytes, brand_dir, rec, alt):
    horiz = Image.open(os.path.join(brand_dir, "prosperum_logo_horizontal@3x.png"))
    stacked = Image.open(os.path.join(brand_dir, "prosperum_logo_stacked_hires.png"))
    mark = Image.open(os.path.join(brand_dir, "prosperum_logomark_hires.png"))
    src = zipfile.ZipFile(io.BytesIO(docx_bytes))
    out = io.BytesIO()
    roles = {}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            name = item.filename
            if name.startswith("word/media/") and name.lower().endswith((".png", ".jpg", ".jpeg")):
                img = Image.open(io.BytesIO(data))
                role = classify(img)
                roles[name] = role
                fmt = "JPEG" if name.lower().endswith((".jpg", ".jpeg")) else "PNG"
                if role == "cover":
                    data = _png(logo_panel(img.size, stacked, 0.62), fmt)
                elif role == "letter":
                    data = _png(logo_panel(img.size, horiz, 0.92), fmt)
                elif role == "logomark":
                    data = _png(square_mark(img.size, mark))
                elif role == "chart":
                    data = _png(recolour_chart(img, rec["chart"]))
            elif name.startswith("word/") and name.endswith(".xml"):
                x = data.decode("utf-8")
                x = P.recolour_xml(x, rec.get("recolour") or {})
                x = re.sub(r'((?:descr|title)=")[^"]*[Bb]rightday[^"]*(")', r"\g<1>" + alt + r"\g<2>", x)
                data = x.encode("utf-8")
            dst.writestr(item, data)
    return out.getvalue(), roles


def build(practice_key):
    rec = P.load(practice_key)
    if practice_key != "prosperum":
        raise SystemExit("Only prosperum has a text map so far; add one for a new practice.")
    brand_dir = os.path.join(SHARED, "brand", practice_key)
    out_dir = os.path.join(NEWSOATOOL, "practices", practice_key)
    os.makedirs(out_dir, exist_ok=True)
    jobs = (("Master_SOA_Template.docx", "Statement of Advice"), ("ROA_No_Change_Template.docx", "Record of Advice"))
    for fname, label in jobs:
        doc = Document(os.path.join(NEWSOATOOL, fname))
        for p in list(all_paragraphs(doc)):
            full = ptext(p).strip()
            for start, new in PROSPERUM_PARAGRAPHS.items():
                if full.startswith(start):
                    set_text(p, new)
                    full = new
            replace_in(p, PROSPERUM_TEXT)
        for p in list(doc.element.body.iter(qn("w:p"))):
            full = ptext(p).strip()
            for start, note in PROSPERUM_NOTES.items():
                if full.startswith(start):
                    add_note_after(p, note)
        footer_label(doc, f"{rec['short_name']} | {label}")
        buf = io.BytesIO()
        doc.save(buf)
        data, roles = swap_media(buf.getvalue(), brand_dir, rec, f"{rec['short_name']} logo")
        path = os.path.join(out_dir, fname)
        with open(path, "wb") as f:
            f.write(data)
        left = check(path)
        print(f"{path}: images {sorted(set(roles.values()))}; Brightday terms left: {left or 'none'}")
        if left:
            raise SystemExit(1)


def check(path):
    """Brightday-specific words still in any Word part (body, headers, footers, alt text)."""
    z = zipfile.ZipFile(path)
    found = set()
    for n in z.namelist():
        if n.startswith("word/") and n.endswith(".xml"):
            x = z.read(n).decode("utf-8", "ignore")
            text = re.sub(r"<[^>]+>", "", x) + " ".join(re.findall(r'(?:descr|title)="([^"]*)"', x))
            found.update(BRIGHTDAY_TERMS.findall(text))
    return sorted(found)


if __name__ == "__main__":
    build(P.key(sys.argv[1] if len(sys.argv) > 1 else "prosperum"))
