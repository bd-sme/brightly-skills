#!/usr/bin/env python3
"""
Model-specific asset swap for the master SOA template.

The master template (`Master_SOA_Template.docx`) was built from a *Balanced* example
SOA, so two decorative-but-model-specific images are baked in and would otherwise
appear for EVERY client regardless of the recommended model:

  * word/media/image5.png — the "Your Risk Profile vs Recommendation" allocation
    BAR CHART (titled "Balanced").
  * word/media/image4.png — the full-page Pearl fact sheet ("Pearl X (DAA) Balanced").

This module regenerates both for the client's actual (platform, model) and swaps the
image bytes in place — the risk-allocation table + narrative (from
build_risk_allocation) were already model-aware; this fixes the pictures too.

  - The bar chart is generated with matplotlib from the SAME allocation spreadsheet the
    table uses (single source of truth), so chart and table can never disagree.
  - The fact sheet is rendered (page 1) from the current Pearl fact sheet PDF for that
    (platform, model) via PyMuPDF.

Swapping the image *bytes* (not the drawing/XML) keeps the layout and avoids any
document.xml corruption. The two media names are fixed by the bundled template; if the
template is rebuilt and the numbering changes, update CHART_MEDIA / FACTSHEET_MEDIA.
"""
import os
import io
import glob
import zipfile
import shutil

CHART_MEDIA     = "word/media/image5.png"   # the allocation bar chart (landscape)
FACTSHEET_MEDIA = "word/media/image4.png"   # the Pearl fact sheet (portrait, full page)

# Brand colours (match the original Balanced chart / build_risk_allocation navy)
_NAVY = "#1D2951"
_PINK = "#960145"

# ── Factsheet lookup ─────────────────────────────────────────────────────────
# client-facing platform name -> fact sheet family token(s) in the PDF filenames.
# From 14 Dec 2026 the sheets are named with the client-facing names only ("Pearl Lite Balanced - Factsheet",
# "Pearl X Balanced - Factsheet"); the old "Pearl X (SAA)" / "Pearl X (DAA)" tokens are still accepted as a fallback.
def _factsheet_families(platform):
    p = (platform or "").strip().lower()
    if "plus" in p:               return ["Pearl Plus"]
    if "lite" in p or "saa" in p: return ["Pearl Lite", "Pearl X (SAA)"]
    return ["Pearl X", "Pearl X (DAA)"]      # Pearl X / DAA / default


def _factsheet_family(platform):
    return _factsheet_families(platform)[0]


# Standard fact sheet locations (macOS/OpenClaw SharePoint sync + Windows OneDrive).
_DEFAULT_FACTSHEET_DIRS = [
    "/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Admin ( Do Not Touch )/Templates/Pearl Factsheets",
    os.path.expanduser("~/brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Templates/Pearl Factsheets"),
]


def find_factsheet(platform, model, factsheets_dir=None):
    """Return the PDF path of the current fact sheet for (platform, model), or None.

    Matches "<family> <model> - Factsheet" as a substring, which naturally excludes
    'Growth' matching 'High Growth' (the '(DAA) Growth - Factsheet' anchor differs) and
    excludes the ESG variants unless the model itself says ESG. Skips any Archive/ copy
    and prefers the most-recently-modified match when several remain.
    """
    dirs = [factsheets_dir] if factsheets_dir else list(_DEFAULT_FACTSHEET_DIRS)
    model_norm = (model or "").strip()
    if not model_norm:
        return None
    # "] Pearl X Growth - Factsheet" must not match "Pearl X (DAA) Growth" or "Pearl Lite ESG Growth": the needle is
    # anchored on the family token directly after the "[date] " prefix (or at the start of the name).
    for family in _factsheet_families(platform):
        needle = f"{family} {model_norm} - Factsheet".lower()
        for d in dirs:
            if not d or not os.path.isdir(d):
                continue
            matches = []
            for p in glob.glob(os.path.join(d, "*.pdf")):
                base = os.path.basename(p).lower()
                if "archive" in p.lower():
                    continue
                if base.startswith(needle) or f"] {needle}" in base:
                    matches.append(p)
            if matches:
                matches.sort(key=lambda p: os.path.getmtime(p), reverse=True)
                return matches[0]
    return None


def render_factsheet_png(pdf_path, dpi=170):
    """Render page 1 of the fact sheet PDF to PNG bytes (PyMuPDF)."""
    import fitz  # PyMuPDF
    doc = fitz.open(pdf_path)
    try:
        page = doc[0]
        pix = page.get_pixmap(dpi=dpi)
        return pix.tobytes("png")
    finally:
        doc.close()


# ── Allocation bar chart ─────────────────────────────────────────────────────
_CHART_LABELS = {
    "Australian Equities": "AU Equities",
    "International Equities": "Int'l Equities",
}


def generate_allocation_chart_png(platform, model, alloc_xlsx=None):
    """Grouped bar chart (Your Risk Profile vs Recommendation) for the model's
    allocation, read from the same spreadsheet as the {{RiskAllocationTable}}."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import build_risk_allocation as bra

    # House font: Calibri (Carlito is its metric twin where Calibri isn't installed).
    import logging
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = ["Calibri", "Carlito"] + list(plt.rcParams["font.sans-serif"])

    alloc = bra.read_allocation(platform, model, alloc_xlsx)
    cats, yours, recs = [], [], []
    for r in alloc["rows"]:
        if r["kind"] == "asset" and r.get("target") is not None:
            cats.append(_CHART_LABELS.get(r["asset"], r["asset"]))
            yours.append((r["target"] or 0) * 100)
            recs.append((r["rec"] or 0) * 100)

    n = len(cats)
    x = range(n)
    w = 0.38
    fig, ax = plt.subplots(figsize=(7.4, 3.5), dpi=110)
    b1 = ax.bar([i - w / 2 for i in x], yours, w, label="Your Risk Profile", color=_NAVY)
    b2 = ax.bar([i + w / 2 for i in x], recs, w, label="Recommendation", color=_PINK)

    ax.set_title(alloc["header_label"] or (model or ""), fontsize=15, color="#595959", pad=26)
    ax.set_xticks(list(x))
    ax.set_xticklabels(cats, fontsize=9, color="#404040")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.02), ncol=2,
              frameon=False, fontsize=9)
    # data labels above bars
    for bars in (b1, b2):
        for rect in bars:
            h = rect.get_height()
            ax.annotate(f"{h:.2f}%", (rect.get_x() + rect.get_width() / 2, h),
                        ha="center", va="bottom", fontsize=7.5, color="#404040",
                        xytext=(0, 1), textcoords="offset points")
    # strip chart junk (match the original: no y-axis, no gridlines, no top/right spine)
    ax.get_yaxis().set_visible(False)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#BFBFBF")
    ax.set_ylim(0, max(max(yours), max(recs)) * 1.18 if (yours or recs) else 1)
    ax.tick_params(axis="x", length=0)
    fig.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


# ── Swap into the generated SOA ──────────────────────────────────────────────
def _png_is_landscape(data):
    # PNG IHDR: width @ bytes 16-20, height @ 20-24 (big-endian)
    import struct
    w, h = struct.unpack(">II", data[16:24])
    return w >= h


def swap_model_assets(docx_path, platform, model, alloc_xlsx=None, factsheets_dir=None):
    """Replace the template's hardcoded Balanced chart + fact-sheet images with the
    correct model's versions. Returns a dict of what was swapped/skipped. Best-effort:
    a failure on one asset never blocks the other or the SOA."""
    result = {"chart": None, "factsheet": None}

    # Build the replacement PNGs first (so a generation failure leaves the file untouched).
    chart_png = None
    try:
        chart_png = generate_allocation_chart_png(platform, model, alloc_xlsx)
        if not _png_is_landscape(chart_png):
            chart_png = None
            result["chart"] = "skip: generated chart not landscape"
    except Exception as e:
        result["chart"] = f"skip: {e}"

    fs_png = None
    try:
        fs_pdf = find_factsheet(platform, model, factsheets_dir)
        if fs_pdf:
            # The fact sheet lives on OneDrive and may be a cloud-only placeholder:
            # `find_factsheet` sees it in the listing, but PyMuPDF can't read bytes
            # that aren't local. Force it local first so we don't silently fall back
            # to the template's Balanced default.
            hydrated = True
            try:
                from onedrive_hydrate import ensure_hydrated
                hydrated = ensure_hydrated(fs_pdf, min_bytes=1024)
            except Exception:
                hydrated = True  # helper unavailable — attempt the read anyway
            if not hydrated:
                result["factsheet"] = (
                    f"skip: fact sheet is cloud-only (OneDrive sync pending) — "
                    f"{os.path.basename(fs_pdf)}. Pin the Pearl Factsheets folder to "
                    f"'Always keep on this device' (or open the PDF once) and re-run.")
            else:
                fs_png = render_factsheet_png(fs_pdf)
                result["factsheet"] = os.path.basename(fs_pdf)
        else:
            result["factsheet"] = (f"skip: no fact sheet found for "
                                   f"{_factsheet_family(platform)} {model}")
    except Exception as e:
        result["factsheet"] = f"skip: {e}"

    if not chart_png and not fs_png:
        return result

    # Rewrite the docx zip, replacing only the target media entries verbatim otherwise.
    # Stage the rewrite OUTSIDE the OneDrive-synced tree (a multi-MB `.tmp` written and
    # renamed inside the synced folder makes OneDrive upload a file that is being actively
    # written then deleted — a reliable way to wedge the sync engine). We build in the
    # system temp dir, then land it into the client folder with a single atomic replace.
    import tempfile
    fd, staged = tempfile.mkstemp(suffix=".docx", dir=tempfile.gettempdir())
    os.close(fd)
    with zipfile.ZipFile(docx_path, "r") as zin, \
         zipfile.ZipFile(staged, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == CHART_MEDIA and chart_png:
                # only swap if the original was landscape (a bar chart), as expected
                if _png_is_landscape(data):
                    data = chart_png
                    if result["chart"] is None:
                        result["chart"] = "swapped"
                else:
                    result["chart"] = "skip: template chart media not landscape"
            elif item.filename == FACTSHEET_MEDIA and fs_png:
                if not _png_is_landscape(data):   # fact sheet is portrait
                    data = fs_png
                    if isinstance(result["factsheet"], str) and not result["factsheet"].startswith("skip"):
                        pass  # keep the filename we recorded
                else:
                    result["factsheet"] = "skip: template fact-sheet media not portrait"
                    fs_png = None
            zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
            zi.compress_type = item.compress_type
            zi.external_attr = item.external_attr
            zout.writestr(zi, data)
    # Land atomically: copy the finished file into the client folder as a single `.part`
    # write, then os.replace() it over the target (atomic on the same filesystem). The
    # syncing folder never sees a partially-written document.
    part = docx_path + ".part"
    try:
        shutil.copy2(staged, part)
        os.replace(part, docx_path)
    finally:
        for leftover in (staged, part):
            try:
                os.unlink(leftover)
            except OSError:
                pass
    if result["chart"] is None:
        result["chart"] = "media not found"
    return result


if __name__ == "__main__":
    import sys, json
    # smoke test: python model_assets.py "Pearl X" "High Growth"
    plat = sys.argv[1] if len(sys.argv) > 1 else "Pearl X"
    mdl = sys.argv[2] if len(sys.argv) > 2 else "High Growth"
    png = generate_allocation_chart_png(plat, mdl)
    open("/tmp/_alloc_chart.png", "wb").write(png)
    print("chart bytes:", len(png))
    print("factsheet:", find_factsheet(plat, mdl,
          sys.argv[3] if len(sys.argv) > 3 else None))
