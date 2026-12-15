"""
Advice-document font: every SOA and ROA that Brightly or Claude produces is set
entirely in Calibri (Brightday decision, 2026-10-19). Other outputs (KYC note,
fee comparison, calculator, Pearl pages, dashboards, call sheets) keep their
own brand fonts -- don't call this on them.

Templates and inserted wording carry a mix of fonts (Arial in the SOA/ROA tables,
Aptos in the fee agreement and scenario library, Lucida Sans, Segoe UI), and a
theme font silently overrides an explicit run font. So rather than chase each
run as it is written, outputs are normalised in one pass just before they are
saved: every font name in the package becomes Calibri, theme references are
dropped so they can't override it, and the theme fonts themselves are set to
Calibri.

Bullet/symbol glyph fonts (Symbol, Wingdings, Courier New "o" bullets, ...) are
left alone -- switching them to Calibri turns bullets into stray letters.

Usage:
    from house_font import calibri_bytes, calibri_file
    data = calibri_bytes(data, "x.docx")     # bytes in, bytes out (by extension)
    calibri_file(path)                       # rewrite a saved .docx/.xlsx in place
"""
import io
import os
import re
import zipfile

HOUSE_FONT = "Calibri"

# Glyph fonts used for bullets and symbols -- never replaced.
GLYPH_FONTS = {
    "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings",
    "courier new", "noto sans symbols", "noto sans symbols2", "segoe ui symbol",
    "marlett", "mt extra",
}

# Word: font attributes on w:rFonts, and the theme attributes that override them.
_W_FONT_ATTR = re.compile(r'(w:(?:ascii|hAnsi|cs|eastAsia)=")([^"]*)(")')
_W_THEME_ATTR = re.compile(r'\s+w:(?:asciiTheme|hAnsiTheme|cstheme|eastAsiaTheme)="[^"]*"')
# Word font table / fonts declared by name (w:font w:name="...").
_W_FONT_NAME = re.compile(r'(<w:font\s+w:name=")([^"]*)(")')
# DrawingML (themes, charts, text boxes): latin/ea/cs typefaces.
_A_TYPEFACE = re.compile(r'(<a:(?:latin|ea|cs)\s+typeface=")([^"]*)(")')
# Excel styles.xml / chart / drawing fonts: <name val="..."/> and <rFont val="..."/>.
_X_FONT_NAME = re.compile(r'(<(?:name|rFont)\s+val=")([^"]*)(")')


def _swap(m):
    name = m.group(2)
    if not name or name.lower() in GLYPH_FONTS or name.startswith("+"):
        # "+mn-lt"/"+mj-lt" are theme placeholders; the theme itself is set to Calibri.
        return m.group(0)
    return m.group(1) + HOUSE_FONT + m.group(3)


def _docx_part(name, xml):
    if name.startswith("word/theme/") or name.startswith("word/charts/") or "drawing" in name:
        return _A_TYPEFACE.sub(_swap, xml)
    if name == "word/fontTable.xml":
        return xml  # the declared font list; harmless and needed by any glyph fonts still in use
    xml = _W_THEME_ATTR.sub("", xml)
    xml = _W_FONT_ATTR.sub(_swap, xml)
    return _A_TYPEFACE.sub(_swap, xml)


def _xlsx_part(name, xml):
    if name.startswith("xl/theme/"):
        return _A_TYPEFACE.sub(_swap, xml)
    if name == "xl/styles.xml" or name.startswith("xl/sharedStrings") or name.startswith("xl/worksheets/") \
            or name.startswith("xl/charts/") or name.startswith("xl/drawings/") or name.startswith("xl/comments"):
        xml = _X_FONT_NAME.sub(_swap, xml)
        return _A_TYPEFACE.sub(_swap, xml)
    return xml


def calibri_bytes(data, filename):
    """Return `data` (a .docx/.docm/.dotx/.xlsx/.xlsm package) with every font set to
    Calibri. Any other extension, or anything that isn't a readable zip, is returned
    unchanged -- this must never be the reason an output fails to save."""
    ext = os.path.splitext(str(filename))[1].lower()
    if ext in (".docx", ".docm", ".dotx"):
        fix = _docx_part
    elif ext in (".xlsx", ".xlsm"):
        fix = _xlsx_part
    else:
        return data
    try:
        src = zipfile.ZipFile(io.BytesIO(data))
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
            for info in src.infolist():
                raw = src.read(info.filename)
                if info.filename.endswith((".xml", ".rels")) and not info.filename.endswith(".rels"):
                    try:
                        raw = fix(info.filename, raw.decode("utf-8")).encode("utf-8")
                    except UnicodeDecodeError:
                        pass
                dst.writestr(info, raw, compress_type=info.compress_type)
        return out.getvalue()
    except Exception:
        return data


def calibri_file(path):
    """Rewrite a saved .docx/.xlsx in place with every font set to Calibri (atomic replace)."""
    ext = os.path.splitext(str(path))[1].lower()
    if ext not in (".docx", ".docm", ".dotx", ".xlsx", ".xlsm") or not os.path.isfile(path):
        return
    with open(path, "rb") as f:
        data = f.read()
    new = calibri_bytes(data, path)
    if new is data or new == data:
        return
    part = str(path) + ".font.part"
    with open(part, "wb") as f:
        f.write(new)
    os.replace(part, path)
