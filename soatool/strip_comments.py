#!/usr/bin/env python3
"""
Remove ALL Word review comments from a .docx (given as bytes) and return clean bytes.

Why this lives in soatool: finished SOAs are now routinely run through ChatGPT by the
compliance team and by prospective clients. Word comments are stored in
word/comments.xml INSIDE the docx, so an LLM reading the file also reads internal notes
like "Check with Nathan" / "Does this apply to the client?" / "personalise to client".
Those are (a) internal process leakage and (b) read as an unfinished document. The tasks
those comments represent are handled by the skill (conditionals, generated tables,
red adviser prompts), so the comments themselves are removed from every output.

Removes:
  - the comment parts (comments.xml, commentsExtended.xml, commentsIds.xml, people.xml,
    threadedComments*.xml)
  - the in-body anchors: <w:commentRangeStart>, <w:commentRangeEnd>, and the runs that
    carry <w:commentReference> (in document.xml and every header/footer part)
  - the matching [Content_Types].xml overrides and .rels relationships
"""
import io, re, zipfile
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
RE = "{http://schemas.openxmlformats.org/package/2006/relationships}"

COMMENT_PARTS = {
    "word/comments.xml", "word/commentsExtended.xml", "word/commentsIds.xml",
    "word/people.xml", "word/threadedComments.xml",
}
_BODY_RE = re.compile(r"^word/(document\.xml|(header|footer)\d+\.xml)$")

def _clean_body_xml(xml_bytes):
    root = etree.fromstring(xml_bytes)
    # commentRangeStart / commentRangeEnd — empty anchor elements
    for tag in ("commentRangeStart", "commentRangeEnd"):
        for el in list(root.iter(f"{W}{tag}")):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    # runs (<w:r>) that carry a <w:commentReference>
    for ref in list(root.iter(f"{W}commentReference")):
        run = ref.getparent()               # the <w:r>
        if run is not None and run.getparent() is not None:
            run.getparent().remove(run)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

def _clean_content_types(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for ov in list(root.findall(f"{CT}Override")):
        pn = (ov.get("PartName") or "").lstrip("/")
        if pn in COMMENT_PARTS:
            root.remove(ov)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

def _clean_rels(xml_bytes):
    root = etree.fromstring(xml_bytes)
    for rel in list(root.findall(f"{RE}Relationship")):
        tgt  = (rel.get("Target") or "").split("/")[-1]
        typ  = rel.get("Type") or ""
        if tgt in {p.split("/")[-1] for p in COMMENT_PARTS} or typ.endswith(
                ("/comments", "/commentsExtended", "/commentsIds", "/people", "/threadedComment")):
            root.remove(rel)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

def strip_comments(docx_bytes):
    """Return a new .docx (bytes) with all Word comments removed. Idempotent / safe on
    documents that have no comments."""
    zin = zipfile.ZipFile(io.BytesIO(docx_bytes))
    items = {n: zin.read(n) for n in zin.namelist()}

    for name in list(items):
        if _BODY_RE.match(name):
            items[name] = _clean_body_xml(items[name])
    for part in list(items):
        if part in COMMENT_PARTS or part.startswith("word/threadedComments"):
            del items[part]
    if "[Content_Types].xml" in items:
        items["[Content_Types].xml"] = _clean_content_types(items["[Content_Types].xml"])
    for name in list(items):
        if name.endswith(".rels"):
            items[name] = _clean_rels(items[name])

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)
    return out.getvalue()

def count_comments(docx_bytes):
    z = zipfile.ZipFile(io.BytesIO(docx_bytes))
    if "word/comments.xml" not in z.namelist():
        return 0
    root = etree.fromstring(z.read("word/comments.xml"))
    return len(root.findall(f"{W}comment"))

if __name__ == "__main__":
    import sys
    for path in sys.argv[1:]:
        b = open(path, "rb").read()
        before = count_comments(b)
        clean = strip_comments(b)
        after = count_comments(clean)
        outp = path.replace(".docx", "_nocomments.docx")
        open(outp, "wb").write(clean)
        print(f"{path}: {before} -> {after} comments  =>  {outp}")
