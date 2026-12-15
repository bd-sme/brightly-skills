"""Estate planning scope flag (Brightday rule, 2026-11-24).

Estate planning is always scoped in, but only for super beneficiary nominations and the
will (kycnote's ESTATE_SCOPE_LABEL). When a client wants more than that (a trust for the
children, powers of attorney, guardians, succession for their trusts and companies) and
"Wider estate planning" was not scoped, we neither advise on it nor drop it: the adviser
and/or paraplanner is told, with the client's own words, so they can decide whether to
widen the scope, refer to a solicitor, or record it as out of scope, and what to gather.

One detector, used by kycnote (an "Adviser Scope Check" section), newsoatool preflight
(a WARN flag and an orange note in the draft) and client-docs-summary (a section for the
adviser). It reads sentences, not words, so a quote can be shown back to the adviser.

Two levels:
  flag   the client said they want something beyond nominations and the will
  check  their circumstances usually need wider estate work (they hold trusts or
         companies, a blended family, a dependant with special needs); worth asking
"""
import re

# Topics that are a wish beyond nominations and the will whenever they appear.
_WISH = [
    ("trust_wish", "A trust to hold or pass on assets",
     r"\b(set(ting)? up|put(ting)?|establish(ing)?|creat(e|ing)|start(ing)?|want(s|ed)?|would like)\b[^.;]{0,40}"
     r"\b(a|an|the|family|discretionary|testamentary|children'?s)\s+trusts?\b(?!\s+in\s+(him|her|them|us|you)\b)"),
    ("testamentary_trust", "A testamentary trust", r"\btestamentary trusts?\b"),
    ("special_disability_trust", "A special disability trust", r"\bspecial disability trusts?\b"),
    ("split_assets", "How assets are split between family members",
     r"\b(split|divide|divvy|share|distribute)\w*\s+(up\s+)?((your|his|her|their|my|our|the)\s+)?(assets|estate|property|properties|wealth)\b"
     r"[^.;]{0,50}\b(between|among|amongst|equally)\b"),
    ("protect_inheritance", "Protecting an inheritance",
     r"\bprotect\w*\b[^.;]{0,40}\binherit\w*|\binherit\w*\b[^.;]{0,40}\bprotect\w*|\bbloodline\b|\bestate equali[sz]ation\b"),
]
# Topics that only count as a wish when the sentence also says they want or need it.
# Powers of attorney, guardians and executors are deliberately NOT here: the standard
# estate narrative recommends a solicitor for them on nearly every note (tested on 448
# KYC notes, 2026-11-24), so they would flag everyone. Succession is the exception.
_INTENT_TOPICS = [
    ("succession", "Succession for a business, trust or company", r"\bsuccession\b|\bcontrol of the (trust|company)\b"),
]
_INTENT = re.compile(r"\b(want|wants|wanted|would like|keen|plan|plans|planning|thinking|think about|consider|"
                     r"need|needs|interested|asked|looking (at|into)|hope|wish|address|sort out|set up|put in place)\b", re.I)
# Circumstances that usually need wider estate work. An employer's "Pty Ltd" is not one:
# a company only counts when the client owns, directs or is trustee of it.
_CHECK = [
    ("entities", "Holds trusts or companies (succession and control pass outside the will)",
     r"\bATF\b|\bas trustee (for|of)\b|\btrustee of the\b|\bcorporate trustee\b|\b(family|discretionary|unit|property) trust\b"
     r"|\b(own|owns|owned|director|shareholder|co-?owns?|holding company)\b[^.;]{0,60}\bpty\.? ltd\b"
     r"|\bpty\.? ltd\b[^.;]{0,40}\b(owns?|owner|holds?|trustee)\b"),
    ("blended_family", "A blended family", r"\bblended family\b|\bstep-?(children|child|son|daughter)\b|\bprevious (marriage|relationship)\b"),
    ("special_needs", "A dependant with special needs", r"\bspecial needs\b|\bspecialNeedsDependant\b"),
]
# Lines that state the scope itself; never quoted back as a client wish.
_SCOPE_LINE = re.compile(r"(scoped in|not part of this advice|not in scope|out of scope|limited to (super|beneficiar))", re.I)

DECISION = ("Decide: widen the scope to include Wider estate planning (and quote the fee), "
            "refer the client to a solicitor, or record it as out of scope for this advice.")
GATHER = [
    "Current wills, with their dates (and whether anything has changed since)",
    "Trust deeds and company details for each entity, and who controls each one",
    "How each asset is owned (personally, jointly, in a trust or company, in super)",
    "Existing powers of attorney and guardianship appointments",
    "Questions for the client: who should inherit what and when, any beneficiary who needs "
    "protecting, guardians for young children, and who should act as executor",
]


def _sentences(text):
    for line in re.split(r"[\r\n]+", text or ""):
        for s in re.split(r"(?<=[.!?])\s+", line):
            s = s.strip(" -•*\t")
            if len(s) > 3:
                yield s


def detect(texts):
    """Return a list of hits {level, topic, label, quote}, one per (topic, sentence),
    in the order found. `texts` is a string or an iterable of strings."""
    if isinstance(texts, str):
        texts = [texts]
    hits, seen = [], set()

    def add(level, topic, label, s):
        key = (topic, s.lower())
        if key not in seen:
            seen.add(key)
            hits.append({"level": level, "topic": topic, "label": label, "quote": s[:300]})

    for text in texts:
        for s in _sentences(text):
            scope_line = bool(_SCOPE_LINE.search(s))
            for topic, label, rx in _WISH:
                if re.search(rx, s, re.I):
                    add("flag", topic, label, s)
            if not scope_line and _INTENT.search(s):
                for topic, label, rx in _INTENT_TOPICS:
                    if re.search(rx, s, re.I):
                        add("flag", topic, label, s)
            if not scope_line:
                for topic, label, rx in _CHECK:
                    if re.search(rx, s, re.I):
                        add("check", topic, label, s)
    # A sentence already shown as a wish is not repeated as a check.
    wish_quotes = {h["quote"] for h in hits if h["level"] == "flag"}
    return [h for h in hits if h["level"] == "flag" or h["quote"] not in wish_quotes]


def wider_estate_in_scope(modules=None, holistic=None):
    """True when Wider estate planning was scoped. `modules`: scope module names
    (client-docs facts / Scope Price Check); `holistic`: newsoatool read_kyc_note()'s
    holistic dict or kycnote content's holistic.modules."""
    for m in modules or []:
        if "wider estate" in str(m).lower():
            return True
    w = (holistic or {}).get("wider_estate")
    if isinstance(w, dict):
        sc = str(w.get("scope") or "in").lower()
        return not any(p in sc for p in ("out", "not in scope", "not discussed", "declined", "not activated"))
    return False


def summary_line(hits):
    """One line for logs and preflight: what was found, wishes first."""
    flags = sorted({h["label"] for h in hits if h["level"] == "flag"})
    checks = sorted({h["label"] for h in hits if h["level"] == "check"})
    parts = []
    if flags:
        parts.append("client wants: " + "; ".join(flags))
    if checks:
        parts.append("worth checking: " + "; ".join(checks))
    return ("Estate planning beyond super nominations and the will (" + " | ".join(parts) + "). "
            "Wider estate planning is not in scope. " + DECISION)
