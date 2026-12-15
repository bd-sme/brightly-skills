# Brightday skills: house rules

These rules apply to every task in this folder, whether Brightly (Teams) or Claude is running the skills.

## Which practice: Prosperum or Brightday Australia

Brightly paraplans for two practices under Banyan Securities. Before producing any advice document (SOA, ROA, OFA, review), decide the practice from the client's notes (fact find, file notes, KYC note, the request):

- The notes say **Prosperum** (or name the Prosperum advisers **Scott Brouwer** or **David Jennings**): use the Prosperum templates (`"practice": "prosperum"`, plus `newsoatool/prosperum_native/` only where Brightday has no template).
- The notes say **Brightday Australia**, or name **Thomas / Tom Strmecki**: use the Brightday Australia templates (the default).
- **When unsure (neither practice is mentioned, or both are), ask the adviser or paraplanner which practice before producing anything. Never guess.** A document with the wrong practice's details is a compliance error.

`shared/practice.py` `detect(notes)` applies this rule. It returns `prosperum`, `brightday`, or `None` (ask). The trigger words are in `shared/practices.json` (`detect`). An explicit `practice` in the config or inputs always wins.

## Advice documents (SOAs and ROAs) are always Calibri

- Every Statement of Advice and Record of Advice is set entirely in **Calibri**: body text, headings, tables, cover and charts. Don't keep a template's other fonts in an SOA/ROA.
- The skill scripts enforce this when they save an SOA/ROA (`shared/house_font.py`). If you create or edit one yourself, use Calibri: python-docx `run.font.name = "Calibri"`, matplotlib `font.sans-serif = ["Calibri", "Carlito"]`.
- Symbol fonts used only for bullet characters (Symbol, Wingdings, Courier New "o") stay as they are.
- **Everything else keeps its brand fonts** (KYC notes, fee comparisons, fee agreements, the insurance calculator, Pearl pages, dashboards, call sheets). Don't switch those to Calibri.
