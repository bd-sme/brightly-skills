---
name: client-docs-summary
description: >
  Builds a dated "Client Document Summary" Word file for a client and saves it in their Brightly folder: every document received, what information was gathered from it, which part of the advice it is used for, and what is still outstanding. Use after client-docs-reader has read the documents, and again (with a new Part tag) when more documents arrive.

  Trigger on any of: "document summary for [name]", "summarise the documents for [name]", "what have we gathered for [name]", "document register for [name]".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: []
      pip: ["python-docx"]
---

# client-docs-summary

One file that tells a paraplanner, adviser or reviewer: *these are the documents we hold, this is what we took from each, and this is where it is used in the advice.*

It reports; it does not advise. No recommendation, no outcome claim (see `brightday-advice-language-rules`). Figures are "as shown in" the document at its own date.

## Workflow

1. **Find the client folder**: `/Users/<ops-host>/.openclaw/workspace/skills/custom/shared/onedrive_find.py clients "<name>"` (never `find`/`ls`/`cat`).
2. **Make sure the documents have been read.** The summary reads `<client>/Brightly/client-docs/facts.json`. If it is missing, or new documents have arrived since it was written, run `client-docs-reader` first:
   `/Users/<ops-host>/.openclaw/workspace/skills/custom/client-docs-reader/scripts/read_docs.py --client-folder "<client folder>"`
   (and finish its review step: exceptions, merchants to categorise).
3. **Annotate what the reader can't interpret.** Screenshots, valuations, notes, and any information the client gave in an email or call instead of a document: add to `<client>/Brightly/client-docs/annotations.json`:
   `{"<file name>": {"gathered": "what we took from it", "used_for": "advice area"}}`.
   Information the client **told us** (no document) goes in as its own entry with `gathered` starting "Client-stated:", so it is never presented as documented. Entries that match no document are listed in their own section, "Information the client told us (no document)"; an entry that isn't client-stated is shown there too, marked "no matching document found", so a mistyped file name is visible rather than lost.
4. **Choose the tag.** `Part 1 - YYYY-MM-DD` for the first run; `Part 2 - YYYY-MM-DD` when more arrives. Use the real date. The script refuses a tag that already exists, so earlier parts are never overwritten.
5. **Build:**
   ```bash
   /Users/<ops-host>/.openclaw/workspace/skills/custom/client-docs-summary/scripts/build_summary.py --client-folder "<client folder>" --tag "Part 1 - 2026-11-04"
   ```
   Writes `<client>/Brightly/Client Document Summary - <tag>.docx`.
6. **Log it** with `changelog.py append` (skill `client-docs-summary`, the file as an output; one flag per open outstanding item if the run is `partial`).
7. **Reply in Teams**, short: how many documents, what was added since the last part, what is still outstanding. Do not paste figures or account numbers.

## What is in the file

- **Basis:** clients, scoping notes and date, modules in scope, number of documents.
- **Documents received:** per document: type, whose, as-at date, information gathered, what it is used for, and notes (older than 90 days, scanned pages, earlier statement superseded by a later one, manual review).
- **By advice area:** which documents support each of the six modules, and whether the module is in scope.
- **For the adviser: estate planning beyond nominations** (only when Wider estate planning is not in scope): wishes past super nominations and the will found in the KYC file notes, scoping notes or annotations (a trust for the children, succession for their entities), trusts or companies the client controls, and any will, POA or trust document held. Gives the adviser's decision (widen the scope, refer to a solicitor, or record as out of scope) and what to gather if widened. Shared detector: shared/estate_scope.py, vendored in scripts/.
- **Still to come:** the requested-vs-received gaps, with the line that clients may tell us instead of sending a document; then **To ask on the follow-up call (no document needed)**: the scope tool's follow-up items for each module in scope. Add any question the documents raise (e.g. what a regular transfer is for) as a "Client-stated:" annotation once answered.
- **Reliance and limits:** documents are dated snapshots; transactions are summarised, not kept; insurance details are confirmed before use.

## Rules

- Never overwrite an earlier part. A new part gets a new tag.
- Never write a transaction list, a full account number or a TFN into the file (the reader already masks them).
- Client-stated information is labelled as such.
- If `facts.json` shows a critical exception (for example no scope PDF), say so in the Teams reply; the file still builds from what is held.
