---
name: client-docs-reader
description: >
  Reads a holistic client's supporting documents (bank and credit card statements, loan and offset statements, payslips, notices of assessment, HELP balance, rental statements, super and insurance statements; PDF, Word, Excel) and extracts the data the Scope Price Check tool asks for. Checks what was requested against what arrived, builds a cash-flow summary from the statements, and writes structured data (JSON + Excel), a KYC-note-ready summary, SOA fact-find tables and a requested-vs-received checklist into the client's Brightly folder.

  Trigger on any of: "read client docs for [name]", "read the documents for [name]", "check the supporting docs for [name]", "what's missing for [name]", "docs check [name]", "extract the statements for [name]".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: []
      pip: ["python-docx", "openpyxl", "pdfplumber", "pypdf", "pymupdf"]
---

# client-docs-reader

Holistic clients send supporting documents (mortgage, bank, tax, super, insurance). This skill reads them once, pulls out the figures the scope tool asked for, and hands clean, sourced data to the KYC note and SOA steps.

Scope tool (reference only, nothing is fetched): https://gbxcaillin.github.io/scope/ . The document lists it prints are mirrored in `references/doc_requirements.json`. If the tool's lists change, update that file (keep the earlier wording as an `alias` so older scope PDFs still match).

**Keep the document burden low (2026-11-20).** Ask for a document only when a figure drives the recommendation and the client can't reasonably tell us; everything else is a question on the follow-up call, recorded as client-stated. The lists are deliberately short: no payslips or notice of assessment by default (only for Tax planning, or if the licensee's file standard asks for income evidence); cash flow needs 3 months of the **main everyday account** only, and other accounts and cards are covered by questions; one statement or app screenshot per loan or platform. Don't add requests the scope list doesn't make. When a statement shows money going to accounts we don't hold, ask what they are for; don't ask for their statements.

## What this skill is and is not

- It **reports what the documents say**, with the source file on every figure. It never invents a value: anything not found is "Not found" and goes on the exceptions list.
- It makes **no recommendation and no outcome claim**. Outputs follow `brightday-advice-language-rules`: describe, do not advise. A cash-flow "surplus" or "deficit" is a description of the statements provided, not a conclusion about the client.
- It does not edit the client's documents, fact finder or CRM.
- Bank and card **transactions are never written to disk or into any output.** Only category totals, monthly averages, a short list of large items and merchant groups to categorise are kept. Account and card numbers are masked to the last 4 digits; TFNs are masked. Person-to-person payment names are dropped.

## Pipeline position

Scope Price Check PDF (meeting 1) -> client sends documents -> **client-docs-reader** -> `kycnote` and the SOA tools read its outputs. The KYC and SOA steps should prefer these outputs over re-reading raw statements.

## Where things are

Scripts: `/Users/<ops-host>/.openclaw/workspace/skills/custom/client-docs-reader/scripts/`

Client folder: find it with `onedrive_find.py clients "<name>"` (never `find`/`ls`/`cat`; see `kycnote/SKILL.md` Step 0 for why). New holistic clients sit under **New Business Clients**. Layout seen in practice:

```
<Client>/Scope/Scoping notes - <names> - <date>.pdf      <- the saved Scope Price Check page
<Client>/Supporting Doc/...                              <- statements, payslips, NOAs (any depth)
<Client>/<Partner>/Fact Finder|Statement|...             <- per-partner folders
<Client>/Brightly/client-docs/                           <- OUTPUT goes here
```

Folder structure is inconsistent, so discovery is recursive and classifies by **document content**, not folder or file name.

## Workflow

### 1. Locate the client and read the scope

```bash
/Users/<ops-host>/.openclaw/workspace/skills/custom/shared/onedrive_find.py clients "<name>"
/Users/<ops-host>/.openclaw/workspace/skills/custom/client-docs-reader/scripts/read_scope.py --client-folder "<client folder>"
```

If there is no scope PDF, **stop and tell the paraplanner** (Teams): "I can't find the saved Scope Price Check PDF in the Scope folder. Save the page as PDF there and I'll run again." The requested-vs-received check can't run without it. You may still read the documents (step 2 without scope) if they ask.

### 2. Read the documents

```bash
.../scripts/read_docs.py --client-folder "<client folder>" [--overrides "<client folder>/Brightly/client-docs/category_overrides.json"]
```

Writes `facts.json` into `<client>/Brightly/client-docs/` and extracted text for non-transactional documents into a temp `work_dir` (printed in the summary; outside the client folder on purpose). Prints counts of document types, exceptions by severity and checklist status.

What it does: extract text (PDF/Word/Excel/CSV) -> classify each document by content -> parse the types it knows (payslip, notice of assessment, HELP, home loan, offset/bank statement incl. the CommBank Transaction Summary, credit card, rental statement, super statement, insurance statement) -> work out whose each is -> check requested vs received -> build the budget -> list exceptions.

### 3. Review (this is the step that matters)

The parsers are deterministic and conservative. You finish the job:

1. **Read `facts.json` exceptions** (critical, then material). For each, decide: resolved by another document, needs the client, or a parser limit.
2. **Read the extracted text** (in `work_dir`) for any document typed `other`, any with `no_text_layer_pages` (scanned: re-run with `--render-scans` and read the page images), and for **insurance and super statements**, whose `cover_candidates` / `candidates` are labelled lines, not final values. Confirm each cover amount, premium, waiting period, benefit period and beneficiary against the text before it goes in any output. Do not copy a candidate line you haven't checked.
3. **Cross-check the meeting notes** (`meeting_notes` in facts.json) against the documents and note differences, without judging them: stated debts vs loan balances; stated incomes vs payslips and NOAs; "money left over each month?" vs the statements' picture; "large costs in 1-3 years"; advisers named.
4. **Categorise the budget.** `budget.uncategorised_merchants` lists merchant groups the rules couldn't place, with totals. Write `category_overrides.json` (`{"<merchant_key>": "<category>"}`, using the existing category names, e.g. "Dining, coffee & takeaway", "Internal transfer") in `<client>/Brightly/client-docs/`, then re-run step 2. Keys starting `in:` are deposits (leave unclassified deposits as they are unless the documents identify them).
5. **Write `review.json`** if any exceptions are resolved: `{"resolved": [{"match": "<text in the exception>", "resolution": "<what was decided>"}], "notes": ["<free text for the note>"]}`. Resolved exceptions stay visible as resolved; nothing is silently dropped.

### 4. Build the outputs

```bash
.../scripts/build_outputs.py --facts "<client>/Brightly/client-docs/facts.json" [--review "<client>/Brightly/client-docs/review.json"] --tag "Part 1 - YYYY-MM-DD"
```

`--tag` adds the part and date to every file name (and keeps a tagged copy of `facts.json`), so a later part never overwrites an earlier one. Use the real date; use `Part 2` when more documents arrive. Then run `client-docs-summary` for the one-file register of what was received and what it is used for.

Writes beside `facts.json`:

| File | For |
|---|---|
| `facts.json` | Structured data (every figure with its source file; the machine-readable output) |
| `Client Documents Data.xlsx` | Same data for people: Documents, Income & tax, Loans & debts, Accounts & super, Insurance, Investment property, Budget, Budget accounts, Large items, To categorise, Checklist, Exceptions |
| `KYC Supporting Documents Note.docx` | Plain-English block the KYC note step can drop in |
| `SOA Fact-Find Tables.docx` | Income, Liabilities, Assets, Living expenses, Insurance in force, each row with its source document |
| `Documents Checklist.docx` | Requested vs received per scope module, plus the exceptions list |

### 5. Log and reply

Append one entry to the client's changelog, as other skills do (see `shared/changelog.py` header for the schema):

```bash
.../scripts/changelog.py append --client-folder "<client folder>" --entry /tmp/entry.json
```

`skill: "client-docs-reader"`, the trigger text, `status` (`completed`, or `partial` if critical exceptions remain), `outputs` (the files above), and one `flags[]` item per **open** critical/material exception (resolved ones carry `resolution` + `resolved_by`). Unresolved is the default; never drop a flag.

Then reply in Teams in plain language, short:

1. What was read: "Read 27 documents for Pat & Sam Example (scope: super & insurance, cash flow, mortgage & debt, investment property, tax, education)."
2. **What's missing or stale**, grouped by module, as a short list the paraplanner can send the client (e.g. "Investment property loan statement", "Sam: notice of assessment" when Tax planning is in scope). Keep it to the scope list's documents; anything else goes in the questions below.
3. **Questions for the follow-up call**: the scope tool's follow-up items for the modules in scope, plus anything the documents raise (what a regular transfer is for, a loan repayment, a balance). Rough figures are fine.
4. The **top things to confirm** (arrears, returned direct debits, payslip split deposits, scope-vs-statement debt differences).
5. Where the files are. Do not paste transactions or full account numbers into Teams.

## Rules the numbers follow

- **Source on every figure.** Each fact keeps its file name; the document's own period or "as at" date is shown, because loan and card balances are dated snapshots.
- **No netting across documents.** Do not net off existing cover, offset balances or card balances to create a "net" figure unless a paraplanner asks. Show what each document says.
- **Cash flow method.** Monthly average per account over that account's own statement window, then summed. Own-account transfers and card repayments are excluded; card purchases are counted once, on the card. If a payslip pays into an account with no statement, the budget under-counts income: say so (the skill raises this exception automatically).
- **Stale** means the latest document of a kind (per account/card/person) ends more than 90 days before today.
- **Statement coverage** for cash flow is 3 months per account, continuous. Gaps inside a provided range are flagged.
- **Sole traders** have no payslips: the checklist says to ask for a BAS or accountant income summary instead.
- **Garbled or scanned PDFs** (doubled glyphs, image-only pages) are flagged, never guessed. Read the page image.
- **Web prints** of card or loan accounts (e.g. ANZ internet banking printed to PDF) are not issued statements: balances are "as printed".
- **CommBank "Transaction Summary"** (the NetBank letter listing transactions for a date range) is read by its own parser: signed amounts, running balance checked line by line (either date order), period from the "transactions from dd/mm/yy-dd/mm/yy" line. CommBank labels a transfer to *any* CBA account "Transfer to CBA A/c", so the categoriser may call a payment to someone else (child support, a family member) an internal transfer: check the "Internal transfer" total and override it.
- **Repeated identical transactions.** Overlapping statements are not double counted, but genuine repeats in one statement (two equal purchases on the same day) are kept: each identical transaction counts as many times as it appears in any one statement.

## Edge cases and limits

- Password-protected PDF: listed as an exception; ask the client for an unlocked copy.
- Images (screenshots): not read automatically; view them and note anything relevant in `review.json`.
- Legacy `.doc` / `.xls`: save as `.docx` / `.xlsx`.
- Document types with no dedicated parser (valuations, depreciation schedules, school fee schedules, bond statements, holdings statements, wills): the text is extracted for you to read; extract the figures by hand into `review.json` notes.
- Statement layouts the parsers haven't seen: the run does not fail; the document falls to `candidates` (labelled lines) and an exception tells you to read the text.
- Re-running overwrites `facts.json` and the outputs. `category_overrides.json` and `review.json` are yours and are kept.

## References

- `references/doc_requirements.json` : the scope tool's document lists, mapped to document types and rules (per-partner, minimum counts, months of statements).
- `references/field-guide.md` : each extracted field, which document it comes from, and which output uses it.
