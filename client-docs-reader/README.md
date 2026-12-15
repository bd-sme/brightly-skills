# client-docs-reader

Brightly/Claude skill that reads a holistic client's supporting documents and extracts what the Scope Price Check tool (https://gbxcaillin.github.io/scope/) asks for.

- **Reads:** PDF (text layer; scanned pages flagged and renderable), Word, Excel, CSV.
- **Understands:** payslips, notices of assessment, HELP balance, home loan and offset statements, bank statements, credit cards, rental statements, super and insurance statements. Other document types are extracted as text for the agent.
- **Checks:** requested (per the saved scope PDF) vs received, per partner, minimum counts, 3 months' statements per account, staleness (90 days), duplicates, unreadable files.
- **Budget:** monthly cash-flow summary from statements. Transactions are never written out.
- **Writes** (into `<client>/Brightly/client-docs/`): `facts.json`, `Client Documents Data.xlsx`, `KYC Supporting Documents Note.docx`, `SOA Fact-Find Tables.docx`, `Documents Checklist.docx`.

Trigger: "read client docs for [name]". See `SKILL.md` for the workflow, `references/` for the field guide and the document lists.

Run by hand (any machine with the pip requirements):

```
python3 scripts/read_docs.py --client-folder "<client folder>"
python3 scripts/build_outputs.py --facts "<client folder>/Brightly/client-docs/facts.json"
```

Tests: `python3 -m pytest tests/test_client_docs_reader.py` (synthetic data only; no client documents are stored in this repo).
