# client-docs-summary

Builds one dated Word file per client, stored in the client's Brightly folder, listing every document received, what information was taken from it, and which part of the advice it feeds. It also shows what is still outstanding.

Trigger: "document summary for [name]", "what have we gathered for [name]".

It reads `<client>/Brightly/client-docs/facts.json` (written by `client-docs-reader`) and writes `<client>/Brightly/Client Document Summary - <tag>.docx`, where the tag is e.g. `Part 1 - 2026-11-04`. A tag is never overwritten, so a second part gets its own file.

```
python3 scripts/build_summary.py --client-folder "<client folder>" --tag "Part 1 - 2026-11-04"
```

Tests: `python3 -m pytest tests/test_client_docs_summary.py` (synthetic data only).
