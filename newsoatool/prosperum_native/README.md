# Prosperum native templates: gap fillers

## Brightday Australia comes first

Brightday Australia's skills and templates are the standard for every client, including Prosperum clients served through `"practice": "prosperum"`. The documents here **do not replace or override them**. They only fill gaps: Prosperum documents for which Brightday Australia has no template.

- **The rule is enforced in code.** `precedence.json` names, for each document, the `shared/practices.json` → `prosperum` key that would hold a Brightday template. If that key is set, `fill.py` refuses to produce the native document and names the Brightday tool to use instead. Registering a Brightday template therefore retires the gap filler automatically.
- **Brightday is unaffected.** This module changes no Brightday template, skill, default or wording, and nothing in Brightday Australia calls it.

| Document | `document` | Brightday Australia equivalent | Role |
|---|---|---|---|
| ROA – No Change | `roa_no_change` | `newsoatool/roa_fill.py` with `"practice": "prosperum"` | **Reference only.** Brightday's ROA is used; `fill.py` refuses this one. It is kept as the single source of the wording `roa_switch` shares. |
| ROA – Investment Switch | `roa_switch` | none | Gap filler |
| OFA renewal and consent to deduct | `ofa` | none. newsoatool's bundled OFA is the **new-business** agreement made with an SOA, and is switched off for Prosperum. | Gap filler for the **annual renewal** |
| Annual Review – Pre-meeting | `review_pre` | none | Gap filler |
| Annual Review – Post-meeting | `review_post` | none | Gap filler |
| Annual Review – adviser agenda (adviser only, never sent to the client) | `review_agenda` | none | Gap filler |

## Which practice?

Use these documents only for Prosperum clients. The house rule in `CLAUDE.md`, applied by `shared/practice.py` `detect(notes)`, decides:
- the notes say Prosperum (or Scott Brouwer / David Jennings): Prosperum;
- the notes say Brightday Australia or Thomas / Tom Strmecki: Brightday Australia;
- unsure: ask.

## Where the documents come from

They are built from Prosperum's own 2026 documents:
- ROAs: 22 No Change ROAs from 2026 (both advisers), and 9 "Sales and Purchases" ROAs from 2025–26.
- OFA: 14 letters from 2026. The one master here retires "Fee_Consent_Template".
- Reviews: 8 pre-meeting and 4 post-meeting reviews from 2026. The "Topics for Discussion (Adviser Use Only)" table is moved out of the client document into `review_agenda`.

The analysis behind each document (fixed wording, fields, conditional sections, and the defects found in the live 2026 documents) is in `Prosperum Template Specs/` in the Prosperum Book Review folder: `roa_spec.md`, `review_spec.md` and `ofa_feeconsent_spec.md`.

## Use (Brightly or a paraplanner)

```bash
python3 newsoatool/prosperum_native/fill.py inputs.json output.docx
```

Only for a gap-filler document (see the table above). Copy the matching `examples/<document>.json` and replace the fictional Sampleton household with the client's data.

- **Practice and adviser details** (ARN, email, sign-off, Authorised Representative wording, director statement) come from `shared/practices.json` → `prosperum`. Never type them into the inputs.
- **Numbers come from one holdings list.** The valuation, asset allocation and management-cost tables are all computed from `portfolio` / `proposed_portfolio`, so they always agree and every subtotal adds up.
- **Asset allocation commentary follows a rule.** If the defensive/growth variance is within `allocation.threshold` (default 10 points, still to be confirmed by Prosperum), the commentary says "broadly in line". Otherwise it states the variance and needs a client-specific reason in `allocation.reasons`. An entity without its own risk profile is assessed against the household profile, and the document says so.
- **Switch ROA wording is chosen from the numbers.** The reason, consequence and alternative banks are switched on by `calc_switch.derive`. For example, cash moved into a term deposit is still cash, so the ROA doesn't say "reduced your overweight cash". Buying an ETF with cash increases costs, and the ROA says so.
- **OFA dates are computed** from the anniversary day: the renewal deadline is the anniversary + 150 days, then the next anniversary and its deadline. The letter can't be dated after the renewal deadline.
- **Missing inputs stay visible** as `{{Code}}` and are listed by the fill script.
- **Wrong inputs stop with `BLOCKED`** and no file is written. Examples:
  - totals that don't add up;
  - a 0% risk profile;
  - purchases that aren't funded;
  - a capital gain larger than the sale proceeds;
  - an unset switch;
  - leftover `[If …]`, `$Err` or `(DO NOT USE)` text.

## Change the wording

1. Edit `wording/<document>.json`. The block types are described in the docstring of `build.py`. Shared sections, such as the ROA cover letter and disclosures, are defined once as `group` blocks in `roa_no_change.json` and reused with `use`. Edit them there.
2. Rebuild: `python3 newsoatool/prosperum_native/build.py <document>`.
3. Run `python3 tests/test_prosperum_native.py`. It fails if a template is out of date with its wording file.

## Status

The wording is Prosperum's 2026 wording with the spec's fixes applied, and it **still needs approval from Prosperum and Banyan before client use**. The open items are listed under `_open_items` in `shared/practices.json`:
- which ABN is correct;
- the practice address;
- David Jennings' ARN and post-nominals;
- the Authorised Representative wording.

The variance threshold also needs confirming, as do the OFA's legal references and fee-recipient wording.
