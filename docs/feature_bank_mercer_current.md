# Mercer Super Trust — current features-bank entry (2026-09-01)

Requested dump for the replacement-values decision. Full content of
`client-fee-comparison/data/platform_features.json`'s `platforms.mercer_super_trust`
entry, verbatim:

| Field | Value |
|---|---|
| `name` | Mercer Super Trust |
| `type` | super |
| `as_at` | 2026 (ProductRex via SOA) |
| `source` | ProductRex Platform Features (Brightday finalised SOA — Mercer Super Trust) |
| `verified` | `false` |
| `last_checked` | 2026-07-28 |

### `features`

| Taxonomy row | Banked value |
|---|---|
| Type Of Fund | Retail |
| Fund Structure | Mastertrust |
| Accepts non-concessional contributions | Yes |
| Accepts concessional contributions | Yes |
| Spousal splitting is available | Yes |
| Account-based pension is available | Yes |
| TTR pension is available | Yes |
| Transfer to pension with nil buy/sell spread costs | No |
| Types of death benefit nominations available | Non-Binding Death Benefit Nomination; Non-Lapsing Binding Death Benefit Nomination; Binding Death Benefit Nomination |
| Frequency of investment switches allowable | No limit |
| Types of investments available | Internal investment options; Australian equities; Managed funds; Cash Account; Term deposits |
| Family fee aggregation is available | No |
| Adviser service fees can be deducted from account balance | Yes |

13 of the taxonomy's rows are populated (Basic Features + a few Client Management
rows); the rest of the taxonomy (deeper Client Management, all of Adviser Tools,
Cashflow Management, Investments beyond the one row above) has no banked value for
this platform and would read "Not stated — confirm against PDS" per row if requested.

## What name/alias the lookup matched on: **none**

This is very likely the actual root cause of the Lange draft showing template
defaults rather than this banked data. Traced the exact resolution path
`_run_generate()` uses (`newsoatool/soatool.py`'s "Reuse the current fund's
already-resolved product key" convention, `client-fee-comparison/scripts/
calc_fees.py::find_product_key()`):

```
>>> import calc_fees
>>> products = calc_fees.load_products()
>>> calc_fees.find_product_key("Mercer Super Trust", products)
None
```

**"Mercer Super Trust" has no entry at all in `client-fee-comparison/data/
platform_fees.json`'s `products` dict** — not a fuzzy-match miss, an absent key.
`find_product_key()` can't match a name against a product that was never banked on
the fee side, regardless of spelling/alias quality.

The two banks are keyed identically by design (`platform_features.json`'s doc
comment: "Feature sets are keyed by the same product keys as `platform_fees.json`"),
and the intended pipeline reuses ONE resolution for both — `newsoatool/soatool.py`'s
`resolved_current_product` is populated only when the **fee-side** lookup
(`resolve_current_product()` → `find_product_key()`) succeeds; the standalone
fee-comparison / features-comparison step (Step 5.5) then reuses that exact key for
the features lookup too, specifically so both are one resolution, not two independent
guesses.

Since Mercer has no fee-side entry, `resolved_current_product` is always `None` for
it, so the automatic "both sides banked → populates automatically" path
(`features_layout.py::build_features_model()`) never even attempts
`mercer_super_trust` as a key — it falls through to whatever the fee-comparison
scenario's `product` field was set to instead. If that field was left as a generic
default, or the paraplanner typed a placeholder/guessed key while building the
scenario JSON by hand (since auto-resolution silently failed), that would produce
exactly the symptom described — generic "Industry" / "Mastertrust"-style values
instead of Mercer's own (admittedly still unverified — `"verified": false`) banked
data.

**Two separate problems, not one:**
1. Mercer Super Trust has no `platform_fees.json` entry, so it can never be
   auto-resolved from a Fact Finder fund name — a real production gap. (Whether this
   should be fixed by adding Mercer's fee schedule to `platform_fees.json`, or by
   some other resolution path, is a decision for whoever owns that data — not made
   here.)
2. Separately, the *features* entry itself is unverified (`"verified": false`) and
   its `source` doesn't cite a URL or a specific PDS edition/date — just "ProductRex
   Platform Features (Brightday finalised SOA — Mercer Super Trust)", i.e. harvested
   from a past SOA rather than sourced directly from Mercer's own PDS/product guide.

## Update (2026-09-01) — reconciled against the PDS + How Your Super Works booklet

Both problems above are now resolved:

1. **Features bank reconciled** against the current Mercer SmartSuper PDS, How Your
   Super Works booklet (1 July 2026), and mercersuper.com.au — see the diff below.
   `verified` is now `true`, `as_at` is `1 July 2026`, `source` cites both documents
   plus the website, and `member_direct: true` is now set (Adviser Tools rows render
   "Not applicable (member-direct fund)" automatically — Mercer has no adviser-tools
   layer, the member deals with the platform directly).
2. **Feature-lookup decoupled from the fee bank.** `features_layout.py` now resolves
   a features-bank key by matching the fund's own name/label directly against
   `platform_features.json` (`find_features_key`) — the fee-side `product` key is a
   secondary fallback only, reused when it happens to also be a features-bank key.
   A fund banked in one file and not the other now populates correctly regardless
   of which one is missing. Test coverage:
   `tests/test_workstream4c_feature_bank.py::test_features_resolve_independently_of_fee_bank`.
3. **`platform_fees.json` now has a Mercer entry** (`mercer_smartsuper`) sourced from
   the same PDS — see below. `find_product_key("Mercer Super Trust", ...)` now
   resolves to it too (its display name is prefixed with "Mercer Super Trust"), so
   the fee-side auto-derive path stops silently failing for Mercer as well —
   belt-and-braces alongside the features-side decoupling in (2).

### Every previously-banked row — addressed

All 13 rows that were banked before this update are covered by the values you sent;
none were left unaddressed. (Two of your values map to a single change each; the
rest are 1:1.)

| Taxonomy row | Old value | New value | Changed? |
|---|---|---|---|
| Type Of Fund | Retail | Retail | No |
| Fund Structure | Mastertrust | Master trust, CSD employer plan; pooled unit-priced options | **Yes** (more detail — trustee MSAL, CSD employer plan, pooled unit pricing) |
| Accepts non-concessional contributions | Yes | Yes | No |
| Accepts concessional contributions | Yes | Yes | No |
| Spousal splitting is available | Yes | Yes (up to 85% prior-year concessional) | **Yes** (cap added) |
| Account-based pension is available | Yes | Yes, via separate Mercer SmartRetirement Income account | **Yes** (mechanism added) |
| TTR pension is available | Yes | Yes, via separate Mercer SmartRetirement Income account | **Yes** (mechanism added) |
| Transfer to pension with nil buy/sell spread costs | **No** | **Yes (no buy/sell spreads)** | **YES — value reversed.** The old banked value said No; the PDS says Yes. This was wrong in the bank and is the most consequential correction here — flag any prior client document that cited the old "No" for review. |
| Types of death benefit nominations available | Non-Binding; Non-Lapsing Binding; Binding | Non-binding; Non-lapsing binding (paper form, certified ID); Binding (lapsing, 3-year) — confirm against current CSD form | **Yes** — 2026-09-01 update: restored. The CSD Nominate Beneficiaries form covers both binding types (lapsing 3-year and non-lapsing); the booklet only details the non-lapsing one, so the lapsing row is marked "confirm against current CSD form" rather than cited with the same confidence as the rest of the row. |
| Frequency of investment switches allowable | No limit | Unlimited, nil fee, online | **Yes** (nil-fee + channel detail added) |
| Types of investments available | Internal investment options; Australian equities; Managed funds; Cash Account; Term deposits | Ready-made diversified (incl. SmartPath MySuper); Select-your-own sector/passive/sustainable; Mercer Direct (ASX shares, ETFs, term deposits) | **Yes** — restructured to the PDS's actual menu categories |
| Family fee aggregation is available | No | No | No |
| Adviser service fees can be deducted from account balance | Yes | Yes, written consent, adviser registered with Mercer, trustee limits | **Yes** (conditions added) |

### New rows added (not previously banked)

| Taxonomy row | Value |
|---|---|
| Transfer to pension without time out of market | Not stated (separate pension product) |
| Transfer unrealised capital gains from super to pension | Not applicable (pooled options) |
| App available on | Apple App Store, Google Play |
| Login methods | MFA (multi-factor authentication) |

### Supplied but not banked (no taxonomy row exists for it)

- **Helpline 1800 682 525, 8am–7pm AEST/AEDT Mon–Fri** — there is no ProductRex
  taxonomy row for a phone helpline (see `references/features-taxonomy.md`'s
  Client Management category — it covers portal/app/reports, not a call centre
  number). Not banked; recorded here in case a future taxonomy row is added for it,
  or you want it noted elsewhere (e.g. the SOA's general contact-details section).

### Adviser Tools

Set `"member_direct": true` on the bank entry instead of writing "Not applicable"
into every Adviser Tools row by hand — `features_layout.py` already renders every
Adviser Tools row as "Not applicable (member-direct fund)" automatically once that
flag is set (see `references/features-taxonomy.md`'s member-direct rule). No
Adviser Tools rows were previously banked for Mercer, so nothing to remove.

### platform_fees.json — new `mercer_smartsuper` entry

```json
{
  "name": "Mercer Super Trust (Mercer SmartSuper, SmartPath MySuper — Born 1984-88)",
  "type": "super",
  "admin_tiers": [{"up_to": null, "rate": 0.0010}],
  "admin_fee_max_pa": null,
  "admin_fee_min_pa": null,
  "fixed_fee_pa": 0,
  "expense_recovery_fixed_pa": 0,
  "expense_recovery_pct": 0.0011,
  "min_cash_pct": 0,
  "cash_margin_pct": 0,
  "family_grouping": false,
  "default_icr_pct": 0.006,
  "default_txn_pct": 0.0005,
  "notes": "SmartPath MySuper lifecycle option, Born 1984-88 cohort: 0.10% asset-based administration fee + approx. 0.11% expense allowance/reserve + 0.60% investment fee + 0.05% transaction costs; no flat dollar admin fee. SmartPath fees vary by birth-year cohort and by investment option chosen outside SmartPath — standard scale, confirm against the member's own statement before use in advice.",
  "as_at": "1 July 2026",
  "source": "Mercer SmartSuper PDS and How Your Super Works booklet (1 July 2026); mercersuper.com.au",
  "verified": false
}
```

Marked `"verified": false` per your instruction ("standard scale, confirm against
member statement") even though the features bank above is now `verified: true` —
these are two different claims: the features are read straight off the PDS/booklet
text, while the fee schedule genuinely varies by the member's birth-year cohort and
by which investment option they're actually in outside SmartPath, so it needs a
member-statement check before use in a real client's advice, every time.

**A real client's SmartPath cohort may not be Born 1984-88** — SmartPath assigns the
admin/expense/investment/transaction rates by birth-year band, and only the
1984-88 band's figures were supplied. If a client's cohort differs, this entry's
rates will be wrong for them; flag it and pull the correct band's figures from the
same PDS before using this entry in that client's fee comparison.
