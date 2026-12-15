# Field guide

Every figure in the outputs keeps the file it came from. "Parser" = deterministic regex/ledger reading; "Candidates" = labelled lines for the agent to read and confirm (never final values).

| Topic | Fields | Document | How | Feeds |
|---|---|---|---|---|
| Scope | client, meeting date, modules, meeting 1 notes, document lines | Scoping notes PDF (Scope Price Check) | Parser (`read_scope.py`) | Checklist, KYC note, cross-checks |
| Employment income | employer, position, annual salary, gross/tax/net this pay, gross YTD, super lines, split deposits | Payslip | Parser | KYC note, SOA income table |
| Tax | taxable income, Medicare levy, HELP repayment, PAYG, outcome, accumulated HELP debt, small-business offset flag | Notice of assessment | Parser (TFN masked) | KYC note, SOA income table |
| HELP / SSL | balances, date printed | ATO online services print | Parser | SOA liabilities |
| Home loan | lender, account (masked), balance owing, arrears, scheduled repayment, interest charged, repayment type, expiry, linked offsets, package fees, returned direct debits | Loan statement | Parser | SOA liabilities, KYC note |
| Interest rate | implied rate (indicative only, hidden if outside 3-9%) | Loan statement | Derived | Exceptions only; never presented as the loan rate |
| Bank / offset | holder, account (masked), period, opening/closing balance, credits/debits, reconciliation | Statement | Ledger parser; direction from running balance | SOA assets, budget |
| Credit card | card (masked), limit, balance as printed, minimum, due date, transactions | Card statement or web print | Parser | SOA liabilities, budget |
| Budget | monthly income, spending by category, loan repayments, large items, merchants to categorise | Bank, offset and card statements | Rules + `category_overrides.json`; transactions kept in memory only | KYC note, SOA living expenses, cash flow module |
| Rental | property, agent, latest rent and period, total income/expenses, paid to owner | Property manager statement | Parser | SOA income, investment property |
| Super | fund, product, closing balance, period end, insurance held, beneficiary nomination | Super benefit statement | Parser + candidates | SOA assets, KYC note |
| Insurance | insurer, policy (masked), life insured, premium, beneficiaries, cover lines | Policy / annual member statement | Parser + candidates | SOA insurance table (agent confirms each cover) |
| Everything else | text only | Valuation, depreciation, school fees, bonds, holdings, wills, titles | Extracted text in work dir | Agent reads; figures go in `review.json` notes |

## Exception severities

- **critical**: the run cannot do its main job (no scope PDF).
- **material**: something the advice depends on is missing, stale, unreadable, unreconciled or inconsistent.
- **minor**: worth knowing (duplicate file, owner unclear, image not read).
- **info**: housekeeping (merchants to categorise).

## Document types read_docs.py recognises

`scope_notes, fact_finder, noa, tax_return, help_balance, payslip, rental_statement, credit_card, home_loan, insurance_statement, super_statement, valuation, depreciation, purchase_contract, rates_strata_insurance, school_fees, bond_statement, holdings_statement, will_poa, centrelink, budget, bank_statement, offset_account, image, other`. Classification is by content first (whitespace-squashed, because some PDFs print words with no spaces), then file name.
