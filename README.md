# RTL Loan Sizer & Pricer: Fix-and-Flip, Bridge & Construction Loan Calculator Excel Template

<table>
<tr>
<td width="50%"><img src="docs/images/free-core-quote-summary.png" alt="RTL Loan Sizer and Pricer Free Core: one-page indicative term sheet with leverage metrics and settlement summary"></td>
<td width="50%"><img src="docs/images/pro-eligibility-checklist.png" alt="RTL Loan Sizer and Pricer Pro Edition: rule-by-rule eligibility checklist with trigger reasons"></td>
</tr>
<tr>
<td align="center"><sub>Free Core: one-page quote with leverage tests and settlement summary</sub></td>
<td align="center"><sub>Pro Edition: rule-by-rule eligibility checklist with trigger reasons</sub></td>
</tr>
</table>

[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](#license)
![Platform](https://img.shields.io/badge/Platform-Excel%20.XLSX%20%2B%20Browser%20Trial-2ea44f.svg)
![Programs](https://img.shields.io/badge/Programs-Bridge%20%7C%20Rehab%20%7C%20Construction-3b82f6.svg)
![Macros](https://img.shields.io/badge/Macros-None-brightgreen.svg)
![Editions](https://img.shields.io/badge/Excel%20Editions-Free%20Core%20%7C%20Pro-0f766e.svg)

> **Stop quoting residential transitional loans that fail underwriting, and stop being surprised by Cash-to-Close.**
>
> **RTL Loan Sizer & Pricer** is an Excel **residential transitional loan (RTL) calculator** for **fix-and-flip, bridge, light/heavy rehab and ground-up construction loans**. Enter the property values, rehab budget and borrower profile, and the workbook tests the leverage caps (**LTV, LTC, LTARV**, plus **LTP** in the Pro Edition), checks the quoted rate against your **buy rate and minimum spread**, works out **net funding, cash-to-close and the liquidity gap**, and prints a one-page indicative term sheet.

It is built for hard money and private lenders, loan originators, processors, underwriters and active house flippers who want consistent deal sizing in a familiar spreadsheet instead of a loan origination system subscription.

**Try the workflow:** [Open the Browser Trial Experience](https://hyvoid.github.io/RTL_Loan_Sizer_Pricer/) — Explore a representative sizing check in your browser. It demonstrates the problem-solving process; it does not include the full analysis capabilities of the Excel workbooks.

**Use the Excel workbench:** [Compare the editions below](#browser-trial-vs-free-core-vs-pro-edition-at-a-glance) — Take the **Free Core** workbook straight from this repository, or get the **Pro Edition** (one-time purchase, 30-day money-back guarantee).

---

## Browser Trial vs. Free Core vs. Pro Edition at a Glance

Both Excel editions follow the same workflow: **deal inputs → program rules → leverage and eligibility tests → buy-rate and margin check → settlement and cash-to-close → one-page quote**. **Free Core** is one compact five-sheet workbook that covers that whole workflow with a leverage-based verdict. The **Pro Edition** is a rebuilt, extended engine rather than the Free workbook plus helper tabs: it keeps the same workflow and adds a six-rule eligibility verdict, maximum-loan sizing, configurable fees and interest rules, an internal profit page, a separate pre-built Originator Version, and a sample scenario pack. The two Excel files are independent; Pro does not need the Free file.

| Capability / Component | Browser Trial | Free Core (`.xlsx`) | Pro Edition (`.xlsx`) |
|---|:---:|:---:|:---:|
| **Best For** | Exploring a representative sizing check | Sizing, pricing and quoting your own deals with a leverage-based verdict | Full underwriting-style verdict, internal margin control and controlled quote distribution |
| **Privacy / Offline Use** | Runs in the browser session | Runs locally in Excel; no cloud service | Runs locally in Excel; no cloud service |
| **Save & Reuse Work** | Session only | Save a named copy per deal | Save a named copy per deal; parameters kept in tables |
| **Program Rules** | Preset demo rules | Editable caps for Bridge, Fix-and-Flip, Light Rehab, Heavy Rehab, Construction | Editable rules table per product (caps, applicability, limits, buffers) |
| **Leverage Tests** | Basic view | LTV, LTC, LTARV tested against caps; LTP shown for reference (no cap) | LTP, LTV, LTC, LTARV tested; applicability follows loan type and purchase vs. refinance |
| **Exception Handling** | — | One adjustable exception buffer (default 5 pts above cap) | Separate buffers for leverage, FICO, loan amount, experience and liquidity |
| **Overall Verdict** | Representative result | `PASS` / `EXCEPTION NEEDED` / `FAIL` / `INCOMPLETE INPUTS` from the leverage tests only | Six rules (loan amount, leverage, FICO, experience, liquidity, margin) with written trigger reasons, plus `INPUT INCOMPLETE` |
| **Maximum Loan Sizing** | — | — (tests the amount you enter) | Maximum eligible loan with the binding constraint (LTP, LTV, LTC, LTARV or policy cap) |
| **Pricing & Margin** | Preset demo grid | FICO × LTV buy-rate grid, note rate entered by you, minimum spread check (`Valid` / `Below Margin`) | Tiered pricing grid with rate adjustments (experience, loan size, purpose, foreign national, market tier, property type); computed note rate; spread floor, absolute floor and exception path |
| **Settlement & Cash-to-Close** | Quick preview | Servicing reserve, prepaid short interest (days entered by you), net funding, cash-to-close, liquidity shortfall | Configurable fee schedule, calendar-based short interest, refinance payoff basis, earnest money, cross-check, liquidity requirement (cash-to-close + interest reserve + rehab contingency) |
| **Input Control** | — | Dropdowns and range checks on five fields; Rehab/ARV grey out for Bridge | Required fields adapt to loan type and purpose; `MISSING` / `INVALID` detection; completeness banner |
| **Client Quote** | Screen view | One-page term sheet (no buy rate, spread or profit shown) | One-page term sheet with status band; same confidentiality rule |
| **Internal Profit & Approval Page** | — | One estimated lender profit line on the engine sheet | Dedicated internal page: pricing breakdown, spread status, fee income, target-profit flag, exception table, approval block |
| **Originator Distribution** | — | Manual hiding and protection steps (documented in the workbook) | Separate pre-built Originator Version with a static rate card, no buy-rate grid, no spread, no profit |
| **Bundled Sample Data** | One online sample | One sample deal | Sample Scenario Pack: 32 deal scenarios for the Internal Master, 31 for the Originator Version, plus a coverage matrix |
| **Documentation Inside the File** | — | `01_ReadMe` sheet | `99_Setup_Operations` sheet: SOP, data dictionary, QA matrix, version log |
| **Excel Version** | Any modern browser | Classic functions only (`INDEX`, `MATCH`, `IFERROR`) | Excel 2021 or Microsoft 365 (uses `XLOOKUP`, `IFS`, `TEXTJOIN`) |
| **License / Access Terms** | Free | Free to use; see [License](#license) | One-time purchase; separate purchase terms; 30-day money-back guarantee |

### Access Options & Terms

| Option | What you get | Where to get it | Terms |
|---|---|---|---|
| **Browser Trial Experience** | Interactive walkthrough of a representative sizing check | [hyvoid.github.io/RTL_Loan_Sizer_Pricer](https://hyvoid.github.io/RTL_Loan_Sizer_Pricer/) | Free. Not an Excel edition and not a replacement for the workbooks |
| **Free Core Edition** | `RTL_Loan_Sizer_Pricer_Free_Core_v2.0.xlsx` | [Download from this repository](free/RTL_Loan_Sizer_Pricer_Free_Core_v2.0.xlsx) (use the download button on the file page) | Free |
| **Pro Edition** | Internal Master workbook, Originator Version workbook, Sample Scenario Pack | [Theseus Workshop product page](https://www.theseusworkshop.com/l/okqdlp?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=residential-transitional-loan) | One-time purchase, no subscription. **30-day money-back guarantee** |

All parameter values shipped in either edition (leverage caps, buy-rate grids, spreads, fees) are **illustrative seed values**. Replace them with your own lending rules before relying on any result.

---

## What It Helps You Track

| User question / problem | What the tool handles | Result or decision supported |
|---|---|---|
| Does this deal stay inside the program's leverage caps? | Loan-to-value, loan-to-cost and loan-to-ARV against caps by loan type; Pro also tests loan-to-purchase and follows purchase vs. refinance | Pass / exception / fail per metric and for the file |
| What is the largest loan this deal supports, and which limit binds? *(Pro)* | Caps from all applicable tests plus the policy maximum loan amount | Maximum eligible loan and the binding constraint |
| Does the quoted rate still clear our minimum margin? | Buy-rate lookup by FICO tier and leverage tier, spread versus the floor | `Valid` / `Below Margin` (Free); compliant / below floor with an exception path (Pro) |
| How much cash does the borrower really need at closing? | Servicing reserve, prepaid short interest, net funding; Pro adds the full fee schedule, refinance payoff and earnest money | Net funding and true cash-to-close |
| Can the borrower cover the cash and the reserves? | Free: cash-to-close versus verified liquid assets. Pro: cash-to-close + interest reserve + rehab contingency | Liquidity shortfall (Free) or liquidity rule result (Pro) |
| Is the file acceptable beyond leverage? *(Pro)* | Loan amount range, FICO, experience, liquidity and margin rules with written reasons | One status with every trigger listed |
| What does the lender earn on this loan? | Free: spread × loan × term estimate. Pro: spread income, retained fees, target-profit check | Internal profitability view (never on the client quote) |
| How do originators quote without seeing our pricing? | Free: documented manual hiding steps. Pro: separate Originator Version with a static rate card | Consistent quotes without exposing the buy-rate grid |
| What do I send the borrower? | One-page indicative term sheet | PDF-ready quote |

---

## Quick Start Workflow

No formula writing and no macros are needed to run either edition.

1. **Try the logic first (optional).** Open the [Browser Trial Experience](https://hyvoid.github.io/RTL_Loan_Sizer_Pricer/) to see a representative sizing check. The complete workflow below runs in the Excel workbooks.
2. **Set your lending rules once.** Free Core: edit the caps, exception buffer, spread floor, servicing fee and buy-rate grid on `03_Pricing_&_Assumptions`. Pro: edit the parameter tables on `02_Assumptions_Rules` (unprotect the sheet first).
3. **Enter the deal and the borrower.** Free Core: `02_Inputs` (loan type, values, rehab budget, ARV, requested amount, note rate, FICO, experience tier, liquid assets, term, short interest days). Pro: `01_Loan_Input` (required fields adapt to the loan type; a banner lists what is missing or invalid).
4. **Review the verdict.** Free Core: the leverage flags, spread status and liquidity shortfall on `04_Calc_Engine`. Pro: the rule-by-rule checklist and trigger reasons on `04_Eligibility_Pricing`.
5. **Check internal margin and profit.** Free Core: the profit line at the bottom of `04_Calc_Engine`. Pro: `06_Internal_Profit_Summary`, including the approval block.
6. **Send the quote.** Export the one-page `05_Quote_Summary` to PDF (File → Export).
7. **Distribute safely *(Pro only as a ready-made workflow)*.** Send originators the Originator Version; refresh its rate card from the Internal Master using the SOP on `99_Setup_Operations`.

---

## The Business Logic & Methodology

### The Industry Logic Behind RTL Loan Sizing (and 4 Costly Blind Spots)

> In transitional lending, the strictest test sets the loan size, and what the borrower actually brings to closing is what is left after the lender's deductions.

The four blind spots below use the Free Core sample parameters (Fix-and-Flip caps: LTV 90%, LTC 85%, LTARV 70%; minimum spread 2.50%; servicing fee 0.25% a year). The numbers are illustrative examples, not market data.

**1. The Single-Ratio Trap**
In practice, a flip is often checked against one ratio, usually LTV. Consider a purchase of $300,000, an as-is value of $320,000, a $100,000 rehab budget, an ARV of $400,000 and a $285,000 loan. LTV is **89.06%** (cap 90%) and LTC is **71.25%** (cap 85%), so the common check passes. LTARV is **71.25%** against a 70% cap. The failure is structural: a larger rehab budget raises the loan without raising the as-is value, so ratios tied to value stay calm while the ratio tied to the finished value moves. The consequence is a quote that has to be re-cut after the borrower has been told yes. The workbook tests every applicable ratio together, so this file shows **`EXCEPTION NEEDED`** (1.25 points over the LTARV cap, inside the 5-point exception buffer) before a quote goes out.

**2. The Rate-vs-Spread Trap**
A loan officer lowers the note rate to win a Bridge loan. With a FICO of 740 and an LTV of 72.5%, the grid buy rate is **9.25%**. Quoting **11.00%** leaves a **1.75%** spread against a **2.50%** floor, a **0.75-point** shortfall. The common approach fails because the rate on the term sheet and the cost of money live in different files. The consequence is a funded loan that earns less than policy allows. The workbook looks up the buy rate from the FICO and LTV tiers and shows **`Below Margin`** immediately; in the Free Core the overall verdict stays leverage-only, so the spread flag appears next to it. In the Pro Edition the margin test is one of the six verdict rules.

**3. The Cash-to-Close Trap**
A borrower buys at $450,000, budgets $90,000 of rehab and receives a $450,000 loan, so the "gap" looks like **$90,000**. The loan is not funded in full: with a 13.25% note rate, 30 prepaid interest days and a 0.25% annual servicing fee over 12 months, prepaid short interest is **$4,968.75** and the servicing reserve is **$1,125.00**. Net funding is **$443,906.25** and true cash-to-close is **$96,093.75**. If the borrower holds $70,000 in liquid assets, the shortfall is **$26,093.75**, found on day one instead of days before closing. The Pro Edition goes further by including origination, underwriting, processing and third-party costs from a configurable fee schedule.

**4. The Partial-Verdict Trap**
A leverage pass is easy to mistake for a file pass. Take a Fix-and-Flip purchase of $300,000 (as-is $320,000, rehab $80,000, ARV $460,000, loan $285,000), a 726 FICO, a first-time borrower with **no completed projects** (entered as the "0-2 Projects" tier in Free Core) and **$60,000** of verified liquidity. The Free Core verdict is **`PASS`** because all leverage tests pass; the liquidity shortfall of **$36,761.46** is visible in the settlement section but does not change the verdict. The Pro Edition evaluates the same file as **`FAIL`**, listing *R04 experience 0 projects versus a minimum of 1* and *R05 liquidity deficit $70,136 (verified $60,000 versus required $130,136)*. Pro also prices the lack of experience into the note rate, whereas the Free Core treats the experience tier as informational.

### Why Understanding RTL Sizing Is Easy — But Applying It Yourself Breaks Down

Checking one ratio is easy. Keeping every moving part consistent for every quote is not, because the factors interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| Caps and applicability differ by loan type | Bridge has no rehab or ARV, so ratios divide by zero or get tested against caps that do not apply | Caps are looked up by loan type; non-applicable tests return `N/A` and Rehab/ARV grey out for Bridge (Free). Pro drives applicability from flags per product and from purchase vs. refinance |
| Four ratios use different numerators and denominators | One formula is pasted into the wrong ratio, or the wrong cost basis is used | Each ratio is its own labelled formula row, shown on the quote next to its cap (Free) or checked rule by rule (Pro) |
| Exception boundaries | A deal exactly at the cap flips between pass and exception because of rounding | Comparisons are rounded before testing; exactly at the cap is `Pass`, up to the buffer above the cap is `Exception`, beyond is `Fail` |
| Buy rate depends on two tiers | Lookups pick the wrong tier at a boundary, or silently return zero for a combination you do not offer | Tier lookups take the largest tier at or below the value; a blank grid cell returns `Check Risk Rules` and the spread test shows `N/A` |
| Spread depends on rate, grid and floor | The floor is hard-coded in several places and drifts | One floor parameter; `Valid` / `Below Margin` and the deficit are formulas (Free). Pro adds an absolute floor and an exception path |
| Settlement items feed each other | Short interest uses the wrong rate or days, so net funding, cash-to-close and the liquidity gap are all off | Short interest, servicing reserve, net funding, cash-to-close and liquidity are chained formulas. Pro adds a cross-check that flags inconsistent fee settings |
| Quotes must reach originators without the pricing | The internal workbook gets forwarded, with its buy-rate grid | Free: documented manual hiding and protection steps. Pro: a separate Originator Version generated without the grid, spreads or profit |

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Approach | How This Product Handles It |
|---|---|---|
| Checking several leverage caps on every deal | A calculator or a single-ratio check, repeated by hand | All applicable ratios are calculated together and compared to the caps you maintain in one place |
| Keeping program rules current | Caps typed into formulas or remembered | Rules live in parameter cells (Free) or tables (Pro); you decide the values and the exception buffer |
| Reviewing margin before the quote leaves | Compare the quoted rate to a separate rate sheet | Buy-rate lookup and spread flag sit beside the leverage result |
| Explaining a borderline file | Free-text notes after the fact | Per-metric statuses (Free); trigger reasons naming each rule (Pro) |
| Telling the borrower what closing really costs | Purchase + rehab − loan | Prepaid interest, servicing and (Pro) the full fee schedule are deducted before cash-to-close |
| Handing quotes to originators | Email the same workbook | Pro Edition: a separate Originator workbook; Free Core: manual steps you carry out yourself |

The workbook does not replace credit judgment. Your caps, grids and policies remain yours to set, and every exception still needs a human decision.

---

## Who Uses It and Where It Applies

**Who uses it**

- **Hard money and private money lenders, boutique debt funds:** apply uniform leverage rules and protect minimum spread on every quote.
- **Mortgage brokers and loan originators:** turn property numbers and a rehab budget into a consistent indicative quote. The Pro Originator Version is built for this role.
- **Loan processors and coordinators:** audit prepaid interest, fees, net funding and borrower liquidity before ordering closing documents.
- **Credit analysts and underwriters:** screen multi-ratio caps and surface exception files early. The six-rule verdict and trigger reasons are Pro features.
- **House flippers and small developers:** estimate how much a lender will fund and the real cash needed at closing before signing a purchase contract.

**Supported scenarios:** Bridge, Fix-and-Flip, Light Rehab, Heavy Rehab and ground-up Construction loans, for purchases and (Pro) rate/term or cash-out refinances.

> **Honest Scope Note:** This workbook is for front-end loan sizing, eligibility screening, margin checking and indicative quotes. It does not replace loan servicing, construction draw accounting or compliance software. The Free Core does not apply refinance payoff logic, fee schedules beyond the servicing reserve, or origination points. Adapting either edition to other products is possible but untested.

---

<details>
<summary><strong>Technical Details</strong> — sheets by edition, data flow, formulas, validation, compatibility and known limits</summary>

### Workbook Architecture by Edition

Both editions separate inputs, program rules, calculations and the client-facing quote.

```text
Inputs  ->  Rules and pricing parameters  ->  Calculations / eligibility  ->  Quote
```

| Free Core (5 sheets) | Role |
|---|---|
| `01_ReadMe` | Guide, optional hardening steps, version history |
| `02_Inputs` | Loan type, property values, rehab, ARV, requested amount, note rate, borrower profile, term, short interest days |
| `03_Pricing_&_Assumptions` | Caps by loan type, exception buffer, minimum spread, servicing fee, FICO × LTV buy-rate grid |
| `04_Calc_Engine` | Leverage metrics and flags, buy rate and spread, settlement, lender profit estimate |
| `05_Quote_Summary` | One-page indicative term sheet (print area A1:E32) |

| Pro Edition: Internal Master (8 sheets) | Role |
|---|---|
| `01_Loan_Input` | Deal input form, validation, completeness banner |
| `02_Assumptions_Rules` | 14 parameter tables (product rules, spread policy, fees, interest rules, liquidity rules, tiers, adjustments, property types, states, global parameters, pricing grid) |
| `03_Loan_Calculation_Engine` | Rule pulls, sizing and leverage, fees and short interest, net funding and cash-to-close, liquidity, profitability |
| `04_Eligibility_Pricing` | Six-rule checklist, overall status and reasons, tiering and rate build-up |
| `05_Quote_Summary` | One-page client quote (US Letter portrait) |
| `06_Internal_Profit_Summary` | Internal pricing breakdown, profit, exception table, approval block |
| `07_Front_End_Rate_Card` | Export area that builds the rate card for the Originator Version |
| `99_Setup_Operations` | Workflow, rate-update SOP, manual actions, data dictionary, QA matrix, version log |

| Pro Edition: Originator Version (6 sheets) | Role |
|---|---|
| `01` to `05` | Same input, rules, calculation, eligibility and quote sheets, with a static rate card and published rate adjustments instead of the buy-rate grid, spread policy and profit sheets |
| `99_Setup_Operations` | Workflow, manual actions, data dictionary, QA matrix, version log |

The **Sample Scenario Pack** (Pro) is a separate workbook: paste-ready deals for the Internal Master (32) and the Originator Version (31), with expected results and a coverage matrix of 39 dashboard alerts and formula paths.

### Free Core: Ratio Definitions and Core Formulas

```excel
LTV    = Loan Amount / As-Is Value
LTC    = Loan Amount / (Purchase Price + Rehab Budget)
LTP    = Loan Amount / Purchase Price          (shown, no cap)
LTARV  = Loan Amount / ARV

Flag   = IF(ratio <= Cap, "Pass", IF(ratio <= Cap + ExceptionBuffer, "Exception", "Fail"))   // ratios rounded to 6 decimals
Verdict = Fail if any flag is Fail; Exception Needed if any is Exception; Incomplete Inputs if every flag is N/A; otherwise Pass

BuyRate = INDEX(Grid, MATCH(FICO, FICOtiers, 1), MATCH(MAX(LTV, FirstLTVtier), LTVtiers, 1))   // blank cell -> "Check Risk Rules"
Spread  = NoteRate - BuyRate
SpreadStatus = IF(Spread < MinSpread, "Below Margin", "Valid")

ServicingFee  = Loan x (AnnualServicingFee / 12) x TermMonths
ShortInterest = Loan x (NoteRate / 360) x ShortInterestDays
NetFunding    = Loan - ShortInterest - ServicingFee
CashToClose   = MAX(0, PurchasePrice + RehabBudget - NetFunding)
LiquidityShortfall = MAX(0, CashToClose - VerifiedLiquidAssets)
LenderProfit  = Loan x Spread x (TermMonths / 12)          // internal estimate, not on the quote
```

### Pro Edition: Definitions and Rules

- **Initial Advance** = Total Loan − rehab holdback (rehab budget × maximum financed share). **LTP** and **LTV** are tested on the Initial Advance; **LTC** and **LTARV** on the Total Loan. This is why the same deal shows a lower LTV in Pro than in Free Core.
- **Maximum eligible loan** = the minimum of the caps from every applicable test and the policy maximum loan amount; the smallest cap is reported as the binding constraint.
- **R01 Loan amount:** inside the range is Pass; above the maximum but inside the tolerance is Exception; below the minimum or beyond the tolerance is Fail.
- **R02 Leverage (LTP, LTV, LTC, LTARV):** at or under the cap is Pass; up to the buffer above is Exception; otherwise Fail. Non-applicable tests show `N/A`.
- **R03 FICO / R04 Experience:** at or above the minimum is Pass; within the buffer below is Exception; otherwise Fail.
- **R05 Liquidity:** required = cash-to-close + monthly interest × reserve months + rehab budget × contingency. A deficit inside the configured share of the requirement is Exception; larger is Fail.
- **R06 Margin (Internal Master):** actual spread at or above the floor is Pass; above the absolute floor with management exceptions allowed is Exception; otherwise Fail (also Fail when no price exists). **R06 (Originator Version):** a rate must exist and the Originator add-on must stay inside the allowed range.
- **Status arbitration:** `FAIL` > `EXCEPTION NEEDED` > `INPUT INCOMPLETE` > `PASS`. Rules that depend on whole-deal data show `Error` while required inputs are missing or invalid.
- **Short interest:** closing date to month-end (or to the next payment day), optionally including the closing day; day count Actual/360 or 30/360; interest base follows the holdback interest rule (drawn balance or full loan).
- **Greenwich margin:** a parameter interface only. Its business definition is not part of the shipped logic, and the default treatment is `Memo Only` (not included in profit).

### Built-In Input Validation by Edition

| Field | Free Core | Pro Edition |
|---|---|---|
| Loan type | Dropdown | Dropdown from the rules table; invalid text flagged `INVALID` |
| FICO | Whole number 300 to 850 | Whole number 300 to 850 |
| Term | Dropdown 12 / 18 / 24 months | Whole months 6 to 36 |
| Short interest | Days entered, 0 to 30 | Calculated from the closing date and the interest rules |
| Required fields | Not enforced; a blank form shows `Incomplete Inputs` | Required / optional / not applicable by loan type, purpose and sizing mode; banner lists missing or invalid fields |
| Rehab / ARV for Bridge | Grey out automatically | Grey out through product flags |
| Unoffered price combination | `Check Risk Rules` | `No Price`, reported as a failed R06 |
| Experience | Dropdown tier (informational) | Whole number of projects; drives R04 and a rate adjustment |

### Compatibility, Protection and Known Limits

- **No macros** in either edition. Free Core describes optional manual steps (hiding sheets via the VBA editor properties, protecting the workbook structure) that you carry out yourself.
- **Free Core** uses classic functions only (`IF`, `IFERROR`, `INDEX`, `MATCH`, `MAX`, `ROUND`, `N`, `TRIM`, `TODAY`). Sheets are not protected; input cells are shaded.
- **Pro Edition** requires Excel 2021 or Microsoft 365 (`XLOOKUP`, `IFS`, `TEXTJOIN`). Sheets ship protected with default passwords that you should change; workbook-structure protection is a manual step listed on `99_Setup_Operations`.
- **Open the workbooks in desktop Excel.** They recalculate on opening; file previews that do not calculate may show blanks or zeros.
- **Parameters are illustrative** in both editions. Pro's default parameters are not client-confirmed pricing.
- **Browser Trial:** demonstrates a representative sizing check with preset rules and a quick settlement preview. It does not include custom grids, saved deals, the printable quote, the Pro verdict rules or the Originator separation.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below.

- **Questions & workflow fit:** [Ask about loan programs, leverage caps, pricing grids or cash-to-close](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest new loan programs, closing-cost rules or quote outputs](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/RTL_Loan_Sizer_Pricer/issues/new?template=bug-report.yml) with your Excel version, edition, affected worksheet and synthetic steps to reproduce
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: Share anonymized or sample data only. Never post real borrower names, property addresses, SSNs or tax IDs, credit reports, bank statements, internal buy rates, pricing grids or live loan files in public Issues or Discussions._

This workbook is an analytical decision-support tool. It is not legal advice, lending advice, an underwriting approval, accounting guidance, a regulatory compliance certification or an investment recommendation. Verify all assumptions, fee schedules and lending guidelines before relying on any output.

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/okqdlp?utm_source=github&utm_medium=GitHub%20README_About&utm_content=residential-transitional-loan)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

- **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel)** *(Free / $0+)* — Check whether a residential subdivision or townhouse build clears its land and build economics before you approach a lender for this loan.
- **[Real-Estate-Valuation-all-in-one-calculator](https://github.com/HyVoid/Real-Estate-Valuation-all-in-one-calculator)** — Evaluate fix-and-flips, BRRRR, rentals and ground-up builds to decide whether a deal is worth financing.
- **[Multifamily-Value-Add-Acquisition-Model](https://github.com/HyVoid/Multifamily-Value-Add-Acquisition-Model)** — Test 5+ unit acquisitions against LTV, DSCR and debt-yield loan caps.

---

## License

The repository contents (this README, the documentation and images, the browser trial source, and the **Free Core workbook** in `free/`) are released under the **Apache License 2.0**. See the repository [`LICENSE`](LICENSE) file for the complete terms.

The **Pro Edition workbooks** are not part of this repository. They are distributed separately through the Theseus Workshop product page under that page's purchase terms and are not covered by the Apache License 2.0.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your deal sizing and quoting clearer, smoother, and more rewarding.
