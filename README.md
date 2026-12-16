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

**RTL Loan Sizer & Pricer** is a macro-free Excel **residential transitional loan (RTL) calculator** for **fix-and-flip, bridge, light/heavy rehab, and ground-up construction loans**. Built for hard money and private lenders, loan originators, processors, underwriters, and active house flippers, it turns property values, rehab budgets, and borrower profiles into structured leverage checks (**LTV, LTC, LTARV**, plus **LTP** in the Pro Edition), **buy-rate and minimum-spread verification**, **net funding, cash-to-close, and liquidity-gap calculations**, and a print-ready **one-page indicative term sheet**—without a loan origination system subscription.

**Try the workflow:** [Open the Browser Trial Experience](https://hyvoid.github.io/loan-sizer-excel/) — Explore a representative RTL sizing check in your browser. This browser experience demonstrates the problem-solving process; it does **not** include the full analysis capabilities, custom grids, printable term sheet, or edition-specific underwriting rules of the Excel workbooks.

**Use the Excel workbench:** [Compare Free Core and Pro Edition below](#browser-trial-vs-free-core-vs-pro-edition-at-a-glance) — Download the **Free Core** workbook directly from this repository, or choose the **Pro Edition** (one-time purchase, 30-day money-back guarantee) for full underwriting-style eligibility screening and controlled originator distribution.

---

## Browser Trial vs. Free Core vs. Pro Edition at a Glance

Both Excel editions follow the same core workflow: **deal inputs -> program rules -> leverage and eligibility tests -> buy-rate and margin check -> settlement and cash-to-close -> one-page quote**. **Free Core** is a compact five-sheet workbook covering that workflow with a leverage-based verdict. The **Pro Edition** is a rebuilt, extended engine rather than the Free workbook plus helper tabs: it keeps the same workflow while adding a six-rule eligibility verdict, maximum-loan sizing, configurable fee and interest schedules, an internal profit and approval page, a separate pre-built Originator Version, and a Sample Scenario Pack. The two Excel editions are independent; Pro does not require the Free file. The **Browser Trial** is a separate, limited walkthrough—not a third Excel edition.

| Capability / Component | Browser Trial *(Experience Only)* | Free Core (`.xlsx`) | Pro Edition (`.xlsx`) |
|---|:---:|:---:|:---:|
| **Best For** | Exploring a representative sizing check before opening Excel | Sizing, pricing, and quoting deals with a leverage-based verdict | Full underwriting-style verdict, internal margin control, and controlled quote distribution |
| **Privacy & Offline Use** | Runs in browser session *(demo inputs only)* | Runs locally offline in Excel; zero macros or cloud dependencies | Runs locally offline in Excel; zero macros or cloud dependencies |
| **Save & Reuse Work** | Session only; no saved deal files | Save a named local copy per deal | Save a named local copy per deal; parameters managed in structured tables |
| **Program Rules & Leverage Tests** | Preset demo rules; basic leverage view | Editable caps for Bridge, Fix-and-Flip, Light/Heavy Rehab, and Construction; tests LTV, LTC, LTARV (LTP shown for reference) | Editable rules table per product; tests LTP, LTV, LTC, and LTARV with applicability driven by loan type and purchase vs. refinance |
| **Overall Verdict & Exception Handling** | Representative result | Leverage-only verdict (`PASS` / `EXCEPTION NEEDED` / `FAIL` / `INCOMPLETE INPUTS`) with one adjustable exception buffer (default 5 pts) | Six-rule verdict (loan amount, leverage, FICO, experience, liquidity, margin) with written trigger reasons, separate buffers, plus `INPUT INCOMPLETE` |
| **Maximum Loan Sizing** | — | — *(tests your entered loan amount)* | Calculates maximum eligible loan and names the binding constraint (LTP, LTV, LTC, LTARV, or policy cap) |
| **Pricing Grid & Margin Control** | Preset demo grid | FICO-by-LTV buy-rate grid, user-entered note rate, minimum spread check (`Valid` / `Below Margin`) | Tiered pricing grid with rate adjustments (experience, loan size, purpose, foreign national, market tier, property type); computed note rate; spread floor, absolute floor, and exception path |
| **Settlement, Cash-to-Close & Liquidity** | Quick preview | Servicing reserve, user-entered prepaid short interest days, net funding, cash-to-close, liquidity shortfall vs. cash-to-close | Configurable fee schedule, calendar-based short interest, refinance payoff basis, earnest money, cross-check, liquidity requirement (cash-to-close + interest reserve + rehab contingency) |
| **Input Validation & Control** | Guided browser inputs | Dropdowns and range checks on five fields; Rehab/ARV grey out for Bridge | Dynamic required fields by loan type and purpose; `MISSING` / `INVALID` detection; completeness banner |
| **Client Quote & Internal Profit** | Screen preview only | One-page PDF-ready term sheet (no buy rate, spread, or profit shown); one estimated profit line on engine sheet | One-page term sheet with status band plus dedicated internal profit and approval page (pricing breakdown, spread status, fee income, target-profit flag, exception table) |
| **Originator Distribution** | — | Documented manual hiding and sheet-protection steps inside workbook | Separate pre-built **Originator Version** with a static rate card and no buy-rate grid, spreads, or profit |
| **Bundled Sample Data & In-File Docs** | One online sample | One sample deal + `01_ReadMe` sheet | **Sample Scenario Pack** (32 Internal Master deals, 31 Originator deals, coverage matrix) + `99_Setup_Operations` (SOP, data dictionary, QA matrix, version log) |
| **Excel Compatibility** | Any modern browser | Classic functions only (`INDEX`, `MATCH`, `IFERROR`) | Excel 2021 or Microsoft 365 (`XLOOKUP`, `IFS`, `TEXTJOIN`) |
| **License / Commercial Terms** | Free browser walkthrough | Free to use under [Apache License 2.0](#license) | One-time purchase; separate commercial terms; 30-day money-back guarantee |

### Available Excel Editions & Access Options

| Excel Edition | Deliverables Included | Where to Get It | Commercial Terms |
|---|---|---|---|
| **Free Core Edition** | `RTL_Loan_Sizer_Pricer_Free_Core_v2.0.xlsx` | [Download from this repository](free/RTL_Loan_Sizer_Pricer_Free_Core_v2.0.xlsx) *(use the download button on the file page)* | Free (Apache License 2.0) |
| **Pro Edition** | Internal Master workbook, Originator Version workbook, Sample Scenario Pack | [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/okqdlp?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=residential-transitional-loan) | One-time purchase, no subscription; **30-day money-back guarantee** |

> **Want to preview the logic first?** [Open the Browser Trial Experience](https://hyvoid.github.io/loan-sizer-excel/) — Free interactive walkthrough of a representative sizing check. *(Delivery/preview channel only—not an Excel edition and not a replacement for the Excel workbooks.)*
>
> **Seed Parameters Notice:** All parameter values shipped in either edition (leverage caps, buy-rate grids, spreads, fees) are **illustrative seed values**. Replace them with your own lending guidelines before relying on any output.

---

## What It Helps You Track

| User Question / Operational Problem | What the Tool Handles | Result or Decision Supported |
|---|---|---|
| **Does this deal stay inside program leverage caps?** | Tests LTV, LTC, and LTARV against caps by loan type; **Pro Edition** also tests LTP and adapts applicability to purchase vs. refinance. | Clear `Pass` / `Exception` / `Fail` flag per metric and for the deal file. |
| **What is the largest loan this deal supports, and which limit binds?** *(Pro Edition)* | Compares maximum loan caps across every applicable leverage test plus the policy loan-amount cap. | Maximum eligible loan amount and the exact binding constraint. |
| **Does the quoted rate still clear our minimum margin?** | Looks up the buy rate by FICO tier and leverage tier, then tests spread against your floor. | `Valid` / `Below Margin` flag (**Free Core**); compliant or below-floor verdict with an exception path (**Pro Edition**). |
| **How much cash does the borrower really need at closing?** | Deducts servicing reserve and prepaid short interest from gross loan; **Pro Edition** adds the full configurable fee schedule, refinance payoff basis, and earnest money. | Net funding and true cash-to-close before closing docs are ordered. |
| **Can the borrower cover closing cash and required reserves?** | **Free Core:** compares cash-to-close against verified liquid assets. **Pro Edition:** tests cash-to-close plus interest reserve and rehab contingency. | Exact liquidity shortfall (**Free Core**) or formal liquidity rule pass/exception/fail (**Pro Edition**). |
| **Is the file acceptable beyond leverage?** *(Pro Edition)* | Evaluates loan amount range, FICO, borrower experience, liquidity, and margin alongside leverage. | Single six-rule verdict with every written trigger reason listed. |
| **What does the lender earn on this loan?** | **Free Core:** estimated spread income line on the engine sheet. **Pro Edition:** full internal breakdown of spread income, retained fees, and target-profit check. | Internal profitability visibility kept completely off the client quote. |
| **How do originators quote without seeing our buy rates?** | **Free Core:** documented manual hiding steps. **Pro Edition:** separate pre-built Originator Version powered by a static rate card. | Consistent front-end quotes without exposing internal pricing grids or spreads. |
| **What do I send the borrower?** | Populates a clean one-page indicative term sheet (`05_Quote_Summary`). | Print-ready / PDF-ready client quote. |

---

## Quick Start Workflow

No formula writing and no macros are required to run either Excel edition:

1. **Set your lending rules once:** In **Free Core**, edit caps, exception buffer, spread floor, servicing fee, and the buy-rate grid on `03_Pricing_&_Assumptions`. In **Pro Edition**, unprotect `02_Assumptions_Rules` and configure your parameter tables.
2. **Enter the deal and borrower profile:** In **Free Core**, populate `02_Inputs` (loan type, property values, rehab budget, ARV, requested loan, note rate, FICO, experience tier, liquid assets, term, and short-interest days). In **Pro Edition**, populate `01_Loan_Input`—required fields adapt dynamically to loan type and purpose, and a completeness banner flags any missing or invalid entry.
3. **Review leverage, eligibility, and settlement:** In **Free Core**, inspect leverage flags, spread status, net funding, cash-to-close, and liquidity shortfall on `04_Calc_Engine`. In **Pro Edition**, review the six-rule checklist, maximum eligible loan, and written trigger reasons on `04_Eligibility_Pricing`.
4. **Check internal margin and approval:** In **Free Core**, review the estimated lender profit line at the bottom of `04_Calc_Engine`. In **Pro Edition**, review `06_Internal_Profit_Summary` (pricing build-up, fee income, exception table, and approval block).
5. **Export the client quote:** Export the one-page `05_Quote_Summary` to PDF (`File -> Export`) without exposing buy rates, spreads, or lender profit.
6. **Distribute to originators *(Pro Edition ready-made workflow)*:** Refresh the front-end rate card from the Internal Master using the SOP on `99_Setup_Operations` and send originators the separate **Originator Version**. *(Free Core users who want to hide pricing sheets can follow the manual workbook-hardening notes in `01_ReadMe`.)*

> **Browser Trial vs. Excel Workbook Scope:** You can try a simplified walkthrough of deal sizing with preset rules and a quick settlement preview in the [Browser Trial Experience](https://hyvoid.github.io/loan-sizer-excel/). Custom lending rules, editable buy-rate grids, saved deal files, PDF-ready term sheets, the six-rule Pro eligibility checklist, and Originator Version distribution all run in the Excel workbooks.

---

## The Business Logic & Methodology

### The Industry Logic Behind RTL Loan Sizing (and 4 Costly Blind Spots)

> In transitional lending, the strictest test sets the loan size, and what the borrower actually brings to closing is what remains after the lender's deductions.

The four blind spots below use the Free Core illustrative seed parameters (Fix-and-Flip caps: LTV `90%`, LTC `85%`, LTARV `70%`; minimum spread `2.50%`; servicing fee `0.25%` annually). All figures are illustrative examples, not market quotes.

#### 1. The Single-Ratio Trap
- **What happens in practice:** A flip is checked against one ratio—usually LTV. On a purchase of $300,000, as-is value of $320,000, $100,000 rehab budget, $400,000 ARV, and $285,000 loan, LTV is **89.06%** (cap `90%`) and LTC is **71.25%** (cap `85%`), so a single-ratio check passes. However, LTARV is **71.25%** against a `70%` cap.
- **Why the common approach fails:** A larger rehab budget raises the total loan without raising as-is value, so as-is ratios stay calm while the ratio tied to finished value breaches policy.
- **The consequence:** A quote has to be re-cut after the borrower has already been told yes.
- **How this workbook addresses it:** Tests every applicable ratio together, flagging this deal as **`EXCEPTION NEEDED`** (`1.25` points over the LTARV cap, inside the 5-point exception buffer) before a term sheet leaves the desk.

#### 2. The Rate-vs-Spread Trap
- **What happens in practice:** A loan officer lowers the note rate to win a Bridge loan. With a `740` FICO and `72.5%` LTV, the grid buy rate is **9.25%**. Quoting **11.00%** leaves a **1.75%** spread against a **2.50%** floor—a **0.75-point** shortfall.
- **Why the common approach fails:** The quoted rate on the term sheet and the internal cost of money live in separate files.
- **The consequence:** A funded loan earns less than policy allows.
- **How this workbook addresses it:** Looks up the buy rate automatically by FICO and LTV tier and flags **`Below Margin`** immediately. In **Free Core**, the spread flag sits directly beside the leverage verdict; in **Pro Edition**, margin compliance is enforced as one of the six verdict rules.

#### 3. The Cash-to-Close Trap
- **What happens in practice:** A borrower buys at $450,000, budgets $90,000 of rehab, and receives a $450,000 loan, making the cash "gap" look like **$90,000**. Yet with a `13.25%` note rate, `30` prepaid interest days, and a `0.25%` annual servicing fee over `12` months, prepaid short interest is **$4,968.75** and the servicing reserve is **$1,125.00**—reducing net funding to **$443,906.25** and lifting true cash-to-close to **$96,093.75**.
- **Why the common approach fails:** Subtracting gross loan from total project cost ignores lender deductions netted at closing.
- **The consequence:** A borrower holding $70,000 in liquid assets faces a **$26,093.75** shortfall discovered days before closing instead of day one.
- **How this workbook addresses it:** Chains short interest, servicing reserve, net funding, cash-to-close, and liquidity automatically; **Pro Edition** extends this with origination, underwriting, processing, and third-party fees from a configurable fee schedule.

#### 4. The Partial-Verdict Trap
- **What happens in practice:** Take a Fix-and-Flip purchase of $300,000 (as-is $320,000, rehab $80,000, ARV $460,000, loan $285,000), `726` FICO, a first-time borrower with **0 completed projects** (entered as `"0-2 Projects"` in Free Core), and **$60,000** in verified liquid assets.
- **Why the common approach fails:** Treating a leverage pass as full deal eligibility misses borrower-level experience and liquidity constraints.
- **The consequence:** **Free Core** returns **`PASS`** on leverage (displaying the **$36,761.46** liquidity shortfall in the settlement block without overriding the verdict), creating risk if non-leverage checks are overlooked.
- **How this workbook addresses it:** **Pro Edition** evaluates all six policy gates together and grades the exact same deal as **`FAIL`**, explicitly listing *R04 experience 0 projects vs. minimum 1* and *R05 liquidity deficit $70,136 (verified $60,000 vs. required $130,136)*—while pricing the lack of experience directly into the note rate.

### Why Understanding RTL Sizing Is Easy — But Applying It Yourself Breaks Down

Checking one ratio by hand takes seconds. Keeping every moving piece synchronized across every quote breaks down in ad-hoc spreadsheets because seven factors constantly interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
|---|---|---|
| **Caps and applicability vary by loan type** | Bridge loans have no rehab or ARV, causing `#DIV/0!` errors or testing ratios against inapplicable caps. | Caps are looked up by loan type; non-applicable tests return `N/A` and Rehab/ARV grey out for Bridge (**Free Core**). **Pro** drives applicability from product flags and purchase vs. refinance rules. |
| **Four ratios use distinct numerators and denominators** | Formulas get pasted into the wrong row or point to the wrong cost basis (as-is vs. purchase vs. total cost). | Each ratio lives in its own labelled formula row alongside its cap (**Free Core**) or structured rule engine (**Pro**). |
| **Exact exception boundaries** | A deal sitting right on a cap flips between pass and exception due to floating-point rounding. | Ratios are rounded before comparison: at or below cap is `Pass`, within the exception buffer is `Exception`, beyond is `Fail`. |
| **Two-dimensional buy-rate lookups** | Boundary tiers pick the wrong cell or silently return zero for an unoffered FICO/LTV combination. | Tier lookups match the highest tier at or below the value; blank grid cells return `Check Risk Rules` (**Free Core**) or `No Price` / failed R06 (**Pro**). |
| **Spread depends on rate, grid, and floor** | Minimum spreads get hard-coded in multiple tabs and drift out of sync after policy updates. | One centralized floor parameter drives `Valid` / `Below Margin` (**Free Core**), plus an absolute floor and exception path (**Pro**). |
| **Settlement figures chain into liquidity** | Wrong short-interest days or rate silently throws off net funding, cash-to-close, and the liquidity shortfall. | Short interest, servicing reserve, net funding, cash-to-close, and liquidity are chained formulas; **Pro** adds an internal cross-check for fee settings. |
| **Originators need quotes without seeing buy rates** | Internal master workbooks get forwarded with the buy-rate grid intact. | **Free Core** documents manual sheet-hiding steps; **Pro Edition** ships a separate **Originator Version** with no buy-rate grid, spreads, or profit. |

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Approach | How This Product Handles It |
|---|---|---|
| **Checking multiple leverage caps per deal** | Running a calculator or single-ratio check manually on each quote. | Calculates all applicable ratios simultaneously and compares each against centralized program caps. |
| **Keeping program guidelines current** | Caps typed inside formulas or checked from memory. | Rules live in dedicated parameter cells (**Free Core**) or structured tables (**Pro**); you retain full control of every cap and buffer. |
| **Verifying margin before quoting** | Comparing a quoted rate manually against a separate rate sheet. | Places buy-rate lookup and spread compliance directly beside the leverage verdict. |
| **Documenting borderline files** | Writing ad-hoc email notes after a deal is questioned. | Produces per-metric flags (**Free Core**) or written rule-by-rule trigger reasons (**Pro**). |
| **Showing true closing cash required** | Estimating $\text{Purchase} + \text{Rehab} - \text{Loan}$. | Nets prepaid short interest, servicing reserve, and (**Pro**) the full fee schedule before calculating cash-to-close. |
| **Distributing quotes to originators** | Emailing the same internal pricing workbook. | **Pro Edition** provides a separate Originator workbook; **Free Core** provides documented manual hardening steps. |

*Note: Neither edition replaces credit judgment. Your leverage caps, pricing grids, and underwriting guidelines remain yours to set, and every exception still requires human approval.*

---

## Who Uses It and Where It Applies

### Who Uses It

- **Hard money and private money lenders, boutique debt funds:** Enforce uniform leverage caps and protect minimum spread across every quote.
- **Mortgage brokers and loan originators:** Turn property values and rehab budgets into consistent indicative term sheets. *(The Pro **Originator Version** is engineered specifically for this role.)*
- **Loan processors and closing coordinators:** Verify prepaid short interest, closing fees, net funding, and borrower liquidity before ordering closing docs.
- **Credit analysts and underwriters:** Screen multi-ratio caps and surface exception files early. *(The six-rule eligibility checklist and trigger reasons are **Pro Edition** features.)*
- **House flippers and small residential developers:** Estimate lender proceeds and true cash-to-close before signing a purchase contract.

### Supported Scenarios

- **Loan Programs:** Bridge, Fix-and-Flip, Light Rehab, Heavy Rehab, and Ground-Up Construction loans.
- **Transaction Purposes:** Purchases (both editions) and rate/term or cash-out refinances (**Pro Edition**).

### Scope Boundaries & Limitations

- **Front-End Decision Scope:** Built specifically for loan sizing, eligibility screening, margin checks, and indicative quotes. It does **not** replace loan servicing platforms, construction draw accounting, or regulatory compliance software.
- **Free Core Specific Scope:** Does not include refinance payoff logic, fee schedules beyond the servicing reserve, origination points, or non-leverage verdict rules.
- **Untested Adaptations:** Adapting either workbook to non-RTL loan structures (such as commercial permanent debt or multifamily agency loans) is possible but untested.

---

## Technical Details

<details>
<summary>Expand for workbook architecture by edition, formulas, Pro eligibility rules, validation matrix, compatibility, and known limits</summary>

### Workbook Architecture by Edition

Both editions enforce a clean one-way data flow separating inputs, rules, calculations, and client-facing output:

```text
Inputs  ->  Rules & Pricing Parameters  ->  Calculations / Eligibility  ->  Client Quote
```

| Free Core (5 Sheets) | Role |
|---|---|
| `01_ReadMe` | Guide, optional manual hardening steps, version history |
| `02_Inputs` | Loan type, property values, rehab, ARV, requested amount, note rate, borrower profile, term, short-interest days |
| `03_Pricing_&_Assumptions` | Caps by loan type, exception buffer, minimum spread, servicing fee, FICO-by-LTV buy-rate grid |
| `04_Calc_Engine` | Leverage metrics and flags, buy rate and spread, settlement, estimated lender profit |
| `05_Quote_Summary` | One-page indicative term sheet (print area `A1:E32`) |

| Pro Edition: Internal Master (8 Sheets) | Role |
|---|---|
| `01_Loan_Input` | Deal input form, validation, completeness banner |
| `02_Assumptions_Rules` | 14 parameter tables (product rules, spread policy, fees, interest rules, liquidity rules, tiers, adjustments, property types, states, global parameters, pricing grid) |
| `03_Loan_Calculation_Engine` | Rule pulls, sizing and leverage, fees and short interest, net funding and cash-to-close, liquidity, profitability |
| `04_Eligibility_Pricing` | Six-rule checklist, overall status and written trigger reasons, tiering, and rate build-up |
| `05_Quote_Summary` | One-page client quote (US Letter portrait) |
| `06_Internal_Profit_Summary` | Internal pricing breakdown, profit, exception table, approval block |
| `07_Front_End_Rate_Card` | Export area that builds the static rate card for the Originator Version |
| `99_Setup_Operations` | Workflow, rate-update SOP, manual actions, data dictionary, QA matrix, version log |

| Pro Edition: Originator Version (6 Sheets) | Role |
|---|---|
| `01` to `05` | Same input, rules, calculation, eligibility, and quote sheets, using a static rate card and published rate adjustments instead of the buy-rate grid, spread policy, and profit sheets |
| `99_Setup_Operations` | Workflow, manual actions, data dictionary, QA matrix, version log |

The **Sample Scenario Pack** (Pro Edition) is a separate workbook containing paste-ready deals for the Internal Master (`32` scenarios) and Originator Version (`31` scenarios), expected benchmark outputs, and a coverage matrix spanning `39` dashboard alerts and formula paths.

### Free Core: Ratio Definitions and Core Formulas

```excel
LTV    = Loan Amount / As-Is Value
LTC    = Loan Amount / (Purchase Price + Rehab Budget)
LTP    = Loan Amount / Purchase Price          // shown for reference, no cap
LTARV  = Loan Amount / ARV

Flag   = IF(ratio <= Cap, "Pass", IF(ratio <= Cap + ExceptionBuffer, "Exception", "Fail"))   // ratios rounded to 6 decimals
Verdict = Fail if any flag is Fail; Exception Needed if any is Exception; Incomplete Inputs if every flag is N/A; otherwise Pass

BuyRate = INDEX(Grid, MATCH(FICO, FICOtiers, 1), MATCH(MAX(LTV, FirstLTVtier), LTVtiers, 1))   // blank cell -> "Check Risk Rules"
Spread  = NoteRate - BuyRate
SpreadStatus = IF(Spread < MinSpread, "Below Margin", "Valid")

ServicingFee  = Loan * (AnnualServicingFee / 12) * TermMonths
ShortInterest = Loan * (NoteRate / 360) * ShortInterestDays
NetFunding    = Loan - ShortInterest - ServicingFee
CashToClose   = MAX(0, PurchasePrice + RehabBudget - NetFunding)
LiquidityShortfall = MAX(0, CashToClose - VerifiedLiquidAssets)
LenderProfit  = Loan * Spread * (TermMonths / 12)          // internal estimate, not on the quote
```

### Pro Edition: Definitions and Eligibility Rules

- **Initial Advance & Ratio Bases:**
  $$\text{Initial Advance} = \text{Total Loan} - (\text{Rehab Budget} \times \text{Max Financed Share})$$
  **LTP** and **LTV** are tested on the Initial Advance, while **LTC** and **LTARV** are tested on the Total Loan. This is why the same deal shows a lower LTV in Pro than in Free Core.
- **Maximum Eligible Loan:** Minimum of the caps from every applicable leverage test and the policy maximum loan amount; the smallest cap is reported as the binding constraint.
- **R01 Loan Amount:** Inside the range is `Pass`; above maximum within tolerance is `Exception`; below minimum or beyond tolerance is `Fail`.
- **R02 Leverage (LTP, LTV, LTC, LTARV):** At or under cap is `Pass`; within buffer above cap is `Exception`; otherwise `Fail`. Non-applicable tests return `N/A`.
- **R03 FICO / R04 Experience:** At or above minimum is `Pass`; within buffer below minimum is `Exception`; otherwise `Fail`.
- **R05 Liquidity:**
  $$\text{Required Liquidity} = \text{Cash-to-Close} + (\text{Monthly Interest} \times \text{Reserve Months}) + (\text{Rehab Budget} \times \text{Contingency})$$
  A deficit inside the configured share of the requirement is `Exception`; larger is `Fail`.
- **R06 Margin (Internal Master):** Actual spread at or above floor is `Pass`; above absolute floor with management exceptions allowed is `Exception`; otherwise `Fail` (also `Fail` when no price exists). **R06 (Originator Version):** A published rate must exist and the Originator add-on must stay within the allowed range.
- **Status Arbitration:** `FAIL` > `EXCEPTION NEEDED` > `INPUT INCOMPLETE` > `PASS`. Rules dependent on whole-deal data return `Error` while required inputs are missing or invalid.
- **Short Interest:** Closing date to month-end (or next payment day), optionally including closing day; `Actual/360` or `30/360` day count; interest base follows the holdback interest rule (drawn balance or full loan).
- **Greenwich Margin:** Parameter interface only. Its business definition is not part of the shipped logic, and the default treatment is `Memo Only` (excluded from profit).

### Built-In Input Validation by Edition

| Field | Free Core | Pro Edition |
|---|---|---|
| Loan type | Dropdown | Dropdown from rules table; invalid text flagged `INVALID` |
| FICO | Whole number `300` to `850` | Whole number `300` to `850` |
| Term | Dropdown `12` / `18` / `24` months | Whole months `6` to `36` |
| Short interest | Days entered, `0` to `30` | Calculated from closing date and interest rules |
| Required fields | Not enforced; blank form shows `Incomplete Inputs` | Required / optional / N/A by loan type, purpose, and sizing mode; banner lists missing or invalid fields |
| Rehab / ARV for Bridge | Grey out automatically | Grey out via product flags |
| Unoffered price combination | `Check Risk Rules` | `No Price`, reported as failed R06 |
| Experience | Dropdown tier (informational) | Whole number of completed projects; drives R04 and rate adjustment |

### Compatibility, Protection, Browser Trial Scope & Known Limits

- **Zero VBA Macros:** Neither Excel edition uses VBA macros. Free Core documents optional manual hardening steps (hiding sheets via VBA properties, protecting workbook structure) that users perform themselves.
- **Excel Requirements:** **Free Core** uses classic functions only (`IF`, `IFERROR`, `INDEX`, `MATCH`, `MAX`, `ROUND`, `N`, `TRIM`, `TODAY`) with unprotected sheets and shaded input cells. **Pro Edition** requires **Excel 2021 or Microsoft 365** (`XLOOKUP`, `IFS`, `TEXTJOIN`); sheets ship protected with default passwords that you should change, and workbook-structure protection is a manual step documented on `99_Setup_Operations`.
- **Desktop Recalculation:** Open the workbooks in desktop Excel so formulas recalculate on open; static file previews that do not execute formulas may display blanks or zeros.
- **Seed Parameters:** Shipped parameters in both editions are illustrative; Pro's defaults are not client-confirmed pricing.
- **Browser Trial Implementation Scope:** The GitHub Pages trial (`https://hyvoid.github.io/loan-sizer-excel/`) demonstrates a representative sizing check using preset rules and a quick settlement preview. It intentionally omits editable buy-rate grids, saved deals, the printable term sheet, Pro's six-rule eligibility verdict, and the Originator Version separation.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the browser trial or either Excel edition, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask about loan programs, leverage caps, pricing grids, or cash-to-close](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest new loan programs, closing-cost rules, or quote outputs](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/loan-sizer-excel/issues/new?template=bug-report.yml) *(include your Excel version, edition, affected worksheet, and synthetic steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

_Privacy reminder: Share anonymized or sample data only. Never post real borrower names, property addresses, SSNs or tax IDs, credit reports, bank statements, internal buy rates, pricing grids, or live loan files in public Issues or Discussions._

*Disclaimer: This workbook is an analytical decision-support tool. It is not legal advice, lending advice, an underwriting approval, accounting guidance, a regulatory compliance certification, or an investment recommendation. Verify all assumptions, fee schedules, and lending guidelines before relying on any output.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Theseus Workshop Product Page](https://www.theseusworkshop.com/l/okqdlp?utm_source=github&utm_medium=GitHub%20README_About&utm_content=residential-transitional-loan)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

- **[real-estate-development-feasibility-excel](https://github.com/HyVoid/real-estate-development-feasibility-excel)** — Check whether a residential subdivision or townhouse build clears its land and build economics before approaching a lender for transitional financing.
- **[Real-Estate-Valuation-all-in-one-calculator](https://github.com/HyVoid/Real-Estate-Valuation-all-in-one-calculator)** — Evaluate fix-and-flips, BRRRR, rentals, and ground-up builds to decide whether a deal is worth financing.
- **[Multifamily-Value-Add-Acquisition-Model](https://github.com/HyVoid/Multifamily-Value-Add-Acquisition-Model)** — Test 5+ unit acquisitions against LTV, DSCR, and debt-yield loan caps.

---

## License

The repository contents (this README, documentation and images, browser trial source, and the **Free Core workbook** in `free/`) are released under the **Apache License 2.0**. See the repository [`LICENSE`](LICENSE) file for the complete terms.

The **Pro Edition workbooks** are not part of this repository. They are distributed separately through the Theseus Workshop product page under that page's purchase terms and are not covered by the Apache License 2.0.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your deal sizing and quoting clearer, smoother, and more rewarding.
