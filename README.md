# Schedule-Driven Construction Cash Curve Workbook (Excel Template — Free Core & Full Version): Gantt Schedule, Cash Flow Forecast, S-Curve, Diagnostics & Baseline Comparison

<img width="1920" height="828" alt="Construction Cash Flow Excel Template and S-Curve Dashboard Preview" src="https://github.com/user-attachments/assets/3dedcabb-bf31-4cc6-8f10-513988fa20ed" />

> **Practical construction project controls, simplified into a ready-to-use Excel workbook.** Turn your Schedule of Values (bid items) and planned job dates into a **DOT-style Gantt Schedule**, a **Time-Phased Planned-Value Cash Curve**, and an **Audited Project S-Curve** reconciled back to your contract total. Start with the **Free Core** (6 sheets) to build and audit your baseline plan, or step up to the **Full Version** (10 sheets + bundled `Sample_Data_Pack.xlsx`) for 23 automated data-quality checks, baseline-vs-revised schedule comparison, and a print-ready one-page management report.

![License: Apache 2.0 (Free Core, Browser Trial & Docs)](https://img.shields.io/badge/License-Apache%202.0%20(Free%20Core%2C%20Trial%20%26%20Docs)-blue.svg)
![Platform](https://img.shields.io/badge/Platform-Microsoft%20Excel%20365%20%7C%20Browser%20Trial-informational.svg)
![Tool Type](https://img.shields.io/badge/Tool-Construction%20Schedule%20%26%20Cash%20Flow%20Analysis-success.svg)

> **Try the workflow:** [Open the interactive browser trial](https://hyvoid.github.io/Construction-Cash-Flow-schedule/) — Explore a representative schedule-driven cash-curve workflow in your browser in about 2 minutes. This trial experience demonstrates how bid dates and allocation rules shape a planned-value S-curve; it does **not** include the full calculation workbook, local project saving, audit guardrails, or extended analysis modules of the Excel editions.
>
> **Use the Excel workbook:** Both the **Free Core ($0)** and the **Full Version** are available on the same [Theseus Workshop product page](https://theseusworkshop.com/l/cfiphb):
> - **Free Core Workbook (`.xlsx` — Free / $0):** Order directly for **$0** on [Theseus Workshop](https://theseusworkshop.com/l/cfiphb). *Store checkout not convenient?* Leave your **email address** and **this repository name (`Schedule-Driven-Construction-Cash-Curve-Workbook`)** in [GitHub Discussions](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) to request an alternative Google Sheets download link (sent within 24 hours).
> - **Full Version Workbook (`.xlsx` + `Sample_Data_Pack.xlsx`):** Select the Full Version on [Theseus Workshop](https://theseusworkshop.com/l/cfiphb) to get everything in Free Core plus four read-only analysis and reporting sheets (`05_DIAGNOSTICS`, `06_BASELINE`, `07_SCENARIO`, `08_REPORT`) and the bundled `Sample_Data_Pack.xlsx`.

**Before you start**

- Requires **Microsoft 365 or Excel 2021+** (the core engine uses dynamic-array functions such as `LET`, `LAMBDA`, `MAKEARRAY`, `BYCOL`, `SCAN`, `TAKE`, and `HSTACK`). Earlier Excel and older WPS builds return `#NAME?`. No macros, add-ins, or external connections.
- One project per workbook file. Capacity: **200 bid items** and **208 weekly or monthly periods**.
- The "cash curve" models **planned value by period**, driven by your bid amounts and dates. It does not model payment terms, retainage, billing lag, actual costs, or actual cash receipts.
- *(Full Version)* The baseline is a **static snapshot you paste as values** (one baseline stored at a time; no automatic revision history). Comparison charts and the one-page report chart display the **first 60 periods**, while all tables cover all 208.

---

## Browser Demo vs. Free Core vs. Full Version at a Glance

The **Browser Demo** (GitHub Pages) is a limited trial experience designed to help you understand how schedule-driven cash curves behave before downloading a workbook; it is not a full Excel edition. Both **Excel editions** share the exact same calculation engine (`02_ENGINE`) and core dashboards—the **Full Version** adds four read-only diagnostics, baseline comparison, and reporting sheets plus the bundled `Sample_Data_Pack.xlsx` without altering the core engine.

| Capability / Component | Browser Demo *(Trial Experience)* | Free Core (`.xlsx`) | Full Version (`.xlsx` + `Sample_Data_Pack.xlsx`) |
|---|:---:|:---:|:---:|
| **Best For** | Exploring a representative workflow in ~2 minutes | Building & auditing schedules on real jobs | Revising schedules, auditing dirty pastes & executive briefings |
| **Privacy / Offline Use** | Runs in browser *(use sample/synthetic data only)* | **100% Offline** on your PC | **100% Offline** on your PC |
| **Save & Reuse Projects** | Session-only browser sandbox | Unlimited local copies | Unlimited local copies |
| **Core 6 Sheets** (`START_HERE`, `00_CONFIG`, `01_INPUT`, `02_ENGINE`, `03_MODULE_A`, `04_MODULE_B`) | Representative web logic only | Included | Included |
| **DOT-Style Gantt Schedule, Planned-Value Curve, S-Curve & Peak Period Callout** | Basic screen preview | Included | Included |
| **Weekly / Monthly Scale & Linear Pro-Rata / Lump-Sum Allocation Toggles** | Interactive preview | Included | Included |
| **Row Input Guard (`BLOCKED`) & Reconciliation Badge (`AUDIT PASS / FAILED`)** | Basic preview check | Included | Included |
| **23 Automated Data-Quality, Reconciliation & Schedule Checks + Guided Fix List (`05_DIAGNOSTICS`)** | — | — | **Included** |
| **Static Baseline Snapshot Store with Formula & Consistency Checks (`06_BASELINE`)** | — | — | **Included** |
| **Baseline vs. Revised Comparison, Period Impact Table & Item Change Register (`07_SCENARIO`)** | — | — | **Included** |
| **Print-Ready One-Page Letter Management Report with Automated Insights (`08_REPORT`)** | — | — | **Included** |
| **Bundled `Sample_Data_Pack.xlsx`** (13 paste-ready test & showcase scenarios) | Sample web preset only | — | **Bundled** |
| **License / Access Terms** | Apache 2.0 *(source code)* | Apache 2.0 *(Free / $0)* | Commercial *(one-time purchase)* |

**Access both Excel editions on one page:** [Theseus Workshop — Free Core ($0) & Full Version](https://theseusworkshop.com/l/cfiphb)

<!-- Additional workbook preview screenshots (Full Version sheets) -->
<details>
<summary><strong>Preview additional Full Version dashboards & analysis sheets</strong></summary>

<br />

<img width="1920" height="890" alt="Full Version Workbook Preview — Diagnostics and Scenario Analysis View 1" src="https://github.com/user-attachments/assets/35490f90-3203-4319-8113-fd25cbebaff1" />

<br />

<img width="1920" height="890" alt="Full Version Workbook Preview — Scenario Comparison and Executive Report View 2" src="https://github.com/user-attachments/assets/592ae429-cee7-4f41-9d0a-b144ec6ce166" />

</details>

---

## What It Helps You Track

*Note: The Browser Trial Experience demonstrates a simplified view of the schedule-to-curve allocation logic below. Complete bid-table auditing, local file reuse, printable dashboards, and all Full Version diagnostics and baseline comparisons require the Excel workbook.*

### Core schedule and cash curve (Free Core & Full Version)

| User question / problem | What the workbook handles | Result or decision supported |
|---|---|---|
| *When does each bid item run, and which trades overlap?* | Bid items with planned start and completion dates are placed on one common weekly or monthly timeline. | A bar-chart schedule (`03_MODULE_A`) with period and cumulative planned progress %. |
| *How much planned value falls in each week or month, and when is the peak?* | Every bid amount is spread across the periods in which the item is active. | Period value, cumulative value, cumulative % and a **peak period value** callout (`04_MODULE_B`). |
| *Does the curve still add up to the signed contract value?* | Continuous reconciliation of bid total vs. time-phased total, plus a check that cumulative progress ends at 100%. | An **`AUDIT PASS` / `AUDIT FAILED`** badge on the engine and dashboards. |
| *Should value be spread over the work period or released at completion?* | A single setting switches between linear pro-rata and lump-sum at completion. | The same data produces either curve without editing formulas. |
| *Weekly or monthly reporting?* | One setting regenerates the timeline and allocation matrix. | A 14-week job and an 18-month job use the same file. |
| *Is a bad row quietly poisoning the forecast?* | Row-level guard on every bid line: missing description, amount not above zero, missing dates, finish before start. | A `BLOCKED` reason beside the offending row in `01_INPUT`. |
| *Where is the plan at the schedule data date?* | A data date drives a current-period marker. | Current-period marker and cumulative planned progress % at the data date. |
| *Can I reuse this on the next bid?* | All inputs live on `00_CONFIG` and `01_INPUT`; nothing downstream is hard-coded. | Clear inputs, paste the next schedule of values, re-check the audit badge. |

### Diagnostics, baseline comparison & reporting (Full Version)

| User question / problem | What the workbook handles | Result or decision supported |
|---|---|---|
| *Which rows never reach the curve?* | Detects rows with data but no Item Code, and totals the bid amount sitting on them. | Count and dollar value of silently ignored input, with the exact row identified (`05_DIAGNOSTICS`). |
| *The audit says PASS. Is the data still wrong?* | 23 checks (10 input-quality, 8 calculation-reconciliation, 5 schedule diagnostics), each rated `ERROR` / `WARN` / `INFO` / `PASS`. | Overall diagnostic status plus counts of errors, warnings, and notices. |
| *What exactly is wrong, where, and how do I fix it?* | Row scan of `01_INPUT` that builds a guided fix list. | Up to 20 listed issues with cell location, severity, issue text, and recommended fix. |
| *The schedule slipped. What did it do to the project?* | Compares a pasted baseline snapshot against the live engine (`06_BASELINE`, `07_SCENARIO`). | Baseline vs. revised start, finish, duration, item count, total value, peak period, and 50%-value milestone date. |
| *Which periods gained or lost value?* | Period-by-period comparison on one common time axis. | Per-period value delta, cumulative % for both versions, and gap in percentage points. |
| *Which bid items changed?* | Item register matched by Item Code. | Flags `UNCHANGED`, `DATES CHANGED`, `AMOUNT CHANGED`, `DATES + AMOUNT`, or `NEW ITEM`, plus removed baseline items. |
| *Can I trust the comparison?* | Snapshot consistency check, formula-in-baseline check, and axis-alignment check. | Refuses to display invalid deltas (`AXIS MISMATCH`, `BASELINE INCONSISTENT`) instead of showing misleading numbers. |
| *How do I brief management in five minutes?* | KPI tiles, automated descriptive insights, value milestones, top 5 largest and longest items (`08_REPORT`). | A one-page, Letter-size printable report with an audit status badge. |

---

## Quick Start Workflow

> **Browser Trial vs. Excel Workbook:** You can preview the core concept behind Steps 1, 2, and 5 (changing timeline scale, switching allocation rules, and observing how schedule dates reshape the S-curve) in the [Interactive Browser Trial](https://hyvoid.github.io/Construction-Cash-Flow-schedule/). Full bid-table pasting, row validation, audit reconciliation, local file saving, and all Extended Workflow steps (Steps 6–9) take place in the Excel workbook.

### Core workflow (Free Core & Full Version)

1. **Set the job rules (`00_CONFIG`).** Choose currency symbol, **Weekly** or **Monthly** timeline, allocation rule (**1 = linear pro-rata**, **2 = lump-sum at completion**), reconciliation tolerance, and warning threshold. *Every downstream formula follows these cells.*
2. **Enter the Schedule of Values (`01_INPUT`).** Fill the project header, then paste bid items (item code, description, amount, planned start, planned completion) into `B10:G209` using **Paste Special > Values**. *The engine rebuilds the timeline and allocation matrix automatically.*
3. **Clear every row guard.** Fix each row marked `BLOCKED` in column J before reading a dashboard.
4. **Confirm the audit badge reads `AUDIT PASS`.** This confirms allocated value matches the bid total within tolerance and cumulative progress converges on 100%. Do not issue a report showing `AUDIT FAILED`.
5. **Read and export the core dashboards.** Use `03_MODULE_A` for trade sequencing and planned progress, and `04_MODULE_B` for period value, peak period, and the S-curve. Export to PDF for owners, lenders, or reviewers.

### Extended workflow (Full Version only)

6. **Run full diagnostics (`05_DIAGNOSTICS`).** Resolve every `ERROR`, review each `WARN`, and follow the guided fix list for row-level problems. The core `AUDIT PASS` badge is necessary, not sufficient.
7. **Capture the agreed baseline (`06_BASELINE`).** Copy `02_ENGINE!A15:E214` and paste as values into `06_BASELINE!B12`; copy `02_ENGINE!I7:HH9` and paste as values into `06_BASELINE!I12`. Capture both blocks in the same sitting and confirm `SNAPSHOT CONSISTENT`.
8. **Revise the schedule and analyze impact (`01_INPUT` → `07_SCENARIO`).** Update dates, amounts, or items in `01_INPUT`, then review `07_SCENARIO` for the change summary, key indicators, curve comparison, period impact table, and item change register.
9. **Print or export the executive summary (`08_REPORT`).** Formatted for a single Letter-size page; export to PDF for owners, lenders, or management meetings.

---

## The Business Logic & Methodology

### The Industry Logic Behind Construction Cash Flow (and 3 Costly Blind Spots)

If you have ever won a profitable job on paper — only to feel a sudden working-capital squeeze halfway through construction — you have already encountered a core operational principle of construction project finance:

> **Planned work value follows overlapping trade schedules, not flat calendar averages.**

Whether you are an independent contractor managing your first commercial build, a small business owner wearing five hats, or a project manager stepping up to larger bids, hand-built spreadsheets routinely fail because of **three predictable blind spots**:

#### 1. The "Flat Average" Blind Spot (Why Dividing by Months Hides the Peak)

Consider an illustrative **$600,000, 6-month project**. Dividing evenly across the calendar suggests **$100,000 per month** in planned work value.

In real construction, planned value almost always moves along a **Construction S-Curve**:

- **Early Phase (Mobilization & Permits):** Light activity and slower value buildup.
- **Middle Phase (Peak Trade Overlap):** Sitework, concrete, framing, and MEP rough-in run side by side. In an example of this size, a single peak month can carry **$180,000–$220,000** in planned value, driving heavy labor, subcontractor, and material float.
- **Late Phase (Finishes & Punch List):** Activity tapers down toward 100% completion.

When you plan with flat monthly averages, you miss the **peak period** until subcontractor invoices are already sitting on your desk. **How this workbook addresses it:** `02_ENGINE` spreads each bid item across its exact active periods and `04_MODULE_B` highlights the resulting **peak period value** and cumulative S-curve automatically.

#### 2. The "Two-File Drift" Blind Spot (Schedule Here, Cash Curve There)

On an active jobsite, start dates slip and change orders happen. When your Gantt schedule lives in one workbook and your cash forecast lives in another, pushing *"Foundation"* back by two weeks never updates your time-phased curve. Within a month, your schedule tells one story, your cash sheet tells another, and working-capital decisions rely on stale numbers. **How this workbook addresses it:** Both the bar-chart schedule (`03_MODULE_A`) and the planned-value cash curve (`04_MODULE_B`) read from one shared engine (`02_ENGINE`) fed by `01_INPUT`, so a date change updates both views simultaneously.

#### 3. The "Smooth Fake Curve" Blind Spot (Visuals That Hide Broken Math)

Dragging formulas manually across 20+ weekly or monthly columns is tedious and fragile. One missed cell, shifted reference, or uncoded bid item can quietly drop an illustrative **$25,000** from your curve — or double-count a milestone. The chart still *looks* like a clean S-curve until an owner, lender, or senior reviewer notices the time-phased numbers no longer add up to 100% of the contract. **How this workbook addresses it:** The core engine continuously reconciles allocated totals against the contract total (`AUDIT PASS / AUDIT FAILED`), while the Full Version's `05_DIAGNOSTICS` runs 23 additional checks to surface skipped rows, text dates, and capacity truncation.

---

### Why Understanding the Theory Is Easy — But Building It Yourself Breaks Down

Once you see those three blind spots, the principle sounds deceptively simple: *"Just spread each bid item's dollar value across the weeks or months it runs, and sum each column."*

In practice, DIY spreadsheets break down because **7 interacting factors** have to stay synchronized at the same time:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet | How This Workbook Handles It |
| :--- | :--- | :--- |
| **1. Partial Period Overlaps** | A task running from *Jan 24 to Mar 5* touches 3 calendar months (or 7 weeks). Manual `IF` formulas frequently miscount boundary days or drop partial periods. | Evaluates strict interval-overlap logic (`Period End >= Item Start` AND `Period Start <= Item Finish`) across every item and period. |
| **2. Weekly vs. Monthly Boundaries** | Switching a 14-week job to an 18-month job forces you to rebuild column headers, date math (`+7` vs. `EOMONTH`), and chart ranges from scratch. | One setting in `00_CONFIG` regenerates the timeline and recalculates the allocation matrix without editing formulas. |
| **3. Different Value-Release Rules** | Some jobs spread value linearly across active periods; milestone-heavy tasks release 100% at completion. Hardcoding one rule breaks when contract terms differ. | Switches centrally between **Rule 1 (Linear Pro-Rata)** and **Rule 2 (Lump-Sum at Completion)** on `00_CONFIG`. |
| **4. Dynamic Project Scaling** | Adding 15 new bid rows or extending the finish date by 2 months silently breaks fixed `SUM` ranges and leaves rows outside the S-curve. | Modern Excel dynamic arrays (`MAKEARRAY`, `SCAN`, `BYCOL`) recalculate across active items and periods up to 200 items and 208 periods. |
| **5. Value-Based Progress Weights** | Calculating planned progress (%) alongside period dollar values usually requires maintaining a second parallel weighting table. | Automatically calculates value-based period progress (`period value / bid total`) from `0%` to `100%`, while displaying an optional *Manual Weight %* column for side-by-side reference. |
| **6. Dirty Input Protection** | One accidentally inverted date (`Finish < Start`), missing amount, blank description, or missing Item Code can silently poison downstream sums. | Free Core flags malformed rows as `BLOCKED` in `01_INPUT`; Full Version adds 23 checks in `05_DIAGNOSTICS` to catch uncoded rows, duplicates, text dates, and timeline overflow. |
| **7. Audited Bid Reconciliation** | Rounding or dropped rows cause time-phased totals to drift from the signed contract value — undermining credibility with owners or lenders. | Continuously verifies `|Bid Total - Allocated Total| <= tolerance` and `Final Cumulative % = 100%` (within `0.01%`), outputting a clear **`AUDIT PASS` / `AUDIT FAILED`** badge. |

---

### Everyday DIY Spreadsheets vs. This Workbook

| Real-World Challenge | Common DIY / Manual Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Spotting Peak Demand** | Dividing contract value by months hides mid-project trade overlap until cash flow tightens. | **Peak Period Callout (`04_MODULE_B`):** Calculates planned value per active period and pinpoints the week or month with the highest planned value. |
| **Updating After Schedule Slips** | Moving a start date in a schedule tab requires manually re-editing or re-dragging cash columns in another tab or file. | **Single-Engine Recalculation (`02_ENGINE`):** Edit dates once in `01_INPUT`; the Gantt schedule, period values, and S-curve recalculate together (dates remain user-controlled inputs). |
| **Tracking What Changed** | Comparing a revised schedule against the original plan manually makes it difficult to verify which items shifted or which periods gained/lost value. | **Baseline vs. Revised Analysis *(Full Version)*:** Stores a user-pasted static baseline snapshot (`06_BASELINE`) and calculates period deltas and item-level changes (`07_SCENARIO`). |
| **Catching Dirty Pasted Data** | Dropped rows, duplicate codes, or text-formatted dates can go unnoticed inside charts that still appear smooth. | **Layered Auditing:** Core row guards + reconciliation badge (Free Core), extended with 23 automated diagnostic checks and a guided fix list (`05_DIAGNOSTICS`, Full Version). |
| **Presenting to Owners & Lenders** | Formatting working calculation tabs for review takes extra time and risks exposing broken links or inconsistent totals. | **Clean Printable Dashboards:** Dedicated Gantt & S-Curve views (`03_MODULE_A`, `04_MODULE_B`) plus a Letter-size one-page executive summary (`08_REPORT`, Full Version). |

---

### Core Rules the Engine Applies

- **Single source of truth:** Instead of maintaining separate schedule and finance spreadsheets, your bid-item register and planned dates (`01_INPUT`) feed one calculation engine (`02_ENGINE`), which drives every downstream view.
- **Active period test:** An item is active in a period when `Period End >= Item Start` and `Period Start <= Item Finish`. Partial overlaps at either end count.
- **Rule 1 — Linear pro-rata:** `Item amount / number of active periods` allocated equally to each active period.
- **Rule 2 — Lump-sum at completion:** 100% of the item amount allocated to the period containing the completion date.
- **Reconciliation:** `|Bid total - Allocated total| <= tolerance` **and** `|Final cumulative % - 100%| <= 0.01%`.
- **Weights:** Period progress is value-based (`period value / bid total`). The optional *Manual Weight %* column is displayed beside each item for reference only and does not alter the curves.

### Why the Full Version Adds Diagnostics and Snapshot Comparison

- **One engine, one snapshot:** The **Revised** schedule is always the live `02_ENGINE` output, while the **Baseline** is a static value snapshot copied from that same engine. Because there is no second allocation engine, baseline and revised curves can never be calculated by conflicting rules.
- **A passing audit is not the same as clean data:**
  - *Rows without an Item Code:* The engine keys every row on Item Code. A row with an amount but no code is skipped while the remaining rows can still balance to `AUDIT PASS`. `05_DIAGNOSTICS` flags the count and dollar total of skipped rows.
  - *Timeline truncation:* Timelines cap at 208 periods. Under linear allocation, a schedule exceeding 208 periods is compressed into the available periods and still balances to `AUDIT PASS`. `05_DIAGNOSTICS` compares periods required vs. capacity (reproduced in sample scenario S07).
  - *Text dates & manual weights:* Dates pasted as text are caught rather than silently misallocated, and any manual weights entered are flagged as informational notices.
- **Guardrails on baseline comparison (`07_SCENARIO`):** Baseline and revised values are matched by **period start date** across a combined axis. If granularity changed or a weekly start date shifted off-grid so totals no longer reconcile on the common axis, status reads `AXIS MISMATCH` and invalid deltas are withheld. Snapshots containing formulas or internal mismatches are likewise blocked.
- **Descriptive insights, not forecasts (`08_REPORT`):** Automated narrative sentences describe the planned profile — peak period, share of value in the top 3 periods, 25% / 50% / 75% milestones, and early / middle / late third splits — without claiming to predict actual cash receipts.

| Severity (`05_DIAGNOSTICS`) | Meaning |
|---|---|
| `ERROR` | Dashboard numbers may be wrong or incomplete. Fix before reporting. |
| `WARN` | Possible problem or unusual schedule structure. Confirm it is intended. |
| `INFO` | Informational notice; no action required unless unexpected. |
| `PASS` | Check passed. |

---

## Who Uses It, Where It Applies & Included Sample Pack

**Users**

- **Solo contractors and small-to-midsize general contractors:** See when subcontractor payouts and material float will peak before signing or mobilizing.
- **Estimators and pre-construction leads:** Test whether a bid timeline creates a mid-project funding squeeze and validate pasted bid data from multiple sources *(extended diagnostics in Full Version)*.
- **Project managers, schedulers, and contract administrators:** Keep schedules and planned-value curves synchronized, track change orders against an agreed baseline *(Full Version)*, and brief owners, lenders, or senior management.

**Supported scenarios**

- Highway, civil, site-work, and commercial projects organized around a Schedule of Values (bid items).
- Single projects with up to 200 bid items and up to 208 weekly or monthly periods.
- DOT-style progress-schedule bar charts *(the layout follows the NCDOT bar-chart convention; it does not assert compliance with any agency's specific submittal rules)*.
- *(Full Version)* Schedule slips, recoveries, scope/change-order revisions against a baseline, and rapid auditing of mixed-quality pasted bid tables.

**Out of scope**

- Activity logic, dependencies, critical-path method (CPM) scheduling, or resource leveling (dates are user inputs).
- Actual cost tracking, earned value management, payment applications, retainage, or billing lag.
- Multiple stored baselines or an automatic revision log (save a file copy to archive prior baselines).
- Multi-project portfolios inside one workbook.

> **Honest Scope Check:** This is a focused spreadsheet tool, not a replacement for Primavera P6, QuickBooks, an accounting system, or a full construction ERP.

### Bundled `Sample_Data_Pack.xlsx` (Full Version)

`Sample_Data_Pack.xlsx` is **bundled and delivered with the Full Version**. It includes **13 paste-ready sample scenarios** designed to demonstrate workflows and trigger specific diagnostic and comparison states:

- Clean baseline, weather slip, and scope change
- Dirty paste with seven classic data errors
- Winter-shutdown gap and mid-project data date
- Monthly lump-sum configuration and timeline overflow (>208 periods, S07)
- Partial manual weights and a date shift that triggers `AXIS MISMATCH`
- 24-item showcase project (baseline + revision pair) and a 190-item stress test

Each scenario lists the configuration settings to apply and the alerts or comparison outputs to expect.

---

## Technical Details

<details>
<summary><strong>Expand technical reference: workbook architecture, data flow, dynamic-array patterns, diagnostics & limits</strong></summary>

### Workbook Architecture (6 Free Core Sheets + 4 Full Version Sheets)

The core uses a layered **Control → Input → Single Calculation Engine → Views** architecture so `02_ENGINE` remains the Single Source of Truth (SSOT). All Full Version sheets only read from the core — they never write back or build a second allocation engine.

| Sheet | Edition | Layer | Primary User | Core Responsibility |
|---|---|---|---|---|
| `START_HERE` | Free Core | Guide | All users | Operating steps and limits |
| `00_CONFIG` | Free Core | Control | Model maintainer / analyst | Central parameters and audit thresholds |
| `01_INPUT` | Free Core | Input | Project manager / estimator | Project metadata, bid-item table, row guard, duration & weight |
| `02_ENGINE` | Free Core | Calculation | Core engine (SSOT) | Timeline, allocation matrix, aggregation, reconciliation |
| `03_MODULE_A` | Free Core | Presentation | PM / superintendent / reviewer | Bar-chart schedule, period and cumulative planned progress |
| `04_MODULE_B` | Free Core | Presentation | Management / owner / finance | Planned period value, S-curve, peak period value |
| `05_DIAGNOSTICS` | Full Version | Diagnostics | Estimator / contract admin | 23 checks, guided fix list (up to 20 items), row scan, item allocation check |
| `06_BASELINE` | Full Version | Snapshot store | Project manager / scheduler | Static baseline: items block and period block (paste values only) |
| `07_SCENARIO` | Full Version | Analysis | Project manager / leadership | Baseline vs. revised: indicators, curves, period impact, item change register |
| `08_REPORT` | Full Version | Presentation | Executive / owner / lender | Print-ready one-page Letter management report |

```text
                    External Bid / Schedule Data
                              │
                              ▼
                 ┌──────────────────────────┐
                 │       01_INPUT           │◄── 00_CONFIG (Currency, Scale,
                 │   Bid Items & Dates      │    Allocation Rule, Tolerance)
                 └────────────┬─────────────┘
                              │
                              ▼
        ┌───────────────────────────────────────────┐
        │                02_ENGINE                  │
        │  Unified Timeline · Allocation Matrix     │
        │  Period Aggregation · Audit Reconciliation│
        └───────────────────┬───────────────────────┘
                            │
        ┌───────────────────┼───────────────────┬──────────────────────┐
        ▼                   ▼                   ▼                      ▼
┌───────────────┐   ┌───────────────┐   ┌────────────────┐   ┌──────────────────┐
│ 03_MODULE_A   │   │ 04_MODULE_B   │   │ 05_DIAGNOSTICS │   │ 08_REPORT (Full) │
│ (Free Core)   │   │ (Free Core)   │   │ (Full Version) │   │ One-Page Summary │
│ Gantt/Progress│   │ Value/S-Curve │   │ 23 Checks/Fixes│   └──────────────────┘
└───────────────┘   └───────────────┘   └────────────────┘
                                                │
                            ┌───────────────────┘
                            ▼
                    ┌──────────────────┐     ┌──────────────────────┐
                    │ 07_SCENARIO      │◄────│ 06_BASELINE (Full)   │
                    │ (Full Version)   │     │ Static Value Snapshot│
                    │ Delta & Register │     └──────────────────────┘
                    └──────────────────┘
```

### Core Data Flow

```text
Configuration (00_CONFIG)
          │
          ▼
Input & Row Guard (01_INPUT)
          │
          ▼
Timeline Generation (02_ENGINE)
          │
          ▼
Item × Period Allocation Matrix
          │
          ├──────────────────┬────────────────────┐
          ▼                  ▼                    ▼
  Progress View      Cash/Value View     Diagnostics & Scenario
  (03_MODULE_A)      (04_MODULE_B)      (05–08 Full Version)
          │                  │
          └────────┬─────────┘
                   ▼
         Audit / Reconciliation
      (AUDIT PASS / AUDIT FAILED)
```

### `00_CONFIG` — Configuration Parameters

| Parameter | Purpose | Example |
|---|---|---|
| `CFG_CURRENCY` | Reporting currency symbol | `$` |
| `CFG_TIME_SCALE` | Timeline granularity (`Weekly` or `Monthly`) | `Weekly` |
| `CFG_ALLOC_RULE` | Time-phasing method (`1` linear pro-rata, `2` lump-sum at completion) | `1` |
| `CFG_ROUND_TOLER` | Maximum accepted `\|bid - allocated\|` in currency units | `0.01` |
| `CFG_WARN_LIMIT` | Variance above this but within tolerance is flagged for review | `0` |

### `01_INPUT` — Project Metadata, Bid Table & Row Guard

Project-level metadata includes `Project_Name`, `Contract_Number`, `County_Location`, `Contractor_Name`, and `Schedule_Data_Date`.

Bid-item columns: `Bid_Item_Code`, `Bid_Item_Description`, `Bid_Item_Amount`, `Planned_Start_Date`, `Planned_Completion_Date`, and optional `Manual_Weight_Pct` (informational only). Derived columns: `Calculated_Duration_Days`, `Calculated_Weight_Pct`, and `Row_Validation_Status`.

A row is flagged `BLOCKED` on the first failing test in this order:

```text
Missing description?
        ├── YES → BLOCKED ("Item description missing")
        ▼
Amount <= 0 or missing?
        ├── YES → BLOCKED ("Amount must be > 0")
        ▼
Start or completion date missing / not a real Excel date?
        ├── YES → BLOCKED ("Start/end date missing")
        ▼
Completion < Start?
        ├── YES → BLOCKED ("Completion before start")
        ▼
      VALID
```

### `02_ENGINE` & `04_MODULE_B` — Representative Dynamic-Array Formula Patterns

The core calculation engine generates a `SEQUENCE`-based timeline (capped at 208 periods; weekly periods step 7 days from the earliest start, monthly periods start on the 1st of each month), builds the item-by-period allocation matrix via `MAKEARRAY`, sums each period via `BYCOL`, accumulates the S-curve via `SCAN`, and reshapes horizontal outputs into the vertical table on `04_MODULE_B` using `TRANSPOSE` and `HSTACK`.

*(Note: Cell addresses below illustrate the formula pattern; refer to the live sheet formulas in your workbook for exact row offsets.)*

```excel
/* Period sequence & dynamic Weekly / Monthly period start dates */
=SEQUENCE(1, n_periods, 1, 1)

=LET(
    p_seq, period_seq,
    scale, '00_CONFIG'!$C$4,
    IF(
        scale="Weekly",
        min_start + (p_seq - 1) * 7,
        EDATE(DATE(YEAR(min_start), MONTH(min_start), 1), p_seq - 1)
    )
)
```

```excel
/* Column aggregation, cumulative S-curve, and cumulative progress % */
=BYCOL(alloc_matrix, LAMBDA(col, SUM(col)))
=SCAN(0, period_vals, LAMBDA(prev, curr, prev + curr))
=IF(total_val > 0, cum_vals / total_val, 0)
```

```excel
/* Horizontal-to-vertical management table projection on 04_MODULE_B */
=LET(
    p_labels, IF(scale="Weekly", "Week ", "Month ") & TRANSPOSE(period_seq),
    date_ranges, TEXT(TRANSPOSE(p_starts), "yyyy-mm-dd") & " ~ " & TEXT(TRANSPOSE(p_ends), "yyyy-mm-dd"),
    HSTACK(p_labels, date_ranges, TRANSPOSE(period_vals), TRANSPOSE(cum_vals), TRANSPOSE(cum_pcts))
)
```

### Core Audit Reconciliation Logic

```text
                ┌─────────────────────────┐
                │   Original Bid Total    │
                └────────────┬────────────┘
                             ▼
                ┌─────────────────────────┐
                │   Time-Phased Total     │
                └────────────┬────────────┘
                             ▼
                ┌─────────────────────────┐
                │ |Variance| <= Tolerance │
                │        (00_CONFIG)      │
                └────────────┬────────────┘
                             ▼
                ┌─────────────────────────┐
                │ |Final Cum % - 100%|    │
                │       <= 0.01%          │
                └────────────┬────────────┘
                    ┌────────┴────────┐
                    ▼                 ▼
               AUDIT PASS       AUDIT FAILED
```

### Full Version Sheets (`05_DIAGNOSTICS` – `08_REPORT`)

- **`05_DIAGNOSTICS` — 23 Automated Checks:**
  - *Input quality (10 checks, rows 10–209 of `01_INPUT`):* rows with data but no Item Code; amount sitting on uncoded rows; duplicate codes; missing description; amount missing or `<= 0`; missing/non-date start or completion; completion before start; manual weights entered; rows blocked by the core row guard.
  - *Calculation reconciliation (8 checks):* all typed amounts vs. engine bid total; bid total vs. allocated total; sum of period values; final cumulative value; final cumulative %; sum of period weights; per-item allocation discrepancy; periods needed vs. 208-period capacity.
  - *Schedule diagnostics (5 checks):* items finishing before data date; items exceeding a configurable share of project span (default 75% — the only editable cell on the sheet); idle periods; data date outside project window; rows used vs. 200-row capacity.
- **`06_BASELINE` — Capture Ranges & Status:**
  - Items block: copy `02_ENGINE!A15:E214` → paste as values into `06_BASELINE!B12`.
  - Periods block: copy `02_ENGINE!I7:HH9` → paste as values into `06_BASELINE!I12`.
  - Status values: `SNAPSHOT CONSISTENT`, `NO SNAPSHOT`, `SNAPSHOT CONTAINS FORMULAS - paste as values`, `INCONSISTENT ...`.
- **`07_SCENARIO` — Comparison Logic:**
  - Revised values read live from `02_ENGINE`; baseline values read from `06_BASELINE`.
  - Periods matched by period start date (`SUMIFS`); items matched by exact text Item Code (`MATCH`).
  - Status values: `NO BASELINE`, `BASELINE INCONSISTENT`, `AXIS MISMATCH`, `NO CHANGE`, `SCHEDULE CHANGED`.
- **`08_REPORT` — Executive Summary:**
  - KPI tiles, four generated descriptive insight sentences, 25% / 50% / 75% value milestones, combined column-and-line chart, top 5 bid items by amount, and top 5 by duration. Page setup: Letter, portrait, fit to 1 page.

### Implementation Notes & Limitations

- Core engine requires **Microsoft 365 or Excel 2021+** (dynamic arrays). Full Version sheets use classical functions (`SUMPRODUCT`, `SUMIFS`, `INDEX`, `MATCH`, `COUNTIF`, `TEXT`, `EDATE`, plus `ISFORMULA`).
- The **Browser Trial Experience** (GitHub Pages) is a lightweight client-side demonstration of the schedule-to-curve logic; it is separate from the Excel calculation engine and does not implement the full 200-item / 208-period workbook, row guards, or Full Version modules.
- Dates must be real Excel dates, not text strings.
- Rows without an Item Code are not read by `02_ENGINE` (`05_DIAGNOSTICS` flags them and totals their value, but does not auto-repair them).
- Manual weights are informational only; curves are strictly amount-based.
- Charts on `04_MODULE_B`, `07_SCENARIO`, and `08_REPORT` bind to fixed ranges (first 60 periods on `07_SCENARIO` and `08_REPORT`; verify the series range on `04_MODULE_B` for very long timelines).
- One baseline snapshot stored at a time. Save a separate workbook copy to archive earlier baselines.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions, workflow fit & Free Core link requests:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions) *(to request the Free Core Google Sheets download link, leave your **email address** and **this repository name**)*
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the product issue form](https://github.com/HyVoid/Schedule-Driven-Construction-Cash-Curve-Workbook/issues/new?template=bug-report.yml) *(include your edition, affected sheet, Excel version, and steps to reproduce)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

### Privacy & Safe Examples

Do not publish customer, supplier, employee, owner, contractor, transaction, payment, bid-pricing, or other confidential business information in public GitHub Issues or Discussions. Do not attach unredacted accounting exports, bank statements, invoices, contracts, bid documents, credentials, or complete operational datasets.

Use synthetic or anonymized examples wherever possible (such as the synthetic scenarios included in `Sample_Data_Pack.xlsx`). If a real-world case is necessary, remove direct and indirect identifiers and commercially sensitive values. Column names, fabricated sample rows, approximate row counts, exact error messages, and expected-versus-actual results are usually enough to reproduce a problem.

For any free browser-based trial, do not upload production data until you have independently reviewed the trial's current privacy and data-handling information and confirmed that its use is appropriate. This README does not claim that browser data is processed only on your device or is never transmitted or retained.

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool (Free Core $0 & Full Version):** [Theseus Workshop Product Page](https://theseusworkshop.com/l/cfiphb)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

Related tools supporting adjacent stages of construction estimating, crew planning, and project execution:

- **[commercial-hvac-plumbing-bid-estimator](https://github.com/HyVoid/commercial-hvac-plumbing-bid-estimator)** — Build the defensible, auditable bid price that becomes the Schedule of Values entered into this cash curve workbook.
- **[crew-scheduling-excel-template](https://github.com/HyVoid/crew-scheduling-excel-template)** — Forecast field crew demand and staffing gaps across a 12-month horizon when project dates shift and overlap.
- **[project-time-tracking-excel-template](https://github.com/HyVoid/project-time-tracking-excel-template)** — Track labor cost allocation and profitability across active projects against your baseline plan.
- **[workforce-planning-payroll-excel-dashboard](https://github.com/HyVoid/workforce-planning-payroll-excel-dashboard)** — Monitor payroll spending, contracted hours, overtime ratios, and workforce utilization before labor burn drifts off plan.

---

## License

### Free Core, Browser Trial Source Code & Documentation — Apache License 2.0

The **Free Core** spreadsheet (`START_HERE`, `00_CONFIG`, `01_INPUT`, `02_ENGINE`, `03_MODULE_A`, `04_MODULE_B`), the **interactive browser trial source code**, and all **documentation** in this repository are released under the **Apache License 2.0**. See the [`LICENSE`](LICENSE) file for the full text.

### Full Version & `Sample_Data_Pack.xlsx` — Commercial License

The **Full Version** workbook (including the four added sheets `05_DIAGNOSTICS`, `06_BASELINE`, `07_SCENARIO`, `08_REPORT`) and the bundled **`Sample_Data_Pack.xlsx`** are commercial products licensed under the terms stated on the [Theseus Workshop product page](https://theseusworkshop.com/l/cfiphb) and are **not** covered by the Apache License 2.0.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your project planning clearer, smoother, and more rewarding.
