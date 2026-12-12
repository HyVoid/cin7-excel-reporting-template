# Cin7 Business Performance Analyzer: Excel Reporting Template & Inventory Profitability Dashboard for Cin7 Core (DEAR) & Omni

![Cin7 Business Performance Analyzer Dashboard](https://github.com/user-attachments/assets/2e8d2054-0ff2-46b5-9716-405840fa0be8)

A lightweight **Excel reporting template and inventory profitability dashboard (`.xlsx`)** built for **Cin7 Core (formerly DEAR Inventory)** and **Cin7 Omni** users. It converts three standard Cin7 CSV exports—**sales orders**, **stock on hand**, and **purchase receipts**—into a structured **SKU gross margin calculator**, **channel contribution analyzer**, **multi-warehouse Available-to-Promise (ATP) & ABC working-capital tracker**, **purchase order (PO) cost variance audit**, and prioritized **exception report**, all inside an offline Microsoft Excel workbook without deploying external BI software.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/cin7-excel-reporting-template/) — Explore a representative Cin7 analytics workflow in your browser to see how SKU profitability, ABC inventory classification, and exception flags connect. This browser trial demonstrates the problem-solving process; it does not include the full 12-worksheet Excel architecture, multi-currency parameter engine, raw CSV ingestion workflow, or offline local archiving.

**Use the Excel workbench:** [Get the Cin7 Business Performance Analyzer Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/ykwzbo?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=cin7-excel-reporting-template) — Run recurring weekly or monthly analyses locally on your own Cin7 CSV exports, customize margin and inventory thresholds, and retain full historical audit records offline.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience that lets you preview how SKU margins, ABC classifications, and operational exception rules work together before adopting the workbook. The **Excel Workbook (`.xlsx`)** is the complete offline operational tool structured across twelve coordinated worksheets (`Instructions`, `Parameters`, three `Import_` sheets, `Data_Cleaning`, `Cost_Engine`, `Margin_Engine`, `Inventory_Analytics`, `Sales_Analytics`, `Exception_Report`, and `Executive_Dashboard`).

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Exploring sample SKU profitability, ABC tiers, and exception logic online | Running recurring S&OP reviews, PO cost audits, and working-capital diagnostics on real Cin7 exports |
| **Access & Format** | Free browser walkthrough (no installation or registration required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://theseusworkshop.com/l/ykwzbo?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=cin7-excel-reporting-template)) |
| **Privacy & Offline Use** | Runs in a web browser; use synthetic test figures only | Runs offline on your local computer; sales orders, supplier costs, and inventory values stay in your own files |
| **Save & Recurring Monthly Archiving** | Session-based preview only | Save separate local snapshots each week or month to track margin and stock trends over time |
| **Raw Three-Export Cin7 Ingestion** | Sample dataset preview | Dedicated paste-values tabs (`Import_Sales`, `Import_Inventory`, `Import_Purchases`) supporting up to ~50,000 rows per table |
| **SKU Normalization & Warehouse Roll-Up** | Representative view | Automated `Data_Cleaning` layer standardizing SKU casing/spaces and consolidating multi-warehouse physical, reserved, and incoming stock |
| **Multi-Currency Costing & PO Variance** | Simplified illustration | Dedicated `Cost_Engine` converting USD/EUR transactions to base currency and benchmarking WAC vs. latest PO unit cost |
| **Channel-Fee Adjusted Margin Analysis** | Basic summary | Full `Margin_Engine` and `Sales_Analytics` applying configurable channel fee allowances and ranking SKU & channel contribution |
| **ABC Pareto & Days of Supply (DOS) Matrix** | Representative output | Dedicated `Inventory_Analytics` isolating unallocated ATP stock, turnover days, ABC value classes, and dead-stock exposure |
| **Prioritized Exception Triage & Dashboard** | Representative flags | Automated `Exception_Report` and `Executive_Dashboard` with configurable thresholds in `Parameters` and inspectable native Excel formulas |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://theseusworkshop.com/l/ykwzbo?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=cin7-excel-reporting-template).*

---

## What It Helps You Track

Companies running Cin7 Core or Cin7 Omni capture detailed operational transactions, yet native exports keep sales lines, warehouse stock snapshots, and supplier purchase receipts in separate modules. This workbook connects all three datasets to answer six recurring commercial and inventory questions:

| User Question / Cin7 Reporting Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **Which SKUs actually generate gross profit after real purchase costs?** | Matches normalized order-line sales revenue against estimated COGS in `Margin_Engine` using weighted-average or reference unit costs from `Cost_Engine`. | Exposes exact **gross profit** and **gross margin (%)** per SKU against your target and minimum thresholds instead of ranking by top-line revenue alone. |
| **Which sales channels contribute real net margin after platform fees?** | Deducts a configurable **channel platform-fee allowance (%)** from channel gross profit in `Sales_Analytics`. | Ranks e-commerce marketplaces, DTC storefronts, and B2B wholesale portals by **fee-adjusted net contribution**. |
| **How much warehouse stock is truly available to sell (SOH vs. ATP)?** | Consolidates multi-warehouse inventory in `Data_Cleaning` and separates **Physical Stock** from **Reserved (Allocated) Stock** and incoming stock. | Isolates **Unallocated Available-to-Promise (ATP)** units so sales teams do not over-commit inventory already reserved for open orders. |
| **Where is working capital trapped in slow-moving or overstocked SKUs?** | Computes **Inventory Value**, **Average Daily Sales**, **Days of Supply (DOS)**, turnover days, and **ABC Pareto value classes (A/B/C)** in `Inventory_Analytics`. | Flags high-capital dead stock (`Class A + Overstock/Slow-Moving`) alongside imminent stockout risks before cash flow tightens or bestsellers backorder. |
| **Are supplier price hikes quietly eroding product margins?** | Converts multi-currency receipts into base currency in `Cost_Engine` and compares **Weighted-Average Purchase Cost (WAC)** against **Latest Recorded PO Unit Cost**. | Flags material **PO cost variances** exceeding your alert threshold so purchasing can renegotiate or adjust price lists before old inventory clears. |
| **Which operational fires need action first this Monday?** | Evaluates every active SKU against your business rules in `Exception_Report` (zero/negative profit, low margin, stockout, overstock, cost spike). | Produces one prioritized exception queue with risk exposure and recommended actions, summarized in `Executive_Dashboard`. |

---

## Quick Start Workflow

The workbook follows a repeatable one-way data pipeline: **configure business rules once, paste raw Cin7 CSV exports as values, and review the automated dashboards**.

### Step 1: Configure Commercial Thresholds & FX Rates (`Parameters`)

Review the `Instructions` tab, then set your 14 centralized operating assumptions in `Parameters` (`C4:C17`): base currency symbol, USD and EUR exchange rates, analysis period in days (e.g., 90 days), target and minimum gross-margin thresholds, channel platform-fee allowance, low-stock and overstock Days of Supply (DOS) limits, slow-moving unit threshold, ABC cumulative value cutoffs (e.g., $70\%$ / $90\%$), PO cost-variance alert threshold, and gross-profit budget target.

### Step 2: Paste Raw Cin7 Sales, Inventory & Purchase Exports (`Import_` Sheets)

Export standard CSV reports from **Cin7 Core** or **Cin7 Omni**, confirm column alignment with the documented field layout, and use **Paste Values** into the three isolated input tabs:

- **`Import_Sales`:** Order-line sales history (order number, date, channel, customer, SKU, quantity, selling price, currency, line discount).
- **`Import_Inventory`:** Multi-warehouse inventory snapshot (SKU, product name, category, warehouse, physical quantity, reserved quantity, incoming purchase quantity, reference unit cost).
- **`Import_Purchases`:** Purchase receipt lines (PO number, receipt date, supplier, SKU, received quantity, unit purchase price, settlement currency).

### Step 3: Inspect Data Quality, KPIs & Prioritized Exceptions (`Data_Cleaning`, `Executive_Dashboard`, `Exception_Report`)

With Excel calculation set to **Automatic**, review the calculated outputs in sequence:

1. Check **`Data_Cleaning`** for master-data anomalies (unmatched SKUs or missing cost references) before relying on aggregate totals.
2. Open **`Executive_Dashboard`** for total net sales, estimated COGS, gross profit, gross margin %, budget attainment, total inventory valuation, turnover days, slow-moving/overstock exposure, high-priority exception count, and your **Top 5 Profit-Contributing SKUs**.
3. Open **`Exception_Report`** to triage negative margins, stockout risks, overstock traps, and PO cost spikes, then drill into **`Sales_Analytics`** and **`Inventory_Analytics`** for SKU- and channel-level details.

### Step 4: Archive & Repeat on Your Weekly or Monthly S&OP Cadence

Save a dated local copy of the workbook after each review cycle so purchasing, warehouse, and finance leads share a consistent historical record without modifying Cin7's live accounting ledger.

> **Browser Demo vs. Full Excel Scope:** You can preview the sample dashboard, ABC inventory tiers, and exception layout in the [Interactive Browser Trial Experience](https://hyvoid.github.io/cin7-excel-reporting-template/). Loading your own Cin7 CSV exports, customizing currency/threshold rules in `Parameters`, and maintaining recurring offline records require the [Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/ykwzbo?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=cin7-excel-reporting-template).

---

## The Business Logic & Methodology

### The Industry Logic Behind Cin7 Margin & Inventory Control (and 4 Costly Blind Spots)

> **Core Principle:** An ERP excels at recording individual transactions, not connecting commercial cause and effect. Reliable inventory and pricing decisions require evaluating **purchase cost movement**, **unallocated stock availability**, **sales velocity**, and **channel fee structure** on the same SKU record.

Wholesale, distribution, and omnichannel teams using Cin7 commonly run into four analytical blind spots when reviewing native module exports separately:

#### 1. The "Top-Line Revenue Illusion" Blind Spot

- **What happens in practice:** A purchasing manager increases reorder quantities for a top-selling SKU because it leads monthly sales reports at $100{,}000$ in revenue.
- **Why the common approach fails:** Revenue rankings ignore matched unit COGS and marketplace fees. In an illustrative comparison, Product A generating $100{,}000$ in net sales against $85{,}000$ in COGS yields $15{,}000$ gross profit ($15\%$ margin), while Product B generating $60{,}000$ against $30{,}000$ in COGS yields $30{,}000$ gross profit ($50\%$ margin).
- **The consequence:** Working capital flows into high-volume, thin-margin items while higher-contribution products are under-funded—and marketplace commissions can push marginal SKUs into net loss.
- **How this workbook addresses it:** `Margin_Engine` and `Sales_Analytics` match every sales line to a base-currency cost benchmark and apply configurable channel platform-fee allowances so products and channels are ranked by gross profit and fee-adjusted contribution.

#### 2. The "Physical Stock vs. Available-to-Promise" Blind Spot

- **What happens in practice:** A sales rep confirms a large wholesale order because the warehouse snapshot shows $100$ physical units on hand.
- **Why the common approach fails:** Physical stock counts include units already reserved for open customer orders. If $80$ of those $100$ physical units are already allocated, only $20$ unreserved units remain available prior to safety-stock rules.
- **The consequence:** Teams oversell committed inventory, trigger preventable backorders, and misstate true free working capital.
- **How this workbook addresses it:** `Data_Cleaning` and `Inventory_Analytics` aggregate multi-warehouse stock while strictly separating **Physical Stock**, **Reserved Stock**, and **Incoming Stock**, computing unreserved physical availability as $\text{Physical Stock} - \text{Reserved Stock}$.

#### 3. The "Delayed Supplier Price Creep" Blind Spot

- **What happens in practice:** A supplier raises unit pricing on the latest purchase receipt from $20$ to $24$ ($+20\%$), while the company's ERP average cost moves slowly because older stock still sits in the warehouse.
- **Why the common approach fails:** Reviewing only historical Weighted-Average Cost (WAC) conceals recent supplier inflation until older batches sell through and quarterly gross margin drops.
- **The consequence:** Sales teams keep quoting outdated list prices below replacement-cost margin targets.
- **How this workbook addresses it:** `Cost_Engine` tracks both historical **Weighted-Average Purchase Cost** and **Latest Recorded Purchase Cost** in base currency, calculating cost variance as:
  $$\text{Cost Variance Rate} = \frac{\text{Latest Unit Cost} - \text{Reference Unit Cost}}{\text{Reference Unit Cost}}$$
  and flagging absolute variances exceeding the configured threshold (`15%` example default) in `Exception_Report`.

#### 4. The "Blanket Inventory Cut" Blind Spot (Capital Tied Up in Dead Stock)

- **What happens in practice:** When cash tightens, management tells planners to reduce inventory across the board or manually scans thousands of warehouse rows to spot overstock.
- **Why the common approach fails:** Treating every SKU identically starves fast-moving A-class revenue drivers while leaving high-capital, zero-velocity slow movers untouched across multiple warehouses.
- **The consequence:** Cash remains locked in stagnant stock while bestsellers suffer stockouts.
- **How this workbook addresses it:** `Inventory_Analytics` pairs **ABC Pareto value classification** (cumulative inventory value share) with **Average Daily Sales** and **Days of Supply (DOS)** to isolate high-value overstock/slow movers separately from urgent A-class replenishment risks.

---

### Why Understanding Cin7 Unit Economics Is Easy — But Applying It Yourself Breaks Down

The individual formulas for gross margin, days of supply, and purchase variance are straightforward. Maintaining them reliably across recurring Cin7 CSV exports in an ad-hoc spreadsheet breaks down because six operational variables constantly interact:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Dirty SKUs & Multi-Warehouse Grain** | Trailing spaces, lowercase/uppercase mismatches, and multiple warehouse rows per SKU cause `VLOOKUP` / `XLOOKUP` misses or duplicated stock sums across Sales, Inventory, and Purchases. | Centralizes `UPPER(TRIM(...))` SKU standardization and multi-warehouse `SUMIFS` consolidation inside `Data_Cleaning` before downstream matching. |
| **Mixed Transaction Currencies & Discounts** | Selling or buying in USD, EUR, and base currency—alongside line-level discounts—leads to silent mixed-currency sums or double-applied discounts. | Applies centralized exchange rates (`Parameters` `C5:C6`) consistently in `Cost_Engine` and `Margin_Engine` with explicit net-revenue and currency conventions. |
| **Missing Cost History Returning "100% Margin"** | A newly launched SKU with sales lines but no purchase receipts defaults to zero COGS in naive lookup formulas, inflating gross profit to $100\%$. | Separates weighted-average purchase cost, reference unit cost, and approved standard cost in `Cost_Engine` and flags master-data/cost gaps in `Data_Cleaning` and `Exception_Report`. |
| **Zero-Sales Division in Days of Supply** | Dividing unreserved stock by zero observed period sales returns `#DIV/0!` or a misleading `0` days of supply, hiding stagnant dead stock. | Applies controlled zero-velocity handling in `Inventory_Analytics` (e.g., classifying stocked items with zero sales as slow-moving / `No Recent Sales`) rather than breaking calculations. |
| **Dynamic ABC Ranking Across Changing Catalogs** | Adding new SKUs forces manual re-sorting, re-dragging cumulative sum percentages, and rebuilding chart ranges every month. | Uses dynamic-array functions (`UNIQUE`, `FILTER`, `SORTBY`, `SCAN`, `MAP`, `LAMBDA`) so SKU lists, cumulative ABC value shares, and rankings expand automatically. |
| **Scattered Thresholds & Alert Fatigue** | Hard-coding margin targets ($35\%$), DOS cutoffs ($15$ / $90$ days), and variance limits ($15\%$) inside individual cell formulas makes policy updates fragile across thousands of rows. | Centralizes all 14 thresholds in `Parameters` (`C4:C17`) and rolls violations into one deterministic `Exception_Report` with priority rankings. |

---

### Everyday DIY Cin7 Spreadsheets vs. This Workbook

Operations analysts can build custom lookup sheets from Cin7 CSVs given enough time. The practical difference is repeatability, auditability, and error control across monthly S&OP cycles:

| Real-World Challenge | Common DIY / Manual CSV Approach | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Combining Sales, SOH & PO Exports** | Downloading three CSVs each month and rebuilding or extending fragile lookup columns directly next to raw pasted rows. | Isolates raw data (`Import_Sales`, `Import_Inventory`, `Import_Purchases`) from calculation layers (`Data_Cleaning`, `Cost_Engine`, `Margin_Engine`) so paste-values updates never overwrite formulas. |
| **Spotting Margin & Supplier Cost Drift** | Reviewing top-line sales separately from purchase receiving logs, discovering margin compression only after monthly accounting closes. | Benchmarks line-level sales against base-currency purchase costs and flags latest-PO vs. reference cost variances automatically. |
| **Evaluating Multi-Warehouse Stock Exposure** | Manually summing warehouse tabs and guessing which items are overstocked or oversold. | Consolidates physical, reserved, and incoming stock per SKU and pairs unallocated ATP with ABC value classes and Days of Supply. |
| **Running Weekly S&OP Exception Meetings** | Filtering thousands of rows manually on Monday morning to assemble a purchasing and pricing agenda. | Consolidates negative/low margins, stockouts, overstock traps, and PO cost spikes into one prioritized `Exception_Report` and `Executive_Dashboard`—while keeping final pricing, ordering, and ERP edits under your team's control. |

---

## Who Uses It & Supported Scenarios

### Intended Users

- **SMB Owners, Founders & Fractional CFOs:** Review gross-profit budget attainment, working-capital exposure in slow-moving inventory, and Top 5 profit-contributing SKUs without deploying custom BI infrastructure.
- **Inventory Planners & Warehouse Operations Managers:** Audit multi-warehouse SOH vs. reserved stock, monitor Days of Supply (DOS) and ABC classifications, protect A-class availability, and build targeted overstock clearance lists.
- **Procurement & Purchasing Managers:** Track multi-currency purchase receipts, detect supplier unit-cost creep (`Latest PO Price vs. Reference Cost`), and prepare evidence-backed vendor negotiations.
- **E-Commerce & Multichannel Sales Managers:** Compare SKU and channel contribution across Shopify, Amazon, eBay, and B2B wholesale after configurable platform-fee allowances.
- **ERP Business Analysts & Operations Consultants:** Replace ad-hoc Cin7 spreadsheet wrangling with a standardized, auditable Excel pipeline that flags data anomalies cleanly.

### Supported Scenarios

- **Weekly or Monthly S&OP Reviews:** Refresh the past 30 or 90 days of Cin7 exports to align sales, warehouse, and purchasing teams around one `Exception_Report`.
- **Pre-Reorder Cost & Margin Checks:** Verify whether recent supplier price increases have compressed a SKU's margin below company policy before approving a large PO in Cin7.
- **Quarterly Dead-Stock & Working-Capital Audits:** Filter `Inventory_Analytics` by `Overstock`, `Slow-Moving`, and `Class A` tiers to prioritize clearance actions that unlock cash.
- **Channel Fee & FX Stress-Testing:** Adjust `Parameters` exchange rates and channel platform-fee allowances to evaluate margin resilience before resetting price lists.

### Scope Boundaries & Limitations

This workbook is an **offline operational decision-support companion for Cin7 Core and Cin7 Omni CSV exports**. Out of the box, it is **not** intended for:

- **Replacing your ERP:** It does not manage live order fulfillment, pick/pack warehouse execution, or automated purchase-order transmission to suppliers.
- **Live API / Webhook Synchronization:** Data intake relies on periodic CSV exports pasted into the `Import_` tabs rather than real-time Cin7 API connectors.
- **Statutory GAAP / IFRS Accounting Audits:** Estimated COGS and channel contribution figures are operational management estimates based on recorded purchase receipts and configurable fee allowances; they do not replace reconciled general-ledger financials incorporating freight bills, customs duties, tax rebates, customer returns, write-offs, or warehouse overhead allocations.
- **Excel Compatibility & Volume Limits:** Uses modern dynamic-array and lambda functions (`UNIQUE`, `FILTER`, `SORT`, `SORTBY`, `XLOOKUP`, `LET`, `SCAN`, `MAP`, `LAMBDA`). Requires **Microsoft 365** or **Excel 2024** (or Excel for the Web / a compatible spreadsheet engine supporting `LAMBDA`, `MAP`, and `SCAN`); Excel 2016, 2019, and perpetual Excel 2021 without `MAP`/`SCAN`/`LAMBDA` support are not compatible. Designed for up to **50,000 rows per source table** (recommended combined total below **100,000 rows**).

---

## Technical Details

<details>
<summary><strong>For technical reviewers, Excel practitioners, and collaborators (12-worksheet architecture, parameters, formulas, validation rules, and troubleshooting)</strong></summary>

### Workbook Architecture

The workbook is structured as a one-way data pipeline across five functional layers and **12 worksheets**, separating raw CSV inputs from calculations, analytical outputs, and executive reporting.

| Layer | Worksheet | Primary Responsibility | Key Outputs |
| :--- | :--- | :--- | :--- |
| Navigation | `Instructions` | Document workbook structure, operating sequence, and input/output conventions | Usage guidance |
| Configuration | `Parameters` | Centralize currency settings, FX rates, analysis period, margin/inventory/ABC/variance thresholds, and budget target | Shared business assumptions (`C4:C17`) |
| Raw Data | `Import_Sales` | Hold exported Cin7 sales order lines | Quantities, selling prices, discounts, currencies, channels, original SKUs |
| Raw Data | `Import_Inventory` | Hold multi-warehouse inventory snapshot | Physical, reserved, and incoming quantities; product attributes; reference unit costs |
| Raw Data | `Import_Purchases` | Hold purchase-receipt lines | Received quantities, purchase unit prices, suppliers, receipt dates, currencies |
| Data Preparation | `Data_Cleaning` | Standardize SKU identifiers and consolidate multi-warehouse inventory | Canonical SKU list, consolidated stock quantities, master-data consistency status |
| Cost Engine | `Cost_Engine` | Convert purchase amounts to base currency and compute cost benchmarks | Weighted-average purchase cost, approved standard unit cost, latest purchase cost, cost variance |
| Margin Engine | `Margin_Engine` | Normalize sales lines, convert net sales to base currency, match unit costs | Net revenue, COGS, line gross profit, line gross margin |
| Inventory Analysis | `Inventory_Analytics` | Evaluate unallocated stock, valuation, velocity, DOS, turnover, ABC class, health status | Stock exposure and replenishment / overstock signals |
| Sales Analysis | `Sales_Analytics` | Aggregate profitability by SKU and sales channel | SKU margin rankings, profitability ratings, fee-adjusted channel contribution & ranking |
| Exception Monitoring | `Exception_Report` | Consolidate profit, inventory, and purchase-cost exceptions | Risk labels, exposure estimates, priority tier, recommended actions |
| Management Reporting | `Executive_Dashboard` | Summarize company-level performance and priorities | Revenue, COGS, gross profit, margin %, budget attainment, inventory value, turnover days, risk exposure, Top 5 profit SKUs |

### Data Flow

```text
Parameters (C4:C17)
    │
    ├── Currency & FX rates
    ├── Analysis period & profitability thresholds
    ├── Inventory & ABC thresholds
    └── Purchase-cost variance threshold & gross-profit budget
            │
            ▼
Raw Cin7 CSV Exports (Paste Values)
    ├── Import_Sales
    ├── Import_Inventory
    └── Import_Purchases
            │
            ▼
Data Preparation & Core Engines
    ├── Data_Cleaning
    ├── Cost_Engine
    └── Margin_Engine
            │
            ▼
Analytical Outputs
    ├── Inventory_Analytics
    ├── Sales_Analytics
    └── Exception_Report
            │
            ▼
Executive_Dashboard
```

### Input & Output Contract

#### Global Parameters (`Parameters` `C4:C17`)

| Cell | Parameter | Example Default | Purpose |
| :--- | :--- | ---: | :--- |
| `C4` | Base currency symbol | User-defined | Controls currency display labels |
| `C5` | USD-to-base-currency exchange rate | `1.0000` | Converts USD-denominated transactions |
| `C6` | EUR-to-base-currency exchange rate | `1.0800` | Converts EUR-denominated transactions |
| `C7` | Analysis period in days | `90` | Sets the sales velocity observation window |
| `C8` | Target gross-margin benchmark | `35%` | Defines target SKU profitability |
| `C9` | Minimum acceptable gross margin | `10%` | Flags low-margin products |
| `C10` | Channel platform-fee rate | `5%` | Estimates channel contribution after platform fees |
| `C11` | Low-stock warning threshold | `15` days | Flags limited Days of Supply |
| `C12` | Overstock threshold | `90` days | Flags excessive Days of Supply |
| `C13` | Slow-moving inventory sales threshold | `0` units | Identifies stocked SKUs with insufficient observed sales |
| `C14` | ABC A-class cumulative value threshold | `70%` | Upper cumulative value boundary for Class A |
| `C15` | ABC B-class cumulative value threshold | `90%` | Upper cumulative value boundary for Class B |
| `C16` | Purchase-cost variance threshold | `15%` | Flags material purchasing cost shifts |
| `C17` | Monthly gross-profit budget target | `500,000` | Denominator for budget-attainment reporting |

*Note: Defaults are illustrative reference settings, not live FX quotes or universal benchmarks. Configure `C5` and `C6` consistently with the base currency selected in `C4`.*

#### Required Source Fields (`Import_` Tabs)

| Worksheet | Required Business Fields (Count) |
| :--- | :--- |
| `Import_Sales` | Sales order number, sales date, channel, customer, original SKU, quantity, unit selling price, transaction currency, line discount rate *(9 fields)* |
| `Import_Inventory` | Original SKU, product name, category, warehouse, physical quantity, reserved quantity, incoming purchase quantity, reference unit cost *(8 fields)* |
| `Import_Purchases` | Purchase order number, receipt date, supplier, original SKU, received quantity, purchase unit price, settlement currency *(7 fields)* |

*Actual Cin7 Core / Cin7 Omni CSV exports may include additional columns or different headers; align exported columns to the expected import layout before routine pasting.*

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/cin7-excel-reporting-template/`) implements a client-side browser preview demonstrating sample SKU margin tables, ABC inventory views, and exception rules. It does not replicate the 12-worksheet Excel pipeline, raw Cin7 CSV ingestion tabs, multi-currency `Cost_Engine`, full `Validation` controls, or local `.xlsx` archiving.

### Illustrative Worked Example

*The following scenario is an illustrative example (not actual company results) using a 90-day analysis window, 35% target margin, 10% minimum margin, 15-day low-stock limit, and 90-day overstock limit:*

| Input or Calculated Metric | Illustrative Value |
| :--- | ---: |
| Net sales in analysis period | `100,000` |
| Matched COGS | `85,000` |
| Gross profit | `15,000` |
| Gross margin | `15%` |
| Physical stock | `500` units |
| Reserved stock | `100` units |
| Net unreserved physical stock | `400` units |
| Units sold during 90-day period | `900` units |
| Average daily sales | `10` units/day |
| Days of supply (DOS) | `40` days |

Here, gross margin ($15\%$) sits below the $35\%$ target but above the $10\%$ minimum threshold, prompting a pricing or supplier-cost review rather than an immediate delisting. Stock coverage ($40$ days) sits comfortably between the $15$-day and $90$-day bounds, though actual reorder decisions still require verifying supplier lead time and safety-stock policies.

### Formula Reference Patterns

The patterns below document the core calculation logic across the engines (adapt column references to exact worksheet ranges if customizing):

1. **SKU Standardization & Multi-Warehouse Roll-Up (`Data_Cleaning`):**
   ```excel
   =UPPER(TRIM(SKU_Cell))
   =UNIQUE(Standardized_SKU_Range)
   =SUMIFS(Physical_Quantity_Range, Standardized_SKU_Range, Current_SKU)
   ```
   *(Apply consistently across physical, reserved, and incoming stock using the normalized SKU key.)*

2. **Purchase Cost & PO Variance (`Cost_Engine`):**
   - $\text{Base-Currency Purchase Amount} = \text{Received Qty} \times \text{Purchase Unit Price} \times \text{FX Rate}$
   - $\text{Weighted-Average Unit Cost} = \frac{\sum \text{Base-Currency Purchase Amount}}{\sum \text{Valid Received Qty}}$
   - $\text{Cost Variance Rate} = \frac{\text{Latest Unit Cost} - \text{Reference Unit Cost}}{\text{Reference Unit Cost}}$ *(flagged when $|\text{Cost Variance Rate}| > \text{Threshold}$; missing/zero reference cost handled as unavailable rather than a valid ratio)*

3. **Sales Line Profitability (`Margin_Engine`):**
   - $\text{Net Sales Revenue} = \text{Qty} \times \text{Unit Selling Price} \times (1 - \text{Line Discount Rate}) \times \text{FX Rate}$ *(avoid double-applying discounts if exports already provide net revenue)*
   - $\text{COGS} = \text{Valid Sales Qty} \times \text{Matched Unit Cost}$
   - $\text{Gross Profit} = \text{Net Sales Revenue} - \text{COGS}$, $\quad \text{Gross Margin} = \frac{\text{Gross Profit}}{\text{Net Sales Revenue}}$ *(guarded against zero revenue)*

4. **Inventory Health & ABC Classification (`Inventory_Analytics`):**
   - $\text{Unreserved Physical Stock} = \text{Physical Stock} - \text{Reserved Stock}$
   - $\text{Average Daily Sales} = \frac{\text{Period Units Sold}}{\text{Analysis Period Days}}$
   - $\text{Days of Supply} = \frac{\text{Available Stock}}{\text{Average Daily Sales}}$ *(returns controlled status such as `No Recent Sales` when average daily sales $= 0$)*
   - **ABC Classification:** Sorts SKUs by inventory value descending, computes cumulative value share via dynamic arrays (`SORTBY`, `SCAN`), and maps against `Parameters` `C14` and `C15`.

5. **Exceptions & Dashboard (`Exception_Report`, `Executive_Dashboard`):**
   - Evaluates five primary exception classes: zero gross profit, negative gross profit, overstock, stockout/low-stock risk, and purchase-cost variance.
   - $\text{Gross-Profit Budget Attainment} = \frac{\text{Actual Gross Profit}}{\text{Gross-Profit Budget Target}}$ *(guarded when target $= 0$ or blank)*.

### Validation Rules & Governance Controls

| Field or Area | Validation Requirement | Expected Behavior |
| :--- | :--- | :--- |
| Base currency & FX rates | Consistent base currency (`C4`) and valid positive rates (`C5:C6`) | Flag missing/invalid rates; prevent unverified mixed-currency sums |
| Analysis period & thresholds | Positive days (`C7`), ordered margin thresholds (`C8 >= C9`), valid ABC bounds ($0\% \le \text{A} \le \text{B} \le 100\%$), non-negative variance limit | Flag invalid configuration values before relying on alerts |
| Budget target | Valid numeric target (`C17`) | Display controlled unavailable status if zero or missing |
| Sales & purchase lines | Valid numeric quantities, prices, discount conventions, and consistent currencies | Flag invalid rows; prevent double-discounted net sales or distorted WAC |
| SKU identifiers & cost matching | Consistent `UPPER(TRIM(...))` normalization; valid cost source or approved fallback | Flag unmatched SKUs or missing costs; never treat missing cost as verified zero COGS |
| Inventory quantities | Separate physical, reserved, and incoming balances | Do not treat incoming PO stock as physically available unless policy allows |
| Zero-denominator guards | Protect gross margin (zero revenue) and DOS (zero velocity) | Return controlled blank or `No Recent Sales` status instead of `#DIV/0!` |
| Dynamic-array spill ranges | Keep formula output areas clear and preserve column import layouts | Resolve blocking cells without deleting anchor formulas |

### Compatibility, Volume Limits & Collaboration

- **Excel Version:** Uses `UNIQUE`, `FILTER`, `SORT`, `SORTBY`, `XLOOKUP`, `SUMIFS`, `LET`, `SCAN`, `MAP`, and `LAMBDA`. Requires **Microsoft 365**, **Excel 2024**, or **Excel for the Web** (or a compatible spreadsheet engine supporting `LAMBDA`, `MAP`, and `SCAN`). Excel 2016, Excel 2019, and perpetual Excel 2021 without `MAP`/`SCAN`/`LAMBDA` are not supported.
- **Data Volume:** Targets up to **50,000 detail rows per source table**, with a recommended combined total below **100,000 rows** for responsive recalculation.
- **Editing Discipline:** Never type into or manually sort dynamic-array spill ranges; avoid concurrent manual CSV pasting by multiple users in the same file; keep untouched copies of raw Cin7 CSV exports for auditability.

### Troubleshooting

- **`#SPILL!` errors:** Select the error cell, inspect the highlighted spill area for manually entered text, spaces, or merged cells, clear only the obstructing cells (preserving the anchor formula), and confirm the array expands.
- **New product shows $100\%$ gross margin or zero COGS:** Verify the SKU exists in `Import_Inventory` or `Import_Purchases`, confirm normalized SKU matching, check for valid purchase receipts or a reference unit cost, and treat zero-cost outputs as unverified until confirmed.
- **Totals look inconsistent across sales, inventory, and purchases:** Check date windows, transaction currencies, duplicate rows, and data grain—sales and purchases are transaction-level logs while inventory is a point-in-time snapshot by SKU and warehouse. Spot-check a single SKU end to end before relying on aggregate totals.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask about Cin7 export columns, SKU normalization, WAC vs. latest cost, channel fees, SOH vs. ATP, ABC/DOS, or PO variance](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest Cin7 export mappings, inventory exception rules, or dashboard metrics](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or technical issue:** [Open the cin7-excel-reporting-template issue form](https://github.com/HyVoid/cin7-excel-reporting-template/issues/new?template=bug-report.yml) *(include the smallest reproducible example, affected worksheet, input field, Excel version, expected vs. actual result, and specify whether the issue occurred in the browser demo or Excel workbook)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish raw Cin7 exports, customer or order details, supplier identifiers, private SKU cost lists, inventory valuation reports, credentials, API tokens, or confidential sales data in public GitHub issues or discussions. Use synthetic SKU IDs, quantities, costs, and transaction values. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—use synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical industry frameworks, simplified into everyday Excel tools.**

Theseus Workshop turns established business and operational logic into practical, lightweight decision tools. Our focus is to make useful analysis accessible through familiar spreadsheets, with clear workflows and without unnecessary software complexity.

- **Get this tool:** [Cin7 Business Performance Analyzer Excel Workbook](https://theseusworkshop.com/l/ykwzbo?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=cin7-excel-reporting-template)
- **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)

### Companion Tools

If your Cin7 reporting connects to landed-cost reconciliation, warehouse billing, or production capacity planning, these adjacent tools cover related operational decisions:

- **[landed-cost-calculator-excel](https://github.com/HyVoid/landed-cost-calculator-excel)** — Reconciles ERP SKU-level landed costs against freight forwarder charges and allocation methods to trace margin erosion.
- **[warehouse-billing-excel-template](https://github.com/HyVoid/warehouse-billing-excel-template)** — Calculates warehouse storage, handling, and transport charges into auditable customer billing statements.
- **[manufacturing-capacity-planning-template](https://github.com/HyVoid/manufacturing-capacity-planning-template)** — Connects production plans and labor data to evaluate capacity utilization, labor cost allocation, and staffing decisions.
- **[shop-floor-mrp-kanban-excel-system](https://github.com/HyVoid/shop-floor-mrp-kanban-excel-system)** — Calculates BOM-driven material requirements and Kanban replenishment signals from shift-level production schedules.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

See the repository's [LICENSE](LICENSE) file for the complete license terms. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Stay Connected with Theseus Workshop

This workbook is part of a wider collection of practical tools for recurring business decisions. **Theseus Workshop** turns established business and industry logic into straightforward Excel tools that everyday operators can use—without unnecessary software complexity.

If you would like to hear about new tools, practical workflow ideas, and updates from our work, you are welcome to follow along *(completely optional)*:

1. **Browse all toolkits:** [Theseus Workshop](https://theseusworkshop.com)
2. **Read the Journal:** [learn the magic here](https://blog.theseusworkshop.com/)
3. **subscribe to our latest updates:** [let's see what's cool next](https://theseusworkshop.com/subscribe)

Thank you again for being part of **Theseus Workshop**. We hope this workbook makes your inventory and profitability reviews clearer, smoother, and more rewarding.
