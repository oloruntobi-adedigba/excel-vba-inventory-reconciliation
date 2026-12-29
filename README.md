# Automated Daily Inventory & Stock Reconciliation System (Excel VBA)

An automated, macro-enabled daily stock balancing and variance-tracking ledger engineered in Microsoft Excel and VBA for high-volume textbook depot operations.

> **Note on Data Privacy:** All company names (*Apex Publishing Depot*), item titles, customer names, and stock figures in this repository have been anonymised with realistic dummy data. All formulas and VBA automation logic remain 100% production-identical.

---

## 1. The Business Problem
Daily stock balancing across physical depot counts, customer dispatches, and warehouse restocks was previously handled through manual sheet duplication and copy-pasting. This created recurring carry-forward errors, accidental overwrites of prior-day balances, duplicate tab names, and slow end-of-day sign-offs.

---

## 2. Data & Architecture
* **Tools Used:** Microsoft Excel (`.xlsm`), VBA Macros, Dynamic Formulas (`SUM`, `COUNTA`, Balance Reconciliation).
* **Workbook Structure:** Single-ledger daily tabs (e.g., `OCT20` → `OCT21`) tracking 60+ SKU lines across Customer Stock-Outs (Columns `C:Q`), Opening Stock (`T`), Stock-In / Returns (`U:AB`), Closing Balance (`AC`), and automated Daily Customer Count (`P2`).
* **Core Automation (`CreateNextDaySheet.vba`):**
  * **Input & Duplicate Validation:** Prompts the store officer for the next day's tab name and runs a case-insensitive check across all worksheets to prevent duplicate-name crashes.
  * **Dynamic Header & Row Indexing:** Automatically detects the last SKU row in Column `B` and scans Row `4` for key headers (`OP/STOCK`, `TOTAL`, `TOTAL STOCK IN`, `BALANCE`) with built-in fallback column defaults so layout tweaks don't break the macro.
  * **Automated Balance Rollover:** Copies yesterday's Closing Balance directly into today's Opening Stock as static values, clears prior-day customer and warehouse dispatch entries, and displays a confirmation summary.

---

## 3. Visual Proof

### One-Click New Day Rollover Prompt
![New Day Prompt](01_new_day_prompt.png)

### Automated Rollover Confirmation
![Rollover Confirmation](02_rollover_confirmation.png)

### Daily Stock-In & Closing Balance Ledger
![Stock-In and Balance Ledger](03_stock_in_balance_ledger.png)

---

## 4. Key Operational Improvements
* **Zero Carry-Forward Errors:** Programmatically transfers closing balances to next-day opening stock, removing manual copy-paste mistakes.
* **Built-In Guardrails:** Prevents duplicate sheet creation and preserves all formulas (`TOTAL`, `TOTAL STOCK IN`, `BALANCE`, and `Total customers supplied`) while clearing only raw input ranges.
* **Low-Friction Adoption:** Triggered via a single `+ New Day` button on the sheet, allowing non-technical depot staff to run daily rollovers in seconds.

---

## 5. Measured Impact
* **Eliminated 2–2.5 hours of daily overtime:** Shifted end-of-day stock reconciliation from 7:00–7:30 PM down to the standard 5:00 PM closing time—saving roughly **10+ hours of staff time per week**.
* **100% daily reconciliation integrity** maintained across depot audits, transit waybills, and sales invoices.

---

## Repository Contents
* `Automated_Inventory_Reconciliation_Demo.xlsm` — Sanitised, runnable demo workbook (enable macros to test the `+ New Day` button).
* `CreateNextDaySheet.vba` — Standalone VBA module code for direct browser inspection.
* `01_new_day_prompt.png`, `02_rollover_confirmation.png`, `03_stock_in_balance_ledger.png` — Workflow screenshots.
