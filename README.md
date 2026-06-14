# Pula — Financial Management Tool for Small Businesses

A hands-on **Excel / Google Sheets** workbook for early-stage SMEs to use *during*
a financial-management course. Participants enter their **own real business
numbers** in simple daily logs, and the workbook builds their cash flow, profit &
loss, balance sheet, budgets, break-even, loan calculations and a KPI dashboard
**automatically**.

> **Note on the course content.** This first version is built on the *standard
> financial-management curriculum* used in SME training (record keeping, costing &
> pricing, break-even, cash flow, income statement, balance sheet, budgeting,
> financing/debt, saving & growth, and financial analysis). It is structured one
> tab per module so it can be re-aligned exactly to the moderator's PDF once that
> content is shared. See [`docs/Facilitator-Guide.md`](docs/Facilitator-Guide.md)
> for the tab → module mapping and how to adapt it.

## What's in the box

| File | Description |
|------|-------------|
| `SME_Financial_Management_Tool.xlsx` | The ready-to-open workbook. Download and open it in Excel or upload to Google Sheets — no setup required. |
| `build_workbook.py` | The generator script. Run it to (re)build `SME_Financial_Management_Tool.xlsx`. Edit it to change categories, labels, currency defaults, modules, etc. |
| `docs/Facilitator-Guide.md` | How each tab maps to a course module, talking points, and how to adapt the tool. |

> The ready-to-open workbook (`SME_Financial_Management_Tool.xlsx`) is committed
> in this repo so non-technical facilitators can download and open it directly,
> without running Python. It is a generated artifact — running the script below
> rebuilds it identically every time, so regenerate and re-commit it after any
> change to `build_workbook.py`.

## The 13 tabs

1. **Start Here** – instructions, colour legend, module index, disclaimer.
2. **Business Profile** – business setup, currency (defaults to **Pula / BWP**), opening balances, money-rules.
3. **Income Log** – record every sale / payment in. *(record keeping)*
4. **Expense Log** – record every cost; COGS vs operating, fixed vs variable. *(record keeping)*
5. **Products & Pricing** – true unit cost + a price that makes a profit. *(costing & pricing)*
6. **Break-even** – units & sales value needed to cover costs; profit-target calculator. *(break-even)*
7. **Cash Flow** – actual cash in/out and closing balance, month by month. *(cash flow management)*
8. **Profit & Loss** – revenue − COGS = gross profit − opex = net profit, with margins. *(income statement)*
9. **Balance Sheet** – assets vs liabilities vs owner's equity, with a balance check. *(balance sheet)*
10. **Budget vs Actual** – plan the year, compare against real results. *(budgeting)*
11. **Loans & Debt** – loan tracker with monthly repayment (PMT) and total interest. *(financing & debt)*
12. **Savings Goals** – set money-aside goals and track progress. *(saving & growth)*
13. **Dashboard** – key numbers and ratios on one screen, with plain-language insights. *(financial analysis)*

### How the automation works

Participants only type into **yellow** cells. **Blue** cells are calculated and
should not be edited. The two logs (Income, Expense) feed everything else via
`SUMIFS` on a hidden month column, so the Cash Flow, Profit & Loss, Budget and
Dashboard update themselves. Cash Flow uses only money actually
**received/paid**; Profit & Loss counts everything by date.

## Using it

**Excel:** just open `SME_Financial_Management_Tool.xlsx`.

**Google Sheets:** Google Drive → New → File upload → select the `.xlsx` → open
with Google Sheets (or "Save as Google Sheets"). All formulas, dropdowns and
formatting carry over.

## Rebuilding / customising

```bash
pip install openpyxl
python3 build_workbook.py      # regenerates SME_Financial_Management_Tool.xlsx
```

Common edits in `build_workbook.py`:
- **Categories / dropdowns** – `INCOME_CATEGORIES`, `COGS_CATEGORIES`, `OPEX_CATEGORIES`.
- **Currency default** – the *Business Profile* defaults (`"P"`, `"Pula (BWP)"`).
- **Colours** – the palette constants near the top (`TEAL`, `GOLD`, `INPUT`, `CALC`…).
- **Log capacity** – `MAX_ROWS` (default 300 rows per log).

## Validation

Formulas were verified by evaluating the workbook with a formula engine
(`formulas`): cash flow, P&L, margins, pricing, break-even, loan PMT/interest and
savings calculations all return the expected results against the built-in example
data. The example rows are labelled "(example — delete)" so participants can clear
them and start with their own data.

## Disclaimer

This tool is for learning and day-to-day management. It is **not** a substitute
for professional accounting or tax advice. For official financial statements and
tax filings, consult a qualified accountant.
