# 💰 Cashflow & Budget Command Centre

An interactive, formula-driven budgeting workbook for **AUD / monthly pay**, built on a
**Barefoot-style bucket system** with an automatic % split each payday.

> Files in this folder
> - `Cashflow_Budget.xlsx` – the workbook (open in Google Sheets or Excel)
> - `build_workbook.py` – regenerates the workbook from scratch
> - `CsvImport.gs` – optional Google Apps Script that auto-imports your weekly CSV
> - `sample_bank_export.csv` – an example weekly bank export to test with

---

## Why this system (and why it suits "keep it easy")

Willpower is a terrible budgeting tool. This system removes the need for it:

- Your pay is **split automatically** into a few purpose-named accounts on payday.
- You **spend only from the right account**, so it's almost impossible to overspend.
- You glance at a **Dashboard** once a week instead of agonising over every dollar.

### The 5 buckets (% of take-home pay)

| Bucket | % | Purpose | Account |
|---|---|---|---|
| **Daily Expenses** | 60% | Rent/mortgage, bills, groceries, fuel, insurance | Everyday account + card |
| **Splurge** | 10% | Guilt-free fun money — spend it all | Second everyday account |
| **Smile** | 10% | Holidays, big purchases, gifts (medium-term joy) | High-interest online saver |
| **Fire Extinguisher** | 15% | Extra mortgage / kill debt / invest | Offset or savings |
| **Mojo** | 5% | Emergency safety net | Online saver at a **different** bank |

> Superannuation (~15%, pre-tax) is paid by your employer and grows your retirement
> *outside* these buckets — you don't budget it here.

The percentages are **editable** (yellow cells on the `Budget` tab). Change them to suit you;
everything recalculates.

---

## Get it into Google Sheets (one time, ~30 seconds)

1. Go to **drive.google.com → New → File upload** and choose `Cashflow_Budget.xlsx`.
2. In Drive, **right-click the file → Open with → Google Sheets**.
   (Or open it and choose **File ▸ Save as Google Sheets** to make a native copy.)
3. Done — all 10 tabs, formulas and charts come across.

Prefer Excel? Just double-click the `.xlsx`. It works there too.

---

## Set it up once (~15 minutes)

1. **`Budget` tab** → put your real **monthly take-home pay** in the yellow cell. Everything recalcs.
2. **`Accounts` tab** → open the listed accounts and set up an **automatic transfer** for the
   `$ / pay` shown against each, scheduled for your payday.
3. Back on **`Budget`**, fine-tune the per-category dollar amounts (edit on the `Categories` tab)
   until each bucket's **Variance ≈ $0**.
4. **`Savings Goals` tab** → set your goals. The **Mojo emergency fund** is already started.

### Recommended account structure (AUD)

- **Daily Expenses** – your main everyday account. Direct-debit *every* regular bill from here.
- **Splurge** – a second everyday account with its own card. Carry this one; leave the Daily card at home.
- **Smile** – a high-interest online saver. Name it after a goal ("Japan 2027") for motivation.
- **Fire Extinguisher** – a mortgage **offset** account if you have a home loan, otherwise a savings account.
- **Mojo** – an online saver at a **different bank** so it's out of sight. Only for genuine emergencies.

A first target: get **$2,000 into Mojo** fast (sell stuff if you have to), then build it toward
**3 months of expenses**.

---

## Every week (~5 minutes)

1. Download the CSV export from your bank.
2. Open the **`Transactions`** tab and paste **Date / Description / Amount** into columns **A–C**.
   - Spending is **negative**, income is **positive**.
3. **Category** and **Bucket** fill in automatically from keyword rules (`Rules` tab).
   Fix anything that shows **Uncategorised** (highlighted red) — either type a category, or add a
   keyword on the `Rules` tab so it's automatic next time.
4. Open the **`Dashboard`** — KPIs and charts update instantly.

### Optional: fully automate the import (Google Apps Script)

`CsvImport.gs` adds a **"💰 Budget" menu** to your sheet that imports a CSV straight from Drive,
auto-categorises it, and appends it to `Transactions` — no copy/paste.

1. In your Google Sheet: **Extensions ▸ Apps Script**.
2. Delete the placeholder, paste the contents of `CsvImport.gs`, **Save**.
3. Reload the sheet → use the new **💰 Budget ▸ Import bank CSV…** menu.

---

## What's on each tab

| Tab | What it does |
|---|---|
| **Start Here** | The 2-minute explainer (read first). |
| **Dashboard** | KPIs (income, spend, surplus, savings rate, Mojo) + 3 charts. Your home screen. |
| **Budget** | Inputs, bucket %s, target $ vs what you've budgeted in categories. |
| **Accounts** | Which accounts to open and exactly how much to transfer each pay. |
| **Transactions** | Paste your weekly CSV here. Category/Bucket/Month auto-fill. |
| **Monthly Summary** | Budget vs actual per category for any month + a 12-month trend. |
| **Savings Goals** | Mojo + sinking funds with progress shading. |
| **Net Worth** | Track assets − debts over time, with a chart. |
| **Categories** | The list of categories → buckets → monthly budget (edit freely). |
| **Rules** | Keyword → category rules that power auto-categorisation. |

**Colour key:** 🟨 yellow = type your numbers here. Everything else is calculated.

---

## Regenerating the workbook

```bash
pip install openpyxl
python3 finance/build_workbook.py
```
