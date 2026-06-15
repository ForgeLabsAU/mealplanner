#!/usr/bin/env python3
"""
Builds an interactive AUD personal cashflow / budget workbook.

System: Barefoot-style buckets with an automatic % split each pay.
Output: finance/Cashflow_Budget.xlsx  (imports cleanly into Google Sheets)

The workbook is formula-driven: change the inputs (yellow cells) and every
total, chart and KPI recalculates. Designed for monthly pay, AUD.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference, Series
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- palette / styles
NAVY      = "1F3A5F"
TEAL      = "2E8B8B"
GREEN     = "2E7D32"
RED       = "C0392B"
AMBER     = "F4B400"
LIGHT     = "EAF2F8"
LIGHT2    = "F2F7F2"
INPUT     = "FFF7CC"   # yellow = "edit me"
HEADERTXT = "FFFFFF"

thin = Side(style="thin", color="BBBBBB")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

AUD = '"$"#,##0'
AUD2 = '"$"#,##0.00'
PCT = '0%'
PCT1 = '0.0%'
MMMYYYY = 'mmm yyyy'
DMY = 'dd mmm yyyy'

wb = Workbook()

def header_cell(ws, cell, text, fill=NAVY, size=11):
    c = ws[cell]
    c.value = text
    c.font = Font(bold=True, color=HEADERTXT, size=size)
    c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border_all

def title(ws, cell, text, size=18, color=NAVY):
    c = ws[cell]
    c.value = text
    c.font = Font(bold=True, size=size, color=color)

def label(ws, cell, text, bold=True, color="333333"):
    c = ws[cell]
    c.value = text
    c.font = Font(bold=bold, color=color)

def inputcell(ws, cell, value, numfmt=None):
    c = ws[cell]
    c.value = value
    c.fill = PatternFill("solid", fgColor=INPUT)
    c.border = border_all
    c.font = Font(bold=True)
    if numfmt:
        c.number_format = numfmt

# ====================================================================== 1. START HERE
ws = wb.active
ws.title = "Start Here"
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 100

title(ws, "B2", "💰  Your Cashflow & Budget Command Centre")
ws["B3"].value = "Barefoot-style buckets  •  Automatic split each pay  •  AUD  •  Monthly pay"
ws["B3"].font = Font(italic=True, color=TEAL, size=11)

steps = [
    ("How this works (2-minute read)", True),
    ("This workbook uses a simple, proven 'bucket' system. Your take-home pay is split by a % into a", False),
    ("handful of purpose-named accounts each payday. You spend only from the right account, so you", False),
    ("literally can't overspend the big stuff. Less willpower, more autopilot.", False),
    ("", False),
    ("The 5 buckets", True),
    ("  •  DAILY EXPENSES (60%) – rent/mortgage, bills, groceries, fuel, insurance. Your everyday account + card.", False),
    ("  •  SPLURGE (10%)       – guilt-free fun money. Spend it all, no guilt. Second card.", False),
    ("  •  SMILE (10%)         – medium-term joy: holidays, big purchases, gifts. High-interest saver.", False),
    ("  •  FIRE EXTINGUISHER (15%) – extra mortgage, debt, investing. Builds wealth / kills debt.", False),
    ("  •  MOJO (5%)           – emergency safety net at a DIFFERENT bank. Out of sight. Don't touch.", False),
    ("(Super ~15% is paid pre-tax by your employer and sits outside these buckets.)", False),
    ("", False),
    ("Set it up once (15 minutes)", True),
    ("  1.  Open the 'Budget' tab. Put your real monthly take-home pay in the yellow cell. Everything recalcs.", False),
    ("  2.  Open 'Accounts'. Open the accounts listed and set up the auto-transfers shown ($ each pay).", False),
    ("  3.  Tweak the category budgets on 'Budget' until each bucket's variance is ~$0.", False),
    ("  4.  Set your goals on 'Savings Goals' (the Mojo emergency fund is already started for you).", False),
    ("", False),
    ("Every week (5 minutes)", True),
    ("  1.  Download the CSV from your bank.", False),
    ("  2.  Paste Date / Description / Amount into columns A–C of the 'Transactions' tab (spending = negative).", False),
    ("  3.  Category & Bucket fill in automatically (keyword rules on the 'Rules' tab). Fix any 'Uncategorised'.", False),
    ("  4.  Open the 'Dashboard' – charts and KPIs update instantly.", False),
    ("", False),
    ("Tab guide", True),
    ("  Dashboard      – KPIs + charts (your home screen).", False),
    ("  Budget         – inputs, bucket %s, category budgets.", False),
    ("  Accounts       – which accounts to open and what to transfer each pay.", False),
    ("  Transactions   – paste your weekly CSV here.", False),
    ("  Monthly Summary– budget vs actual per category, per month.", False),
    ("  Savings Goals  – Mojo + sinking funds with progress bars.", False),
    ("  Net Worth      – track assets vs debts over time.", False),
    ("  Rules / Categories – the engine (auto-categorisation + dropdown lists). Edit anytime.", False),
    ("", False),
    ("Colour key:  YELLOW = type your numbers here.   Everything else is calculated for you.", True),
]
r = 5
for text, head in steps:
    c = ws[f"B{r}"]
    c.value = text
    if head:
        c.font = Font(bold=True, size=12, color=NAVY)
    else:
        c.font = Font(size=11, color="333333")
    r += 1

# ====================================================================== 2. CATEGORIES (engine)
cat = wb.create_sheet("Categories")
cat.sheet_view.showGridLines = False
title(cat, "A1", "Categories → Buckets → Budget", 14)
cat["A1"].font = Font(bold=True, size=14, color=NAVY)
header_cell(cat, "A3", "Category"); header_cell(cat, "B3", "Bucket"); header_cell(cat, "C3", "Monthly Budget")
cat.column_dimensions['A'].width = 26
cat.column_dimensions['B'].width = 20
cat.column_dimensions['C'].width = 16

categories = [
    ("Income",            "Income",            0),
    ("Mortgage / Rent",   "Daily Expenses",    1800),
    ("Utilities",         "Daily Expenses",    200),
    ("Groceries",         "Daily Expenses",    700),
    ("Transport / Fuel",  "Daily Expenses",    250),
    ("Insurance",         "Daily Expenses",    200),
    ("Phone / Internet",  "Daily Expenses",    100),
    ("Health",            "Daily Expenses",    100),
    ("Subscriptions",     "Daily Expenses",    50),
    ("Other Essentials",  "Daily Expenses",    200),
    ("Dining Out",        "Splurge",           250),
    ("Entertainment",     "Splurge",           150),
    ("Shopping",          "Splurge",           150),
    ("Personal Care",     "Splurge",           50),
    ("Holidays",          "Smile",             350),
    ("Big Purchases",     "Smile",             150),
    ("Gifts",             "Smile",             100),
    ("Extra Mortgage",    "Fire Extinguisher", 500),
    ("Investments",       "Fire Extinguisher", 300),
    ("Debt Repayment",    "Fire Extinguisher", 100),
    ("Emergency (Mojo)",  "Mojo",              300),
    ("Transfer",          "Transfer",          0),
    ("Uncategorised",     "Daily Expenses",    0),
]
row = 4
for name, bucket, budget in categories:
    cat[f"A{row}"].value = name
    cat[f"B{row}"].value = bucket
    cat[f"C{row}"].value = budget
    cat[f"C{row}"].number_format = AUD
    for col in "ABC":
        cat[f"{col}{row}"].border = border_all
    row += 1
last_cat = row - 1
# total
cat[f"A{row}"].value = "TOTAL"
cat[f"A{row}"].font = Font(bold=True)
cat[f"C{row}"] = f"=SUM(C4:C{last_cat})"
cat[f"C{row}"].number_format = AUD
cat[f"C{row}"].font = Font(bold=True)
CAT_RANGE_A = f"Categories!$A$4:$A${last_cat}"
CAT_RANGE_AB = f"Categories!$A$4:$B${last_cat}"

# buckets reference list
header_cell(cat, "E3", "Buckets")
buckets = ["Income", "Daily Expenses", "Splurge", "Smile", "Fire Extinguisher", "Mojo", "Transfer"]
for i, b in enumerate(buckets):
    c = cat[f"E{i+4}"]; c.value = b; c.border = border_all
cat.column_dimensions['E'].width = 20
BUCKET_LIST = f"Categories!$E$4:$E${3+len(buckets)}"

# ====================================================================== 3. RULES (auto-categorise)
rules = wb.create_sheet("Rules")
rules.sheet_view.showGridLines = False
title(rules, "A1", "Auto-categorisation rules", 14)
rules["A1"].font = Font(bold=True, size=14, color=NAVY)
rules["A2"].value = "If a transaction description CONTAINS the keyword, it gets this category. Top match wins. Add your own."
rules["A2"].font = Font(italic=True, color="666666")
header_cell(rules, "A3", "Keyword (in description)"); header_cell(rules, "B3", "Category")
rules.column_dimensions['A'].width = 28
rules.column_dimensions['B'].width = 22

rule_rows = [
    ("salary", "Income"), ("payroll", "Income"), ("pay run", "Income"), ("wage", "Income"),
    ("woolworths", "Groceries"), ("coles", "Groceries"), ("aldi", "Groceries"),
    ("iga", "Groceries"), ("costco", "Groceries"),
    ("bp ", "Transport / Fuel"), ("shell", "Transport / Fuel"), ("caltex", "Transport / Fuel"),
    ("ampol", "Transport / Fuel"), ("7-eleven", "Transport / Fuel"), ("uber", "Transport / Fuel"),
    ("opal", "Transport / Fuel"), ("myki", "Transport / Fuel"), ("translink", "Transport / Fuel"),
    ("linkt", "Transport / Fuel"), ("rego", "Transport / Fuel"),
    ("netflix", "Subscriptions"), ("spotify", "Subscriptions"), ("disney", "Subscriptions"),
    ("prime video", "Subscriptions"), ("youtube", "Subscriptions"), ("apple.com", "Subscriptions"),
    ("kayo", "Subscriptions"), ("audible", "Subscriptions"),
    ("telstra", "Phone / Internet"), ("optus", "Phone / Internet"), ("vodafone", "Phone / Internet"),
    ("aussie broadband", "Phone / Internet"), ("tpg", "Phone / Internet"), ("belong", "Phone / Internet"),
    ("agl", "Utilities"), ("origin energy", "Utilities"), ("energy australia", "Utilities"),
    ("water", "Utilities"), ("council", "Utilities"), ("gas", "Utilities"),
    ("mortgage", "Mortgage / Rent"), ("home loan", "Mortgage / Rent"), ("rent", "Mortgage / Rent"),
    ("real estate", "Mortgage / Rent"),
    ("insurance", "Insurance"), ("nrma", "Insurance"), ("aami", "Insurance"), ("budget direct", "Insurance"),
    ("medibank", "Health"), ("bupa", "Health"), ("nib", "Health"), ("chemist", "Health"),
    ("pharmacy", "Health"), ("priceline", "Health"), ("dental", "Health"), ("doctor", "Health"),
    ("mcdonald", "Dining Out"), ("kfc", "Dining Out"), ("uber eats", "Dining Out"),
    ("menulog", "Dining Out"), ("doordash", "Dining Out"), ("cafe", "Dining Out"),
    ("restaurant", "Dining Out"), ("coffee", "Dining Out"), ("bws", "Dining Out"),
    ("dan murphy", "Dining Out"), ("liquor", "Dining Out"),
    ("jb hi-fi", "Shopping"), ("kmart", "Shopping"), ("target", "Shopping"), ("big w", "Shopping"),
    ("bunnings", "Shopping"), ("myer", "Shopping"), ("david jones", "Shopping"),
    ("amazon", "Shopping"), ("ebay", "Shopping"), ("officeworks", "Shopping"),
    ("qantas", "Holidays"), ("jetstar", "Holidays"), ("virgin", "Holidays"),
    ("airbnb", "Holidays"), ("booking.com", "Holidays"), ("hotel", "Holidays"), ("flight", "Holidays"),
    ("gym", "Personal Care"), ("fitness", "Personal Care"), ("hair", "Personal Care"),
    ("anytime", "Personal Care"),
    ("vanguard", "Investments"), ("commsec", "Investments"), ("stake", "Investments"),
    ("spaceship", "Investments"), ("etf", "Investments"),
]
rr = 4
for kw, c in rule_rows:
    rules[f"A{rr}"].value = kw
    rules[f"B{rr}"].value = c
    rules[f"A{rr}"].border = border_all
    rules[f"B{rr}"].border = border_all
    rr += 1
RULES_KW = "Rules!$A$4:$A$200"
RULES_CAT = "Rules!$B$4:$B$200"

# ====================================================================== 4. BUDGET
bud = wb.create_sheet("Budget")
bud.sheet_view.showGridLines = False
for col, w in {'A':24,'B':14,'C':16,'D':18,'E':14,'F':26}.items():
    bud.column_dimensions[col].width = w
title(bud, "A1", "Budget & Pay Split", 16)
bud["A1"].font = Font(bold=True, size=16, color=NAVY)

label(bud, "A3", "Monthly take-home pay (net)")
inputcell(bud, "B3", 6000, AUD)
label(bud, "A4", "Pays per year")
inputcell(bud, "B4", 12)
label(bud, "A5", "Take-home PER PAY")
bud["B5"] = "=B3"           # monthly pay = per pay
bud["B5"].number_format = AUD
bud["B5"].font = Font(bold=True, color=TEAL)

# buckets table
header_cell(bud, "A7", "Bucket")
header_cell(bud, "B7", "Target %")
header_cell(bud, "C7", "Target $/mth")
header_cell(bud, "D7", "Budgeted in categories")
header_cell(bud, "E7", "Variance")
header_cell(bud, "F7", "Suggested account")
bucket_targets = [
    ("Daily Expenses",    0.60, "Everyday transaction account"),
    ("Splurge",           0.10, "Second everyday account"),
    ("Smile",             0.10, "High-interest online saver"),
    ("Fire Extinguisher", 0.15, "Offset / savings"),
    ("Mojo",              0.05, "Online saver @ a DIFFERENT bank"),
]
br = 8
for name, pct, acct in bucket_targets:
    bud[f"A{br}"].value = name
    inputcell(bud, f"B{br}", pct, PCT)
    bud[f"C{br}"] = f"=B{br}*$B$3";                bud[f"C{br}"].number_format = AUD
    bud[f"D{br}"] = f'=SUMIF(Categories!$B:$B,A{br},Categories!$C:$C)'; bud[f"D{br}"].number_format = AUD
    bud[f"E{br}"] = f"=D{br}-C{br}";               bud[f"E{br}"].number_format = AUD
    bud[f"F{br}"].value = acct
    for col in "ABCDEF":
        bud[f"{col}{br}"].border = border_all
    br += 1
tot = br
bud[f"A{tot}"].value = "TOTAL"; bud[f"A{tot}"].font = Font(bold=True)
bud[f"B{tot}"] = f"=SUM(B8:B{br-1})"; bud[f"B{tot}"].number_format = PCT
bud[f"C{tot}"] = f"=SUM(C8:C{br-1})"; bud[f"C{tot}"].number_format = AUD
bud[f"D{tot}"] = f"=SUM(D8:D{br-1})"; bud[f"D{tot}"].number_format = AUD
bud[f"E{tot}"] = f"=SUM(E8:E{br-1})"; bud[f"E{tot}"].number_format = AUD
for col in "ABCDE":
    bud[f"{col}{tot}"].font = Font(bold=True)
    bud[f"{col}{tot}"].border = border_all
# conditional format variance column
bud.conditional_formatting.add(f"E8:E{br-1}",
    CellIsRule(operator="lessThan", formula=["-1"], fill=PatternFill("solid", fgColor="F8D7DA")))
bud.conditional_formatting.add(f"E8:E{br-1}",
    CellIsRule(operator="greaterThan", formula=["1"], fill=PatternFill("solid", fgColor="FFF3CD")))

note_r = tot + 2
bud[f"A{note_r}"].value = ("Tip: aim for Total % = 100% and each Variance ≈ $0. The % cells are yellow – "
                           "tweak them to suit your life. Adjust category $ amounts on the Categories tab.")
bud[f"A{note_r}"].font = Font(italic=True, color="666666")
bud.merge_cells(f"A{note_r}:F{note_r}")

# ====================================================================== 5. ACCOUNTS
acc = wb.create_sheet("Accounts")
acc.sheet_view.showGridLines = False
for col, w in {'A':22,'B':30,'C':40,'D':12,'E':14,'F':12,'G':40}.items():
    acc.column_dimensions[col].width = w
title(acc, "A1", "Accounts to set up & auto-transfers", 16)
acc["A1"].font = Font(bold=True, size=16, color=NAVY)
acc["A2"].value = "Open these accounts, then create an automatic transfer for the $ shown on each payday. Set bills to direct-debit from Daily Expenses."
acc["A2"].font = Font(italic=True, color="666666")
for i, h in enumerate(["Account (nickname)","Where to open it","What it's for","% / pay","$ / pay","Debit card?","Notes"]):
    header_cell(acc, f"{get_column_letter(i+1)}4", h)
acc_rows = [
    ("Daily Expenses","Your main bank – everyday account","Rent/mortgage, all bills, groceries, fuel, insurance","Daily Expenses","Yes","Set every regular bill to direct-debit from here."),
    ("Splurge","Second everyday account (same or other bank)","Guilt-free fun money – spend it all, no guilt","Splurge","Yes","Carry this card; leave Daily card at home."),
    ("Smile","High-interest online saver","Holidays, big purchases, gifts (medium-term joy)","Smile","No","Name the account after the goal for motivation."),
    ("Fire Extinguisher","Mortgage offset, or a savings account","Extra mortgage / kill debt / invest","Fire Extinguisher","No","If you have debt, throw this at the smallest debt first."),
    ("Mojo","Online saver at a DIFFERENT bank","Emergency safety net – your peace of mind","Mojo","No","Out of sight, out of mind. Only for true emergencies."),
]
ar = 5
for nick, where, purpose, bname, card, notes in acc_rows:
    acc[f"A{ar}"].value = nick
    acc[f"B{ar}"].value = where
    acc[f"C{ar}"].value = purpose
    acc[f"D{ar}"] = f'=VLOOKUP("{bname}",Budget!$A$8:$B$12,2,FALSE)'; acc[f"D{ar}"].number_format = PCT
    acc[f"E{ar}"] = f'=VLOOKUP("{bname}",Budget!$A$8:$C$12,3,FALSE)'; acc[f"E{ar}"].number_format = AUD
    acc[f"F{ar}"].value = card
    acc[f"G{ar}"].value = notes
    for col in "ABCDEFG":
        acc[f"{col}{ar}"].border = border_all
        acc[f"{col}{ar}"].alignment = Alignment(wrap_text=True, vertical="top")
    ar += 1
acc[f"A{ar}"].value = "TOTAL each pay"; acc[f"A{ar}"].font = Font(bold=True)
acc[f"E{ar}"] = f"=SUM(E5:E{ar-1})"; acc[f"E{ar}"].number_format = AUD; acc[f"E{ar}"].font = Font(bold=True)
for col in "ABCDEFG":
    acc[f"{col}{ar}"].border = border_all
ar += 2
acc[f"A{ar}"].value = "Also remember: Superannuation (~15% pre-tax) is paid by your employer and grows your retirement outside these accounts."
acc[f"A{ar}"].font = Font(italic=True, color=TEAL)
acc.merge_cells(f"A{ar}:G{ar}")

# ====================================================================== 6. TRANSACTIONS
tx = wb.create_sheet("Transactions")
tx.sheet_view.showGridLines = False
for col, w in {'A':12,'B':36,'C':13,'D':18,'E':18,'F':18,'G':12,'H':24}.items():
    tx.column_dimensions[col].width = w
title(tx, "A1", "Transactions  –  paste your weekly CSV into columns A–C", 13)
tx["A1"].font = Font(bold=True, size=13, color=NAVY)
heads = ["Date","Description","Amount","Account","Category (auto)","Bucket (auto)","Month","Notes"]
for i, h in enumerate(heads):
    header_cell(tx, f"{get_column_letter(i+1)}2", h)
tx.freeze_panes = "A3"

FIRST_TX = 3
LAST_TX = 502   # 500 rows of capacity
# data validation for Account
dv_acct = DataValidation(type="list", formula1='=Accounts!$A$5:$A$9', allow_blank=True)
tx.add_data_validation(dv_acct)
dv_acct.add(f"D{FIRST_TX}:D{LAST_TX}")

# sample data (June 2026) so the dashboard has something to show
samples = [
    ("2026-06-01", "Employer Pay Run - Salary", 6000),
    ("2026-06-02", "Mortgage Repayment - Home Loan", -1800),
    ("2026-06-03", "Woolworths 1234 Sydney", -182.40),
    ("2026-06-04", "AGL Energy", -160.00),
    ("2026-06-05", "BP Service Station", -95.30),
    ("2026-06-06", "Netflix.com", -22.99),
    ("2026-06-07", "Uber Eats", -41.20),
    ("2026-06-08", "Telstra Mobile", -65.00),
    ("2026-06-09", "Coles 5678", -120.15),
    ("2026-06-10", "Transfer to Mojo Saver", -300),
    ("2026-06-11", "Qantas Flights", -240.00),
    ("2026-06-12", "JB Hi-Fi", -149.00),
    ("2026-06-13", "Cafe Latte", -9.50),
    ("2026-06-14", "Bunnings Warehouse", -86.70),
]
for i, (d, desc, amt) in enumerate(samples):
    rr = FIRST_TX + i
    tx[f"A{rr}"].value = d
    tx[f"A{rr}"].number_format = DMY
    tx[f"B{rr}"].value = desc
    tx[f"C{rr}"].value = amt

# formulas for every capacity row
for rr in range(FIRST_TX, LAST_TX + 1):
    tx[f"A{rr}"].number_format = DMY
    tx[f"C{rr}"].number_format = AUD2
    # Category: first rule whose keyword appears in the description
    tx[f"E{rr}"] = (f'=IF($B{rr}="","",IFERROR(INDEX({RULES_CAT},'
                    f'MATCH(TRUE,ISNUMBER(SEARCH({RULES_KW},$B{rr})),0)),"Uncategorised"))')
    # Bucket: look the category up in Categories
    tx[f"F{rr}"] = f'=IF($E{rr}="","",IFERROR(VLOOKUP($E{rr},{CAT_RANGE_AB},2,FALSE),"Uncategorised"))'
    # Month: first day of the month
    tx[f"G{rr}"] = f'=IF($A{rr}="","",EOMONTH($A{rr},-1)+1)'
    tx[f"G{rr}"].number_format = MMMYYYY
    for col in "ABCDEFGH":
        tx[f"{col}{rr}"].border = border_all
# highlight uncategorised
tx.conditional_formatting.add(f"E{FIRST_TX}:E{LAST_TX}",
    CellIsRule(operator="equal", formula=['"Uncategorised"'],
               fill=PatternFill("solid", fgColor="F8D7DA")))

TX_AMT = f"Transactions!$C${FIRST_TX}:$C${LAST_TX}"
TX_CAT = f"Transactions!$E${FIRST_TX}:$E${LAST_TX}"
TX_BUCKET = f"Transactions!$F${FIRST_TX}:$F${LAST_TX}"
TX_MONTH = f"Transactions!$G${FIRST_TX}:$G${LAST_TX}"

# ====================================================================== 7. MONTHLY SUMMARY
summ = wb.create_sheet("Monthly Summary")
summ.sheet_view.showGridLines = False
for col, w in {'A':24,'B':16,'C':16,'D':16,'E':4,'F':14,'G':14,'H':14,'I':14}.items():
    summ.column_dimensions[col].width = w
title(summ, "A1", "Monthly Summary – budget vs actual", 16)
summ["A1"].font = Font(bold=True, size=16, color=NAVY)
label(summ, "A2", "Viewing month:")
inputcell(summ, "B2", "=EOMONTH(TODAY(),-1)+1", MMMYYYY)
summ["C2"].value = "(type any 1st-of-month date, e.g. 1/06/2026)"
summ["C2"].font = Font(italic=True, color="666666")

header_cell(summ, "A4", "Category")
header_cell(summ, "B4", "Budget")
header_cell(summ, "C4", "Actual (spend)")
header_cell(summ, "D4", "Variance")
sr = 5
for name, bucket, _ in categories:
    if bucket in ("Income", "Transfer"):
        continue
    summ[f"A{sr}"].value = name
    summ[f"B{sr}"] = f'=IFERROR(VLOOKUP(A{sr},Categories!$A:$C,3,FALSE),0)'
    summ[f"C{sr}"] = f'=-SUMIFS({TX_AMT},{TX_CAT},A{sr},{TX_MONTH},$B$2,{TX_AMT},"<0")'
    summ[f"D{sr}"] = f"=B{sr}-C{sr}"
    for col in "BCD":
        summ[f"{col}{sr}"].number_format = AUD
    for col in "ABCD":
        summ[f"{col}{sr}"].border = border_all
    sr += 1
summ[f"A{sr}"].value = "TOTAL"; summ[f"A{sr}"].font = Font(bold=True)
for col in "BCD":
    summ[f"{col}{sr}"] = f"=SUM({col}5:{col}{sr-1})"
    summ[f"{col}{sr}"].number_format = AUD
    summ[f"{col}{sr}"].font = Font(bold=True)
for col in "ABCD":
    summ[f"{col}{sr}"].border = border_all
summ.conditional_formatting.add(f"D5:D{sr-1}",
    CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="F8D7DA")))
summ.conditional_formatting.add(f"D5:D{sr-1}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=PatternFill("solid", fgColor="D4EDDA")))

# 12-month trend block (used by dashboard line chart)
header_cell(summ, "F4", "Month")
header_cell(summ, "G4", "Income")
header_cell(summ, "H4", "Expenses")
header_cell(summ, "I4", "Net")
for i in range(12):
    rr = 5 + i
    if i == 0:
        summ[f"F{rr}"] = "=EDATE($B$2,-11)"
    else:
        summ[f"F{rr}"] = f"=EDATE(F{rr-1},1)"
    summ[f"F{rr}"].number_format = MMMYYYY
    summ[f"G{rr}"] = f'=SUMIFS({TX_AMT},{TX_MONTH},F{rr},{TX_AMT},">0")'
    summ[f"H{rr}"] = f'=-SUMIFS({TX_AMT},{TX_MONTH},F{rr},{TX_AMT},"<0")'
    summ[f"I{rr}"] = f"=G{rr}-H{rr}"
    for col in "GHI":
        summ[f"{col}{rr}"].number_format = AUD
    for col in "FGHI":
        summ[f"{col}{rr}"].border = border_all
TREND_FIRST, TREND_LAST = 5, 16

# ====================================================================== 8. SAVINGS GOALS
goals = wb.create_sheet("Savings Goals")
goals.sheet_view.showGridLines = False
for col, w in {'A':26,'B':14,'C':14,'D':14,'E':16,'F':16,'G':12}.items():
    goals.column_dimensions[col].width = w
title(goals, "A1", "Savings Goals & Sinking Funds", 16)
goals["A1"].font = Font(bold=True, size=16, color=NAVY)
for i, h in enumerate(["Goal","Target $","Saved $","Remaining","Target date","$ / month needed","Progress"]):
    header_cell(goals, f"{get_column_letter(i+1)}3", h)
goal_rows = [
    ("Mojo – Emergency fund", 15000, 2000, "2026-12-31"),
    ("Holiday", 6000, 1200, "2026-12-01"),
    ("New car", 20000, 5000, "2028-06-01"),
    ("Home deposit / extra", 50000, 8000, "2029-06-01"),
    ("Christmas", 1500, 300, "2026-12-01"),
]
gr = 4
for name, target, saved, date in goal_rows:
    goals[f"A{gr}"].value = name
    inputcell(goals, f"B{gr}", target, AUD)
    inputcell(goals, f"C{gr}", saved, AUD)
    goals[f"D{gr}"] = f"=B{gr}-C{gr}"; goals[f"D{gr}"].number_format = AUD
    inputcell(goals, f"E{gr}", date, DMY)
    goals[f"F{gr}"] = f'=IFERROR(MAX(0,D{gr})/MAX(1,DATEDIF(TODAY(),E{gr},"m")),0)'
    goals[f"F{gr}"].number_format = AUD
    goals[f"G{gr}"] = f"=IFERROR(C{gr}/B{gr},0)"; goals[f"G{gr}"].number_format = PCT
    for col in "ABCDEFG":
        goals[f"{col}{gr}"].border = border_all
    gr += 1
# data bar on progress
goals.conditional_formatting.add(f"G4:G{gr-1}",
    ColorScaleRule(start_type="num", start_value=0, start_color="F8D7DA",
                   mid_type="num", mid_value=0.5, mid_color="FFF3CD",
                   end_type="num", end_value=1, end_color="D4EDDA"))
goals[f"A{gr}"].value = "Note: 'Mojo – Emergency fund' Saved cell (C4) feeds the Dashboard. Keep it current."
goals[f"A{gr}"].font = Font(italic=True, color="666666")
goals.merge_cells(f"A{gr}:G{gr}")

# ====================================================================== 9. NET WORTH
nw = wb.create_sheet("Net Worth")
nw.sheet_view.showGridLines = False
for col in "ABCDEFGHI":
    nw.column_dimensions[col].width = 15
nw.column_dimensions['A'].width = 13
title(nw, "A1", "Net Worth tracker", 16)
nw["A1"].font = Font(bold=True, size=16, color=NAVY)
nw["A2"].value = "Add a row each month-end. Net Worth = everything you own − everything you owe."
nw["A2"].font = Font(italic=True, color="666666")
nw_heads = ["Date","Cash & Savings","Super","Investments","Property","Other assets","Home loan","Other debts","Net Worth"]
for i, h in enumerate(nw_heads):
    header_cell(nw, f"{get_column_letter(i+1)}4", h)
nw_samples = [
    ("2026-04-30", 12000, 85000, 15000, 650000, 5000, 520000, 8000),
    ("2026-05-31", 13500, 86500, 16000, 650000, 5000, 518000, 7500),
    ("2026-06-30", 15000, 88000, 17000, 660000, 5000, 516000, 7000),
]
nr = 5
for d, cash, sup, inv, prop, other, loan, debt in nw_samples:
    nw[f"A{nr}"].value = d; nw[f"A{nr}"].number_format = DMY
    vals = [cash, sup, inv, prop, other, loan, debt]
    for j, v in enumerate(vals):
        c = nw[f"{get_column_letter(j+2)}{nr}"]
        c.value = v; c.number_format = AUD
    nw[f"I{nr}"] = f"=SUM(B{nr}:F{nr})-SUM(G{nr}:H{nr})"; nw[f"I{nr}"].number_format = AUD
    nw[f"I{nr}"].font = Font(bold=True, color=GREEN)
    for col in "ABCDEFGHI":
        nw[f"{col}{nr}"].border = border_all
    nr += 1
# extra blank rows with NW formula
for rr in range(nr, nr+12):
    nw[f"A{rr}"].number_format = DMY
    nw[f"I{rr}"] = f'=IF(COUNT(B{rr}:H{rr})=0,"",SUM(B{rr}:F{rr})-SUM(G{rr}:H{rr}))'
    nw[f"I{rr}"].number_format = AUD
    for col in "ABCDEFGHI":
        nw[f"{col}{rr}"].border = border_all
NW_FIRST, NW_LAST = 5, 7

nw_chart = LineChart()
nw_chart.title = "Net Worth over time"
nw_chart.style = 12
nw_chart.height = 7; nw_chart.width = 16
data = Reference(nw, min_col=9, min_row=4, max_row=NW_LAST)
cats_ref = Reference(nw, min_col=1, min_row=NW_FIRST, max_row=NW_LAST)
nw_chart.add_data(data, titles_from_data=True)
nw_chart.set_categories(cats_ref)
nw.add_chart(nw_chart, "K4")

# ====================================================================== 10. DASHBOARD
dash = wb.create_sheet("Dashboard")
dash.sheet_view.showGridLines = False
for col, w in {'A':26,'B':16,'C':16,'D':4}.items():
    dash.column_dimensions[col].width = w
title(dash, "A1", "💰  Cashflow Dashboard", 18)
dash["A1"].font = Font(bold=True, size=18, color=NAVY)
label(dash, "A2", "Viewing month:")
dash["B2"] = "='Monthly Summary'!B2"
dash["B2"].number_format = MMMYYYY
dash["B2"].font = Font(bold=True, color=TEAL)
dash["C2"].value = "(change on Monthly Summary tab)"
dash["C2"].font = Font(italic=True, color="999999", size=9)

# KPI cards
kpis = [
    ("Income this month",   f'=SUMIFS({TX_AMT},{TX_MONTH},$B$2,{TX_AMT},">0")', AUD, GREEN),
    ("Spent this month",    f'=-SUMIFS({TX_AMT},{TX_MONTH},$B$2,{TX_AMT},"<0")', AUD, RED),
    ("Surplus / (Deficit)", "=B4-B5", AUD, NAVY),
    ("Savings rate",        "=IF(B4=0,0,(B4-B5)/B4)", PCT1, TEAL),
    ("Monthly budget",      "=SUM(Categories!$C:$C)", AUD, NAVY),
    ("Mojo (emergency) balance", "='Savings Goals'!$C$4", AUD, AMBER),
    ("Mojo target",         "='Savings Goals'!$B$4", AUD, "999999"),
]
kr = 4
for name, formula, fmt, color in kpis:
    c = dash[f"A{kr}"]; c.value = name; c.font = Font(bold=True, color="333333")
    c.fill = PatternFill("solid", fgColor=LIGHT)
    c.border = border_all
    v = dash[f"B{kr}"]; v.value = formula; v.number_format = fmt
    v.font = Font(bold=True, size=12, color=color); v.border = border_all
    kr += 1
dash.conditional_formatting.add("B6",
    CellIsRule(operator="lessThan", formula=["0"], font=Font(bold=True, color=RED)))

# bucket table for charts
btab = kr + 1
header_cell(dash, f"A{btab}", "Bucket")
header_cell(dash, f"B{btab}", "Budgeted")
header_cell(dash, f"C{btab}", "Actual")
chart_buckets = ["Daily Expenses", "Splurge", "Smile", "Fire Extinguisher", "Mojo"]
b0 = btab + 1
for i, b in enumerate(chart_buckets):
    rr = b0 + i
    dash[f"A{rr}"].value = b
    dash[f"B{rr}"] = f'=SUMIF(Categories!$B:$B,A{rr},Categories!$C:$C)'
    dash[f"C{rr}"] = f'=-SUMIFS({TX_AMT},{TX_BUCKET},A{rr},{TX_MONTH},$B$2,{TX_AMT},"<0")'
    for col in "BC":
        dash[f"{col}{rr}"].number_format = AUD
    for col in "ABC":
        dash[f"{col}{rr}"].border = border_all
b_last = b0 + len(chart_buckets) - 1

# Doughnut: budget allocation by bucket
dough = DoughnutChart()
dough.title = "Where each $ is allocated (budget)"
dough.height = 7.5; dough.width = 9
ddata = Reference(dash, min_col=2, min_row=btab, max_row=b_last)
dlabels = Reference(dash, min_col=1, min_row=b0, max_row=b_last)
dough.add_data(ddata, titles_from_data=True)
dough.set_categories(dlabels)
dash.add_chart(dough, "E4")

# Bar: budgeted vs actual by bucket
bar = BarChart()
bar.type = "col"; bar.title = "Budget vs Actual by bucket (this month)"
bar.height = 7.5; bar.width = 11
bdata = Reference(dash, min_col=2, max_col=3, min_row=btab, max_row=b_last)
bcats = Reference(dash, min_col=1, min_row=b0, max_row=b_last)
bar.add_data(bdata, titles_from_data=True)
bar.set_categories(bcats)
bar.y_axis.numFmt = AUD; bar.y_axis.majorGridlines = None
dash.add_chart(bar, "L4")

# Line: 12-month net cashflow
line = LineChart()
line.title = "Income, Expenses & Net (12 months)"
line.height = 8; line.width = 20
ldata = Reference(summ, min_col=7, max_col=9, min_row=4, max_row=TREND_LAST)
lcats = Reference(summ, min_col=6, min_row=TREND_FIRST, max_row=TREND_LAST)
line.add_data(ldata, titles_from_data=True)
line.set_categories(lcats)
line.y_axis.numFmt = AUD
dash.add_chart(line, f"E{b_last+3}")

# order tabs nicely
order = ["Start Here","Dashboard","Budget","Accounts","Transactions",
         "Monthly Summary","Savings Goals","Net Worth","Categories","Rules"]
wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 99)
wb.active = wb.sheetnames.index("Dashboard")

out = "finance/Cashflow_Budget.xlsx"
wb.save(out)
print("Saved", out)
