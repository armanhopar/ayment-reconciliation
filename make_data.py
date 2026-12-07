"""Project 3: match card payments and bank deposits to invoices for a made-up home-services company.
Shows unapplied payments, processor fees, deposits that don't match a payout. Synthetic data, fixed seed."""
import random, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

random.seed(23)
F = "Arial"
hf = Font(name=F, bold=True, color="FFFFFF"); fill = PatternFill("solid", fgColor="1F3864")
body = Font(name=F, size=10); blue = Font(name=F, size=10, color="0000FF")
money = '$#,##0.00;($#,##0.00);"-"'
custs = ["Miller Residence", "Oak Street Dental", "Lopez Family", "Bright Bakery", "Harbor Storage",
         "Patel Residence", "Sunset Motel", "Riverside Church", "Blue Pine Cafe", "Westside Gym"]

# 50 open invoices
inv = []
for i in range(50):
    amt = round(random.choice([random.uniform(150, 900), random.uniform(900, 3000)]), 2)
    inv.append([f"INV-{20101+i}", random.choice(custs), amt])

# 46 card payments; planted problems
pays = []
start = dt.date(2026, 11, 2)
skip = {7, 19, 33, 41}                       # invoices nobody paid yet
for i, (num, cust, amt) in enumerate(inv):
    if i in skip:
        continue
    paid = amt
    ref = num
    if i in (12, 27): paid = round(amt - 50, 2)      # short payment
    if i == 38: ref = ""                              # payment with no invoice number (unapplied)
    d = start + dt.timedelta(days=random.randint(0, 13))
    pays.append([f"PAY-{7001+len(pays)}", d, cust, ref, paid])

# payouts: processor batches payments by date, keeps 2.9% + $0.30 per payment
FEE_PCT, FEE_FIX = 0.029, 0.30
batches = {}
for p in pays:
    batches.setdefault(p[1], []).append(p)
deps = []
for k, d in enumerate(sorted(batches)):
    gross = sum(p[4] for p in batches[d])
    net = round(gross - sum(round(p[4] * FEE_PCT + FEE_FIX, 2) for p in batches[d]), 2)
    if k == 3: net = round(net - 125.00, 2)       # bank shows less than expected (chargeback/hold)
    deps.append([d + dt.timedelta(days=2), f"Card payout {d.isoformat()}", d, net])

wb = Workbook()
rd = wb.active; rd.title = "README"
for i, t in enumerate([
    "Payment and deposit reconciliation (practice project, synthetic data)", "",
    "Scenario: a home-services company takes card payments on its invoices. The card processor pays out",
    "once a day after taking its fee. The bookkeeper asks why the bank deposits don't match the invoices.",
    "", "Sheets:",
    "  Invoices      - 50 invoices (input)",
    "  Payments      - 46 card payments, each meant to reference an invoice (input)",
    "  Deposits      - bank deposits from the processor, one per payment day (input)",
    "  Invoice_Check - paid amount and status per invoice: Paid, Short paid, Unpaid",
    "  Payment_Check - flags payments that don't point to a real invoice (unapplied)",
    "  Deposit_Check - expected payout (payments minus fees) vs what the bank received",
    "  Summary       - totals and counts of every problem",
    "", "Fee rate and fixed fee are on Summary (yellow cells). All numbers are made up."], 1):
    rd.cell(row=i, column=1, value=t).font = Font(name=F, bold=(i == 1), size=12 if i == 1 else 10)
rd.column_dimensions["A"].width = 105

def sheet(name, heads, widths, data, fmts):
    ws = wb.create_sheet(name)
    for c, (h, w) in enumerate(zip(heads, widths), 1):
        cell = ws.cell(row=1, column=c, value=h); cell.font = hf; cell.fill = fill
        ws.column_dimensions[cell.column_letter].width = w
    ws.freeze_panes = "A2"
    for i, r in enumerate(data, 2):
        for c, v in enumerate(r, 1):
            cell = ws.cell(row=i, column=c, value=v); cell.font = blue
            if c in fmts: cell.number_format = fmts[c]
    return ws, len(data) + 1

wi, nI = sheet("Invoices", ["Invoice #", "Customer", "Amount"], [12, 20, 12], inv, {3: money})
wp, nP = sheet("Payments", ["Payment #", "Date", "Customer", "Invoice ref", "Amount"], [12, 12, 20, 12, 12], pays, {2: "yyyy-mm-dd", 5: money})
wd, nD = sheet("Deposits", ["Bank date", "Description", "Payment date", "Amount"], [12, 26, 13, 12], deps, {1: "yyyy-mm-dd", 3: "yyyy-mm-dd", 4: money})

ic = wb.create_sheet("Invoice_Check")
for c, (h, w) in enumerate(zip(["Invoice #", "Customer", "Amount", "Paid", "Difference", "Status"], [12, 20, 12, 12, 12, 12]), 1):
    cell = ic.cell(row=1, column=c, value=h); cell.font = hf; cell.fill = fill; ic.column_dimensions[cell.column_letter].width = w
for i in range(2, nI + 1):
    ic[f"A{i}"] = f"=Invoices!A{i}"; ic[f"B{i}"] = f"=Invoices!B{i}"; ic[f"C{i}"] = f"=Invoices!C{i}"
    ic[f"D{i}"] = f"=SUMIFS(Payments!$E$2:$E${nP},Payments!$D$2:$D${nP},A{i})"
    ic[f"E{i}"] = f"=ROUND(C{i}-D{i},2)"
    ic[f"F{i}"] = f'=IF(D{i}=0,"Unpaid",IF(E{i}>0,"Short paid",IF(E{i}<0,"Overpaid","Paid")))'
    for c in "ABCDEF": ic[f"{c}{i}"].font = body
    for c in "CDE": ic[f"{c}{i}"].number_format = money

pc = wb.create_sheet("Payment_Check")
for c, (h, w) in enumerate(zip(["Payment #", "Customer", "Invoice ref", "Amount", "Status"], [12, 20, 12, 12, 14]), 1):
    cell = pc.cell(row=1, column=c, value=h); cell.font = hf; cell.fill = fill; pc.column_dimensions[cell.column_letter].width = w
for i in range(2, nP + 1):
    pc[f"A{i}"] = f"=Payments!A{i}"; pc[f"B{i}"] = f"=Payments!C{i}"
    pc[f"C{i}"] = f'=IF(Payments!D{i}="","",Payments!D{i})'; pc[f"D{i}"] = f"=Payments!E{i}"
    pc[f"E{i}"] = f'=IF(COUNTIF(Invoices!$A$2:$A${nI},C{i})=0,"Unapplied","Applied")'
    for c in "ABCDE": pc[f"{c}{i}"].font = body
    pc[f"D{i}"].number_format = money

sm = wb.create_sheet("Summary")
sm.column_dimensions["A"].width = 34; sm.column_dimensions["B"].width = 14; sm.column_dimensions["C"].width = 14
sm["A1"] = "Processor fee %"; sm["B1"] = FEE_PCT; sm["B1"].number_format = "0.0%"
sm["A2"] = "Processor fixed fee per payment"; sm["B2"] = FEE_FIX; sm["B2"].number_format = money
for c in ("B1", "B2"):
    sm[c].font = blue; sm[c].fill = PatternFill("solid", fgColor="FFFF00")

dc = wb.create_sheet("Deposit_Check")
for c, (h, w) in enumerate(zip(["Payment date", "Payments", "Gross ($)", "Fees ($)", "Expected payout", "Bank deposit", "Difference", "Status"],
                               [13, 10, 12, 10, 14, 13, 12, 12]), 1):
    cell = dc.cell(row=1, column=c, value=h); cell.font = hf; cell.fill = fill; dc.column_dimensions[cell.column_letter].width = w
P_D, P_E = f"Payments!$B$2:$B${nP}", f"Payments!$E$2:$E${nP}"
for i in range(2, nD + 1):
    dc[f"A{i}"] = f"=Deposits!C{i}"
    dc[f"B{i}"] = f"=COUNTIF({P_D},A{i})"
    dc[f"C{i}"] = f"=SUMIFS({P_E},{P_D},A{i})"
    dc[f"D{i}"] = f"=ROUND(C{i}*Summary!$B$1+B{i}*Summary!$B$2,2)"
    dc[f"E{i}"] = f"=C{i}-D{i}"
    dc[f"F{i}"] = f"=Deposits!D{i}"
    dc[f"G{i}"] = f"=ROUND(F{i}-E{i},2)"
    dc[f"H{i}"] = f'=IF(ABS(G{i})<=0.05,"Matches","Check")'
    for c in "ABCDEFGH": dc[f"{c}{i}"].font = body
    dc[f"A{i}"].number_format = "yyyy-mm-dd"
    for c in "CDEFG": dc[f"{c}{i}"].number_format = money

rows = [("Invoices", f"=COUNTA(Invoices!A2:A{nI})", f"=SUM(Invoices!C2:C{nI})"),
        ("  Paid in full", f'=COUNTIF(Invoice_Check!F2:F{nI},"Paid")', f'=SUMIFS(Invoice_Check!C2:C{nI},Invoice_Check!F2:F{nI},"Paid")'),
        ("  Short paid", f'=COUNTIF(Invoice_Check!F2:F{nI},"Short paid")', f'=SUMIFS(Invoice_Check!E2:E{nI},Invoice_Check!F2:F{nI},"Short paid")'),
        ("  Unpaid (no payment found)", f'=COUNTIF(Invoice_Check!F2:F{nI},"Unpaid")', f'=SUMIFS(Invoice_Check!C2:C{nI},Invoice_Check!F2:F{nI},"Unpaid")'),
        ("Payments", f"=COUNTA(Payments!A2:A{nP})", f"=SUM(Payments!E2:E{nP})"),
        ("  Unapplied (no valid invoice)", f'=COUNTIF(Payment_Check!E2:E{nP},"Unapplied")', f'=SUMIFS(Payment_Check!D2:D{nP},Payment_Check!E2:E{nP},"Unapplied")'),
        ("Processor fees", "", f"=SUM(Deposit_Check!D2:D{nD})"),
        ("Bank deposits", f"=COUNTA(Deposits!A2:A{nD})", f"=SUM(Deposits!D2:D{nD})"),
        ("  Deposits that don't match payout", f'=COUNTIF(Deposit_Check!H2:H{nD},"Check")', f'=SUMIFS(Deposit_Check!G2:G{nD},Deposit_Check!H2:H{nD},"Check")')]
sm["A4"], sm["B4"], sm["C4"] = "Item", "Count", "Amount ($)"
for c in "ABC": sm[f"{c}4"].font = hf; sm[f"{c}4"].fill = fill
for k, (a, b, c) in enumerate(rows, 5):
    sm[f"A{k}"] = a; sm[f"B{k}"] = b if b else None; sm[f"C{k}"] = c
    for col in "ABC": sm[f"{col}{k}"].font = Font(name=F, size=10, bold=not a.startswith(" "))
    sm[f"C{k}"].number_format = money
wb.move_sheet("Summary", offset=-(wb.sheetnames.index("Summary") - 1))
wb.save("payment-reconciliation.xlsx")
print(len(inv), "invoices", len(pays), "payments", len(deps), "deposits")
