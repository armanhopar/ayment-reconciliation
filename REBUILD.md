# Rebuild it yourself (about 1.5 hours)

## Setup

1. Open `payment-reconciliation.xlsx`, then save a copy as `my-rebuild.xlsx`.
2. Delete **Invoice_Check**, **Payment_Check** and **Deposit_Check**. Keep **Invoices**, **Payments**, **Deposits** and the two fee cells on **Summary** (B1 = 2.9%, B2 = $0.30).

## Step 1. Invoice_Check: how much was paid on each invoice?

Fill row 2, then copy it down to row 51:

| Column | Formula | In plain words |
|---|---|---|
| A to C | `=Invoices!A2`, `B2`, `C2` | invoice, customer, amount |
| D | `=SUMIFS(Payments!$E$2:$E$47,Payments!$D$2:$D$47,A2)` | add up every payment that references this invoice |
| E | `=ROUND(C2-D2,2)` | what is still owed |
| F | `=IF(D2=0,"Unpaid",IF(E2>0,"Short paid",IF(E2<0,"Overpaid","Paid")))` | status |

**Check yourself:** 43 Paid, 2 Short paid ($50 each), 5 Unpaid.

## Step 2. Payment_Check: payments that don't point to an invoice

| Column | Formula |
|---|---|
| C | `=IF(Payments!D2="","",Payments!D2)` (the invoice reference, or blank) |
| E | `=IF(COUNTIF(Invoices!$A$2:$A$51,C2)=0,"Unapplied","Applied")` |

**Check yourself:** exactly 1 Unapplied payment, PAY-7036, for $549.33.

## Step 3. Deposit_Check: did the bank get what it should?

The card processor sends one payout per day. It keeps 2.9% of each payment plus $0.30 per payment.

| Column | Formula | In plain words |
|---|---|---|
| A | `=Deposits!C2` | the payment day this deposit covers |
| B | `=COUNTIF(Payments!$B$2:$B$47,A2)` | number of payments that day |
| C | `=SUMIFS(Payments!$E$2:$E$47,Payments!$B$2:$B$47,A2)` | payments that day, before fees |
| D | `=ROUND(C2*Summary!$B$1+B2*Summary!$B$2,2)` | fees: 2.9% of the total + $0.30 × number of payments |
| E | `=C2-D2` | expected payout |
| F | `=Deposits!D2` | what the bank received |
| G | `=ROUND(F2-E2,2)` | difference |
| H | `=IF(ABS(G2)<=0.05,"Matches","Check")` | allows a few cents of rounding |

**Check yourself:** total fees $1,359.12. One day (6 Nov) is $125.00 short.

## Questions you should be able to answer

1. **Why is the bank always lower than the payments?** The processor takes its fee before paying out.
2. **Why does the $549.33 payment match INV-20139?** Same customer (Bright Bakery) and exactly the same amount. That invoice shows as unpaid because the customer left out the invoice number.
3. **What does a short deposit usually mean?** A chargeback or a hold by the processor. The next step is to check the processor's payout report for that day.
4. **How many invoices are really unpaid?** 4. The fifth one is INV-20139, which was paid without its invoice number.
5. **How would you explain all this to the customer?** Read the reply in README.md, then say it in your own words in under a minute.
