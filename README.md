# Payment and deposit reconciliation

Practice project with made-up data, made with an AI assistant as a learning exercise. A home-services company takes card payments on its invoices. The card processor sends one payout a day after taking its fee. The bookkeeper calls support: "The money in the bank doesn't match my invoices." This workbook finds where the difference comes from.

## What's in the workbook

`payment-reconciliation.xlsx`:

- **Invoices**: 50 open invoices, $54,481.40 in total
- **Payments**: 46 card payments; each one should reference an invoice number
- **Deposits**: 13 bank deposits from the card processor, one for each payment day
- **Invoice_Check**: how much was paid against each invoice, with a status of Paid, Short paid or Unpaid
- **Payment_Check**: payments that don't point to a real invoice
- **Deposit_Check**: expected payout (payments minus 2.9% + $0.30 per payment) compared with what the bank received
- **Summary**: totals and counts for each problem. The fee rate is in the yellow cells and can be changed.

Formulas only: SUMIFS, COUNTIF, nested IF, ROUND.

## What it found

| Problem | Count | Amount |
|---|---|---|
| Invoices with no payment | 5 | $8,540.03 |
| Short-paid invoices ($50 under each) | 2 | $100.00 |
| Payment with no invoice number (unapplied) | 1 | $549.33 |
| Deposit lower than the expected payout | 1 | $125.00 |
| Processor fees (not an error, but part of the gap) | | $1,359.12 |

The unapplied $549.33 is exactly the amount of INV-20139 (Bright Bakery), which shows as unpaid. The customer paid but left out the invoice number. Once the payment is applied to that invoice, only 4 invoices are actually unpaid.

The 6 Nov payout is $125.00 short. That usually means a chargeback or a hold by the processor, so the next step is to check the processor's payout report for that date.

## How I'd explain it to the customer

> Hi, I compared your invoices, card payments and bank deposits for 2 to 15 November. The difference comes from four things:
>
> 1. Card fees of $1,359.12 are taken before the money reaches your bank, so deposits will always be lower than payments.
> 2. One payment of $549.33 from Bright Bakery came in without an invoice number. It matches INV-20139, so if you apply it there, that invoice will close.
> 3. Two invoices were paid $50 short (INV-20113 and INV-20128). You may want to contact those customers.
> 4. The 6 Nov deposit is $125.00 less than expected. Please check your processor's payout report for that day; it's likely a chargeback or a hold.
>
> After these, 4 invoices are still unpaid ($7,990.70).

## Rebuild the data

```
pip install openpyxl
python make_data.py
```

All companies, customers and numbers are fictional.
