---
name: irish-ca
description: Calculate Irish Capital Gains Tax (CGT) on shares and crypto from broker statements, with historical ECB exchange rates, transaction fees, the Jan-Nov / December payment split and an Excel workbook. Use whenever the user mentions Irish CGT, Revenue, form CG1, capital gains or losses on stocks or crypto while Irish tax resident, Revolut P&L statements for tax, or asks what they owe by 15 December or 31 January, even if they only say "do my tax on these trades".
---

# Irish CGT from broker statements

This is a calculation aid, not tax advice. Say so once, and do not file or pay anything for the user.

## 1. Gather

- Stock profit and loss statement for the tax year (Revolut PDF is parsed directly).
- Crypto statement for the year, if any (Revolut PDF).
- ECB rate history CSV (`eurofxref-hist.csv`) that reaches past the last trade date. If theirs is stale, ask them to download a fresh one from the ECB's euro reference rates page, or ask before downloading it.
- Account statement showing all buys, for the 4-week rule.
- Last year's calculation or CG1, for losses carried forward and the method used.

## 2. Run

```bash
python -I scripts/cgt.py --year 2026 --ecb eurofxref-hist.csv \
  --stocks stock-pnl.pdf --crypto crypto-statement.pdf --out CGT_2026.xlsx
```

Needs `pdfplumber` and `openpyxl` (use a virtual environment). Optional: `--losses-bf 500` for losses brought forward, `--exemption 0` if already used. For another broker, write the sold lots to a CSV with columns `acquired,sold,symbol,cost_usd,proceeds_usd,fee_eur` (ISO dates) and pass `--lots-csv` instead of `--stocks`.

The script stops if parsed lots do not add up to the statement totals, or if the rate file ends before a trade date. Do not work around either: fix the input or the parser.

## 3. Rules the figures rest on

- Convert cost at the rate on the **purchase** date and proceeds at the rate on the **sale** date. Converting both at the sale rate is a common error that changes the tax; check last year's sheet for it.
- Fees: deduct buy and sell charges. Revolut lists them separately from cost and proceeds.
- Rate 33%, annual exemption EUR 1,270 (not transferable, not carried forward). Confirm both are current on revenue.ie.
- Disposals 1 Jan to 30 Nov are paid by 15 December; December disposals by 31 January. A December loss does not reduce the December-15 payment, but it gives a refund through the return. Show both the payment due and the full-year position, or the user will not understand why they pay while at a loss.
- Return is due 31 October of the following year.
- FIFO applies, except for the 4-week rule (s.581 TCA 1997): a loss on shares reacquired within 4 weeks can only be set against gains on the reacquired shares. The script lists loss sales and their window end dates but cannot see unsold buys. Ask the user in plain words ("did you buy the same company again after selling at a loss?"), because "buyback" and "loss harvesting" are easy to misread.
- Dividends and staking rewards are income tax, not CGT. Gains on foreign currency cash balances are not calculated.

## 4. Report

Lead with the amount to pay and its date. Then a short table: stocks, crypto, total, split Jan-Nov and December. Then fees deducted, the full-year position, and what was not checked. Warn if a deadline is within two weeks.
