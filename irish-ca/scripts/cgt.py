#!/usr/bin/env python3
"""Irish CGT from Revolut statements (or a lots CSV) using ECB reference rates."""
import argparse, csv, datetime as dt, json, re, sys

RATE = 0.33
D = dt.date.fromisoformat


def num(s):
    return float(re.sub(r"[^\d.\-]", "", s.replace("US$", "")))


def pdf_text(path):
    import pdfplumber
    with pdfplumber.open(path) as d:
        return "\n".join(p.extract_text() or "" for p in d.pages)


def check(label, got, want, tol):
    if abs(got - want) > tol:
        sys.exit(f"STOP: parsed {label} {got:.2f} does not match statement total {want:.2f}")


def revolut_stocks(path, year):
    t = pdf_text(path).split("USD Profit and Loss Statement\nGenerated")[0]
    lines = [l for l in t.split("\n") if not l.startswith("Date acquired")]
    row = re.compile(r"(\d{4}-\d\d-\d\d) (\d{4}-\d\d-\d\d) (\S+) .*? [A-Z]{2}[A-Z0-9]{10} [A-Z]{2} "
                     r"[\d.]+ (-?US\$\S+) (-?US\$\S+) (-?US\$\S+) (-?US\$\S+)")
    lots = []
    for i, line in enumerate(lines):
        m = row.match(line)
        if m:
            acq, sold, sym, cost, pro, _, _ = m.groups()
            # A page break can put the column header between a lot and its EUR line.
            eur = lines[i + 1].split()
            lots.append(dict(acquired=acq, sold=sold, symbol=sym, cost_usd=num(cost),
                             proceeds_usd=num(pro), fee_eur=num(eur[3]),
                             broker_gain=num(eur[1]) - num(eur[0]) - num(eur[3])))
    total = re.search(r"^Total (US\$\S+) (US\$\S+) (-?US\$\S+) (US\$\S+)", t, re.M)
    if not total:
        sys.exit("STOP: no sells total found in stock statement; is it the Revolut P&L PDF?")
    check("stock cost USD", sum(x["cost_usd"] for x in lots), num(total[1]), 0.02)
    check("stock proceeds USD", sum(x["proceeds_usd"] for x in lots), num(total[2]), 0.02)
    return [x for x in lots if x["sold"].startswith(str(year))]


def revolut_crypto(path, year):
    t = pdf_text(path)
    if "Transaction statement (only sales)" not in t:
        return []
    body = t.split("Transaction statement (only sales)")[1]
    body = body.split("Transaction statement (only acquisitions)")[0]
    body, _, tail = body.partition("\nTotal + €")
    iso = lambda a: f"20{a[6:]}-{a[3:5]}-{a[:2]}"
    sales = re.findall(r"^(\d\d\.\d\d\.\d\d) ([A-Z][A-Z0-9]*) .*?\+ €[\d,.]+ \+ €([\d,]+\.\d\d) "
                       r"[+-] ?€[\d,]+\.\d\d €([\d,.]+)", body, re.M)
    costs = re.findall(r"- €[\d,.]+ - €([\d,]+\.\d\d)", body)
    bought = re.findall(r"^(\d\d\.\d\d\.\d\d)(?! [A-Z])", body, re.M)
    if not len(sales) == len(costs) == len(bought):
        sys.exit(f"STOP: crypto layout not understood ({len(sales)}/{len(costs)}/{len(bought)})")
    lots = [dict(acquired=iso(a), sold=iso(s), symbol=sym, cost=num(c), proceeds=num(p), fee=num(f))
            for a, (s, sym, p, f), c in zip(bought, sales, costs)]
    head = re.match(r"([\d,.]+)", tail)
    cost_total = re.search(r"- €([\d,]+\.\d\d)", tail)
    if lots and head and cost_total:
        tol = 0.01 * len(lots)  # each row is rounded to cents
        check("crypto proceeds", sum(x["proceeds"] for x in lots), num(head[1]), tol)
        check("crypto cost", sum(x["cost"] for x in lots), num(cost_total[1]), tol)
    elif lots:
        sys.exit("STOP: crypto statement total not found, cannot verify")
    return [x for x in lots if x["sold"].startswith(str(year))]


def load_rates(path):
    with open(path) as f:
        return {r["Date"]: float(r["USD"]) for r in csv.DictReader(f) if r["USD"] != "N/A"}


def rate(rates, day):
    if day > max(rates):
        sys.exit(f"STOP: ECB file ends {max(rates)}, trade dated {day}. Get a newer file.")
    for back in range(7):  # weekends and holidays use the previous business day
        k = (D(day) - dt.timedelta(back)).isoformat()
        if k in rates:
            return rates[k]
    sys.exit(f"STOP: no ECB rate within 7 days of {day}")


def workbook(path, stocks, crypto, summary):
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "Summary"
    s.column_dimensions["A"].width, s.column_dimensions["B"].width = 44, 18
    for k, v in summary.items():
        if k != "four_week_review":
            s.append([k.replace("_", " "), v])
    s.append([])
    s.append(["4-week rule review (not applied)"])
    for r in summary["four_week_review"]:
        s.append([f"{r['symbol']} sold {r['sold']} at a loss", f"window ends {r['window_ends']}"])

    def sheet(title, header, rows):
        ws = wb.create_sheet(title)
        ws.append(header)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in rows:
            ws.append(r)
        for i in range(len(header)):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = 16
        ws.freeze_panes = "A2"

    sheet("Stocks", ["Acquired", "Sold", "Symbol", "Cost USD", "Proceeds USD", "USD per EUR buy",
                     "USD per EUR sell", "Cost EUR", "Proceeds EUR", "Fees EUR", "Gain EUR"],
          [[x["acquired"], x["sold"], x["symbol"], x["cost_usd"], x["proceeds_usd"], x["rb"], x["rs"],
            f"=D{i}/F{i}", f"=E{i}/G{i}", x["fee"], f"=I{i}-H{i}-J{i}"]
           for i, x in enumerate(stocks, 2)])
    sheet("Crypto", ["Acquired", "Sold", "Symbol", "Cost EUR", "Proceeds EUR", "Fees EUR", "Gain EUR"],
          [[x["acquired"], x["sold"], x["symbol"], x["cost"], x["proceeds"], x["fee"],
            f"=E{i}-D{i}-F{i}"] for i, x in enumerate(crypto, 2)])
    wb.save(path)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--year", type=int, required=True)
    p.add_argument("--ecb", help="ECB eurofxref-hist CSV (needed for USD stock lots)")
    p.add_argument("--stocks", help="Revolut stock P&L PDF")
    p.add_argument("--lots-csv", help="acquired,sold,symbol,cost_usd,proceeds_usd,fee_eur")
    p.add_argument("--crypto", help="Revolut crypto statement PDF")
    p.add_argument("--exemption", type=float, default=1270)
    p.add_argument("--losses-bf", type=float, default=0)
    p.add_argument("--out", help="xlsx to write (will not overwrite)")
    a = p.parse_args()

    stocks = []
    if a.stocks:
        stocks = revolut_stocks(a.stocks, a.year)
    if a.lots_csv:
        with open(a.lots_csv) as f:
            for r in csv.DictReader(f):
                for k in ("cost_usd", "proceeds_usd", "fee_eur"):
                    r[k] = float(r[k])
                if r["sold"].startswith(str(a.year)):
                    stocks.append(r)
    if stocks and not a.ecb:
        sys.exit("STOP: --ecb is required for USD lots")
    rates = load_rates(a.ecb) if stocks else {}
    for x in stocks:
        x["rb"], x["rs"] = rate(rates, x["acquired"]), rate(rates, x["sold"])
        x["fee"] = x["fee_eur"]
        x["cost"], x["proceeds"] = x["cost_usd"] / x["rb"], x["proceeds_usd"] / x["rs"]
    crypto = revolut_crypto(a.crypto, a.year) if a.crypto else []
    everything = stocks + crypto
    if not everything:
        sys.exit("STOP: no disposals found for that year")
    for x in everything:
        x["gain"] = x["proceeds"] - x["cost"] - x["fee"]

    total = lambda lots, k="gain": round(sum(x[k] for x in lots), 2)
    early = [x for x in everything if D(x["sold"]).month < 12]
    late = [x for x in everything if D(x["sold"]).month == 12]
    tax = lambda g: round(max(0, g - a.losses_bf - a.exemption) * RATE, 2)
    first, full = tax(total(early)), tax(total(everything))

    days = {}
    for x in stocks:
        days.setdefault((x["symbol"], x["sold"]), []).append(x)
    review = [dict(symbol=sym, sold=sold, window_ends=(D(sold) + dt.timedelta(28)).isoformat())
              for (sym, sold), lots in sorted(days.items(), key=lambda k: k[0][1])
              if any(x["gain"] < 0 for x in lots)]

    out = dict(
        tax_year=a.year,
        stocks_proceeds=total(stocks, "proceeds"), stocks_cost=total(stocks, "cost"),
        stocks_fees=total(stocks, "fee"), stocks_gain=total(stocks),
        crypto_proceeds=total(crypto, "proceeds"), crypto_cost=total(crypto, "cost"),
        crypto_fees=total(crypto, "fee"), crypto_gain=total(crypto),
        jan_nov_gain=total(early), december_gain=total(late), full_year_gain=total(everything),
        losses_brought_forward=a.losses_bf, exemption=a.exemption,
        due_15_december=first, due_31_january=round(max(0, full - first), 2),
        refund_expected=round(max(0, first - full), 2),
        loss_to_carry_forward=round(max(0, a.losses_bf - total(everything)), 2),
        total_of_gains=round(sum(x["gain"] for x in everything if x["gain"] > 0), 2),
        total_of_losses=round(-sum(x["gain"] for x in everything if x["gain"] < 0), 2),
        four_week_review=review,
    )
    if stocks and all("broker_gain" in x for x in stocks):
        out["stocks_gain_at_broker_rates"] = total(stocks, "broker_gain")
    if a.out:
        import os
        if os.path.exists(a.out):
            sys.exit(f"STOP: {a.out} exists; choose another name")
        workbook(a.out, stocks, crypto, out)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
