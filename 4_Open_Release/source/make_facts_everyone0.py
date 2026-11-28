# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Vijayakumar Yeddula
"""Facts for "Everyone 0: Microsoft Excel for Absolute Beginners": every number used in the learner files.

Reads the four CSV files in <course>/1_Learner_Data (made by gen_everyone0.py) and writes Facts_Everyone0.md
next to this script. The builders read their numbers from Facts_Everyone0.md only. Do not edit the facts by hand.
Usage: python3 make_facts_everyone0.py
"""
import csv, datetime, os
from gen_everyone0 import LOW_STOCK_BELOW, RETURNED_ABOVE

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
DATA = os.path.join(ROOT, "1_Learner_Data")


def rd(name):
    return list(csv.DictReader(open(os.path.join(DATA, name), encoding="utf-8")))


def main():
    st, sl, bu = rd("Everyone0_stock.csv"), rd("Everyone0_sales_log.csv"), rd("Everyone0_budget.csv")
    inc = float(rd("Everyone0_income.csv")[0]["Amount (USD)"])
    q = [int(r["Qty (pcs)"]) for r in st]; pr = [float(r["Price each (USD)"]) for r in st]; w = [float(r["Weight each (g)"]) for r in st]
    name = [r["Item"] for r in st]
    lv = [a * b for a, b in zip(q, pr)]; lw = [a * b for a, b in zip(q, w)]
    n = len(st)
    plan = [int(r["Planned (pcs)"]) for r in sl]; sold = [int(r["Sold (pcs)"]) for r in sl]; ret = [int(r["Returned (pcs)"]) for r in sl]
    days = [r["Date"] for r in sl]
    bb = [float(r["Budget (USD)"]) for r in bu]; ba = [float(r["Actual (USD)"]) for r in bu]
    F = []
    add = lambda *a: F.append(a)
    # stock list
    add("K01", "S06", "Number of items in the stock list", f"{n}", "=COUNT(G2:G21)")
    add("K02", "S06", "Average price each (USD, 2 decimals)", f"{sum(pr) / n:.2f}", "=AVERAGE(F2:F21)")
    add("K03", "S06", "Highest / lowest price each (USD)", f"{max(pr):.2f} / {min(pr):.2f}", "=MAX(F2:F21) / =MIN(F2:F21)")
    add("K04", "S06", "Average weight each (g, 1 decimal)", f"{sum(w) / n:.1f}", "=AVERAGE(G2:G21)")
    add("K05", "S06", "Heaviest / lightest weight each (g)", f"{max(w):.1f} / {min(w):.1f}", "=MAX(G2:G21) / =MIN(G2:G21)")
    add("K06", "S04", "Item with the lowest price each", name[pr.index(min(pr))], "Look at the Price each (USD) column")
    add("K07", "S04", "Heaviest item", name[w.index(max(w))], "Look at the Weight each (g) column")
    add("K08", "S07", "Total line value (USD)", f"{sum(lv):.2f}", "=SUM(I2:I21), Line value = Qty x Price each")
    add("K09", "S07", "Total line weight (g, 1 decimal)", f"{sum(lw):.1f}", "=SUM(J2:J21), Line weight = Qty x Weight each")
    add("K10", "S07", "Total line weight (kg, 3 decimals)", f"{sum(lw) / 1000:.3f}", "=SUM(K2:K21), kg = g / 1000")
    add("K11", "S08", "Largest line value (USD), first row after sorting largest to smallest", f"{max(lv):.2f}", "Sort Line value (USD) largest to smallest")
    add("K12", "S08", "Low-stock rule: Qty (pcs) less than", f"{LOW_STOCK_BELOW}", "Highlight Cells Rules > Less Than")
    add("K13", "S08", "Items with low stock (highlighted)", f"{sum(1 for x in q if x < LOW_STOCK_BELOW)}", "Count of Qty (pcs) less than the rule value")
    add("K14", "S08", "Items in the category Kitchen", f"{sum(1 for r in st if r['Category'] == 'Kitchen')}", "Filter Category = Kitchen")
    sup = lambda x: sum(1 for r in st if r["Supplier"] == x)
    add("K15", "S08", "Items from Supplier A", f"{sup('Supplier A')}", "Filter Supplier = Supplier A")
    add("K16", "S06", "Item names counted with COUNTA", f"{sum(1 for x in name if x)}", "=COUNTA(B2:B21)")
    add("K17", "S06", "COUNT on the item names (text cells, so no numbers)", "0", "=COUNT(B2:B21)")
    add("K18", "Quiz", "Highest Qty (pcs), first row after sorting Qty largest to smallest", f"{max(q)}", "Sort Qty (pcs) largest to smallest")
    add("K19", "Quiz", "Items from Supplier C", f"{sup('Supplier C')}", "Filter Supplier = Supplier C")
    add("K20", "S02", "Qty (pcs) in cell E2 of the sheet Stock in the start file", f"{q[0]}", "Name Box: E2")
    # sales log and plan
    for i, r in enumerate(sl, 1):
        add(f"D{i}", "S03", f"Sales log day {i}: date / regular / extra / planned / sold / returned (pcs)",
            " / ".join([r["Date"], r["Regular (pcs)"], r["Extra (pcs)"], r["Planned (pcs)"], r["Sold (pcs)"], r["Returned (pcs)"]]),
            "Typed in S03 (planned pasted as values from Plan)")
    add("L01", "S03", "Number of days in the sales log", f"{len(sl)}", "Rows 2 to 6")
    add("L02", "S04", "Columns in the sales log before Net sold (pcs) is added", "4", "Date, Planned, Sold, Returned")
    add("L03", "S05", "Net sold per day (pcs)", " / ".join(str(s - r) for s, r in zip(sold, ret)), "=C2-D2 copied down")
    add("L04", "S05", "Planned minus sold per day (pcs)", " / ".join(str(p - s) for p, s in zip(plan, sold)), "=B2-C2")
    add("L05", "S06", "Total planned / sold / returned / net sold (pcs)",
        f"{sum(plan)} / {sum(sold)} / {sum(ret)} / {sum(sold) - sum(ret)}", "=SUM(B2:B6) ... =SUM(E2:E6)")
    add("L06", "S09", "Most / fewest sold in one day (pcs)", f"{max(sold)} / {min(sold)}", "Tallest and shortest column")
    add("L07", "S08", "Day with the most sold (longest data bar)", days[sold.index(max(sold))], "Data bars on Sold (pcs)")
    add("L08", "S04", "Day with 0 returned", days[ret.index(0)], "Returned (pcs) = 0")
    add("L09", "S08", "Returned rule: Returned (pcs) greater than", f"{RETURNED_ABOVE}", "Highlight Cells Rules > Greater Than")
    add("L10", "S08", "Days with Returned (pcs) greater than the rule value", f"{sum(1 for x in ret if x > RETURNED_ABOVE)}", "Count of highlighted cells")
    add("L11", "S06", "Average sold per day (pcs, 1 decimal)", f"{sum(sold) / len(sold):.1f}", "=AVERAGE(C2:C6)")
    add("L12", "S06", "Sold as a percent of planned (%, 0 decimals)", f"{100 * sum(sold) / sum(plan):.0f}", "=C8/B8 with Percent style")
    add("L13", "S04", "Columns in the Plan sheet", "4", "Date, Regular, Extra, Planned")
    add("L14", "S09", "Most returned in one day (pcs)", f"{max(ret)}", "Tallest column of a Returned (pcs) chart")
    add("L15", "S02", "Sheets in the start file", "4", "README, Stock, Sales log, Plan")
    add("L16", "S02", "Sheets in a new blank workbook (Excel 2016 and later, Excel for the web)", "1", "File > New > Blank workbook")
    # household budget
    add("B01", "S10", "Number of budget categories", f"{len(bu)}", "Rows 2 to 11")
    add("B02", "S10", "Total budget / total actual (USD)", f"{sum(bb):.2f} / {sum(ba):.2f}", "=SUM(B2:B11) / =SUM(C2:C11)")
    add("B03", "S10", "Total remaining (USD), budget minus actual", f"{sum(bb) - sum(ba):.2f}", "=SUM(D2:D11), Remaining = Budget - Actual")
    add("B04", "S10", "Used (%, 1 decimal), total actual / total budget", f"{100 * sum(ba) / sum(bb):.1f}", "=C13/B13 with format 0.0 %")
    add("B05", "S10", "Categories over budget (Remaining (USD) less than 0)", f"{sum(1 for x, y in zip(bb, ba) if y > x)}", "Count of negative Remaining (USD)")
    add("B07", "S10", "Income after tax (USD)", f"{inc:.2f}", "Given in cell B15 of the sheet Budget")
    add("B08", "S10", "Left to save (USD), income minus total actual", f"{inc - sum(ba):.2f}", "=B15-C13")
    demo = 2400.0   # S10 video demo only: a test income in the spare cell D15; the learner task in B16 is not changed
    add("B09", "S10", "Video demo: test income in cell D15 / Left to save with that income (USD)", f"{demo:.2f} / {demo - sum(ba):.2f}", "=D15-C13")
    add("B06", "S11", "Pages in the print preview after Fit Sheet on One Page", "1", "Page Layout or Print > Fit Sheet on One Page")
    out = ["# Facts_Everyone0 - Everyone 0: Microsoft Excel for Absolute Beginners",
           "Generated by make_facts_everyone0.py from the files in 1_Learner_Data. Do not edit by hand.",
           "Fictional shop Engxtech and a household budget. Synthetic data, for learning only.", "",
           "| ID | Section | Fact | Value | Excel formula |", "|---|---|---|---|---|"]
    out += [f"| {a} | {b} | {c} | {d} | `{e}` |" for a, b, c, d, e in F]
    open(os.path.join(HERE, "Facts_Everyone0.md"), "w", encoding="utf-8", newline="\n").write("\n".join(out) + "\n")
    print(f"PASS {len(F)} facts written")


if __name__ == "__main__":
    main()
