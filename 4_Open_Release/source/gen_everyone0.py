# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Vijayakumar Yeddula
"""Seeded practice data for "Everyone 0: Microsoft Excel for Absolute Beginners".

Fictional shop Engxtech (stock list, a 5-day sales log with a small daily plan) and a household budget.
Synthetic data, for learning only. No people: suppliers are Supplier A to Supplier D.
Writes four CSV files to <course>/1_Learner_Data (stock, sales log, budget, income). Same seed, same files.
Usage: python3 gen_everyone0.py
"""
import csv, datetime, os, random

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DATA = os.path.join(ROOT, "1_Learner_Data")
SEED = 20261121
LOW_STOCK_BELOW = 5          # rule used in S08: Qty (pcs) less than this value is low stock
RETURNED_ABOVE = 2           # rule used in S08: Returned (pcs) greater than this value is highlighted

# Category, code prefix, items as (name, nominal weight in g); price rises with weight inside a category.
CATALOGUE = [
    ("Stationery", "ST", [("Pencil", 6), ("Blue pen", 11), ("Sticky notes", 48), ("Notebook", 165), ("Stapler", 230)]),
    ("Kitchen", "KI", [("Kitchen towel", 60), ("Coffee mug", 320), ("Glass jar", 410), ("Frying pan", 880), ("Kettle", 1150)]),
    ("Cleaning", "CL", [("Sponge pack", 30), ("Cleaning cloth pack", 120), ("Dish soap", 540), ("Bucket", 700), ("Floor cleaner", 1060)]),
    ("Electrical", "EL", [("LED bulb", 55), ("USB charger", 75), ("Batteries pack", 98), ("Extension cable", 460), ("Desk lamp", 820)]),
]
PRICE_PER_G = {"Stationery": (0.6, 0.020), "Kitchen": (2.5, 0.016), "Cleaning": (1.2, 0.006), "Electrical": (2.0, 0.030)}
BUDGET_CATS = ["Rent", "Food", "Electricity", "Water", "Internet", "Transport", "Insurance", "Clothes", "Health", "Leisure"]
BUDGET_BASE = [900, 420, 90, 40, 60, 150, 80, 70, 50, 120]


def working_day(rng, start, end):
    while True:
        d = start + datetime.timedelta(days=rng.randrange((end - start).days + 1))
        if d.weekday() < 5:
            return d


def stock(rng):
    rows = []
    for cat, pre, items in CATALOGUE:
        a, b = PRICE_PER_G[cat]
        w = [round(nw * rng.uniform(0.92, 1.08), 1) for _, nw in items]
        p = [round(a + b * x * rng.uniform(0.9, 1.1), 2) for x in w]
        # price must rise with weight inside the category
        order = sorted(range(len(items)), key=lambda i: w[i])
        p_sorted = sorted(p)
        price = {i: p_sorted[r] for r, i in enumerate(order)}
        for i, (name, _) in enumerate(items):
            rows.append({"Item code": f"{pre}-{101 + i:03d}", "Item": name, "Category": cat,
                         "Supplier": "Supplier " + "ABCD"[rng.randrange(4)],
                         "Qty (pcs)": rng.randint(1, 40), "Price each (USD)": f"{price[i]:.2f}",
                         "Weight each (g)": f"{w[i]:.1f}",
                         "Date added": working_day(rng, datetime.date(2026, 1, 5), datetime.date(2026, 9, 25)).isoformat()})
    rng.shuffle(rows)
    return rows


def stock_ok(rows):
    q = [r["Qty (pcs)"] for r in rows]; pr = [float(r["Price each (USD)"]) for r in rows]; w = [float(r["Weight each (g)"]) for r in rows]
    lv = [a * b for a, b in zip(q, pr)]
    low = sum(1 for x in q if x < LOW_STOCK_BELOW)
    avg_p = sum(pr) / len(pr) * 100
    avg_w = sum(w) / len(w) * 10
    kg = sum(a * b for a, b in zip(q, w))      # grams; shown in kg with 3 decimals
    unique = all(len(set(x)) == len(x) for x in (pr, w)) and lv.count(max(lv)) == 1
    return (2 <= low <= 4 and unique and abs(avg_p - round(avg_p)) < 0.4 and abs(avg_w - round(avg_w)) < 0.4
            and abs(kg - round(kg)) < 0.4 and len({r["Supplier"] for r in rows}) == 4)


def sales(rng):
    mondays = [datetime.date(2026, 10, 5) + datetime.timedelta(weeks=i) for i in range(4)]
    d0 = rng.choice(mondays)
    rows = []
    for i in range(5):
        reg = 30; extra = rng.choice([0, 5, 10])
        planned = reg + extra
        sold = max(15, planned + rng.randint(-8, 4))
        rows.append({"Date": (d0 + datetime.timedelta(days=i)).isoformat(), "Regular (pcs)": reg, "Extra (pcs)": extra,
                     "Planned (pcs)": planned, "Sold (pcs)": sold, "Returned (pcs)": rng.randint(0, 4)})
    return rows


def sales_ok(rows):
    s = [r["Sold (pcs)"] for r in rows]; ret = [r["Returned (pcs)"] for r in rows]
    pct = 100 * sum(s) / sum(r["Planned (pcs)"] for r in rows)
    return (s.count(max(s)) == 1 and s.count(min(s)) == 1 and ret.count(0) == 1
            and 1 <= sum(1 for x in ret if x > RETURNED_ABOVE) <= 2 and abs(pct - round(pct)) < 0.4
            and len({r["Planned (pcs)"] for r in rows}) >= 2)


def budget(rng):
    rows = []
    for c, b in zip(BUDGET_CATS, BUDGET_BASE):
        act = round(b * rng.uniform(0.80, 1.15), 2)
        if c == "Rent":      # rent is a fixed cost: actual = budget
            act = float(b)
        rows.append({"Category": c, "Budget (USD)": f"{b:.2f}", "Actual (USD)": f"{act:.2f}"})
    return rows


def budget_ok(rows):
    b = [float(r["Budget (USD)"]) for r in rows]; a = [float(r["Actual (USD)"]) for r in rows]
    over = sum(1 for x, y in zip(b, a) if y > x)
    pct = 100 * sum(a) / sum(b)
    used = [100 * y / x for x, y in zip(b, a)]
    return (2 <= over <= 4 and abs(pct - round(pct)) < 0.4 and all(abs(u - round(u)) < 0.4 for u in used)
            and used.count(max(used)) == 1 and sum(a) < sum(b))


def income(rng, budget_rows):
    """One monthly income after tax, about 10 % to 20 % above the total budget, rounded to 10 USD."""
    total = sum(float(r["Budget (USD)"]) for r in budget_rows)
    return [{"Item": "Income after tax", "Amount (USD)": f"{round(total * rng.uniform(1.10, 1.20), -1):.2f}"}]


def draw(rng, make, good):
    for _ in range(10000):
        rows = make(rng)
        if good(rows):
            return rows
    raise SystemExit("no data set met the rules")


def write(name, rows):
    with open(os.path.join(DATA, name), "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0]))
        w.writeheader(); w.writerows(rows)


def main():
    os.makedirs(DATA, exist_ok=True)
    rng = random.Random(SEED)
    write("Everyone0_stock.csv", draw(rng, stock, stock_ok))
    write("Everyone0_sales_log.csv", draw(rng, sales, sales_ok))
    bud = draw(rng, budget, budget_ok)
    write("Everyone0_budget.csv", bud)
    write("Everyone0_income.csv", income(rng, bud))
    print("PASS data written (seed %d)" % SEED)


if __name__ == "__main__":
    main()
