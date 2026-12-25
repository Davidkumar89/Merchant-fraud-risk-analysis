"""Create synthetic card payments (not real data). Run: python3 make_data.py"""
import csv, math, random
from datetime import date, timedelta

random.seed(42)
CATS = ["Grocery", "Dining", "Travel", "Electronics", "Fashion", "Digital Goods"]
merchants = [(f"M{i:04d}", random.choice(CATS)) for i in range(800)]
rows = []
for i in range(30000):
    mid, cat = random.choice(merchants)
    online = random.random() < (0.95 if cat == "Digital Goods" else 0.38)
    cross = random.random() < (0.25 if cat == "Travel" else 0.07)
    hour = random.randrange(0, 5) if random.random() < 0.08 else random.randrange(5, 24)
    amount = round(random.lognormvariate(3.8, 0.9) * (2.2 if cat in ("Travel", "Electronics") else 1), 2)
    burst = int(random.random() < 0.015)
    z = (-6.4 + 1.3 * online + 1.4 * cross + 1.0 * (hour < 5) + 1.1 * (amount > 300)
         + 2.2 * burst + 0.9 * (cat in ("Electronics", "Digital Goods")))
    fraud = int(random.random() < 1 / (1 + math.exp(-z)))
    day = date(2026, 1, 1) + timedelta(days=random.randrange(181))
    rows.append([f"T{i:06d}", day.isoformat(), hour, mid, cat,
                 "Online" if online else "In-store", amount, int(cross), burst, fraud])
# Add problems for the cleaning step: duplicates and blank amounts.
rows += random.sample(rows, 120)
for r in random.sample(range(30000), 60):
    rows[r] = rows[r][:6] + [""] + rows[r][7:]
with open("payments_raw.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow("txn_id,txn_date,txn_hour,merchant_id,category,channel,amount,cross_border,rapid_repeat,is_fraud".split(","))
    w.writerows(rows)
print("payments_raw.csv:", len(rows), "rows")
