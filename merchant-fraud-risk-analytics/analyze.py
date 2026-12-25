"""Clean the data, run analysis.sql, test a risk score. Run: python3 analyze.py"""
import csv, json, sqlite3
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill

NAVY = PatternFill("solid", fgColor="1F3864")

def build(clean, data, score, limit):
    wb = Workbook()
    d = wb.active
    d.title = "Dashboard"
    t = wb.create_sheet("Data")
    t.append(list(clean[0]) + ["month", "score", "fraud_value"])
    for i, r in enumerate(clean, 2):
        t.append([r["txn_id"], r["txn_date"], int(r["txn_hour"]), r["merchant_id"], r["category"],
                  r["channel"], float(r["amount"]), int(r["cross_border"]), int(r["rapid_repeat"]),
                  int(r["is_fraud"]), int(r["txn_date"][5:7]), score(r), f"=G{i}*J{i}"])
    n = len(clean) + 1
    col = lambda c: f"Data!${c}$2:${c}${n}"
    E, F, G, J, K, L, M, D = (col(c) for c in "EFGJKLMD")

    def put(cell, value, fmt=None):
        d[cell] = value
        if fmt:
            d[cell].number_format = fmt

    def header(row, start, names):
        for j, name in enumerate(names):
            c = d.cell(row, start + j, name)
            c.font = Font(name="Arial", bold=True, color="FFFFFF")
            c.fill = NAVY

    put("A1", "Merchant Fraud Risk Dashboard (synthetic data, Jan-Jun 2026)")
    header(3, 1, ["Overall", "Value"])
    for i, (label, f, fmt) in enumerate([
            ("Payments", f"=COUNT({G})", "#,##0"), ("Sales (USD)", f"=SUM({G})", "$#,##0"),
            ("Fraud cases", f"=SUM({J})", "#,##0"), ("Fraud value (USD)", f"=SUM({M})", "$#,##0"),
            ("Fraud per 10,000 of sales", "=IFERROR(B7/B5*10000,0)", "0.0")], 4):
        put(f"A{i}", label); put(f"B{i}", f, fmt)

    header(3, 4, ["Risk rule test (May-Jun)", "Value"])
    put("D4", "Alert if score is at least (edit)"); put("E4", limit)
    d["E4"].fill = PatternFill("solid", fgColor="FFFF00")
    alerts = f'COUNTIFS({K},">=5",{L},">="&$E$4)'
    hits = f'COUNTIFS({K},">=5",{L},">="&$E$4,{J},1)'
    put("D5", "Payments reviewed"); put("E5", f'=IFERROR({alerts}/COUNTIFS({K},">=5"),0)', "0.0%")
    put("D6", "Fraud caught"); put("E6", f'=IFERROR({hits}/COUNTIFS({K},">=5",{J},1),0)', "0.0%")
    put("D7", "Alerts that are fraud"); put("E7", f"=IFERROR({hits}/{alerts},0)", "0.0%")

    header(10, 1, ["Month", "Fraud per 10,000"])
    for i, name in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun"], 1):
        put(f"A{10+i}", name)
        put(f"B{10+i}", f"=IFERROR(SUMIFS({M},{K},{i})/SUMIFS({G},{K},{i})*10000,0)", "0.0")

    header(10, 4, ["Segment", "Fraud rate"])
    for i, s in enumerate(data["segments"], 11):
        cat, ch = s["label"].split(", ")
        put(f"D{i}", s["label"])
        put(f"E{i}", f'=IFERROR(COUNTIFS({E},"{cat}",{F},"{ch}",{J},1)/COUNTIFS({E},"{cat}",{F},"{ch}"),0)', "0.00%")

    header(36, 1, ["Top merchant", "Category", "Fraud cases", "Fraud value (USD)"])
    for i, m in enumerate(data["merchants"], 37):
        put(f"A{i}", m["merchant_id"]); put(f"B{i}", m["category"])
        put(f"C{i}", f"=SUMIFS({J},{D},A{i})")
        put(f"D{i}", f"=SUMIFS({M},{D},A{i})", "$#,##0")

    for chart, title, c, last, anchor in [
            (LineChart(), "Monthly fraud rate", 2, 16, "A20"),
            (BarChart(), "Riskiest segments", 5, 18, "D20")]:
        chart.title, chart.legend, chart.roundedCorners = title, None, False
        chart.title.overlay = False
        chart.add_data(Reference(d, min_col=c, min_row=10, max_row=last), titles_from_data=True)
        chart.set_categories(Reference(d, min_col=c - 1, min_row=11, max_row=last))
        chart.x_axis.delete = chart.y_axis.delete = False
        chart.width, chart.height = (7.5, 7) if c == 2 else (11, 7)
        if c == 2:
            chart.series[0].smooth = False
        d.add_chart(chart, anchor)

    for letter, width in zip("ABCDE", [26, 18, 14, 32, 18]):
        d.column_dimensions[letter].width = width
    d["A1"].font = Font(name="Arial", bold=True, size=16)
    for c in "ABCDEFGHIJKLM":
        t.column_dimensions[c].width = 15
    t.freeze_panes = "A2"
    d.page_setup.orientation = "landscape"
    d.page_setup.fitToWidth = d.page_setup.fitToHeight = 1
    d.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save("fraud_dashboard.xlsx")

def web_page(data):
    """Write index.html, the live view of the same results (GitHub Pages cannot show Excel)."""
    s = data["summary"]
    def bars(rows, fmt):
        top = max(r["value"] for r in rows)
        return "".join(f'<div class="row"><span>{r["label"]}</span><span><i style="width:{100*r["value"]/top:.0f}%"></i></span><b>{fmt.format(r["value"])}</b></div>' for r in rows)
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    monthly = [{"label": names[int(r["label"][5:]) - 1], "value": r["value"]} for r in data["monthly"]]
    cards = "".join(f"<div><b>{v}</b>{k}</div>" for k, v in [
        ("Clean payments", f'{s["payments"]:,}'), ("Fraud cases", s["fraud_cases"]),
        ("Payments reviewed", f'{s["reviewed_pct"]}%'), ("Fraud caught", f'{s["caught_pct"]}%'),
        ("Alerts that are fraud", f'{s["precision_pct"]}%')])
    table = "".join(f'<tr><td>{m["rank"]}</td><td>{m["merchant_id"]}</td><td>{m["category"]}</td><td>{m["cases"]}</td><td>${m["fraud_value"]:,.0f}</td></tr>' for m in data["merchants"])
    page = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Merchant Fraud Risk Dashboard</title>
<style>
body{{margin:0;padding:24px;background:#f3f6fb;color:#14233d;font-family:Arial,sans-serif}}
main{{max-width:1000px;margin:auto}} h1{{margin:0 0 4px}} h2{{font-size:17px;margin:0 0 12px}}
.cards,.two{{display:flex;flex-wrap:wrap;gap:12px;margin:16px 0}}
.cards div{{flex:1 1 150px;background:#1f3864;color:#fff;padding:14px;font-size:13px}}
.cards b{{display:block;font-size:26px}}
section{{flex:1 1 360px;background:#fff;padding:16px;border:1px solid #d5deec;overflow-x:auto}}
.row{{display:flex;align-items:center;gap:8px;margin:7px 0;font-size:13px}}
.row span:first-child{{width:145px}} .row span+span{{flex:1}} .row b{{width:48px;text-align:right}}
.row i{{display:block;height:14px;background:#2f6fd0}}
table{{width:100%;border-collapse:collapse;font-size:13px}} td,th{{text-align:left;padding:6px;border-bottom:1px solid #d5deec}}
a{{color:#1f5fbf}}
</style></head><body><main>
<h1>Merchant Fraud Risk Dashboard</h1>
<p>Synthetic data, January to June 2026. Personal project. Rule test uses May and June.
<a href="fraud_dashboard.xlsx">Download the Excel dashboard</a></p>
<div class="cards">{cards}</div>
<div class="two"><section><h2>Fraud value per 10,000 of sales</h2>{bars(monthly, "{:.1f}")}</section>
<section><h2>Riskiest segments (fraud rate)</h2>{bars(data["segments"], "{:.2f}%")}</section></div>
<section><h2>Top 10 merchants by fraud value</h2>
<table><tr><th>Rank</th><th>Merchant</th><th>Category</th><th>Cases</th><th>Fraud value</th></tr>{table}</table></section>
</main></body></html>
"""
    with open("index.html", "w", encoding="utf-8") as f:
        f.write(page)

with open("payments_raw.csv", newline="") as f:
    raw = list(csv.DictReader(f))
seen, clean = set(), []
for r in raw:
    if r["txn_id"] not in seen and r["amount"]:
        clean.append(r)
    seen.add(r["txn_id"])
with open("payments_clean.csv", "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(raw[0]))
    w.writeheader()
    w.writerows(clean)

db = sqlite3.connect(":memory:")
db.execute("""CREATE TABLE payments (txn_id TEXT PRIMARY KEY, txn_date TEXT, txn_hour INT,
  merchant_id TEXT, category TEXT, channel TEXT, amount REAL, cross_border INT,
  rapid_repeat INT, is_fraud INT)""")
db.executemany("INSERT INTO payments VALUES (?,?,?,?,?,?,?,?,?,?)", [list(r.values()) for r in clean])
db.row_factory = sqlite3.Row
data = {}
with open("analysis.sql") as f:
    for block in f.read().split("-- name: ")[1:]:
        name, query = block.split("\n", 1)
        data[name.strip()] = [dict(x) for x in db.execute(query)]

def score(r):
    return (2 * (r["channel"] == "Online") + 2 * int(r["cross_border"]) + (int(r["txn_hour"]) < 5)
            + (float(r["amount"]) > 300) + 3 * int(r["rapid_repeat"])
            + (r["category"] in ("Electronics", "Digital Goods")))

# Pick the alert threshold on Jan-Apr only, then test it on May-Jun.
train = [r for r in clean if r["txn_date"] < "2026-05-01"]
test = [r for r in clean if r["txn_date"] >= "2026-05-01"]
limit = next(t for t in range(1, 12) if sum(score(r) >= t for r in train) <= 0.05 * len(train))
alerts = [r for r in test if score(r) >= limit]
caught = sum(int(r["is_fraud"]) for r in alerts)
fraud = sum(int(r["is_fraud"]) for r in test)
data["summary"] = {
    "payments": len(clean), "removed": len(raw) - len(clean),
    "fraud_cases": sum(int(r["is_fraud"]) for r in clean), "threshold": limit,
    "reviewed_pct": round(100 * len(alerts) / len(test), 1),
    "caught_pct": round(100 * caught / fraud, 1),
    "precision_pct": round(100 * caught / len(alerts), 1),
    "base_pct": round(100 * fraud / len(test), 2)}
build(clean, data, score, limit)
web_page(data)
assert len(clean) == len({r["txn_id"] for r in clean})
print(json.dumps(data["summary"], indent=1))
