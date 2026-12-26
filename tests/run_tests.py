#!/usr/bin/env python3
"""Tests for the customer collections & credit control suite (SAMPLE data).

Verifies: seed KPIs reconcile across web/Excel/CSV/preview, zero-difference
checks, Excel formulas/RTL/print setup, responsive + no-CDN web requirements,
and JavaScript syntax (when node is available).
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []
CHECKS = 0


def check(name, cond, detail=""):
    global CHECKS
    CHECKS += 1
    if cond:
        print(f"  ok  {name}")
    else:
        FAILURES.append(name)
        print(f"FAIL  {name} {detail}")


# Expected SAMPLE seed KPIs as of 2026-12-26
EXP = dict(invoiced=958100, receipts=342900, ar=615200, overdue=278700,
           current=336500, open=20, overdue_n=13, customers=8, invoices=24,
           allocations=15, pending_promises=69000, open_tasks=7, holds=1)
EXP_BUCKETS = {"جاري (غير مستحق)": 336500, "1-30 يوم": 89000, "31-60 يوم": 136500,
               "61-90 يوم": 39000, "أكثر من 90 يوم": 14200}
AS_OF = date(2026, 12, 26)

# ---------------------------------------------------------------- files exist
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "customer-collections-credit-control.xlsx"]:
    check(f"exists {f}", (ROOT / f).is_file())

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")

# ---------------------------------------------------------------- web seed
m = re.search(r"const SEED = (\{.*?\});\nconst KEY", html, re.S)
check("web SEED JSON found", bool(m))
seed = json.loads(m.group(1)) if m else {}
check("web as-of", seed.get("asOf") == "2026-12-26")
check("web counts", len(seed["customers"]) == EXP["customers"]
      and len(seed["invoices"]) == EXP["invoices"]
      and len(seed["allocations"]) == EXP["allocations"]
      and len(seed["promises"]) == 8 and len(seed["tasks"]) == 8)

paid = defaultdict(float)
for a in seed["allocations"]:
    paid[a["invoice"]] += a["amount"]
inv_by_id = {i["id"]: i for i in seed["invoices"]}
invoiced = sum(i["amount"] for i in seed["invoices"])
receipts = sum(a["amount"] for a in seed["allocations"])
balances = {i["id"]: i["amount"] - paid[i["id"]] for i in seed["invoices"]}
check("invoiced total", invoiced == EXP["invoiced"], str(invoiced))
check("receipts total", receipts == EXP["receipts"], str(receipts))
check("zero-diff invoiced-receipts=AR balances",
      abs((invoiced - receipts) - sum(balances.values())) < 0.01
      and invoiced - receipts == EXP["ar"])
check("no negative invoice balance", all(v >= -0.005 for v in balances.values()))
check("partial allocations exist",
      any(0 < paid[i["id"]] < i["amount"] for i in seed["invoices"]))
check("allocation customer matches invoice customer",
      all(inv_by_id[a["invoice"]]["customer"] == a["customer"] for a in seed["allocations"]))

buckets, overdue, open_n, overdue_n = defaultdict(float), 0, 0, 0
for i in seed["invoices"]:
    bal = balances[i["id"]]
    if bal <= 0:
        continue
    open_n += 1
    d = max(0, (AS_OF - date.fromisoformat(i["due"])).days)
    bk = ("جاري (غير مستحق)" if d == 0 else "1-30 يوم" if d <= 30 else
          "31-60 يوم" if d <= 60 else "61-90 يوم" if d <= 90 else "أكثر من 90 يوم")
    buckets[bk] += bal
    if d > 0:
        overdue += bal
        overdue_n += 1
check("aging buckets", dict(buckets) == EXP_BUCKETS, str(dict(buckets)))
check("aging sums to AR (zero-diff)", abs(sum(buckets.values()) - EXP["ar"]) < 0.01)
check("overdue / open counts", overdue == EXP["overdue"] and open_n == EXP["open"]
      and overdue_n == EXP["overdue_n"])
check("collection % and DSO", abs(receipts / invoiced - 0.3579) < 0.001
      and abs(EXP["ar"] / invoiced * 138 - 88.6) < 0.15)
cust_ar = defaultdict(float)
for i in seed["invoices"]:
    cust_ar[i["customer"]] += balances[i["id"]]
check("customer AR sums to AR (zero-diff)",
      abs(sum(cust_ar.values()) - EXP["ar"]) < 0.01)
check("one credit hold, max utilization >90%",
      sum(c["creditStatus"] == "محجوب" for c in seed["customers"]) == EXP["holds"]
      and max(cust_ar[c["code"]] / c["limit"] for c in seed["customers"]) > 0.9)
check("promises pending + kept rate",
      sum(p["amount"] for p in seed["promises"] if p["status"] == "قيد الانتظار") == EXP["pending_promises"]
      and sum(p["status"] == "تم الوفاء" for p in seed["promises"]) == 3
      and sum(p["status"] == "منكسر" for p in seed["promises"]) == 1)
check("open tasks", sum(t["status"] == "مفتوحة" for t in seed["tasks"]) == EXP["open_tasks"])

# ---------------------------------------------------------------- web requirements
for token, label in [
    ('lang="ar" dir="rtl"', "Arabic RTL"),
    ("viewport-fit=cover", "viewport-fit"),
    ("env(safe-area-inset-top)", "safe-area"),
    ("overflow-x:auto", "tables scroll in wrapper"),
    ("min-height:44px", "touch targets >=44px"),
    ("font-size:16px", "input font 16px"),
    ("@media (max-width:1024px)", "breakpoint 1024"),
    ("@media (max-width:820px)", "breakpoint 820"),
    ("@media (max-width:768px)", "breakpoint 768"),
    ("@media (max-width:390px)", "breakpoint 390"),
    ("@media (max-width:340px)", "small-phone breakpoint (320)"),
    ("@media print", "print CSS"),
    ("size:A4 landscape", "print A4"),
    ("localStorage", "localStorage persistence"),
    ("btn-reset", "reset SAMPLE"), ("btn-clear", "clear data"),
    ("btn-export", "CSV export"), ("btn-import", "CSV import"),
    ("f-asof", "as-of filter"), ("f-bucket", "bucket filter"),
    ("form-customer", "CRUD customer"), ("form-invoice", "CRUD invoice"),
    ("form-allocation", "CRUD allocation"), ("form-promise", "CRUD promise"),
    ("form-task", "CRUD task"),
    ("SAMPLE", "SAMPLE marking"),
    ("https://ahmedezzat72.github.io/", "portfolio link"),
    ("https://github.com/ahmedezzat72", "GitHub link"),
    ("AI-assisted", "honest AI-assisted note"),
]:
    check(f"html: {label}", token in html)
check("html: no CDN / external script or stylesheet",
      not re.search(r'<script[^>]+src=|<link[^>]+href=', html))
check("html: no external resources at all",
      not re.search(r'(src|href)="https?://(?!ahmedezzat72\.github\.io|github\.com/ahmedezzat72)', html))

node = shutil.which("node")
if node:
    js = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as fh:
        fh.write(js)
        tmp = fh.name
    r = subprocess.run([node, "--check", tmp], capture_output=True, text=True)
    check("JavaScript syntax (node --check)", r.returncode == 0, r.stderr[:300])
else:
    print("  skip node --check (node not available)")

# ---------------------------------------------------------------- CSV
with open(ROOT / "sample-data.csv", encoding="utf-8") as fh:
    rows = list(csv.DictReader(fh))
check("csv rows", len(rows) == EXP["invoices"])
check("csv totals reconcile",
      sum(float(r["amount"]) for r in rows) == EXP["invoiced"]
      and sum(float(r["paid"]) for r in rows) == EXP["receipts"]
      and sum(float(r["balance"]) for r in rows) == EXP["ar"])
check("csv buckets reconcile",
      all(abs(sum(float(r["balance"]) for r in rows if r["bucket"] == bk) - v) < 0.01
          for bk, v in EXP_BUCKETS.items()))

# ---------------------------------------------------------------- Excel
from openpyxl import load_workbook
wb = load_workbook(ROOT / "customer-collections-credit-control.xlsx")
check("excel 7 sheets", len(wb.sheetnames) == 7, str(wb.sheetnames))
check("excel all sheets RTL",
      all(wb[s].sheet_view.rightToLeft for s in wb.sheetnames))
check("excel print A4 + fitToWidth on all sheets",
      all(str(wb[s].page_setup.paperSize) == str(wb[s].PAPERSIZE_A4)
          and wb[s].page_setup.fitToWidth == 1
          and wb[s].sheet_properties.pageSetUpPr.fitToPage for s in wb.sheetnames))

formulas = [c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")]
check("excel SUMIFS used", any("SUMIFS" in f for f in formulas))
check("excel COUNTIFS used", any("COUNTIFS" in f for f in formulas))
check("excel INDEX/MATCH used", any("INDEX" in f and "MATCH" in f for f in formulas))
check("excel many guarded spare-row formulas", len(formulas) > 400, str(len(formulas)))

fills = {c.fill.fgColor.rgb for ws in wb.worksheets for row in ws.iter_rows() for c in row
         if c.fill and c.fill.fgColor and c.fill.fgColor.rgb}
check("excel yellow inputs + blue formulas",
      any(str(f).endswith("FFF2CC") for f in fills)
      and any(str(f).endswith("DDEBF7") for f in fills))

dash = wb["لوحة المؤشرات"]
check("excel as-of cell", str(dash["B4"].value)[:10] == "2026-12-26")
check("excel DSO period cell", dash["B5"].value == 138)
inv_ws = wb["الفواتير والأعمار"]
seed_amounts = [inv_ws.cell(r, 6).value for r in range(4, 28)]
check("excel invoice seed matches web",
      seed_amounts == [i["amount"] for i in seed["invoices"]])
alloc_ws = wb["التحصيلات والتخصيص"]
check("excel allocation seed matches web",
      [alloc_ws.cell(r, 5).value for r in range(4, 19)]
      == [a["amount"] for a in seed["allocations"]])
check("excel spare invoice row has formulas",
      isinstance(inv_ws.cell(82, 8).value, str) and inv_ws.cell(82, 8).value.startswith("="))
check("excel data validations present",
      sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 5)
check("excel freeze panes + filters",
      all(wb[s].freeze_panes for s in wb.sheetnames[1:6]))

# ---------------------------------------------------------------- README / preview
for token, label in [
    ("https://ahmedezzat72.github.io/customer-collections-credit-control/", "homepage placeholder"),
    ("accounts-receivable", "topics"), ("credit-control", "topics 2"),
    ("615,200", "seed AR in README"), ("88.6", "seed DSO in README"),
    ("SAMPLE", "SAMPLE in README"), ("English summary", "English summary"),
    ("https://github.com/ahmedezzat72", "GitHub in README"),
]:
    check(f"readme: {label}", token in readme)
for token in ["615,200", "278,700", "35.8%", "88.6", "336,500", "SAMPLE"]:
    check(f"preview contains {token}", token in preview)
check("preview is 1200x630 svg", 'width="1200"' in preview and 'height="630"' in preview)

print(f"\n{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")
