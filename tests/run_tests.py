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
EXP_BUCKETS = {"لم يحن موعد سداده": 336500, "متأخر من 1 إلى 30 يوما": 89000,
               "متأخر من 31 إلى 60 يوما": 136500, "متأخر من 61 إلى 90 يوما": 39000,
               "متأخر أكثر من 90 يوما": 14200}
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
      and len(seed["promises"]) == 8 and len(seed["tasks"]) == 8
      and len(seed["disputes"]) == 5 and len(seed["contacts"]) == 6)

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
    bk = ("لم يحن موعد سداده" if d == 0 else "متأخر من 1 إلى 30 يوما" if d <= 30 else
          "متأخر من 31 إلى 60 يوما" if d <= 60 else "متأخر من 61 إلى 90 يوما" if d <= 90
          else "متأخر أكثر من 90 يوما")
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
      sum(c["creditStatus"] == "موقوف البيع الآجل" for c in seed["customers"]) == EXP["holds"]
      and max(cust_ar[c["code"]] / c["limit"] for c in seed["customers"]) > 0.9)
check("promises pending + kept rate",
      sum(p["amount"] for p in seed["promises"] if p["status"] == "قيد الانتظار") == EXP["pending_promises"]
      and sum(p["status"] == "تم الوفاء" for p in seed["promises"]) == 3
      and sum(p["status"] == "لم يتم الوفاء به" for p in seed["promises"]) == 1)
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
    ("بمساعدة الذكاء الاصطناعي", "honest AI-assisted note"),
]:
    check(f"html: {label}", token in html)
check("html: no CDN / external script or stylesheet",
      not re.search(r'<script[^>]+src=|<link[^>]+href=', html))
check("html: no external resources at all",
      not re.search(r'(src|href)="https?://(?!ahmedezzat72\.github\.io|github\.com/ahmedezzat72)', html))

node = shutil.which("node")
if node:
    js = "\n".join(re.findall(r"<script[^>]*>(.*?)</script>", html, re.S))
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
check("excel 17 sheets v4 home first guide last", len(wb.sheetnames) == 17
      and wb.sheetnames[0] == "الرئيسية"
      and wb.sheetnames[-1] == "دليل الاستخدام والفحوص", str(wb.sheetnames))
for _sh in ["كشف حساب عميل", "أداء مسؤولي التحصيل", "إغلاق الشهر وسجل الإجراءات",
            "مراحل التذكير والمتابعة", "اعتراضات العملاء والخصومات", "سجل التواصل",
            "فحص الائتمان والمخاطر", "المبالغ المتوقع تحصيلها"]:
    check(f"excel sheet {_sh}", _sh in wb.sheetnames)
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
inv_ws = wb["الفواتير وفترات التأخير"]
seed_amounts = [inv_ws.cell(r, 6).value for r in range(4, 28)]
check("excel invoice seed matches web",
      seed_amounts == [i["amount"] for i in seed["invoices"]])
alloc_ws = wb["التحصيلات وتوزيعها"]
check("excel allocation seed matches web",
      [alloc_ws.cell(r, 5).value for r in range(4, 19)]
      == [a["amount"] for a in seed["allocations"]])
check("excel spare invoice row has formulas",
      isinstance(inv_ws.cell(82, 8).value, str) and inv_ws.cell(82, 8).value.startswith("="))
check("excel data validations present",
      sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 8)
check("excel home links + back links",
      sum(1 for row in wb["الرئيسية"].iter_rows() for c in row if c.hyperlink) >= 15
      and all(any(c.hyperlink and "الرئيسية" in str(c.hyperlink.location or c.hyperlink.target or "")
                  for row in wb[sh].iter_rows() for c in row)
              for sh in wb.sheetnames[1:]))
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


# ---------------------------------------------------------------- v2 web tokens
for token, label in [
    ("emptyState", "empty start"), ("migrateState", "migrate existing data"),
    ("تحميل بيانات SAMPLE التجريبية", "optional labelled SAMPLE"),
    ("مسح كل البيانات والبدء من جديد", "wipe label"),
    ('typed!=="مسح"', "wipe typing confirm"),
    ("importPreview", "import preview"), ("أخطاء مرقمة برقم الصف", "numbered row errors"),
    ("ولا يضاف شيء قبل أن تؤكد", "nothing applied before confirm"),
    ("rowsFromXlsx", "xlsx import"), ("rowsFromSpreadsheetML", "xls import"),
    ("buildExcelXml", "local SpreadsheetML export"), ("btn-export-excel", "Excel export button"),
    ("makeBackup", "JSON backup"), ("restoreBackup", "JSON restore validated"),
    ("planAutoAllocate", "oldest-first allocation"), ("btn-aa-preview", "auto-alloc preview"),
    ("buildStatement", "customer statement"), ("btn-print-statement", "statement print"),
    ("promiseAutoStatus", "promise auto status"), ("btn-promise-tasks", "follow-up task generation"),
    ("suggestHold", "credit hold suggestion"), ("اقتراح إيقاف البيع الآجل", "hold suggestion label"),
    ("tb-dso", "DSO by customer"), ("tb-collectors", "collector performance"),
    ("lockedMonths", "month lock"), ("سبب إعادة فتح الشهر", "documented unlock"),
    ("auditLog", "audit log"), ("guardLocked", "locked guard"),
    ('id="guide"', "Arabic guide"), (":focus-visible", "focus outline"),
    ("overflow-wrap:anywhere", "KPI overflow fix"),
]:
    check(f"v2 html: {label}", token in html)
for token, label in [
    ("الإصدار الرابع", "v4 badge"), ("periodMetrics", "CEI logic"), ("tb-worklist", "worklist"), ("tb-conc", "concentration"), ("tb-trend", "trend"), ("btn-draft", "reminder draft"), ("مسودة تذكير جاهزة للنسخ", "draft label"), ("مراحل التذكير والمتابعة", "cadence section"),
    ("tb-cadence", "cadence table"), ("btn-cadence-tasks", "cadence tasks"),
    ("اعتراضات العملاء والخصومات", "disputes section"), ("form-dispute", "dispute form"),
    ("سجل التواصل", "contacts section"), ("form-contact", "contact form"),
    ("فحص الائتمان ودرجة المخاطر", "credit check section"),
    ("btn-credit-check", "credit check button"), ("tb-risk", "risk table"),
    ("المبالغ المتوقع تحصيلها في 4 أسابيع", "forecast section"), ("tb-forecast", "forecast table"),
    ("btn-theme", "dark toggle"), ('data-theme="dark"', "dark css"),
    ("tabular-nums", "tabular numbers"), ("pendingExposure", "pending exposure"),
    ("creditCheck", "credit check logic"), ("disputeStats", "dispute stats"),
    ("التطبيق لا يرسل أي رسائل", "no sending claim"),
]:
    check(f"v4 html: {label}", token in html)
check("v2 html: no CDN at all", "cdn" not in html.lower() and "exceljs" not in html.lower())
check("v2 html: no shadda", "\u0651" not in html)

# ---------------------------------------------------------------- v2 Node logic
if node:
    logic = re.search(r'<script id="collections-logic">(.*?)</script>', html, re.S).group(1)
    node_test = logic + r"""
const assert = require("assert");
const L = CollectionsLogic;
const seed = SEED_PLACEHOLDER;
const st = L.migrateState(JSON.parse(JSON.stringify(seed))); st.mode = "sample";
const d = L.deriveState(st);
assert.strictEqual(d.invoiced, 958100); assert.strictEqual(d.receipts, 342900);
assert.strictEqual(d.ar, 615200); assert.strictEqual(d.overdue, 278700);
assert.ok(Math.abs(d.dso - 88.6) < 0.15);
assert.deepStrictEqual(d.aging.map(a=>a.amount), [336500,89000,136500,39000,14200]);
assert.strictEqual(d.kept, 3); assert.strictEqual(d.broken, 1);
assert.strictEqual(d.pendingPromises.length, 4);
assert.ok(d.suggestedHolds.some(c=>c.code==="C003"), "C003 hold suggestion");
assert.strictEqual(d.collectors.length, 3);
assert.strictEqual(d.collectors.reduce((s,c)=>s+c.ar,0), 615200);
/* empty + migrate preserve */
const empty = L.emptyState("2026-12-26");
assert.strictEqual(empty.customers.length + empty.invoices.length, 0);
const legacy = L.migrateState({asOf:"2026-12-26",customers:seed.customers,invoices:seed.invoices,
  allocations:seed.allocations,promises:seed.promises,tasks:seed.tasks});
assert.strictEqual(legacy.mode, "migrated"); assert.strictEqual(legacy.invoices.length, 24);
assert.deepStrictEqual(legacy.lockedMonths, []);
/* oldest-first allocation + unallocated remainder */
const plan = L.planAutoAllocate(st, "C007", 50000);
assert.deepStrictEqual(plan.lines.map(l=>[l.invoice,l.amount]),
  [["INV-1018",39000],["INV-1017",11000]]);
assert.strictEqual(plan.unallocated, 0);
const over = L.planAutoAllocate(st, "C007", 999999);
assert.strictEqual(over.allocated, 79000); assert.strictEqual(over.unallocated, 920999);
/* statement opening/moves/closing */
const stmt = L.buildStatement(st, "C001", "2026-11-01", "2026-12-26");
assert.strictEqual(stmt.opening, 22000); assert.strictEqual(stmt.totalDebit, 84500);
assert.strictEqual(stmt.totalCredit, 30000); assert.strictEqual(stmt.closing, 76500);
assert.strictEqual(stmt.moves[stmt.moves.length-1].running, stmt.closing);
/* promise auto kept / broken */
assert.deepStrictEqual(
  L.promiseAutoStatus({customer:"C1",date:"2026-12-20",amount:100,status:"قيد الانتظار"},
    [{customer:"C1",date:"2026-12-21",amount:100}], "2026-12-26"),
  {status:"تم الوفاء", auto:true});
assert.deepStrictEqual(
  L.promiseAutoStatus({customer:"C1",date:"2026-12-20",amount:100,status:"قيد الانتظار"},
    [], "2026-12-26"),
  {status:"لم يتم الوفاء به", auto:true});
/* validation */
assert.ok(L.validateCustomer({code:"C001",name:"x",collector:"y",terms:30,limit:-1,creditStatus:"نشط"}, st).length >= 2);
assert.ok(L.validateInvoice({id:"INV-1001",customer:"C001",issue:"2026-12-10",due:"2026-12-01",amount:0}, st).length >= 3);
assert.ok(L.validateAllocation({receipt:"R",date:"2026-12-10",customer:"C002",invoice:"INV-1001",amount:999999}, st).length >= 2);
assert.ok(L.validatePromise({id:"P-001",customer:"ZZ",date:"bad",amount:0,status:"؟"}, st).length >= 4);
assert.ok(L.validateTask({id:"T-001",customer:"ZZ",due:"bad",priority:"؟",status:"؟"}, st).length >= 4);
/* month lock blocks invoice + allocation + import */
const locked = L.migrateState(JSON.parse(JSON.stringify(seed)));
locked.lockedMonths = ["2026-11"];
assert.ok(L.validateInvoice({id:"INV-NEW",customer:"C001",issue:"2026-11-05",due:"2026-12-05",amount:100}, locked)
  .some(e=>e.includes("مغلق")));
assert.ok(L.validateAllocation({receipt:"R",date:"2026-11-05",customer:"C001",invoice:"INV-1001",amount:100}, locked)
  .some(e=>e.includes("مغلق")));
const lockImp = L.importPreview(L.parseCSV(
  "record_type,id,customer,issue,due,amount\ninvoice,INV-NEW,C001,2026-11-05,2026-12-05,100"), locked);
assert.strictEqual(lockImp.accepted.length, 0); assert.strictEqual(lockImp.rejected[0].row, 2);
/* unified import EN headers, numbered errors, skip bad, state untouched */
const before = JSON.stringify(empty);
const rows = L.parseCSV([
 "record_type,code,name,collector,terms,limit,credit_status,id,customer,issue,due,date,amount,receipt,invoice,method,status,type,priority,next,note",
 "customer,C100,عميل اختبار,سارة,30,10000,نشط,,,,,,,,,,,,,,",
 "invoice,,,,,,,INV-1,C100,2026-12-01,2026-12-31,,8000,,,,,,,,",
 "invoice,,,,,,,INV-1,C100,2026-12-01,2026-12-31,,8000,,,,,,,,",
 "invoice,,,,,,,INV-2,C999,2026-12-01,2026-11-01,,500,,,,,,,,",
 "allocation,,,,,,,,C100,,,2026-12-10,9000,R1,INV-1,تحويل بنكي,,,,,",
 "allocation,,,,,,,,C100,,,2026-12-10,3000,R1,INV-1,تحويل بنكي,,,,,",
 "promise,,,,,,,P1,C100,,,2026-12-20,3000,,,,قيد الانتظار,,,,",
 "task,,,,,,,T1,C100,,2026-12-28,,,,,,مفتوحة,مكالمة تحصيل,عالية,اتصال,"
].join("\n"));
const imp = L.importPreview(rows, empty);
assert.deepStrictEqual(imp.accepted.map(x=>x.kind),
  ["customer","invoice","allocation","promise","task"]);
assert.deepStrictEqual(imp.rejected.map(x=>x.row), [4,5,6]);
assert.strictEqual(JSON.stringify(empty), before, "nothing applied before confirm");
/* Arabic headers */
const ar = L.importPreview(L.parseCSV(
 "نوع السجل,كود العميل,اسم العميل,مسؤول التحصيل,مهلة السداد بالأيام,حد الائتمان,حالة العميل\nعميل,C200,عميل عربي,منى,14,5000,تحت المتابعة"), empty);
assert.strictEqual(ar.accepted.length, 1); assert.strictEqual(ar.accepted[0].data.code, "C200");
/* legacy invoice CSV with paid */
const leg = L.importPreview(L.parseCSV(
 "invoice_id,customer_id,customer_name,issue_date,due_date,amount,paid\nINV-9,C300,عميل قديم,2026-12-01,2026-12-31,1000,400"), empty);
assert.strictEqual(leg.rejected.length, 0); assert.strictEqual(leg.accepted.length, 3);
/* backup roundtrip + foreign / duplicate / orphan rejection */
const restored = L.restoreBackup(L.makeBackup(st));
assert.strictEqual(restored.invoices.length, 24);
assert.throws(()=>L.restoreBackup({app:"other-app",state:st}), /تطبيق آخر/);
const dupState = JSON.parse(JSON.stringify(st)); dupState.customers.push(dupState.customers[0]);
assert.throws(()=>L.restoreBackup({app:"customer-collections-credit-control",state:dupState}), /مكرر/);
const orphan = JSON.parse(JSON.stringify(st));
orphan.invoices.push({id:"INV-Z",customer:"ZZ",issue:"2026-01-01",due:"2026-01-02",amount:10});
assert.throws(()=>L.restoreBackup({state:orphan}), /غير معروف/);
/* v3 cadence / disputes / forecast / credit / risk */
assert.strictEqual(d.cadence.filter(x=>!x.suppressed).length, 7);
assert.strictEqual(d.cadence.filter(x=>x.suppressed).length, 7);
assert.strictEqual(d.cadence.find(x=>x.invoice==="INV-1016").stage, "إشعار رسمي");
assert.ok(d.cadence.find(x=>x.invoice==="INV-1009").suppressReasons.some(r=>r.includes("اعتراض مفتوح")));
assert.ok(d.cadence.find(x=>x.invoice==="INV-1014").suppressReasons.some(r=>r.includes("موقوف")));
assert.ok(d.cadence.find(x=>x.invoice==="INV-1020").suppressReasons.some(r=>r.includes("تواصل حديث")));
assert.strictEqual(d.disputeStats.openCount, 2);
assert.strictEqual(d.disputeStats.openAmount, 10200);
assert.strictEqual(d.disputeStats.deadlineOverdue, 1);
assert.ok(Math.abs(d.disputeStats.recoveryRate - 1/6) < 0.001);
assert.strictEqual(d.forecast.totalExpected, 212500);
assert.deepStrictEqual(d.forecast.weeks.map(w=>w.expected), [117000,95500,0,0]);
assert.strictEqual(d.forecast.overdueNoPromise, 209700);
const cc = L.creditCheck(st, "C002", 20000);
assert.strictEqual(cc.decision, "إيقاف مقترح"); assert.strictEqual(cc.exposureAfter, 150000);
assert.strictEqual(cc.availableAfter, -20000);
assert.strictEqual(L.creditCheck(st, "C001", 10000).decision, "يمكن البيع ضمن الحد");
assert.strictEqual(L.creditCheck(st, "C007", 1000).decision, "إيقاف مقترح");
const c002 = d.cust.find(c=>c.code==="C002");
assert.strictEqual(c002.exposure, 130000); assert.strictEqual(c002.available, 0);
assert.strictEqual(c002.riskGrade, "D"); assert.strictEqual(c002.riskScore, 62);
assert.strictEqual(d.cust.find(c=>c.code==="C003").riskGrade, "E");
assert.ok(L.validateDispute({id:"D-001",invoice:"INV-1001",amount:999999,reason:"؟",owner:"",opened:"2026-12-10",deadline:"2026-12-01",status:"؟"}, st).length >= 5);
assert.ok(L.validateContact({id:"CT-001",customer:"ZZ",invoice:"INV-1001",date:"bad",channel:"؟",outcome:"",owner:""}, st).length >= 5);
/* v2 backup migrates to v3 with defaults */
const v2state = JSON.parse(JSON.stringify(seed));
delete v2state.disputes; delete v2state.contacts;
v2state.customers.forEach(c=>{delete c.group; delete c.pendingExposure; delete c.reminders;});
const v2restored = L.restoreBackup({app:"customer-collections-credit-control",version:2,state:v2state});
assert.strictEqual(v2restored.version, 4);
assert.deepStrictEqual(v2restored.disputes, []); assert.deepStrictEqual(v2restored.contacts, []);
assert.strictEqual(v2restored.customers[0].pendingExposure, 0);
assert.strictEqual(v2restored.customers[0].reminders, "مفعلة");
assert.strictEqual(L.makeBackup(st).version, 4);
/* v4 CEI / ADD / worklist / concentration / trend / draft */
const pm = L.periodMetrics(st, "2026-12-01", st.asOf);
assert.strictEqual(pm.check, 0);
assert.ok(pm.cei > 0 && pm.cei <= 1, "CEI in range "+pm.cei);
assert.ok(pm.add > 0, "ADD positive");
assert.strictEqual(pm.ending, d.ar);
assert.ok(d.worklist.length > 0 && d.worklist[0].score >= d.worklist[d.worklist.length-1].score);
assert.ok(d.worklist.every(w=>w.action && w.score>=0 && w.score<=100));
assert.ok(d.concentration.top5.length===5 && d.concentration.top5Share>0 && d.concentration.top5Share<=1);
assert.strictEqual(d.concentration.groups.reduce((x,g)=>x+g.ar,0), d.ar);
assert.strictEqual(d.trend[d.trend.length-1].endingAR, d.ar);
const draft = L.reminderDraft(st, d.worklist[0].code, "firm");
assert.ok(draft.includes("تذكير رسمي") && draft.includes("[اسم المسؤول]"));
assert.ok(L.reminderDraft(st, "ZZ", "soft") === "");
/* dispute/contact import with numbered errors */
const imp3 = L.importPreview(L.parseCSV([
 "record_type,id,customer,invoice,amount,reason,owner,opened,deadline,status,evidence,date,channel,outcome,next_date",
 "dispute,D-100,C001,INV-1001,1000,فرق سعر,سارة,2026-12-20,2026-12-30,مفتوح,قائمة أسعار,,,,",
 "dispute,D-101,C002,INV-1001,1000,فرق سعر,سارة,2026-12-20,2026-12-30,مفتوح,,,,,",
 "contact,CT-100,C001,INV-1001,,,,,,,,2026-12-25,مكالمة,تأكيد موعد السداد,2026-12-29"
].join("\n")), st);
assert.deepStrictEqual(imp3.accepted.map(x=>x.kind), ["dispute","contact"]);
assert.deepStrictEqual(imp3.rejected.map(x=>x.row), [3]);
/* formatted Excel export + unified CSV roundtrip */
const sheets = L.exportSheets(st);
assert.strictEqual(sheets.length, 19);
assert.strictEqual(sheets[0].name, "بيانات للاستيراد");
assert.ok(sheets.some(s=>s.name==="كشوف العملاء"));
assert.ok(sheets.some(s=>s.name==="مراحل التذكير والمتابعة") && sheets.some(s=>s.name==="اعتراضات العملاء والخصومات")
  && sheets.some(s=>s.name==="فحص الائتمان والمخاطر") && sheets.some(s=>s.name==="المبالغ المتوقع تحصيلها"));
const xml = L.buildExcelXml(sheets);
assert.ok(xml.includes("<Workbook") && xml.includes("كشوف العملاء") && !xml.includes("cdn"));
const csvRows = L.unifiedCsv(st);
const reimp = L.importPreview(csvRows, L.emptyState("2026-12-26"));
assert.strictEqual(reimp.rejected.length, 0, JSON.stringify(reimp.rejected));
assert.strictEqual(reimp.accepted.length, 8+24+15+8+8+5+6);

/* dates DD/MM/YYYY + import formats + real round trip */
assert.strictEqual(L.fmtDateDMY("2026-12-01"), "01/12/2026");
assert.strictEqual(L.fmtDateDMY("2026-12"), "12/2026");
assert.strictEqual(L.excelDateToISO("01/12/2026"), "2026-12-01");
assert.strictEqual(L.excelDateToISO("2026-12-01"), "2026-12-01");
assert.strictEqual(L.excelDateToISO(46357), "2026-12-01");
assert.strictEqual(L.excelDateToISO("46357"), "2026-12-01");
assert.strictEqual(L.excelDateToISO("2026-12-01T00:00:00.000"), "2026-12-01");
const fmtImp = L.importPreview(L.parseCSV([
 "رقم الفاتورة,كود العميل,اسم العميل,تاريخ الإصدار,تاريخ الاستحقاق,المبلغ,المحصل",
 "INV-9,C100,شركة اختبار,01/12/2026,31/12/2026,\"12,345.67\",\"2,345.67\"",
 "INV-10,C100,شركة اختبار,2026-12-02,2027-01-01,1000,0",
 "INV-11,C100,شركة اختبار,46327,46357,2000,500",
 "INV-12,C100,شركة اختبار,31/02/2026,31/03/2026,100,0"].join("\n")), L.emptyState("2026-12-26"));
assert.strictEqual(fmtImp.accepted.filter(x=>x.kind==="invoice").length, 3);
assert.strictEqual(fmtImp.rejected.length, 1);
assert.ok(fmtImp.rejected[0].errors[0].includes("يوم/شهر/سنة"));
const semi = L.importPreview(L.parseCSV(
 "نوع السجل;كود العميل;اسم العميل;مسؤول التحصيل;مهلة السداد;حد الائتمان\nعميل;C100;شركة اختبار;أحمد;30;50000,50"),
 L.emptyState("2026-12-26"));
assert.strictEqual(semi.accepted[0].data.limit, 50000.5);
/* own CSV export re-imports with totals preserved */
assert.ok(csvRows.flat().includes("01/12/2026"), "CSV dates are DD/MM/YYYY");
assert.ok(!csvRows.flat().some(v=>typeof v==="string" && /^\d{4}-\d{2}-\d{2}$/.test(v)), "no ISO dates in CSV export");
const rt = L.emptyState("2026-12-26");
reimp.accepted.forEach(x=>{({customer:rt.customers,invoice:rt.invoices,allocation:rt.allocations,
  promise:rt.promises,task:rt.tasks,dispute:rt.disputes,contact:rt.contacts})[x.kind].push(x.data);});
const rd = L.deriveState(rt);
assert.strictEqual(rd.invoiced, 958100); assert.strictEqual(rd.receipts, 342900);
assert.strictEqual(rd.ar, 615200); assert.strictEqual(rd.overdue, 278700);
/* Excel export: real date cells + numbers, unified sheet picked for re-import */
assert.ok(xml.includes('ss:Type="DateTime"') && xml.includes("dd/mm/yyyy"));
assert.ok(xml.includes('ss:Type="Number"'));
const picked = L.pickImportRows(sheets.map(s=>[["عنوان"]].concat(s.rows)));
assert.deepStrictEqual(picked[1].slice(0,2), ["record_type","code"]);
const xlImp = L.importPreview(picked, L.emptyState("2026-12-26"));
assert.strictEqual(xlImp.rejected.length, 0, JSON.stringify(xlImp.rejected));
assert.strictEqual(xlImp.accepted.length, 74);
/* old wording migrates */
const oldSt = L.migrateState({asOf:"2026-12-26",
  customers:[{code:"C1",name:"x",collector:"y",terms:30,limit:100,creditStatus:"محجوب"},
             {code:"C2",name:"x",collector:"y",terms:30,limit:100,creditStatus:"مراقبة"}],
  invoices:[],allocations:[],tasks:[],
  promises:[{id:"P1",customer:"C1",date:"2026-12-01",amount:10,status:"منكسر"}]});
assert.strictEqual(oldSt.customers[0].creditStatus, "موقوف البيع الآجل");
assert.strictEqual(oldSt.customers[1].creditStatus, "تحت المتابعة");
assert.strictEqual(oldSt.promises[0].status, "لم يتم الوفاء به");
console.log("NODE_LOGIC_OK");
"""
    node_test = node_test.replace("SEED_PLACEHOLDER", json.dumps(seed, ensure_ascii=False))
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as fh:
        fh.write(node_test); tmp = fh.name
    r = subprocess.run([node, tmp], capture_output=True, text=True)
    check("v4 Node logic cadence/disputes/forecast/credit/CEI/worklist/draft/import/backup",
          r.returncode == 0 and "NODE_LOGIC_OK" in r.stdout,
          (r.stdout + r.stderr)[:600])


check("sample csv dates DD/MM/YYYY",
      all(re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["issue_date"]) and
          re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["due_date"]) for r in rows))
check("workbook date cells dd/mm/yyyy",
      dash["B4"].number_format == "dd/mm/yyyy"
      and inv_ws.cell(4, 4).number_format == "dd/mm/yyyy")
check("no shadda in readme/preview/sample",
      "\u0651" not in readme and "\u0651" not in preview)

# ---------------------------------------------------------------- LibreOffice recalc
soffice = shutil.which("libreoffice") or shutil.which("soffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                            "--outdir", td,
                            str(ROOT / "customer-collections-credit-control.xlsx")],
                           capture_output=True, text=True, timeout=180)
        out = Path(td) / "customer-collections-credit-control.xlsx"
        check("LibreOffice recalc converts", r.returncode == 0 and out.is_file(),
              (r.stdout + r.stderr)[:300])
        if out.is_file():
            from openpyxl import load_workbook as _lw
            calc = _lw(out, data_only=True)
            dash_c = calc["لوحة المؤشرات"]
            check("LibreOffice KPIs", dash_c["B8"].value == 958100
                  and dash_c["B9"].value == 342900 and dash_c["B10"].value == 615200
                  and dash_c["B11"].value == 278700
                  and abs(dash_c["B15"].value - 88.6) < 0.15,
                  str([dash_c[c].value for c in ("B8","B9","B10","B11","B15")]))
            zero_vals = [dash_c.cell(rr, 2).value for rr in range(35, 44)]
            check("LibreOffice 9 zero checks", all(
                isinstance(v, (int, float)) and abs(v) < 0.01 for v in zero_vals),
                str(zero_vals))
            stmt_ws = calc["كشف حساب عميل"]
            check("LibreOffice statement C001",
                  stmt_ws["B6"].value == 22000 and stmt_ws["B9"].value == 76500,
                  str([stmt_ws["B6"].value, stmt_ws["B9"].value]))
            perf = calc["أداء مسؤولي التحصيل"]
            check("LibreOffice collector AR sums to AR",
                  sum(perf.cell(rr, 6).value or 0 for rr in range(4, 7)) == 615200)
            errors = [c.value for ws in calc.worksheets for row in ws.iter_rows()
                      for c in row if isinstance(c.value, str)
                      and c.value.startswith("#")]
            home_c = calc["الرئيسية"]
            check("LibreOffice home KPIs", home_c["B4"].value == 615200
                  and home_c["B6"].value == 2 and home_c["B7"].value == 212500,
                  str([home_c[c].value for c in ("B4", "B6", "B7")]))
            fc = calc["المبالغ المتوقع تحصيلها"]
            check("LibreOffice forecast", fc["F4"].value == 117000
                  and fc["F5"].value == 95500 and fc["F8"].value == 212500
                  and fc["F10"].value == 209700,
                  str([fc[c].value for c in ("F4", "F5", "F8", "F10")]))
            cc_ws = calc["فحص الائتمان والمخاطر"]
            check("LibreOffice credit check", cc_ws["B9"].value == 150000
                  and cc_ws["B11"].value == -20000
                  and cc_ws["B14"].value == "يقترح إيقاف البيع الآجل",
                  str([cc_ws[c].value for c in ("B9", "B11", "B14")]))
            cad_ws = calc["مراحل التذكير والمتابعة"]
            check("LibreOffice cadence active/suppressed",
                  sum(1 for rr in range(4, 46) if cad_ws.cell(rr, 10).value == "يحتاج إلى متابعة") == 7
                  and sum(1 for rr in range(4, 46)
                          if cad_ws.cell(rr, 10).value == "متوقف مؤقتا") == 7)
            check("LibreOffice no formula errors", not errors, str(errors[:5]))
else:
    print("  skip LibreOffice recalc (not available)")

print(f"\n{CHECKS - len(FAILURES)}/{CHECKS} checks passed")
if FAILURES:
    print("FAILED:", ", ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")

