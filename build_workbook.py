#!/usr/bin/env python3
"""Build customer-collections-credit-control.xlsx — Arabic RTL, SAMPLE data only.

v3 (2026-12-29): Home sheet first with links to every sheet, reminder ladder,
customer disputes/deductions, contact log, credit check + risk grades and
4-week collection forecast. Guide sheet last. v2 statement/collector/lock kept.

Customer AR collections & credit control (distinct from supplier payables):
aging buckets as-of a date, promises to pay, collection tasks, credit
limits/holds/utilization, and receipt allocation to invoices (partial ok).

Yellow cells = inputs. Blue cells = formulas (SUMIFS / COUNTIFS / INDEX-MATCH).
Spare rows are pre-filled with guarded formulas so new rows just work.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).with_name("customer-collections-credit-control.xlsx")
AS_OF = date(2026, 12, 26)
SALES_PERIOD_DAYS = 138  # earliest sample invoice (2026-08-10) -> as-of date

# ---------------------------------------------------------------- SAMPLE seed
# Fictional SAMPLE data only — no real company or customer data.
CUSTOMERS = [
    # code, name, collector, terms_days, credit_limit, credit_status, group, pending_exposure, reminders
    ("C001", "شركة النيل للتجارة", "سارة محمود", 30, 120000, "نشط", "تجزئة", 0, "مفعلة"),
    ("C002", "مجموعة الأهرام للتوزيع", "كريم عادل", 45, 130000, "مراقبة", "توزيع", 18000, "مفعلة"),
    ("C003", "مؤسسة الدلتا للأغذية", "منى سامي", 30, 60000, "مراقبة", "اغذية", 0, "مفعلة"),
    ("C004", "شركة البحر الأحمر للضيافة", "سارة محمود", 60, 200000, "نشط", "ضيافة", 35000, "مفعلة"),
    ("C005", "متاجر القاهرة الحديثة", "كريم عادل", 21, 50000, "نشط", "تجزئة", 0, "موقوفة"),
    ("C006", "شركة الوادي للتوريدات", "منى سامي", 30, 90000, "نشط", "توريدات", 6000, "مفعلة"),
    ("C007", "مجموعة الصحراء اللوجستية", "كريم عادل", 45, 85000, "محجوب", "لوجستيات", 12000, "مفعلة"),
    ("C008", "شركة الشمس للإلكترونيات", "سارة محمود", 14, 55000, "نشط", "الكترونيات", 0, "مفعلة"),
]

INVOICES = [
    # id, customer, issue, due, amount
    ("INV-1001", "C001", date(2026, 12, 1), date(2026, 12, 31), 48000),
    ("INV-1002", "C001", date(2026, 11, 10), date(2026, 12, 10), 36500),
    ("INV-1003", "C001", date(2026, 10, 5), date(2026, 11, 4), 22000),
    ("INV-1004", "C002", date(2026, 12, 15), date(2027, 1, 29), 72000),
    ("INV-1005", "C002", date(2026, 11, 1), date(2026, 12, 16), 54000),
    ("INV-1006", "C002", date(2026, 9, 20), date(2026, 11, 4), 31000),
    ("INV-1007", "C003", date(2026, 11, 25), date(2026, 12, 25), 28500),
    ("INV-1008", "C003", date(2026, 10, 18), date(2026, 11, 17), 19750),
    ("INV-1009", "C003", date(2026, 8, 10), date(2026, 9, 9), 14200),
    ("INV-1010", "C004", date(2026, 12, 10), date(2027, 2, 8), 96000),
    ("INV-1011", "C004", date(2026, 11, 5), date(2027, 1, 4), 64000),
    ("INV-1012", "C004", date(2026, 9, 15), date(2026, 11, 14), 45000),
    ("INV-1013", "C005", date(2026, 12, 18), date(2027, 1, 8), 23750),
    ("INV-1014", "C005", date(2026, 11, 20), date(2026, 12, 11), 18250),
    ("INV-1015", "C006", date(2026, 11, 28), date(2026, 12, 28), 41000),
    ("INV-1016", "C006", date(2026, 10, 12), date(2026, 11, 11), 33500),
    ("INV-1017", "C007", date(2026, 10, 1), date(2026, 11, 15), 58000),
    ("INV-1018", "C007", date(2026, 8, 15), date(2026, 9, 29), 39000),
    ("INV-1019", "C008", date(2026, 12, 20), date(2027, 1, 3), 26750),
    ("INV-1020", "C008", date(2026, 11, 30), date(2026, 12, 14), 15900),
    ("INV-1021", "C001", date(2026, 9, 1), date(2026, 10, 1), 40000),
    ("INV-1022", "C004", date(2026, 8, 20), date(2026, 10, 19), 80000),
    ("INV-1023", "C006", date(2026, 9, 10), date(2026, 10, 10), 30000),
    ("INV-1024", "C008", date(2026, 10, 20), date(2026, 11, 3), 21000),
]

ALLOCATIONS = [
    # receipt, date, customer, invoice, allocated amount, method, note
    ("RCP-501", date(2026, 9, 28), "C001", "INV-1021", 40000, "تحويل بنكي", "سداد كامل"),
    ("RCP-502", date(2026, 10, 5), "C004", "INV-1022", 80000, "تحويل بنكي", "سداد كامل قبل الاستحقاق"),
    ("RCP-503", date(2026, 10, 8), "C006", "INV-1023", 30000, "تحويل بنكي", "سداد كامل"),
    ("RCP-504", date(2026, 11, 2), "C008", "INV-1024", 21000, "محفظة إلكترونية", "سداد كامل"),
    ("RCP-505", date(2026, 12, 8), "C001", "INV-1002", 20000, "تحويل بنكي", "سداد جزئي"),
    ("RCP-506", date(2026, 12, 12), "C001", "INV-1003", 10000, "شيك", "سداد جزئي"),
    ("RCP-507", date(2026, 12, 15), "C002", "INV-1005", 30000, "تحويل بنكي", "سداد جزئي — وعد تم الوفاء به"),
    ("RCP-508", date(2026, 11, 20), "C002", "INV-1006", 15000, "تحويل بنكي", "سداد جزئي"),
    ("RCP-509", date(2026, 12, 2), "C003", "INV-1008", 9750, "نقدي", "سداد جزئي"),
    ("RCP-510", date(2026, 12, 18), "C004", "INV-1011", 24000, "تحويل بنكي", "دفعة مقدمة جزئية"),
    ("RCP-511", date(2026, 11, 30), "C004", "INV-1012", 20000, "شيك", "سداد جزئي"),
    ("RCP-512", date(2026, 12, 11), "C005", "INV-1014", 8250, "محفظة إلكترونية", "سداد جزئي"),
    ("RCP-513", date(2026, 12, 20), "C006", "INV-1015", 11000, "تحويل بنكي", "سداد جزئي"),
    ("RCP-514", date(2026, 11, 25), "C007", "INV-1017", 18000, "تحويل بنكي", "سداد جزئي"),
    ("RCP-515", date(2026, 12, 22), "C008", "INV-1020", 5900, "محفظة إلكترونية", "سداد جزئي — وعد تم الوفاء به"),
]

PROMISES = [
    # id, customer, promise date, amount, status, note
    ("P-001", "C002", date(2026, 12, 28), 24000, "قيد الانتظار", "باقي INV-1005"),
    ("P-002", "C003", date(2026, 12, 20), 10000, "منكسر", "لم يصل السداد — تصعيد"),
    ("P-003", "C007", date(2026, 12, 30), 20000, "قيد الانتظار", "شرط رفع الحجز جزئيًا"),
    ("P-004", "C001", date(2026, 12, 8), 20000, "تم الوفاء", "RCP-505"),
    ("P-005", "C006", date(2027, 1, 5), 15000, "قيد الانتظار", "من INV-1016"),
    ("P-006", "C008", date(2026, 12, 22), 5900, "تم الوفاء", "RCP-515"),
    ("P-007", "C005", date(2026, 12, 27), 10000, "قيد الانتظار", "باقي INV-1014"),
    ("P-008", "C004", date(2026, 12, 18), 24000, "تم الوفاء", "RCP-510"),
]

TASKS = [
    # id, customer, type, due, priority, status, next action
    ("T-001", "C003", "مكالمة تحصيل", date(2026, 12, 27), "عالية", "مفتوحة", "متابعة الوعد المنكسر P-002 وطلب جدول سداد مكتوب"),
    ("T-002", "C007", "زيارة", date(2026, 12, 28), "عالية", "مفتوحة", "مراجعة الحجز الائتماني واستخدام الحد قبل أي شحنة جديدة"),
    ("T-003", "C002", "بريد إلكتروني", date(2026, 12, 27), "متوسطة", "مفتوحة", "إرسال كشف حساب وتأكيد وعد 28 ديسمبر"),
    ("T-004", "C001", "مكالمة تحصيل", date(2026, 12, 29), "متوسطة", "مفتوحة", "تأكيد سداد INV-1001 في موعدها"),
    ("T-005", "C008", "مكالمة تحصيل", date(2026, 12, 26), "منخفضة", "مكتملة", "تم التأكيد — RCP-515 وصل"),
    ("T-006", "C004", "اجتماع", date(2027, 1, 3), "منخفضة", "مفتوحة", "مراجعة شروط 60 يومًا وحجم التعرض"),
    ("T-007", "C006", "بريد إلكتروني", date(2026, 12, 30), "متوسطة", "مفتوحة", "تذكير بـ INV-1016 المتأخرة"),
    ("T-008", "C005", "مكالمة تحصيل", date(2026, 12, 27), "عالية", "مفتوحة", "تأكيد وعد P-007 قبل نهاية اليوم"),
]

DISPUTES = [
    # id, invoice, customer, amount, reason, owner, opened, deadline, status, evidence, note
    ("D-001", "INV-1006", "C002", 6000, "فرق سعر", "كريم عادل", date(2026, 12, 10), date(2026, 12, 30), "غير صحيح قيد الاسترداد", "قائمة اسعار متفق عليها", "العميل خصم عند السداد الجزئي"),
    ("D-002", "INV-1009", "C003", 4200, "نقص كمية", "منى سامي", date(2026, 11, 28), date(2026, 12, 20), "مفتوح", "اذن تسليم موقع", "فات موعد القرار ويحتاج تصعيد"),
    ("D-003", "INV-1012", "C004", 5000, "خصم ترويجي", "سارة محمود", date(2026, 12, 5), date(2027, 1, 4), "صحيح لصالح العميل", "اتفاق عرض موسمي", "ينتظر اعتماد تسوية"),
    ("D-004", "INV-1018", "C007", 9000, "تلف", "كريم عادل", date(2026, 10, 15), date(2026, 11, 15), "مشطوب", "محضر تلف", "شطب معتمد في المثال"),
    ("D-005", "INV-1003", "C001", 3000, "خصم سداد مبكر", "سارة محمود", date(2026, 11, 20), date(2026, 12, 5), "تم الاسترداد", "شروط فاتورة", "خصم خارج مدة الخصم وتم استرداده"),
]
CONTACTS = [
    # id, customer, invoice, date, channel, outcome, next_date, owner
    ("CT-001", "C003", "INV-1009", date(2026, 12, 24), "مكالمة", "مراجعة اذن التسليم ورد نهائي", date(2026, 12, 27), "منى سامي"),
    ("CT-002", "C007", "INV-1017", date(2026, 12, 23), "زيارة", "طلب جدول سداد مكتوب", date(2026, 12, 30), "كريم عادل"),
    ("CT-003", "C002", "INV-1005", date(2026, 12, 21), "بريد الكتروني", "تاكيد وعد السداد", date(2026, 12, 28), "كريم عادل"),
    ("CT-004", "C001", "INV-1001", date(2026, 12, 24), "مكالمة", "تاكيد الاستحقاق القادم", date(2026, 12, 29), "سارة محمود"),
    ("CT-005", "C006", "INV-1016", date(2026, 12, 18), "بريد الكتروني", "تذكير بالفاتورة المتأخرة", date(2026, 12, 27), "منى سامي"),
    ("CT-006", "C008", "INV-1020", date(2026, 12, 20), "مكالمة", "وصل سداد جزئي ووعد بالباقي", None, "سارة محمود"),
]

BUCKETS = ["جاري (غير مستحق)", "1-30 يوم", "31-60 يوم", "61-90 يوم", "أكثر من 90 يوم"]

# ------------------------------------------------------------------- styling
INDIGO = "2B2350"
INDIGO2 = "3D348B"
ROSE = "B76E79"
ROSE_LIGHT = "F7E8EA"
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # inputs
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formulas
HEAD_FILL = PatternFill("solid", fgColor=INDIGO)
TITLE_FILL = PatternFill("solid", fgColor=INDIGO)
ACCENT_FILL = PatternFill("solid", fgColor=ROSE)
LIGHT_FILL = PatternFill("solid", fgColor=ROSE_LIGHT)
WHITE_BOLD = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=16)
SUB_FONT = Font(name="Calibri", color="FFFFFF", size=10)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
SMALL = Font(name="Calibri", size=9, color="555555")
THIN = Side(style="thin", color="C9C2D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
MONEY = '#,##0'
PCT = '0.0%'
DATEFMT = 'yyyy-mm-dd'

HOME = "الرئيسية"
DASH = "لوحة المؤشرات"
CUST = "العملاء"
INV = "الفواتير والأعمار"
ALLOC = "التحصيلات والتخصيص"
PROM = "وعود السداد"
TASK = "مهام المتابعة"
GUIDE = "دليل الاستخدام والفحوص"
STMT = "كشف حساب عميل"
PERF = "اداء المحصلين وDSO"
LOCK = "قفل الشهر والتدقيق"
CAD = "سلم التذكير"
DISP = "النزاعات والخصومات"
CONT = "سجل التواصل"
CREDIT = "فحص الائتمان والمخاطر"
FORECAST = "توقع التحصيل"
HOLD_THRESHOLD_DAYS = 60

# row capacities (seed + spare rows with guarded formulas)
CUST_LAST, INV_LAST, ALLOC_LAST, PROM_LAST, TASK_LAST = 42, 82, 92, 42, 42
DISP_LAST, CONT_LAST = 42, 62


def setup_sheet(ws, title, widths, landscape=True, tab=INDIGO2):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.tabColor = tab
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = f"{title} — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = "1:3"


def title_block(ws, title, subtitle, last_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.fill, c.alignment = TITLE_FONT, TITLE_FILL, RIGHT
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font, c.fill, c.alignment = SUB_FONT, PatternFill("solid", fgColor=ROSE), RIGHT
    ws.row_dimensions[2].height = 20


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = WHITE_BOLD, HEAD_FILL, CENTER, BORDER
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.alignment, c.border = font, align, BORDER
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def add_validation(ws, formula, rng):
    dv = DataValidation(type="list", formula1=f'"{formula}"', allow_blank=True)
    dv.error = "اختر قيمة من القائمة"
    dv.prompt = "اختر من القائمة"
    ws.add_data_validation(dv)
    dv.add(rng)


def build():
    wb = Workbook()

    # ---------------------------------------------------------- home (first)
    ws = wb.active
    ws.title = HOME
    setup_sheet(ws, HOME, [34, 22, 72], landscape=False, tab=ROSE)
    title_block(ws, "تحصيل العملاء والتحكم الائتماني — الرئيسية",
                "SAMPLE فقط • ابدأ من هنا، وكل شيت فيه رابط رجوع للرئيسية • اصفر ادخال وازرق معادلات", 3)
    put(ws, 4, 1, "رصيد العملاء AR", LIGHT_FILL, font=BOLD)
    put(ws, 4, 2, f"='{DASH}'!B10", BLUE, MONEY, BOLD, CENTER)
    put(ws, 4, 3, "من لوحة المؤشرات عند تاريخ التقييم.", font=SMALL)
    put(ws, 5, 1, "المتأخر", LIGHT_FILL, font=BOLD)
    put(ws, 5, 2, f"='{DASH}'!B11", BLUE, MONEY, BOLD, CENTER)
    put(ws, 5, 3, "راجع سلم التذكير لترتيب اجراء اليوم.", font=SMALL)
    put(ws, 6, 1, "نزاعات مفتوحة", LIGHT_FILL, font=BOLD)
    put(ws, 6, 2, f"=COUNTIFS('{DISP}'!I4:I{DISP_LAST},\"مفتوح\")+COUNTIFS('{DISP}'!I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\")", BLUE, MONEY, BOLD, CENTER)
    put(ws, 6, 3, "النزاع لا يغير رصيد العميل حتى اعتماد تسوية.", font=SMALL)
    put(ws, 7, 1, "توقع تحصيل 4 اسابيع", LIGHT_FILL, font=BOLD)
    put(ws, 7, 2, f"='{FORECAST}'!F8", BLUE, MONEY, BOLD, CENTER)
    put(ws, 7, 3, "وعود قادمة زائد مستحق غير موعود من غير ازدواج.", font=SMALL)
    header_row(ws, 9, ["الشيت", "افتح", "يستخدم في ايه"])
    ws.auto_filter.ref = None
    home_rows = [
        (DASH, "المؤشرات والاعمار والفحوص الصفرية وتاريخ التقييم"),
        (CUST, "العملاء والحدود والتعرض القادم والمجموعة والتذكير"),
        (INV, "الفواتير والارصدة وشرائح العمر"),
        (ALLOC, "التحصيلات وتخصيصها على الفواتير"),
        (PROM, "وعود السداد وحالتها التلقائية"),
        (TASK, "مهام ومكالمات المتابعة"),
        (CAD, "مرحلة كل فاتورة مفتوحة والاجراء المقترح وسبب الايقاف المؤقت"),
        (DISP, "نزاعات وخصومات العميل بالسبب والمالك وموعد القرار والدليل"),
        (CONT, "سجل التواصل والنتيجة والمتابعة التالية"),
        (CREDIT, "فحص قبل بيع مقترح ودرجات مخاطر وسلوك سداد"),
        (FORECAST, "توقع تحصيل 4 اسابيع من غير ازدواج"),
        (STMT, "كشف حساب عميل بفترة"),
        (PERF, "اداء المحصلين وDSO"),
        (LOCK, "توثيق قفل الشهر وسجل التدقيق"),
        (GUIDE, "الدليل والفحوص وحدود النموذج — اخر شيت"),
    ]
    for i, (sheet, purpose) in enumerate(home_rows):
        r = 10 + i
        put(ws, r, 1, sheet, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        c = put(ws, r, 2, "افتح الشيت", BLUE, font=BOLD, align=CENTER)
        c.hyperlink = f"#'{sheet}'!A1"
        c.font = Font(name="Calibri", bold=True, color="1D5FAE", underline="single")
        put(ws, r, 3, purpose)
    ws.print_area = f"A1:C{9 + len(home_rows)}"

    # ---------------------------------------------------------- dashboard
    ws = wb.create_sheet(DASH)
    setup_sheet(ws, DASH, [38, 20, 20, 16, 44], landscape=False, tab=ROSE)
    title_block(ws, "تحصيل العملاء والتحكم الائتماني — لوحة المؤشرات",
                "بيانات تجريبية SAMPLE فقط • أصفر = إدخال • أزرق = معادلة • غير تاريخ التقييم تتحدث الأعمار فورًا", 5)

    put(ws, 4, 1, "تاريخ التقييم (As-of)", LIGHT_FILL, font=BOLD)
    put(ws, 4, 2, AS_OF, YELLOW, DATEFMT, BOLD, CENTER)
    put(ws, 4, 5, "كل شرائح العمر وأيام التأخير محسوبة عند هذا التاريخ.", font=SMALL)
    put(ws, 5, 1, "أيام فترة المبيعات لحساب DSO", LIGHT_FILL, font=BOLD)
    put(ws, 5, 2, SALES_PERIOD_DAYS, YELLOW, MONEY, BOLD, CENTER)
    put(ws, 5, 5, "DSO = رصيد العملاء ÷ إجمالي الفواتير × أيام الفترة.", font=SMALL)
    put(ws, 6, 1, "حد التاخير لاقتراح الحجز (يوم)", LIGHT_FILL, font=BOLD)
    put(ws, 6, 2, HOLD_THRESHOLD_DAYS, YELLOW, MONEY, BOLD, CENTER)
    put(ws, 6, 5, "اقتراح الحجز تنبيه فقط: استخدام فوق 100% او فاتورة متاخرة فوق هذا الحد.", font=SMALL)

    header_row(ws, 7, ["المؤشر", "القيمة", "", "", "طريقة الحساب"])
    ws.auto_filter.ref = None
    kpis = [
        ("إجمالي الفواتير الصادرة", f"=SUM('{INV}'!F4:F{INV_LAST})", MONEY, "مجموع مبالغ الفواتير"),
        ("إجمالي التحصيلات المخصصة", f"=SUM('{ALLOC}'!E4:E{ALLOC_LAST})", MONEY, "مجموع التخصيصات على الفواتير (جزئي أو كامل)"),
        ("رصيد العملاء المستحق (AR)", "=B8-B9", MONEY, "الفواتير − التحصيلات المخصصة"),
        ("المتأخر عن الاستحقاق", f"=SUMIFS('{INV}'!H4:H{INV_LAST},'{INV}'!I4:I{INV_LAST},\">0\")", MONEY, "أرصدة فواتير تجاوزت تاريخ الاستحقاق"),
        ("الجاري غير المستحق", "=B10-B11", MONEY, "AR − المتأخر"),
        ("نسبة التحصيل", "=IF(B8=0,0,B9/B8)", PCT, "التحصيلات ÷ الفواتير"),
        ("نسبة المتأخر من AR", "=IF(B10=0,0,B11/B10)", PCT, "المتأخر ÷ AR"),
        ("DSO — متوسط أيام التحصيل", "=IF(B8=0,0,B10/B8*B5)", '0.0', "AR ÷ الفواتير × أيام الفترة (B5)"),
        ("عدد العملاء", f"=COUNTA('{CUST}'!A4:A{CUST_LAST})", MONEY, "عملاء مسجلون"),
        ("فواتير مفتوحة", f"=COUNTIFS('{INV}'!H4:H{INV_LAST},\">0\")", MONEY, "رصيدها أكبر من صفر"),
        ("فواتير متأخرة", f"=COUNTIFS('{INV}'!H4:H{INV_LAST},\">0\",'{INV}'!I4:I{INV_LAST},\">0\")", MONEY, "مفتوحة وتجاوزت الاستحقاق"),
        ("وعود قيد الانتظار (عدد)", f"=COUNTIFS('{PROM}'!H4:H{PROM_LAST},\"قيد الانتظار\")", MONEY, "بالحالة التلقائية من شيت وعود السداد"),
        ("مبلغ الوعود القادمة", f"=SUMIFS('{PROM}'!E4:E{PROM_LAST},'{PROM}'!H4:H{PROM_LAST},\"قيد الانتظار\")", MONEY, "مجموع الوعود قيد الانتظار"),
        ("نسبة الوفاء بالوعود", f"=IF((COUNTIF('{PROM}'!H4:H{PROM_LAST},\"تم الوفاء*\")+COUNTIF('{PROM}'!H4:H{PROM_LAST},\"منكسر*\"))=0,0,COUNTIF('{PROM}'!H4:H{PROM_LAST},\"تم الوفاء*\")/(COUNTIF('{PROM}'!H4:H{PROM_LAST},\"تم الوفاء*\")+COUNTIF('{PROM}'!H4:H{PROM_LAST},\"منكسر*\")))", PCT, "تم الوفاء ÷ (تم الوفاء + منكسر) بالحالة التلقائية"),
        ("مهام متابعة مفتوحة", f"=COUNTIFS('{TASK}'!G4:G{TASK_LAST},\"مفتوحة\")", MONEY, "مكالمات وزيارات ورسائل"),
        ("عملاء محجوبون ائتمانيًا", f"=COUNTIFS('{CUST}'!K4:K{CUST_LAST},\"محجوب\")", MONEY, "حالة الائتمان = محجوب"),
        ("متوسط استخدام الحد الائتماني", f"=IFERROR(AVERAGE('{CUST}'!H4:H{CUST_LAST}),0)", PCT, "متوسط (AR ÷ الحد) لكل عميل"),
        ("اقتراحات حجز ائتماني", f"=COUNTIF('{CUST}'!P4:P{CUST_LAST},\"يقترح الحجز*\")", MONEY, "تنبيه فقط، لا حجز تلقائي"),
    ]
    for i, (label, formula, fmt, note) in enumerate(kpis):
        r = 8 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, fmt, BOLD, CENTER)
        put(ws, r, 5, note, font=SMALL)

    ar_row = 8 + len(kpis) + 1  # aging header row
    put(ws, ar_row, 1, "أعمار الذمم (Aging) عند تاريخ التقييم", ACCENT_FILL, font=WHITE_BOLD)
    for col, h in [(2, "المبلغ"), (3, "عدد الفواتير"), (4, "% من AR")]:
        put(ws, ar_row, col, h, ACCENT_FILL, font=WHITE_BOLD, align=CENTER)
    for i, bucket in enumerate(BUCKETS):
        r = ar_row + 1 + i
        put(ws, r, 1, bucket, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, f"=SUMIFS('{INV}'!H4:H{INV_LAST},'{INV}'!J4:J{INV_LAST},A{r})", BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 3, f"=COUNTIFS('{INV}'!J4:J{INV_LAST},A{r})", BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 4, f"=IF($B$10=0,0,B{r}/$B$10)", BLUE, PCT, NORMAL, CENTER)
    aging_first, aging_last = ar_row + 1, ar_row + len(BUCKETS)

    chk = aging_last + 2
    put(ws, chk, 1, "فحوص صفرية (يجب أن تكون صفرًا)", ACCENT_FILL, font=WHITE_BOLD)
    put(ws, chk, 2, "الفرق", ACCENT_FILL, font=WHITE_BOLD, align=CENTER)
    put(ws, chk, 3, "الحالة", ACCENT_FILL, font=WHITE_BOLD, align=CENTER)
    checks = [
        ("فواتير − تحصيلات − أرصدة الفواتير", f"=(B8-B9)-SUM('{INV}'!H4:H{INV_LAST})"),
        ("مجموع شرائح العمر − AR", f"=SUM(B{aging_first}:B{aging_last})-B10"),
        ("مجموع AR العملاء − AR الفواتير", f"=SUM('{CUST}'!F4:F{CUST_LAST})-SUM('{INV}'!H4:H{INV_LAST})"),
        ("تخصيصات بعميل غير مطابق للفاتورة", f"=COUNTIF('{ALLOC}'!H4:H{ALLOC_LAST},\"⚠*\")"),
        ("كشف العميل: ختامي − (افتتاحي + مدين − دائن)", f"='{STMT}'!B9-('{STMT}'!B6+'{STMT}'!B7-'{STMT}'!B8)"),
        ("مجموع AR المحصلين − AR الفواتير", f"=SUM('{PERF}'!F4:F13)-SUM('{INV}'!H4:H{INV_LAST})"),
        ("تعرض العملاء − AR − التعرض القادم", f"=SUM('{CUST}'!T4:T{CUST_LAST})-B10-SUM('{CUST}'!R4:R{CUST_LAST})"),
        ("اسابيع التوقع − اجمالي التوقع", f"=SUM('{FORECAST}'!F4:F7)-'{FORECAST}'!F8"),
        ("نزاعات مفتوحة بالحالات − عد اللوحة", f"=(COUNTIF('{DISP}'!I4:I{DISP_LAST},\"مفتوح\")+COUNTIF('{DISP}'!I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\"))-'{HOME}'!B6"),
    ]
    for i, (label, formula) in enumerate(checks):
        r = chk + 1 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, '#,##0.00', BOLD, CENTER)
        put(ws, r, 3, f"=IF(ABS(B{r})<0.01,\"✓ صفر\",\"⚠ راجع\")", BLUE, None, BOLD, CENTER)
    ws.conditional_formatting.add(f"C{chk+1}:C{chk+len(checks)}",
        FormulaRule(formula=[f'ISNUMBER(SEARCH("راجع",C{chk+1}))'],
                    fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:E{chk+len(checks)}"

    # ---------------------------------------------------------- customers
    ws = wb.create_sheet(CUST)
    setup_sheet(ws, CUST, [12, 30, 16, 14, 16, 16, 16, 14, 16, 13, 14, 26, 16, 16, 12, 30, 14, 16, 12, 16, 16, 12, 12])
    title_block(ws, "العملاء والحدود الائتمانية", "SAMPLE • الحد والحالة والمجموعة والتعرض القادم والتذكير إدخال أصفر — الرصيد والتعرض والمتاح وDSO والمخاطر معادلات زرقاء", 23)
    header_row(ws, 3, ["كود العميل", "اسم العميل", "مسؤول التحصيل", "شروط الائتمان (يوم)",
                       "حد الائتمان", "رصيد AR", "المتاح من الحد", "نسبة الاستخدام",
                       "المتأخر", "فواتير مفتوحة", "حالة الائتمان", "تنبيه",
                       "اجمالي الفواتير", "المحصل", "DSO بالعميل (فترة اللوحة)", "اقتراح حجز (تنبيه فقط)",
                       "المجموعة", "تعرض قادم لم يفوتر", "التذكير", "اجمالي التعرض", "المتاح بعد التعرض",
                       "نقاط المخاطر", "درجة المخاطر"])
    for r in range(4, CUST_LAST + 1):
        seed = CUSTOMERS[r - 4] if r - 4 < len(CUSTOMERS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, MONEY, align=CENTER)
        put(ws, r, 5, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, f"=IF($A{r}=\"\",\"\",SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r}))", BLUE, MONEY)
        put(ws, r, 7, f"=IF($A{r}=\"\",\"\",$E{r}-$F{r})", BLUE, MONEY)
        put(ws, r, 8, f"=IF(OR($A{r}=\"\",$E{r}=0),\"\",$F{r}/$E{r})", BLUE, PCT, align=CENTER)
        put(ws, r, 9, f"=IF($A{r}=\"\",\"\",SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$I$4:$I${INV_LAST},\">0\"))", BLUE, MONEY)
        put(ws, r, 10, f"=IF($A{r}=\"\",\"\",COUNTIFS('{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$H$4:$H${INV_LAST},\">0\"))", BLUE, MONEY, align=CENTER)
        put(ws, r, 11, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 12, f"=IF($A{r}=\"\",\"\",IF($K{r}=\"محجوب\",\"⛔ محجوب — لا شحن جديد\",IF($H{r}>=0.9,\"⚠ استخدام 90%+\",IF($I{r}>0,\"متأخر — تابع التحصيل\",\"✓ ضمن الحد\"))))", BLUE)
        put(ws, r, 13, f"=IF($A{r}=\"\",\"\",SUMIFS('{INV}'!$F$4:$F${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r}))", BLUE, MONEY)
        put(ws, r, 14, f"=IF($A{r}=\"\",\"\",SUMIFS('{ALLOC}'!$E$4:$E${ALLOC_LAST},'{ALLOC}'!$C$4:$C${ALLOC_LAST},$A{r}))", BLUE, MONEY)
        put(ws, r, 15, f"=IF(OR($A{r}=\"\",$M{r}=0),\"\",$F{r}/$M{r}*'{DASH}'!$B$5)", BLUE, '0.0', align=CENTER)
        put(ws, r, 16, f"=IF(OR($A{r}=\"\",$K{r}=\"محجوب\"),\"\",IF(OR($H{r}>1,SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$I$4:$I${INV_LAST},\">\"&'{DASH}'!$B$6)>0),\"يقترح الحجز — راجع العميل\",\"\"))", BLUE)
        put(ws, r, 17, seed[6] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 18, seed[7] if seed else None, YELLOW, MONEY)
        put(ws, r, 19, seed[8] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 20, f"=IF($A{r}=\"\",\"\",$F{r}+MAX(0,$R{r}))", BLUE, MONEY, BOLD)
        put(ws, r, 21, f"=IF($A{r}=\"\",\"\",$E{r}-$T{r})", BLUE, MONEY)
        put(ws, r, 22, f"=IF($A{r}=\"\",\"\",MIN(100,(IF($E{r}=0,0,IF($T{r}/$E{r}>1,30,IF($T{r}/$E{r}>0.9,22,IF($T{r}/$E{r}>0.75,14,IF($T{r}/$E{r}>0.5,7,0))))))+(IF($F{r}=0,0,IF($I{r}/$F{r}>0.5,25,IF($I{r}/$F{r}>0.25,16,IF($I{r}>0,8,0)))))+(IF(SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$I$4:$I${INV_LAST},\">90\")>0,20,IF(SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$I$4:$I${INV_LAST},\">60\")>0,15,IF(SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$B$4:$B${INV_LAST},$A{r},'{INV}'!$I$4:$I${INV_LAST},\">30\")>0,10,IF($I{r}>0,5,0)))))+MIN(16,COUNTIFS('{PROM}'!$B$4:$B${PROM_LAST},$A{r},'{PROM}'!$H$4:$H${PROM_LAST},\"منكسر*\")*8)+(IF(COUNTIFS('{DISP}'!$C$4:$C${DISP_LAST},$A{r},'{DISP}'!$I$4:$I${DISP_LAST},\"مفتوح\")+COUNTIFS('{DISP}'!$C$4:$C${DISP_LAST},$A{r},'{DISP}'!$I$4:$I${DISP_LAST},\"غير صحيح قيد الاسترداد\")>0,7,0))+(IF($K{r}=\"محجوب\",15,IF($K{r}=\"مراقبة\",7,0)))))", BLUE, MONEY, align=CENTER)
        put(ws, r, 23, f"=IF($A{r}=\"\",\"\",IF($V{r}<20,\"A\",IF($V{r}<40,\"B\",IF($V{r}<60,\"C\",IF($V{r}<80,\"D\",\"E\")))))", BLUE, font=BOLD, align=CENTER)
    add_validation(ws, "نشط,مراقبة,محجوب", f"K4:K{CUST_LAST}")
    add_validation(ws, "مفعلة,موقوفة", f"S4:S{CUST_LAST}")
    ws.conditional_formatting.add(f"H4:H{CUST_LAST}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.9"],
                   fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:W{CUST_LAST}"

    # ---------------------------------------------------------- invoices
    ws = wb.create_sheet(INV)
    setup_sheet(ws, INV, [14, 12, 30, 14, 14, 16, 16, 16, 13, 18, 16])
    title_block(ws, "فواتير العملاء وأعمار الذمم", "SAMPLE • المحصل = SUMIFS من التخصيصات • الشريحة والحالة عند تاريخ التقييم في اللوحة", 11)
    header_row(ws, 3, ["رقم الفاتورة", "كود العميل", "اسم العميل", "تاريخ الإصدار", "تاريخ الاستحقاق",
                       "مبلغ الفاتورة", "المحصل المخصص", "الرصيد المستحق", "أيام التأخير",
                       "شريحة العمر", "الحالة"])
    for r in range(4, INV_LAST + 1):
        seed = INVOICES[r - 4] if r - 4 < len(INVOICES) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$B$4:$B${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 5, seed[3] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 6, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 7, f"=IF($A{r}=\"\",\"\",SUMIFS('{ALLOC}'!$E$4:$E${ALLOC_LAST},'{ALLOC}'!$D$4:$D${ALLOC_LAST},$A{r}))", BLUE, MONEY)
        put(ws, r, 8, f"=IF($A{r}=\"\",\"\",$F{r}-$G{r})", BLUE, MONEY, BOLD)
        put(ws, r, 9, f"=IF(OR($A{r}=\"\",$H{r}<=0),\"\",MAX(0,'{DASH}'!$B$4-$E{r}))", BLUE, MONEY, align=CENTER)
        put(ws, r, 10, f"=IF($A{r}=\"\",\"\",IF($H{r}<=0,\"مسددة\",IF($I{r}=0,\"جاري (غير مستحق)\",IF($I{r}<=30,\"1-30 يوم\",IF($I{r}<=60,\"31-60 يوم\",IF($I{r}<=90,\"61-90 يوم\",\"أكثر من 90 يوم\"))))))", BLUE, align=CENTER)
        put(ws, r, 11, f"=IF($A{r}=\"\",\"\",IF($H{r}<=0,\"مسددة\",IF($I{r}>0,IF($G{r}>0,\"جزئي — متأخر\",\"متأخر\"),IF($G{r}>0,\"جزئي — جاري\",\"جاري\"))))", BLUE, align=CENTER)
    ws.conditional_formatting.add(f"I4:I{INV_LAST}",
        CellIsRule(operator="greaterThan", formula=["60"],
                   fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.conditional_formatting.add(f"H4:H{INV_LAST}",
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:K{INV_LAST}"

    # ---------------------------------------------------------- allocations
    ws = wb.create_sheet(ALLOC)
    setup_sheet(ws, ALLOC, [14, 14, 12, 14, 17, 18, 30, 16, 16, 16, 18])
    title_block(ws, "التحصيلات وتخصيصها على الفواتير", "SAMPLE • كل سطر تخصيص: إيصال واحد قد يُقسم على أكثر من فاتورة، والفاتورة قد تُسدد جزئيًا", 11)
    header_row(ws, 3, ["رقم التحصيل", "التاريخ", "كود العميل", "رقم الفاتورة",
                       "المبلغ المخصص", "وسيلة السداد", "ملاحظة", "فحص العميل",
                       "ايام بعد الاستحقاق", "مبلغ في الموعد", "ايام مرجحة بالمبلغ"])
    for r in range(4, ALLOC_LAST + 1):
        seed = ALLOCATIONS[r - 4] if r - 4 < len(ALLOCATIONS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 5, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, seed[6] if seed else None, YELLOW)
        put(ws, r, 8, f"=IF($A{r}=\"\",\"\",IF(IFERROR(INDEX('{INV}'!$B$4:$B${INV_LAST},MATCH($D{r},'{INV}'!$A$4:$A${INV_LAST},0)),\"\")=$C{r},\"✓ مطابق\",\"⚠ غير مطابق\"))", BLUE, align=CENTER)
        put(ws, r, 9, f"=IF($A{r}=\"\",\"\",$B{r}-IFERROR(INDEX('{INV}'!$E$4:$E${INV_LAST},MATCH($D{r},'{INV}'!$A$4:$A${INV_LAST},0)),$B{r}))", BLUE, MONEY, align=CENTER)
        put(ws, r, 10, f"=IF($A{r}=\"\",\"\",IF($I{r}<=0,$E{r},0))", BLUE, MONEY)
        put(ws, r, 11, f"=IF($A{r}=\"\",0,$I{r}*$E{r})", BLUE, MONEY)
    add_validation(ws, "تحويل بنكي,شيك,نقدي,محفظة إلكترونية", f"F4:F{ALLOC_LAST}")
    ws.print_area = f"A1:K{ALLOC_LAST}"

    # ---------------------------------------------------------- promises
    ws = wb.create_sheet(PROM)
    setup_sheet(ws, PROM, [12, 12, 30, 14, 16, 16, 36, 20, 16])
    title_block(ws, "وعود السداد", "SAMPLE • الحالة التلقائية: الوعد الفائت وفاء اذا غطته تحصيلات العميل من تاريخه حتى التقييم والا منكسر", 9)
    header_row(ws, 3, ["كود الوعد", "كود العميل", "اسم العميل", "تاريخ الوعد", "المبلغ", "الحالة", "ملاحظة",
                       "الحالة التلقائية", "مسؤول التحصيل"])
    for r in range(4, PROM_LAST + 1):
        seed = PROMISES[r - 4] if r - 4 < len(PROMISES) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$B$4:$B${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 5, seed[3] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[4] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, seed[5] if seed else None, YELLOW)
        put(ws, r, 8, f"=IF($A{r}=\"\",\"\",IF($F{r}=\"تم الوفاء\",\"تم الوفاء\",IF($F{r}=\"منكسر\",\"منكسر\",IF('{DASH}'!$B$4>$D{r},IF(SUMIFS('{ALLOC}'!$E$4:$E${ALLOC_LAST},'{ALLOC}'!$C$4:$C${ALLOC_LAST},$B{r},'{ALLOC}'!$B$4:$B${ALLOC_LAST},\">=\"&$D{r},'{ALLOC}'!$B$4:$B${ALLOC_LAST},\"<=\"&'{DASH}'!$B$4)+0.005>=$E{r},\"تم الوفاء (تلقائي)\",\"منكسر (تلقائي)\"),\"قيد الانتظار\"))))", BLUE, align=CENTER)
        put(ws, r, 9, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$C$4:$C${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE, align=CENTER)
    add_validation(ws, "قيد الانتظار,تم الوفاء,منكسر", f"F4:F{PROM_LAST}")
    ws.conditional_formatting.add(f"F4:F{PROM_LAST}",
        FormulaRule(formula=['$F4="منكسر"'],
                    fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:I{PROM_LAST}"

    # ---------------------------------------------------------- tasks
    ws = wb.create_sheet(TASK)
    setup_sheet(ws, TASK, [12, 12, 30, 16, 14, 12, 12, 44])
    title_block(ws, "مهام ومكالمات متابعة التحصيل", "SAMPLE • رتب يومك بالأولوية وتاريخ الاستحقاق — المهام المفتوحة تظهر في اللوحة", 8)
    header_row(ws, 3, ["كود المهمة", "كود العميل", "اسم العميل", "نوع المتابعة",
                       "تاريخ الاستحقاق", "الأولوية", "الحالة", "الإجراء التالي"])
    for r in range(4, TASK_LAST + 1):
        seed = TASKS[r - 4] if r - 4 < len(TASKS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$B$4:$B${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 5, seed[3] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 6, seed[4] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 8, seed[6] if seed else None, YELLOW)
    add_validation(ws, "مكالمة تحصيل,زيارة,بريد إلكتروني,اجتماع", f"D4:D{TASK_LAST}")
    add_validation(ws, "عالية,متوسطة,منخفضة", f"F4:F{TASK_LAST}")
    add_validation(ws, "مفتوحة,مكتملة", f"G4:G{TASK_LAST}")
    ws.conditional_formatting.add(f"F4:F{TASK_LAST}",
        FormulaRule(formula=['AND($F4="عالية",$G4="مفتوحة")'],
                    fill=PatternFill("solid", fgColor="F4CCCC"), font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:H{TASK_LAST}"


    # ---------------------------------------------------------- statement
    ws = wb.create_sheet(STMT)
    setup_sheet(ws, STMT, [34, 20, 20, 44], landscape=False, tab=ROSE)
    title_block(ws, "كشف حساب عميل", "SAMPLE • اختر العميل والفترة — الافتتاحي والحركات والختامي معادلات", 4)
    put(ws, 4, 1, "كود العميل", LIGHT_FILL, font=BOLD)
    put(ws, 4, 2, "C001", YELLOW, font=BOLD, align=CENTER)
    put(ws, 4, 3, f"=IFERROR(INDEX('{CUST}'!B4:B{CUST_LAST},MATCH(B4,'{CUST}'!A4:A{CUST_LAST},0)),\"غير معروف\")", BLUE, font=BOLD)
    put(ws, 5, 1, "الفترة من / الى", LIGHT_FILL, font=BOLD)
    put(ws, 5, 2, date(2026, 11, 1), YELLOW, DATEFMT, BOLD, CENTER)
    put(ws, 5, 3, AS_OF, YELLOW, DATEFMT, BOLD, CENTER)
    put(ws, 6, 1, "رصيد افتتاحي", LIGHT_FILL, font=BOLD)
    put(ws, 6, 2, f"=SUMIFS('{INV}'!F4:F{INV_LAST},'{INV}'!B4:B{INV_LAST},$B$4,'{INV}'!D4:D{INV_LAST},\"<\"&$B$5)-SUMIFS('{ALLOC}'!E4:E{ALLOC_LAST},'{ALLOC}'!C4:C{ALLOC_LAST},$B$4,'{ALLOC}'!B4:B{ALLOC_LAST},\"<\"&$B$5)", BLUE, MONEY, BOLD, CENTER)
    put(ws, 7, 1, "مدين الفترة (فواتير)", LIGHT_FILL, font=BOLD)
    put(ws, 7, 2, f"=SUMIFS('{INV}'!F4:F{INV_LAST},'{INV}'!B4:B{INV_LAST},$B$4,'{INV}'!D4:D{INV_LAST},\">=\"&$B$5,'{INV}'!D4:D{INV_LAST},\"<=\"&$C$5)", BLUE, MONEY, BOLD, CENTER)
    put(ws, 8, 1, "دائن الفترة (تحصيلات)", LIGHT_FILL, font=BOLD)
    put(ws, 8, 2, f"=SUMIFS('{ALLOC}'!E4:E{ALLOC_LAST},'{ALLOC}'!C4:C{ALLOC_LAST},$B$4,'{ALLOC}'!B4:B{ALLOC_LAST},\">=\"&$B$5,'{ALLOC}'!B4:B{ALLOC_LAST},\"<=\"&$C$5)", BLUE, MONEY, BOLD, CENTER)
    put(ws, 9, 1, "رصيد ختامي", ACCENT_FILL, font=WHITE_BOLD)
    put(ws, 9, 2, "=B6+B7-B8", BLUE, MONEY, BOLD, CENTER)
    put(ws, 9, 4, "يفحص صفرا في لوحة المؤشرات.", font=SMALL)
    header_row(ws, 11, ["التاريخ", "المستند", "البيان", "المبلغ بالاشارة (+ فاتورة / − تحصيل)"])
    ws.auto_filter.ref = None
    moves = sorted(
        [(i[2], i[0], f"فاتورة {i[0]} — {i[1]}", i[4]) for i in INVOICES]
        + [(a[1], a[0], f"تحصيل على {a[3]} — {a[2]}", -a[4]) for a in ALLOCATIONS])
    r = 12
    for d0, doc, label, amt in moves:
        put(ws, r, 1, d0, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 2, doc, YELLOW, align=CENTER)
        put(ws, r, 3, label, YELLOW)
        put(ws, r, 4, amt, YELLOW, MONEY)
        r += 1
    put(ws, r + 1, 1, "الحركات اعلاه كل مستندات SAMPLE مرتبة بالتاريخ؛ المجاميع والافتتاحي والختامي بالمعادلات للعميل والفترة المختارين. كشف الويب يعرض حركات العميل وحده برصيد متحرك ويطبع وحده.", font=SMALL)
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=4)
    ws.print_area = f"A1:D{r + 1}"

    # ---------------------------------------------------------- collector performance
    ws = wb.create_sheet(PERF)
    setup_sheet(ws, PERF, [18, 12, 16, 16, 14, 16, 16, 12, 14, 14, 14])
    title_block(ws, "اداء المحصلين وDSO", "SAMPLE • مجاميع كل مسؤول من شيت العملاء والوعود والمهام بمعادلات", 11)
    header_row(ws, 3, ["مسؤول التحصيل", "عملاء", "اجمالي الفواتير", "المحصل", "نسبة التحصيل",
                       "رصيد AR", "المتأخر", "DSO", "وعود وفاء", "وعود منكسرة", "مهام مفتوحة"])
    collectors = sorted({c[2] for c in CUSTOMERS})
    for r in range(4, 14):
        name = collectors[r - 4] if r - 4 < len(collectors) else None
        put(ws, r, 1, name, YELLOW, align=CENTER)
        put(ws, r, 2, f"=IF($A{r}=\"\",\"\",COUNTIF('{CUST}'!$C$4:$C${CUST_LAST},$A{r}))", BLUE, MONEY, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",SUMIF('{CUST}'!$C$4:$C${CUST_LAST},$A{r},'{CUST}'!$M$4:$M${CUST_LAST}))", BLUE, MONEY)
        put(ws, r, 4, f"=IF($A{r}=\"\",\"\",SUMIF('{CUST}'!$C$4:$C${CUST_LAST},$A{r},'{CUST}'!$N$4:$N${CUST_LAST}))", BLUE, MONEY)
        put(ws, r, 5, f"=IF(OR($A{r}=\"\",$C{r}=0),\"\",$D{r}/$C{r})", BLUE, PCT, align=CENTER)
        put(ws, r, 6, f"=IF($A{r}=\"\",\"\",SUMIF('{CUST}'!$C$4:$C${CUST_LAST},$A{r},'{CUST}'!$F$4:$F${CUST_LAST}))", BLUE, MONEY)
        put(ws, r, 7, f"=IF($A{r}=\"\",\"\",SUMIF('{CUST}'!$C$4:$C${CUST_LAST},$A{r},'{CUST}'!$I$4:$I${CUST_LAST}))", BLUE, MONEY)
        put(ws, r, 8, f"=IF(OR($A{r}=\"\",$C{r}=0),\"\",$F{r}/$C{r}*'{DASH}'!$B$5)", BLUE, '0.0', align=CENTER)
        put(ws, r, 9, f"=IF($A{r}=\"\",\"\",COUNTIFS('{PROM}'!$I$4:$I${PROM_LAST},$A{r},'{PROM}'!$H$4:$H${PROM_LAST},\"تم الوفاء*\"))", BLUE, MONEY, align=CENTER)
        put(ws, r, 10, f"=IF($A{r}=\"\",\"\",COUNTIFS('{PROM}'!$I$4:$I${PROM_LAST},$A{r},'{PROM}'!$H$4:$H${PROM_LAST},\"منكسر*\"))", BLUE, MONEY, align=CENTER)
        put(ws, r, 11, f"=IF($A{r}=\"\",\"\",SUMPRODUCT(('{TASK}'!$G$4:$G${TASK_LAST}=\"مفتوحة\")*(IFERROR(INDEX('{CUST}'!$C$4:$C${CUST_LAST},MATCH('{TASK}'!$B$4:$B${TASK_LAST},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"\")=$A{r})))", BLUE, MONEY, align=CENTER)
    ws.print_area = "A1:K13"

    # ---------------------------------------------------------- month lock / audit
    ws = wb.create_sheet(LOCK)
    setup_sheet(ws, LOCK, [18, 20, 26, 70], landscape=False, tab=ROSE)
    title_block(ws, "قفل الشهر وسجل التدقيق", "SAMPLE • توثيق هنا، والقفل المانع للتعديل في تطبيق الويب", 4)
    header_row(ws, 3, ["الشهر المقفل", "الحالة", "الحدث", "التفاصيل او سبب الفتح"])
    ws.auto_filter.ref = None
    put(ws, 4, 1, None, YELLOW, align=CENTER)
    put(ws, 4, 2, '=IF(A4="","لا شهور مقفلة في SAMPLE","مقفل")', BLUE, align=CENTER)
    put(ws, 4, 3, "مثال توثيق", YELLOW, align=CENTER)
    put(ws, 4, 4, "اكتب الشهر بصيغة yyyy-mm عند قفله في الويب، وسجل سبب اي فتح هنا وفي سجل تدقيق الويب.", YELLOW)
    for r in range(5, 15):
        for c in range(1, 5):
            put(ws, r, c, None, YELLOW, align=CENTER if c < 4 else RIGHT)
    put(ws, 16, 1, "عدد الشهور الموثقة", LIGHT_FILL, font=BOLD)
    put(ws, 16, 2, "=COUNTA(A4:A14)", BLUE, MONEY, BOLD, CENTER)
    ws.print_area = "A1:D16"


    # ---------------------------------------------------------- reminder ladder
    ws = wb.create_sheet(CAD)
    setup_sheet(ws, CAD, [14, 12, 28, 16, 14, 16, 13, 22, 38, 16, 42])
    title_block(ws, "سلم التذكير والتصعيد", "SAMPLE • مرحلة محسوبة من الاستحقاق — لا ارسال تلقائي، والايقاف المؤقت له سبب ظاهر", 11)
    header_row(ws, 3, ["الفاتورة", "كود العميل", "اسم العميل", "المسؤول", "الاستحقاق", "الرصيد",
                       "ايام التأخير", "المرحلة", "الاجراء المقترح", "الحالة", "سبب الايقاف المؤقت"])
    for r in range(4, 46):
        ir = r  # same row in invoices sheet
        put(ws, r, 1, f"=IF('{INV}'!A{ir}=\"\",\"\",'{INV}'!A{ir})", BLUE, align=CENTER)
        put(ws, r, 2, f"=IF($A{r}=\"\",\"\",'{INV}'!B{ir})", BLUE, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",'{INV}'!C{ir})", BLUE)
        put(ws, r, 4, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$C$4:$C${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE, align=CENTER)
        put(ws, r, 5, f"=IF($A{r}=\"\",\"\",'{INV}'!E{ir})", BLUE, DATEFMT, align=CENTER)
        put(ws, r, 6, f"=IF($A{r}=\"\",\"\",'{INV}'!H{ir})", BLUE, MONEY)
        put(ws, r, 7, f"=IF($A{r}=\"\",\"\",MAX(0,'{DASH}'!$B$4-$E{r}))", BLUE, MONEY, align=CENTER)
        put(ws, r, 8, f"=IF(OR($A{r}=\"\",$F{r}<=0),\"\",IF($E{r}-'{DASH}'!$B$4>3,\"لا اجراء بعد\",IF($E{r}-'{DASH}'!$B$4>=1,\"تذكير قبل الاستحقاق\",IF($E{r}='{DASH}'!$B$4,\"يوم الاستحقاق\",IF($G{r}<=7,\"تذكير اول\",IF($G{r}<=14,\"متابعة\",IF($G{r}<=29,\"مكالمة وكشف حساب\",IF($G{r}<=59,\"اشعار رسمي\",\"تصعيد ومراجعة حجز\"))))))))", BLUE, align=CENTER)
        put(ws, r, 9, f"=IF($H{r}=\"\",\"\",IF($H{r}=\"تذكير قبل الاستحقاق\",\"تاكيد الاستحقاق ووسيلة السداد\",IF($H{r}=\"يوم الاستحقاق\",\"تاكيد السداد اليوم\",IF($H{r}=\"تذكير اول\",\"تذكير ودي مع رقم الفاتورة والمبلغ\",IF($H{r}=\"متابعة\",\"اتصال وطلب موعد سداد واضح\",IF($H{r}=\"مكالمة وكشف حساب\",\"مكالمة وارسال كشف حساب وطلب وعد مكتوب\",IF($H{r}=\"اشعار رسمي\",\"اشعار رسمي ومراجعة حد الائتمان\",IF($H{r}=\"تصعيد ومراجعة حجز\",\"تصعيد للمسؤول ومراجعة الحجز قبل بيع جديد\",\"انتظر قرب الاستحقاق\"))))))))", BLUE)
        put(ws, r, 11, f"=IF($H{r}=\"\",\"\",TRIM(IF(IFERROR(INDEX('{CUST}'!$S$4:$S${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"\")=\"موقوفة\",\"التذكير موقوف لهذا العميل \",\"\")&IF(COUNTIFS('{DISP}'!$B$4:$B${DISP_LAST},$A{r},'{DISP}'!$I$4:$I${DISP_LAST},\"مفتوح\")+COUNTIFS('{DISP}'!$B$4:$B${DISP_LAST},$A{r},'{DISP}'!$I$4:$I${DISP_LAST},\"غير صحيح قيد الاسترداد\")>0,\"نزاع مفتوح على الفاتورة \",\"\")&IF(COUNTIFS('{PROM}'!$B$4:$B${PROM_LAST},$B{r},'{PROM}'!$H$4:$H${PROM_LAST},\"قيد الانتظار\",'{PROM}'!$D$4:$D${PROM_LAST},\">=\"&'{DASH}'!$B$4,'{PROM}'!$D$4:$D${PROM_LAST},\"<=\"&'{DASH}'!$B$4+7)>0,\"وعد قادم خلال 7 ايام \",\"\")&IF(AND($G{r}<30,COUNTIFS('{CONT}'!$B$4:$B${CONT_LAST},$B{r},'{CONT}'!$D$4:$D${CONT_LAST},$A{r},'{CONT}'!$E$4:$E${CONT_LAST},\">=\"&'{DASH}'!$B$4-6,'{CONT}'!$E$4:$E${CONT_LAST},\"<=\"&'{DASH}'!$B$4)+COUNTIFS('{CONT}'!$B$4:$B${CONT_LAST},$B{r},'{CONT}'!$D$4:$D${CONT_LAST},\"\",'{CONT}'!$E$4:$E${CONT_LAST},\">=\"&'{DASH}'!$B$4-6,'{CONT}'!$E$4:$E${CONT_LAST},\"<=\"&'{DASH}'!$B$4)>0),\"تواصل حديث\",\"\")))", BLUE)
        put(ws, r, 10, f"=IF($H{r}=\"\",\"\",IF($H{r}=\"لا اجراء بعد\",\"لا اجراء بعد\",IF($K{r}=\"\",\"نشط\",\"موقوف مؤقتا\")))", BLUE, align=CENTER)
    ws.print_area = "A1:K45"

    # ---------------------------------------------------------- disputes
    ws = wb.create_sheet(DISP)
    setup_sheet(ws, DISP, [12, 14, 12, 28, 16, 18, 16, 14, 24, 30, 13, 18, 34])
    title_block(ws, "نزاعات وخصومات العميل", "SAMPLE • متابعة فقط ولا يغير الرصيد حتى اعتماد تسوية او اشعار في النظام المحاسبي", 13)
    header_row(ws, 3, ["كود النزاع", "الفاتورة", "كود العميل", "اسم العميل", "المبلغ", "كود السبب",
                       "المالك", "تاريخ الفتح", "الحالة", "مرجع الدليل", "العمر باليوم",
                       "موعد القرار وحالته", "ملاحظة"])
    # deadline date kept in hidden-ish col N for formulas
    ws.column_dimensions["N"].width = 14
    put(ws, 3, 14, "موعد القرار", HEAD_FILL, font=WHITE_BOLD, align=CENTER)
    for r in range(4, DISP_LAST + 1):
        seed = DISPUTES[r - 4] if r - 4 < len(DISPUTES) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 4, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$B$4:$B${CUST_LAST},MATCH($C{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE)
        put(ws, r, 5, seed[3] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[4] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 8, seed[6] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 9, seed[8] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 10, seed[9] if seed else None, YELLOW)
        put(ws, r, 11, f"=IF($A{r}=\"\",\"\",MAX(0,'{DASH}'!$B$4-$H{r}))", BLUE, MONEY, align=CENTER)
        put(ws, r, 14, seed[7] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 12, f"=IF($A{r}=\"\",\"\",TEXT($N{r},\"yyyy-mm-dd\")&\" — \"&IF(AND($I{r}<>\"مفتوح\",$I{r}<>\"غير صحيح قيد الاسترداد\"),\"منتهي\",IF($N{r}<'{DASH}'!$B$4,\"فات موعد القرار\",IF($N{r}-'{DASH}'!$B$4<=7,\"القرار قريب\",\"في الموعد\"))))", BLUE, align=CENTER)
        put(ws, r, 13, seed[10] if seed else None, YELLOW)
    add_validation(ws, "فرق سعر,نقص كمية,تلف,خصم ترويجي,خصم سداد مبكر,رسوم نقل,مستند ناقص,اخرى موثقة", f"F4:F{DISP_LAST}")
    add_validation(ws, "مفتوح,صحيح لصالح العميل,غير صحيح قيد الاسترداد,تم الاسترداد,مشطوب,مغلق", f"I4:I{DISP_LAST}")
    sr = DISP_LAST + 2
    put(ws, sr, 1, "مؤشرات النزاعات", ACCENT_FILL, font=WHITE_BOLD)
    stats = [
        ("مفتوح عدد", f"=COUNTIF(I4:I{DISP_LAST},\"مفتوح\")+COUNTIF(I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\")", MONEY),
        ("مفتوح مبلغ", f"=SUMIF(I4:I{DISP_LAST},\"مفتوح\",E4:E{DISP_LAST})+SUMIF(I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\",E4:E{DISP_LAST})", MONEY),
        ("تم الاسترداد", f"=SUMIF(I4:I{DISP_LAST},\"تم الاسترداد\",E4:E{DISP_LAST})", MONEY),
        ("مشطوب", f"=SUMIF(I4:I{DISP_LAST},\"مشطوب\",E4:E{DISP_LAST})", MONEY),
        ("نسبة الاسترداد", f"=IF((SUMIF(I4:I{DISP_LAST},\"تم الاسترداد\",E4:E{DISP_LAST})+SUMIF(I4:I{DISP_LAST},\"مشطوب\",E4:E{DISP_LAST})+SUMIF(I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\",E4:E{DISP_LAST}))=0,0,SUMIF(I4:I{DISP_LAST},\"تم الاسترداد\",E4:E{DISP_LAST})/(SUMIF(I4:I{DISP_LAST},\"تم الاسترداد\",E4:E{DISP_LAST})+SUMIF(I4:I{DISP_LAST},\"مشطوب\",E4:E{DISP_LAST})+SUMIF(I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\",E4:E{DISP_LAST})))", PCT),
    ]
    for i, (label, formula, fmt) in enumerate(stats):
        put(ws, sr + 1 + i, 1, label, LIGHT_FILL, font=BOLD)
        put(ws, sr + 1 + i, 2, formula, BLUE, fmt, BOLD, CENTER)
    ws.print_area = f"A1:N{sr + len(stats)}"

    # ---------------------------------------------------------- contacts
    ws = wb.create_sheet(CONT)
    setup_sheet(ws, CONT, [13, 12, 28, 14, 14, 16, 42, 16, 16])
    title_block(ws, "سجل التواصل", "SAMPLE • نتيجة كل تواصل وموعد المتابعة التالية", 9)
    header_row(ws, 3, ["كود التواصل", "كود العميل", "اسم العميل", "الفاتورة", "التاريخ",
                       "الوسيلة", "النتيجة", "المتابعة التالية", "المسؤول"])
    for r in range(4, CONT_LAST + 1):
        seed = CONTACTS[r - 4] if r - 4 < len(CONTACTS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, f"=IF($A{r}=\"\",\"\",IFERROR(INDEX('{CUST}'!$B$4:$B${CUST_LAST},MATCH($B{r},'{CUST}'!$A$4:$A${CUST_LAST},0)),\"غير معروف\"))", BLUE)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 5, seed[3] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 6, seed[4] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, seed[5] if seed else None, YELLOW)
        put(ws, r, 8, seed[6] if seed else None, YELLOW, DATEFMT, align=CENTER)
        put(ws, r, 9, seed[7] if seed else None, YELLOW, align=CENTER)
    add_validation(ws, "مكالمة,بريد الكتروني,زيارة,اجتماع,رسالة", f"F4:F{CONT_LAST}")
    ws.print_area = f"A1:I{CONT_LAST}"

    # ---------------------------------------------------------- credit check + risk
    ws = wb.create_sheet(CREDIT)
    setup_sheet(ws, CREDIT, [30, 20, 20, 54], landscape=False, tab=ROSE)
    title_block(ws, "فحص الائتمان والمخاطر", "SAMPLE • اقتراح فقط ولا يغير حالة العميل ولا حده تلقائيا", 4)
    put(ws, 4, 1, "كود العميل", LIGHT_FILL, font=BOLD)
    put(ws, 4, 2, "C002", YELLOW, font=BOLD, align=CENTER)
    put(ws, 4, 3, f"=IFERROR(INDEX('{CUST}'!B4:B{CUST_LAST},MATCH(B4,'{CUST}'!A4:A{CUST_LAST},0)),\"غير معروف\")", BLUE, font=BOLD)
    put(ws, 5, 1, "قيمة البيع المقترح", LIGHT_FILL, font=BOLD)
    put(ws, 5, 2, 20000, YELLOW, MONEY, BOLD, CENTER)
    checks_cc = [
        ("رصيد AR", f"=IFERROR(INDEX('{CUST}'!F4:F{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),0)", MONEY),
        ("تعرض قادم", f"=IFERROR(INDEX('{CUST}'!R4:R{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),0)", MONEY),
        ("التعرض الحالي", "=B6+B7", MONEY),
        ("التعرض بعد البيع", "=B8+$B$5", MONEY),
        ("حد الائتمان", f"=IFERROR(INDEX('{CUST}'!E4:E{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),0)", MONEY),
        ("المتاح بعد البيع", "=B10-B9", MONEY),
        ("الاستخدام بعد البيع", "=IF(B10=0,0,B9/B10)", PCT),
        ("درجة المخاطر", f"=IFERROR(INDEX('{CUST}'!W4:W{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),\"\")&\" \"&IFERROR(INDEX('{CUST}'!V4:V{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),\"\")", None),
    ]
    for i, (label, formula, fmt) in enumerate(checks_cc):
        put(ws, 6 + i, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, 6 + i, 2, formula, BLUE, fmt, BOLD, CENTER)
    put(ws, 14, 1, "القرار المقترح", ACCENT_FILL, font=WHITE_BOLD)
    put(ws, 14, 2, f"=IF(IFERROR(INDEX('{CUST}'!K4:K{CUST_LAST},MATCH($B$4,'{CUST}'!A4:A{CUST_LAST},0)),\"\")=\"محجوب\",\"ايقاف مقترح\",IF(AND(B10>0,B9>B10),\"ايقاف مقترح\",IF(OR(B10=0,B12>0.9,COUNTIFS('{PROM}'!B4:B{PROM_LAST},$B$4,'{PROM}'!H4:H{PROM_LAST},\"منكسر*\")>0,COUNTIFS('{DISP}'!C4:C{DISP_LAST},$B$4,'{DISP}'!I4:I{DISP_LAST},\"مفتوح\")+COUNTIFS('{DISP}'!C4:C{DISP_LAST},$B$4,'{DISP}'!I4:I{DISP_LAST},\"غير صحيح قيد الاسترداد\")>0,SUMIFS('{INV}'!H4:H{INV_LAST},'{INV}'!B4:B{INV_LAST},$B$4,'{INV}'!I4:I{INV_LAST},\">\"&'{DASH}'!B6)>0),\"مراجعة\",\"سماح ضمن الحد\")))", BLUE, font=BOLD, align=CENTER)
    put(ws, 14, 4, "غير الكود والقيمة في B4 وB5. الاسباب التفصيلية في تطبيق الويب وجدول المخاطر اسفل.", font=SMALL)
    header_row(ws, 16, ["العميل", "التعرض", "المتاح", "المخاطر وسلوك السداد"])
    ws.auto_filter.ref = None
    for r in range(17, 17 + 20):
        cr = r - 13  # customer sheet row
        put(ws, r, 1, f"=IF('{CUST}'!A{cr}=\"\",\"\",'{CUST}'!B{cr}&\" (\"&'{CUST}'!A{cr}&\")\")", BLUE)
        put(ws, r, 2, f"=IF('{CUST}'!A{cr}=\"\",\"\",'{CUST}'!T{cr})", BLUE, MONEY)
        put(ws, r, 3, f"=IF('{CUST}'!A{cr}=\"\",\"\",'{CUST}'!U{cr})", BLUE, MONEY)
        put(ws, r, 4, f"=IF('{CUST}'!A{cr}=\"\",\"\",\"درجة \"&'{CUST}'!W{cr}&\" \"&'{CUST}'!V{cr}&\" — متوسط سداد بعد الاستحقاق \"&TEXT(IF(SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$E$4:$E${ALLOC_LAST})=0,0,SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$K$4:$K${ALLOC_LAST})/SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$E$4:$E${ALLOC_LAST})),\"0.0\")&\" يوم — في الموعد \"&TEXT(IF(SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$E$4:$E${ALLOC_LAST})=0,0,SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$J$4:$J${ALLOC_LAST})/SUMIF('{ALLOC}'!$C$4:$C${ALLOC_LAST},'{CUST}'!A{cr},'{ALLOC}'!$E$4:$E${ALLOC_LAST})),\"0.0%\"))", BLUE)
    ws.print_area = "A1:D36"

    # ---------------------------------------------------------- forecast
    ws = wb.create_sheet(FORECAST)
    setup_sheet(ws, FORECAST, [16, 16, 16, 18, 20, 20, 18, 52], landscape=False, tab=ROSE)
    title_block(ws, "توقع التحصيل 4 اسابيع", "SAMPLE • وعود قادمة زائد مستحق غير موعود من غير ازدواج", 8)
    header_row(ws, 3, ["الاسبوع", "من", "الى", "وعود قادمة", "مستحق يستحق", "المتوقع",
                       "تسوية منع الازدواج", "ملاحظة"])
    ws.auto_filter.ref = None
    adjustments = [15000, 10000, 0, 0]
    for w in range(4):
        r = 4 + w
        put(ws, r, 1, f"الاسبوع {w + 1}", LIGHT_FILL, font=BOLD, align=CENTER)
        put(ws, r, 2, f"='{DASH}'!$B$4+{w * 7}", BLUE, DATEFMT, align=CENTER)
        put(ws, r, 3, f"='{DASH}'!$B$4+{w * 7 + 6}", BLUE, DATEFMT, align=CENTER)
        put(ws, r, 4, f"=SUMIFS('{PROM}'!$E$4:$E${PROM_LAST},'{PROM}'!$H$4:$H${PROM_LAST},\"قيد الانتظار\",'{PROM}'!$D$4:$D${PROM_LAST},\">=\"&$B{r},'{PROM}'!$D$4:$D${PROM_LAST},\"<=\"&$C{r})", BLUE, MONEY)
        put(ws, r, 5, f"=SUMIFS('{INV}'!$H$4:$H${INV_LAST},'{INV}'!$E$4:$E${INV_LAST},\">=\"&$B{r},'{INV}'!$E$4:$E${INV_LAST},\"<=\"&$C{r})", BLUE, MONEY)
        put(ws, r, 7, adjustments[w], YELLOW, MONEY)
        put(ws, r, 6, f"=$D{r}+$E{r}-$G{r}", BLUE, MONEY, BOLD)
        put(ws, r, 8, "التسوية هي الجزء الموعود من فواتير تستحق في نفس الاسبوع حتى لا يحسب مرتين. تطبيق الويب يحسبها تلقائيا لكل عميل.", font=SMALL)
    put(ws, 8, 1, "الاجمالي المتوقع", ACCENT_FILL, font=WHITE_BOLD)
    for col in (4, 5, 6, 7):
        letter = get_column_letter(col)
        put(ws, 8, col, f"=SUM({letter}4:{letter}7)", BLUE, MONEY, BOLD, CENTER)
    put(ws, 10, 1, "متأخر بلا وعد كاف", LIGHT_FILL, font=BOLD)
    put(ws, 10, 6, f"='{DASH}'!B11-MIN('{DASH}'!B11,SUMIFS('{PROM}'!$E$4:$E${PROM_LAST},'{PROM}'!$H$4:$H${PROM_LAST},\"قيد الانتظار\"))", BLUE, MONEY, BOLD, CENTER)
    put(ws, 10, 8, "يحتاج متابعة وقرارا، فلا يدخل في المتوقع الا بقدر الوعود القادمة.", font=SMALL)
    ws.print_area = "A1:H10"

    # ---------------------------------------------------------- guide (last)
    ws = wb.create_sheet(GUIDE)
    setup_sheet(ws, GUIDE, [34, 86], landscape=False, tab=ROSE)
    title_block(ws, "دليل الاستخدام والفحوص", "SAMPLE — بيانات تجريبية خيالية للعرض والتعلم فقط", 2)
    rows = [
        ("الهدف", "متابعة ذمم العملاء (AR): أعمار الفواتير، وعود السداد، مهام التحصيل، الحدود الائتمانية والحجز، وتخصيص التحصيلات على الفواتير حتى لو جزئيًا."),
        ("الألوان", "الأصفر إدخال يدوي، والأزرق معادلات — لا تكتب فوق الأزرق. الصفوف الاحتياطية مجهزة بمعادلات محروسة حتى آخر صف في كل شيت."),
        ("تاريخ التقييم", f"في «{DASH}» الخلية B4. غيره فيتحدث عمر كل فاتورة وشريحتها وحالتها وكل مؤشرات اللوحة."),
        ("إضافة عميل", f"سطر جديد في «{CUST}»: الكود والاسم والمسؤول والشروط والحد والحالة. الرصيد والاستخدام والمتاح يظهران تلقائيًا."),
        ("إضافة فاتورة", f"سطر جديد في «{INV}»: الرقم وكود العميل والتاريخان والمبلغ. الاسم والمحصل والرصيد والشريحة معادلات."),
        ("تحصيل وتخصيص", f"سطر لكل تخصيص في «{ALLOC}». إيصال واحد على فاتورتين = سطران بنفس رقم التحصيل. السداد الجزئي طبيعي: الرصيد ينقص ولا تُقفل الفاتورة إلا عند الصفر."),
        ("وعود ومهام", f"«{PROM}» لتسجيل وعد العميل وحالته، و«{TASK}» لمكالمات وزيارات المتابعة. حدث الحالة ولا تحذف السطر، حتى تبقى نسبة الوفاء صادقة."),
        ("الحجز الائتماني", "حالة «محجوب» في شيت العملاء تعني إيقاف الشحن/البيع الآجل حتى قرار مسؤول. «مراقبة» تعني متابعة أقرب دون حجز."),
        ("DSO", "متوسط أيام التحصيل = AR ÷ إجمالي الفواتير × أيام فترة المبيعات (B5 في اللوحة). عدل أيام الفترة لتناسب نافذة مبيعاتك الفعلية."),
        ("الفحوص الصفرية", "أسفل اللوحة تسعة فحوص يجب أن تبقى صفرًا، منها شرائح العمر−AR، والتعرض−AR−التعرض القادم، واسابيع التوقع−اجمالي التوقع."),
        ("رصيد سالب؟", "يعني تخصيصًا أكبر من مبلغ الفاتورة — راجع سطور التخصيص لتلك الفاتورة؛ الخلية تتلون بالأحمر."),
        ("الطباعة", "كل شيت مضبوط A4 مع عناوين مكررة وملاءمة للعرض. راجع معاينة الطباعة قبل الإرسال."),
        ("كشف حساب عميل", f"شيت «{STMT}»: اختر كود العميل والفترة فيظهر الافتتاحي وحركات الفترة والرصيد المتحرك والختامي بمعادلات، مع فحص صفري في اللوحة."),
        ("اداء المحصلين وDSO", f"شيت «{PERF}» يجمع الفواتير والمحصل وAR والمتأخر وDSO ونسبة التحصيل لكل مسؤول، وDSO بالعميل في شيت العملاء."),
        ("اقتراح الحجز", "عمود في شيت العملاء ينبه فقط عند استخدام فوق 100% او تاخير فوق حد اللوحة B6، ولا يغير حالة العميل تلقائيا."),
        ("الوعد التلقائي", "الوعد قيد الانتظار الفائت يصبح وفاء تلقائيا اذا غطته تحصيلات العميل من تاريخ الوعد حتى تاريخ التقييم، والا منكسرا تلقائيا. في الويب يولد زر مهام متابعة للمنكسر."),
        ("قفل الشهر", f"شيت «{LOCK}» يوثق الشهور المقفلة وسجل التدقيق. القفل الفعلي المانع للتعديل في تطبيق الويب، وفتحه يحتاج سببا موثقا."),
        ("الاستيراد والنسخ", "في الويب: استيراد Excel وCSV موحد بمعاينة واخطاء مرقمة، وتصدير Excel منسق محلي، ونسخة JSON متحقق منها، ومسح بتاكيد مزدوج."),
        ("الرئيسية", "اول شيت ويربط كل الشيتات، وكل شيت فيه رابط رجوع للرئيسية. الدليل اخر شيت."),
        ("سلم التذكير", f"شيت «{CAD}» يحسب مرحلة كل فاتورة مفتوحة من الاستحقاق ويوقف الصف مؤقتا عند نزاع مفتوح او وعد قادم خلال 7 ايام او تواصل حديث او ايقاف تذكير العميل. لا ارسال تلقائي."),
        ("النزاعات والخصومات", f"شيت «{DISP}» بكود سبب ومالك وموعد قرار ودليل وحالة ومؤشرات استرداد وشطب. لا يغير رصيد العميل حتى اعتماد تسوية او اشعار."),
        ("سجل التواصل", f"شيت «{CONT}» يوثق النتيجة والمتابعة التالية، والتواصل الحديث يوقف التذكير مؤقتا."),
        ("فحص الائتمان والمخاطر", f"شيت «{CREDIT}»: غير كود العميل وقيمة البيع المقترح فيظهر التعرض بعد البيع والمتاح والقرار المقترح. التعرض القادم والمجموعة والتذكير في شيت العملاء، والدرجة اقتراح فقط."),
        ("توقع التحصيل", f"شيت «{FORECAST}» لاربعة اسابيع: وعود قادمة زائد مستحق غير موعود، وتسوية منع الازدواج صفراء تراجع عند تغيير البيانات. الويب يحسب التسوية تلقائيا."),
        ("حدود النموذج", "نموذج متابعة تحصيل وائتمان للعرض والتعلم، وليس نظامًا محاسبيًا متكاملًا ولا بديلًا عن مراجعة محاسب مختص لبيانات حقيقية."),
    ]
    r = 4
    for label, text in rows:
        put(ws, r, 1, label, LIGHT_FILL, font=BOLD)
        c = put(ws, r, 2, text)
        c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 42
        r += 1
    ws.print_area = f"A1:B{r-1}"

    # back-to-home link on every sheet except Home itself
    for sheet in wb.worksheets:
        if sheet.title == HOME:
            continue
        col = sheet.max_column + 2
        c = sheet.cell(row=1, column=col, value="الرئيسية")
        c.hyperlink = f"#'{HOME}'!A1"
        c.font = Font(name="Calibri", bold=True, color="1D5FAE", underline="single")
        sheet.column_dimensions[get_column_letter(col)].width = 14
    wb.active = wb[HOME]
    wb.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build())
