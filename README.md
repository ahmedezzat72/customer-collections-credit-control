# تحصيل العملاء والتحكم الائتماني — Customer Collections & Credit Control

![Preview](preview.svg)

> **Description:** Arabic RTL customer collections & credit-control suite (web + Excel): AR aging as-of any date, promises to pay, collection calls/tasks, credit limits, holds and utilization, partial receipt allocation to invoices, DSO/collection KPIs, CSV import/export, and live zero-difference checks — fictional SAMPLE data only.
>
> **Topics:** `accounts-receivable` `collections` `credit-control` `ar-aging` `dso` `arabic` `rtl` `excel` `openpyxl` `accounting` `cash-collection` `credit-limit`
>
> **Homepage:** https://ahmedezzat72.github.io/customer-collections-credit-control/

عرض صمّمه محاسب بمساعدة الذكاء الاصطناعي (accountant-designed, AI-assisted demo).
كل الأسماء والأرقام **SAMPLE خيالية** للعرض والتعلم — ليست بيانات شركة حقيقية،
وليس هذا نظامًا محاسبيًا متكاملًا ولا بديلًا عن مراجعة محاسب مختص لبيانات حقيقية.
هذا المشروع عن **ذمم العملاء والتحصيل**، وهو مختلف عن متابعة مستحقات الموردين.

## ماذا يفعل؟

- **عملاء وحدود ائتمانية:** حد لكل عميل، شروط ائتمان، مسؤول تحصيل، حالة
  (نشط / مراقبة / محجوب)، رصيد AR، المتاح من الحد، ونسبة الاستخدام مع تنبيه عند 90%+.
- **فواتير وأعمار ذمم (Aging):** شرائح جاري / 1-30 / 31-60 / 61-90 / أكثر من 90 يوم
  محسوبة عند **تاريخ تقييم (As-of)** تختاره، مع أيام التأخير وحالة كل فاتورة.
- **تحصيلات وتخصيص:** كل سطر تخصيص إيصال على فاتورة؛ السداد الجزئي طبيعي،
  وإيصال واحد قد يُقسم على أكثر من فاتورة، والتخصيص لا يتجاوز رصيد الفاتورة.
- **وعود سداد:** قيد الانتظار / تم الوفاء / منكسر، مع مبلغ الوعود القادمة ونسبة الوفاء.
- **مهام متابعة:** مكالمات وزيارات ورسائل واجتماعات بأولوية وتاريخ استحقاق وإجراء تالٍ.
- **مؤشرات:** AR، المتأخر ونسبته، نسبة التحصيل، **DSO**، فواتير مفتوحة/متأخرة،
  متوسط استخدام الحد، عدد المحجوبين — مع رسم أعمار ورسم نسبة تحصيل.
- **فحوص صفرية حية:** فواتير − تحصيلات − أرصدة الفواتير = صفر، شرائح العمر − AR = صفر،
  AR العملاء − AR الفواتير = صفر، ولا تخصيص بعميل غير مطابق ولا رصيد سالب.
- **أدوات:** فلاتر (بحث/عميل/شريحة/مسؤول)، إضافة وتعديل وحذف لكل سجل،
  استيراد وتصدير CSV، طباعة A4، حفظ تلقائي في المتصفح (localStorage)
  مع استعادة SAMPLE أو مسح كامل.

## أرقام SAMPLE عند تاريخ التقييم 2026-12-26

| المؤشر | القيمة |
|---|---:|
| إجمالي الفواتير (24 فاتورة، 8 عملاء) | 958,100 ج.م |
| التحصيلات المخصصة (15 تخصيصًا) | 342,900 ج.م |
| رصيد العملاء AR | **615,200 ج.م** |
| المتأخر عن الاستحقاق (13 فاتورة) | 278,700 ج.م (45.3% من AR) |
| الجاري غير المستحق | 336,500 ج.م |
| نسبة التحصيل | 35.8% |
| DSO (فترة مبيعات 138 يومًا) | 88.6 يوم |
| شرائح العمر | جاري 336,500 · 1-30: ‏89,000 · 31-60: ‏136,500 · 61-90: ‏39,000 · +90: ‏14,200 |
| وعود قادمة / نسبة الوفاء | 69,000 ج.م (4 وعود) / 75.0% |
| مهام مفتوحة / عملاء محجوبون | 7 / 1 |
| متوسط استخدام الحد | 77.0% (الأعلى: مجموعة الصحراء اللوجستية 92.9% — محجوب) |

DSO = رصيد العملاء ÷ إجمالي الفواتير × أيام فترة المبيعات.
في الويب تُحسب الفترة من أول فاتورة حتى تاريخ التقييم؛ في Excel هي خلية إدخال (B5 في اللوحة).

## الاستخدام

**الويب:** افتح `index.html` في أي متصفح — ملف واحد، بلا أي مكتبات خارجية.
غيّر تاريخ التقييم فتتحدث الأعمار والحالات والمؤشرات فورًا.

**Excel:** افتح `customer-collections-credit-control.xlsx` — 7 شيتات عربية RTL:

1. **لوحة المؤشرات** — تاريخ التقييم، KPIs، شرائح العمر، الفحوص الصفرية.
2. **العملاء** — الحدود والحالة إدخالًا، والرصيد/المتاح/الاستخدام/المتأخر معادلات.
3. **الفواتير والأعمار** — المحصل بـ `SUMIFS` من التخصيصات، والشريحة والحالة تلقائيًا.
4. **التحصيلات والتخصيص** — سطر لكل تخصيص، مع فحص مطابقة عميل الفاتورة.
5. **وعود السداد** — الحالة تحدّث نسبة الوفاء في اللوحة.
6. **مهام المتابعة** — مكالمات وزيارات بأولوية وحالة.
7. **دليل الاستخدام والفحوص** — شرح خطوة بخطوة.

الأصفر إدخال، والأزرق معادلات (`SUMIFS` / `COUNTIFS` / `INDEX`+`MATCH`)،
وصفوف احتياطية مجهزة بمعادلات محروسة، وطباعة A4 مضبوطة لكل شيت.
لإعادة بناء الملف: `python3 build_workbook.py` (يتطلب `openpyxl`).

**CSV:** `sample-data.csv` بنفس صيغة تصدير الويب:
`invoice_id,customer_id,customer_name,issue_date,due_date,amount,paid,balance,bucket,status`
— والاستيراد يقبل نفس الأعمدة (المطلوب: أول خمسة + `amount`، و`paid` اختياري
فيُنشئ تخصيصًا مستوردًا بقيمته).

## التوافق

واجهة عربية RTL متجاوبة من 320px حتى الشاشات الكبيرة (320/390/768/820/1024/1280/1440)،
`viewport-fit=cover` مع هوامش أمان (safe-area)، أزرار لمس ≥44px، خط إدخال 16px،
جداول تُمرَّر أفقيًا داخل حاويتها فقط بلا تجاوز لعرض الصفحة، ورسوم مرنة وطباعة A4.

## الاختبارات

```bash
python3 tests/run_tests.py
```

تتحقق من تطابق أرقام الويب وExcel وCSV والمعاينة، والمعادلات والفحوص الصفرية،
واتجاه RTL وإعدادات الطباعة، ومتطلبات التجاوب، وصحة كود JavaScript.

## English summary

An Arabic RTL, single-file web demo plus a 7-sheet Excel workbook for
**customer** accounts-receivable collections and credit control: aging buckets
as of a chosen date, promises to pay with a kept-rate, collection call/task
follow-up, per-customer credit limits with holds and utilization alerts,
receipt allocation to invoices including partial payments, DSO and collection
KPIs with charts, filters, full CRUD, CSV import/export, print-ready A4,
localStorage persistence with reset/clear, and live zero-difference checks
(invoiced − receipts = AR; aging and customer totals reconcile to AR).
All data is fictional SAMPLE data. Responsive from 320px to desktop, no CDN.

## المؤلف

أحمد عزت أحمد — محاسب، القاهرة وعن بُعد (Cairo & Remote)
· [Portfolio](https://ahmedezzat72.github.io/) · [GitHub](https://github.com/ahmedezzat72)
