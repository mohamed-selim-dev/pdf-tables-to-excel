# PDF Tables to Excel | تحويل جداول PDF إلى Excel

<div dir="rtl">

## بالعربي

**عندك تقارير أو فواتير أو كشوف أسعار في ملفات PDF، ومحتاجها في Excel؟**
السكريبت ده بيقرا كل ملفات الـ PDF مرة واحدة، ويطلّع الجداول اللي فيها، ويحطها في ملف Excel واحد منظم وجاهز للحسابات.

### بيعمل إيه بالظبط
- بيقرا **أي عدد من ملفات PDF** مرة واحدة من فولدر `input`.
- بيجمع الجدول لو كان مقسوم على **أكتر من صفحة** في جدول واحد، ويشيل رأس الجدول المتكرر في أول كل صفحة.
- بيحوّل الأرقام زي `1,250.00` لـ **أرقام حقيقية**، فتقدر تعمل `SUM` والفلاتر على طول.
- بيحافظ على الأكواد اللي بتبدأ بصفر زي `00412` من غير ما الأصفار تضيع.
- بيعمل **صفحة لكل ملف PDF** + صفحة **Summary** فيها عدد الصفحات والصفوف وحالة كل ملف.
- تنسيق جاهز: رأس ملون، صف أول ثابت، فلتر، وعرض أعمدة مظبوط.
- لو ملف فيه مشكلة، البرنامج **بيكمّل على الباقي** ويكتب المشكلة في الملخص.

### التجربة
في المثال المرفق: تقرير مبيعات **3 صفحات (75 فاتورة)** + قائمة أسعار مورد، اتحولوا لملف Excel واحد في ثانية.
البيانات في الأمثلة وهمية.

</div>

## English

**Turn tables inside PDF files into one clean, ready-to-use Excel workbook.**

### Features
- Batch: converts **every PDF** in the `input` folder in one run.
- Joins tables that span **multiple pages** and removes repeated headers.
- Converts text like `1,250.00` into **real numbers** (SUM and filters work right away).
- Keeps codes with leading zeros (`00412`) as text.
- One sheet per PDF + a **Summary** sheet (pages, rows, columns, status).
- Styled output: coloured header, frozen first row, auto-filter, fitted column widths.
- One bad file doesn't stop the run; the problem is logged in the Summary.

### Demo
A 3-page sales report (75 invoices) and a supplier price list are converted into one Excel file (`output/pdf_tables.xlsx`). All demo data is fake.

## How to run | طريقة التشغيل

```bash
pip install -r requirements.txt
python make_sample_pdfs.py   # creates demo PDFs in input/ (optional)
python pdf_to_excel.py       # converts every PDF in input/
```

On Windows you can also double-click `run_demo.bat`.
To use your own files, put your PDFs in the `input` folder and run `pdf_to_excel.py`.

## Project structure | ملفات المشروع

```
pdf-tables-to-excel/
├── pdf_to_excel.py       # main script (commented step by step)
├── make_sample_pdfs.py   # builds the demo PDFs
├── input/                # put PDF files here
├── output/               # the Excel result is saved here
├── requirements.txt
└── run_demo.bat          # Windows one-click demo
```

## Tech | التقنيات
Python 3 · pdfplumber · openpyxl · reportlab (demo files only)

## Limits | حدود الإصدار ده
- Works with **text-based PDFs** (made from Word/Excel/systems). Scanned PDFs (images) need OCR, which is a planned next step.
- Arabic text inside PDFs can come out in the wrong letter order; a fix for Arabic is planned.

---
Need this for your own files? Contact me on Khamsat / Mostaql.
محتاج تحوّل ملفاتك؟ كلمني على خمسات أو مستقل.
