"""
PDF Tables to Excel
===================
يقرأ كل ملفات PDF اللي في فولدر input، ويطلّع الجداول اللي جواها،
ويحطها في ملف Excel واحد منظم: صفحة (Sheet) لكل ملف PDF + صفحة ملخص.

Reads every PDF in the "input" folder, extracts its tables, and saves them
into one clean Excel file: one sheet per PDF + a "Summary" sheet.

التشغيل / How to run:
    python pdf_to_excel.py

المكتبات المطلوبة / Requirements:
    pip install -r requirements.txt
"""

import re
from pathlib import Path

import pdfplumber                      # بيقرا الـ PDF ويطلّع الجداول
from openpyxl import Workbook          # بيعمل ملف Excel
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# ------------------------------------------------------------------
# الإعدادات / Settings
# ------------------------------------------------------------------
# Path(__file__).parent = الفولدر اللي فيه السكريبت ده،
# علشان البرنامج يشتغل صح من أي مكان تشغّله منه.
PROJECT_FOLDER = Path(__file__).parent
INPUT_FOLDER = PROJECT_FOLDER / "input"
OUTPUT_FILE = PROJECT_FOLDER / "output" / "pdf_tables.xlsx"

# لون رأس الجدول في Excel (أزرق غامق) / Header colour in Excel
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")


# ------------------------------------------------------------------
# 1) تنظيف الخلية / Clean one cell
# ------------------------------------------------------------------
def clean_cell(value):
    """
    بيشيل المسافات الزيادة والسطور الجديدة من الخلية.
    لو الخلية فاضية (None) بيرجّع نص فاضي.

    Removes extra spaces and line breaks. Empty cell -> "".
    """
    if value is None:
        return ""
    text = str(value)
    # \s+ يعني "أي مسافات أو سطور ورا بعض"، بنبدلها بمسافة واحدة
    text = re.sub(r"\s+", " ", text)
    return text.strip()


# ------------------------------------------------------------------
# 2) تحويل النص لرقم / Turn text into a real number
# ------------------------------------------------------------------
def to_number(text):
    """
    في الـ PDF كل حاجة نص، حتى الأرقام، زي "1,250.00".
    لو سبناها نص، العميل مش هيعرف يعمل بيها SUM في Excel.
    فبنحاول نحولها لرقم حقيقي، ولو منفعش نرجّع النص زي ما هو.

    In a PDF everything is text, even "1,250.00". We convert it to a real
    number so the client can use SUM in Excel. If it isn't a number, we
    return the text unchanged.
    """
    if text == "":
        return text

    # أكواد زي "00412" لازم تفضل نص، علشان لو بقت رقم هتبقى 412 والأصفار هتضيع
    # Codes like "00412" must stay text, or Excel drops the leading zeros.
    if len(text) > 1 and text.startswith("0") and not text.startswith("0."):
        return text

    candidate = text.replace(",", "")   # نشيل فاصلة الآلاف: 1,250 -> 1250
    try:
        number = float(candidate)
    except ValueError:
        return text                      # مش رقم، نسيبه نص

    # لو الرقم صحيح (زي 12.0) نخليه 12 علشان شكله يبقى أنضف
    if number.is_integer():
        return int(number)
    return number


# ------------------------------------------------------------------
# 3) استخراج الجدول من ملف PDF واحد / Extract tables from one PDF
# ------------------------------------------------------------------
def extract_rows(pdf_path):
    """
    بيلف على كل صفحات الـ PDF ويجمع صفوف الجداول كلها في جدول واحد.
    أول صف بنقابله بنعتبره رأس الجدول (Header).
    لو الرأس اتكرر في أول كل صفحة (وده بيحصل كتير) بنشيله.

    Goes through every page and joins all table rows into one table.
    The first row found is the header; repeated headers on later pages
    are skipped.

    Returns: (header, rows, page_count)
    """
    header = None
    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)

        for page in pdf.pages:
            # extract_tables بترجّع لستة جداول، وكل جدول لستة صفوف
            for table in page.extract_tables():
                for raw_row in table:
                    row = [clean_cell(cell) for cell in raw_row]

                    # صف فاضي خالص؟ نتخطاه / Skip fully empty rows
                    if all(cell == "" for cell in row):
                        continue

                    # أول صف = رأس الجدول / First row = header
                    if header is None:
                        header = row
                        continue

                    # الرأس متكرر في صفحة جديدة؟ نتخطاه / Skip repeated header
                    if row == header:
                        continue

                    rows.append([to_number(cell) for cell in row])

    return header, rows, page_count


# ------------------------------------------------------------------
# 4) اسم صالح للـ Sheet / A valid sheet name
# ------------------------------------------------------------------
def make_sheet_name(file_stem, used_names):
    """
    Excel عنده شروط لاسم الصفحة: 31 حرف بالكتير، ومن غير الرموز دي: [ ] : * ? / \\
    وكمان مينفعش اسمين يبقوا زي بعض.

    Excel sheet names: max 31 chars, no [ ] : * ? / \\ and must be unique.
    """
    name = re.sub(r"[\[\]:*?/\\]", "_", file_stem)[:31] or "Sheet"
    base = name
    counter = 2
    while name.lower() in used_names:
        suffix = f"_{counter}"
        name = base[: 31 - len(suffix)] + suffix
        counter += 1
    used_names.add(name.lower())
    return name


# ------------------------------------------------------------------
# 5) تنسيق الصفحة / Make the sheet look professional
# ------------------------------------------------------------------
def style_sheet(sheet):
    """
    - رأس الجدول بخط عريض ولون أزرق
    - تثبيت أول صف (Freeze) علشان يفضل ظاهر وانت بتنزل
    - عرض الأعمدة يتظبط على حسب الكلام اللي جواها
    - فلتر على رأس الجدول

    Bold coloured header, frozen first row, auto column width, filter.
    """
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_cells in sheet.columns:
        longest = max(len(str(cell.value)) if cell.value is not None else 0
                      for cell in column_cells)
        letter = get_column_letter(column_cells[0].column)
        sheet.column_dimensions[letter].width = min(longest + 3, 50)


# ------------------------------------------------------------------
# 6) البرنامج الرئيسي / Main program
# ------------------------------------------------------------------
def main():
    pdf_files = sorted(INPUT_FOLDER.glob("*.pdf"))

    if not pdf_files:
        print(f"مفيش ملفات PDF في الفولدر: {INPUT_FOLDER}")
        print("No PDF files found. Put your PDFs in the 'input' folder.")
        return

    workbook = Workbook()
    summary = workbook.active          # أول صفحة هتبقى صفحة الملخص
    summary.title = "Summary"
    summary.append(["PDF file", "Pages", "Rows extracted", "Columns", "Status"])

    used_names = {"summary"}

    for pdf_path in pdf_files:
        print(f"بقرا / Reading: {pdf_path.name} ...")

        # try/except: لو ملف واحد فيه مشكلة، البرنامج يكمّل على الباقي ومايقفش
        # If one file fails, keep going with the others.
        try:
            header, rows, page_count = extract_rows(pdf_path)
        except Exception as error:
            summary.append([pdf_path.name, "", 0, 0, f"Error: {error}"])
            print(f"   مشكلة / Problem: {error}")
            continue

        if header is None:
            # غالبًا PDF متصوّر (Scanned) ومحتاج OCR
            summary.append([pdf_path.name, page_count, 0, 0,
                            "No table found (scanned PDF?)"])
            print("   مفيش جدول في الملف ده / No table found")
            continue

        sheet = workbook.create_sheet(make_sheet_name(pdf_path.stem, used_names))
        sheet.append(header)
        for row in rows:
            sheet.append(row)
        style_sheet(sheet)

        summary.append([pdf_path.name, page_count, len(rows), len(header), "OK"])
        print(f"   تمام / Done: {len(rows)} rows from {page_count} pages")

    style_sheet(summary)

    OUTPUT_FILE.parent.mkdir(exist_ok=True)   # نعمل فولدر output لو مش موجود
    workbook.save(OUTPUT_FILE)
    print(f"\nاتحفظ الملف / Saved: {OUTPUT_FILE}")


# السطر ده معناه: شغّل main() بس لو انت مشغّل الملف ده مباشرة
# Run main() only when this file is run directly.
if __name__ == "__main__":
    main()
