"""
بيعمل ملفات PDF تجريبية في فولدر input علشان تجرب عليها البرنامج.
الأسماء والأرقام وهمية، مش بيانات حقيقية.

Creates demo PDF files in the "input" folder (fake data) so you can test
pdf_to_excel.py. Needs: pip install reportlab
"""

import random
from datetime import date, timedelta
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

INPUT_FOLDER = Path(__file__).parent / "input"

TABLE_STYLE = TableStyle([
    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),          # خطوط الجدول
    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),     # لون الرأس
    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ("FONTSIZE", (0, 0), (-1, -1), 8),
])


def build_pdf(file_name, title, rows):
    """بيكتب جدول في PDF. repeatRows=1 بيكرر الرأس في أول كل صفحة."""
    doc = SimpleDocTemplate(str(INPUT_FOLDER / file_name), pagesize=A4)
    styles = getSampleStyleSheet()
    table = Table(rows, repeatRows=1)
    table.setStyle(TABLE_STYLE)
    doc.build([Paragraph(title, styles["Title"]), Spacer(1, 12), table])


def sales_report():
    """تقرير مبيعات طويل (أكتر من صفحة)."""
    random.seed(7)  # علشان الأرقام تطلع هي هي كل مرة
    customers = ["Nile Trading", "Delta Foods", "Cairo Tech", "Alex Marine",
                 "Giza Stores", "Sinai Build", "Aswan Agro"]
    cities = ["Cairo", "Giza", "Alexandria", "Mansoura", "Tanta", "Aswan"]
    products = [("Printer Paper A4", 180), ("Office Chair", 2350),
                ("LED Monitor 24in", 5400), ("Keyboard", 450),
                ("Mouse", 220), ("Laptop Bag", 690)]

    rows = [["Invoice No", "Date", "Customer", "City", "Product",
             "Qty", "Unit Price (EGP)", "Total (EGP)"]]
    start = date(2026, 10, 1)
    for i in range(1, 76):
        product, price = random.choice(products)
        qty = random.randint(1, 20)
        rows.append([
            f"INV-{i:04d}",
            (start + timedelta(days=random.randint(0, 60))).isoformat(),
            random.choice(customers),
            random.choice(cities),
            product,
            str(qty),
            f"{price:,.2f}",           # بفاصلة الآلاف زي الفواتير الحقيقية
            f"{price * qty:,.2f}",
        ])
    build_pdf("sales_report_q4.pdf", "Sales Report - Q4 2026 (demo data)", rows)


def supplier_prices():
    """قائمة أسعار مورد (صفحة واحدة) فيها أكواد بأصفار في الأول."""
    rows = [["Item Code", "Item", "Unit", "Price (EGP)", "In Stock"],
            ["00412", "Cement 50kg", "Bag", "310.00", "Yes"],
            ["00413", "Steel Rebar 12mm", "Ton", "38,500.00", "Yes"],
            ["00520", "Ceramic Tile 60x60", "m2", "265.50", "No"],
            ["00521", "Porcelain Tile 60x120", "m2", "540.00", "Yes"],
            ["00733", "Wall Paint 18L", "Bucket", "1,450.00", "Yes"],
            ["00734", "Gypsum Board", "Sheet", "195.00", "No"],
            ["00910", "PVC Pipe 4in", "Meter", "88.75", "Yes"]]
    build_pdf("supplier_prices.pdf", "Supplier Price List (demo data)", rows)


if __name__ == "__main__":
    INPUT_FOLDER.mkdir(exist_ok=True)
    sales_report()
    supplier_prices()
    print(f"اتعملت ملفات PDF التجريبية في / Demo PDFs created in: {INPUT_FOLDER}")
