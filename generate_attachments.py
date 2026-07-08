#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from pathlib import Path
from datetime import date

from docx import Document
from docx.shared import Pt

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.styles import Font, PatternFill, Alignment

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "output"
OUT.mkdir(exist_ok=True)


def create_txt():
    txt = """تقرير فني أولي - مبنى الإدارة
=================================

رقم الطلب: MR-2026-071
تاريخ البلاغ: 2026-07-06
الموقع: مبنى الإدارة - الدور الثاني
القسم: الموارد البشرية
نوع العطل: تسرب مياه + ضعف في نظام التكييف

وصف الحالة:
تم رصد تسرب مياه محدود بالقرب من سقف الممر المؤدي إلى مكاتب الموارد البشرية،
مع انخفاض ملحوظ في كفاءة التبريد في نفس المنطقة، خاصة في الفترة من 12:00 إلى 15:00.

الإجراءات المتخذة:
1) عزل مصدر المياه مؤقتًا وفحص خطوط الصرف.
2) تنظيف فلاتر وحدة التكييف الداخلية.
3) إعادة معايرة حساس الحرارة.
4) التوصية باستبدال جزء من العازل الحراري خلال أسبوعين.

التوصية النهائية:
اعتماد أعمال الصيانة التصحيحية خلال 72 ساعة.

توقيع الفني: ____________________
الاسم: م. أحمد السبيعي
"""
    (OUT / "تقرير_فني.txt").write_text(txt, encoding="utf-8")


def create_csv_copy():
    data = """معرف_المهمة,الموقع,النوع,الأولوية,تاريخ_البداية,تاريخ_الانتهاء,الفريق_المسؤول,الحالة,التكلفة_المقدرة
PM-001,مبنى الإدارة - السطح,فحص عزل,متوسطة,2026-07-10,2026-07-11,فريق الإنشاءات,مجدولة,1800
PM-002,مبنى الإدارة - الدور 1,صيانة كهربائية,عالية,2026-07-12,2026-07-12,فريق الكهرباء,مجدولة,2200
PM-003,مبنى الإدارة - الدور 2,تنظيف مجاري تكييف,متوسطة,2026-07-14,2026-07-14,فريق التكييف,مجدولة,950
PM-004,مبنى الإدارة - المدخل الرئيسي,فحص كاميرات ومخارج طوارئ,عالية,2026-07-16,2026-07-16,فريق السلامة,مجدولة,1300
PM-005,مبنى الإدارة - دورة المياه,معالجة تسرب,عالية,2026-07-18,2026-07-18,فريق السباكة,مجدولة,1600
"""
    (OUT / "خطة_الصيانة_السنوية.csv").write_text(data, encoding="utf-8")


def create_docx():
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(12)

    doc.add_heading("نموذج طلب صيانة مبنى الإدارة", level=1)
    doc.add_paragraph("رقم الطلب: MR-2026-071")
    doc.add_paragraph(f"تاريخ التقديم: {date.today().isoformat()}")
    doc.add_paragraph("الجهة الطالبة: إدارة الموارد البشرية")
    doc.add_paragraph("الموقع: مبنى الإدارة - الدور الثاني")
    doc.add_paragraph("الأولوية: عالية")

    doc.add_heading("وصف المشكلة", level=2)
    doc.add_paragraph(
        "تم ملاحظة تسرب مياه في سقف الممر مع ضعف في التكييف في نفس المنطقة، "
        "مما يؤثر على بيئة العمل وسلامة الممرات."
    )

    doc.add_heading("الخطة المقترحة", level=2)
    table = doc.add_table(rows=1, cols=4)
    hdr = table.rows[0].cells
    hdr[0].text = "البند"
    hdr[1].text = "الوصف"
    hdr[2].text = "المدة"
    hdr[3].text = "التكلفة"

    rows = [
        ("1", "إصلاح مصدر التسرب", "1 يوم", "850"),
        ("2", "معالجة العزل", "1 يوم", "600"),
        ("3", "صيانة وحدة التكييف", "1 يوم", "900"),
        ("4", "اختبار نهائي", "0.5 يوم", "300"),
    ]
    for r in rows:
        row_cells = table.add_row().cells
        for i, v in enumerate(r):
            row_cells[i].text = v

    doc.add_paragraph("\nالتوقيعات:")
    doc.add_paragraph("مقدم الطلب: ____________________")
    doc.add_paragraph("مدير الإدارة: ____________________")
    doc.add_paragraph("مدير الصيانة: ____________________")

    doc.save(OUT / "نموذج_طلب_صيانة.docx")


def create_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "سجل الأعطال"

    headers = ["الشهر", "عدد البلاغات", "تكلفة الصيانة"]
    ws.append(headers)
    data = [
        ("يناير", 12, 4200),
        ("فبراير", 16, 5100),
        ("مارس", 10, 3900),
        ("أبريل", 21, 6400),
        ("مايو", 18, 5800),
        ("يونيو", 24, 7300),
    ]
    for row in data:
        ws.append(row)

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    chart = BarChart()
    chart.title = "عدد البلاغات الشهرية"
    chart.y_axis.title = "عدد البلاغات"
    chart.x_axis.title = "الشهر"
    values = Reference(ws, min_col=2, min_row=1, max_row=7)
    cats = Reference(ws, min_col=1, min_row=2, max_row=7)
    chart.add_data(values, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8
    chart.width = 16
    ws.add_chart(chart, "E2")

    pie = PieChart()
    pie.title = "توزيع تكلفة الصيانة"
    values2 = Reference(ws, min_col=3, min_row=1, max_row=7)
    pie.add_data(values2, titles_from_data=True)
    pie.set_categories(cats)
    pie.height = 8
    pie.width = 12
    ws.add_chart(pie, "E20")

    wb.save(OUT / "سجل_الأعطال.xlsx")


def draw_signature(c: canvas.Canvas, x: float, y: float, label: str):
    c.setStrokeColor(colors.darkblue)
    c.setLineWidth(1.8)
    c.bezier(x, y, x + 25, y + 24, x + 55, y - 10, x + 90, y + 8)
    c.bezier(x + 90, y + 8, x + 120, y + 24, x + 160, y - 4, x + 190, y + 10)
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 10)
    c.drawString(x, y - 14, label)


def create_pdf():
    pdf_path = OUT / "طلب_صيانة_مبنى_الإدارة.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=A4)
    width, height = A4

    # Page 1
    c.setFont("Helvetica-Bold", 18)
    c.drawString(2 * cm, height - 2.5 * cm, "Administrative Building Maintenance Request")
    c.setFont("Helvetica", 11)
    lines = [
        "Request No: MR-2026-071",
        f"Date: {date.today().isoformat()}",
        "Department: Human Resources",
        "Location: Admin Building - 2nd Floor",
        "Priority: High",
    ]
    y = height - 3.5 * cm
    for line in lines:
        c.drawString(2 * cm, y, line)
        y -= 0.6 * cm

    c.setFont("Helvetica-Bold", 12)
    c.drawString(2 * cm, y - 0.3 * cm, "Issue Description")
    c.setFont("Helvetica", 11)
    text = c.beginText(2 * cm, y - 1.0 * cm)
    for t in [
        "Water leakage was observed near corridor ceiling, along with reduced AC efficiency.",
        "The condition impacts comfort and may present minor safety risks.",
        "Immediate corrective maintenance is recommended within 72 hours.",
    ]:
        text.textLine(t)
    c.drawText(text)
    c.showPage()

    # Page 2 - table + bar visualization
    c.setFont("Helvetica-Bold", 14)
    c.drawString(2 * cm, height - 2.2 * cm, "Proposed Maintenance Plan")

    table_data = [
        ["Item", "Description", "Duration", "Cost (SAR)"],
        ["1", "Fix leakage source", "1 day", "850"],
        ["2", "Thermal insulation treatment", "1 day", "600"],
        ["3", "AC maintenance + duct cleaning", "1 day", "900"],
        ["4", "Final test and closure report", "0.5 day", "300"],
    ]

    t = Table(table_data, colWidths=[2 * cm, 8 * cm, 3 * cm, 3 * cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("BACKGROUND", (0, 1), (-1, -1), colors.whitesmoke),
    ]))
    t.wrapOn(c, width, height)
    t.drawOn(c, 2 * cm, height - 8.5 * cm)

    c.setFont("Helvetica-Bold", 12)
    c.drawString(2 * cm, height - 10.2 * cm, "Monthly Tickets (Last 6 months)")

    values = [12, 16, 10, 21, 18, 24]
    labels = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    x0, y0 = 2 * cm, height - 18 * cm
    bw, gap, scale = 1.3 * cm, 0.5 * cm, 0.22 * cm
    c.setStrokeColor(colors.black)
    c.line(x0, y0, x0 + (bw + gap) * len(values), y0)
    c.line(x0, y0, x0, y0 + 6 * cm)
    for i, v in enumerate(values):
        x = x0 + i * (bw + gap) + 0.2 * cm
        h = v * scale
        c.setFillColor(colors.HexColor("#2563EB"))
        c.rect(x, y0, bw, h, fill=1, stroke=0)
        c.setFillColor(colors.black)
        c.setFont("Helvetica", 9)
        c.drawCentredString(x + bw / 2, y0 - 0.4 * cm, labels[i])
        c.drawCentredString(x + bw / 2, y0 + h + 0.2 * cm, str(v))

    c.showPage()

    # Page 3 - approvals & signatures
    c.setFont("Helvetica-Bold", 14)
    c.drawString(2 * cm, height - 2.4 * cm, "Approvals and Signatures")
    c.setFont("Helvetica", 11)
    c.drawString(2 * cm, height - 3.3 * cm, "Requested by: HR Department")
    c.drawString(2 * cm, height - 4.0 * cm, "All information provided is accurate as per initial inspection.")

    draw_signature(c, 2.5 * cm, height - 8 * cm, "Manager Signature")
    draw_signature(c, 2.5 * cm, height - 12 * cm, "Maintenance Head Signature")

    c.setStrokeColor(colors.HexColor("#1D4ED8"))
    c.setLineWidth(3)
    c.circle(width - 4 * cm, height - 6 * cm, 2 * cm)
    c.setFont("Helvetica-Bold", 12)
    c.setFillColor(colors.HexColor("#1D4ED8"))
    c.drawCentredString(width - 4 * cm, height - 6 * cm, "APPROVED")

    c.save()


def main():
    create_txt()
    create_csv_copy()
    create_docx()
    create_xlsx()
    create_pdf()
    print(f"Generated files in: {OUT}")


if __name__ == "__main__":
    main()
