"""Regenerate the fictional demo files in this folder.

uv run --with python-docx --with openpyxl python demo/generate.py
"""
import datetime
import struct
import zlib
from io import BytesIO
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor

here = Path(__file__).parent
GREEN, COPPER = "164D43", "995325"

PRICES = [
    ("sku", "product", "price_vnd"),
    ("DEN-010", "Pendant lamp", 795000),
    ("DEN-01", "Bamboo desk lamp", 425000),
    ("DEN-02", "Reading lamp", 365000),
]

REPLY_TEMPLATE = """Dear {{customer}},

Example Lighting Co. is pleased to quote the following, before tax:
- {{product}} (SKU {{sku}}): {{quantity}} x {{unit_price}} {{currency}} = {{amount}} {{currency}}

Total before tax: {{total}} {{currency}}

If you need more information, please reply to this email.

Kind regards,
Sales Team, Example Lighting Co.
"""


def write_text():
    (here / "reply-template.txt").write_text(REPLY_TEMPLATE, encoding="utf-8", newline="\n")
    csv = "\n".join(",".join(map(str, row)) for row in PRICES) + "\n"
    (here / "prices.csv").write_text(csv, encoding="utf-8", newline="\n")


def write_xlsx():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prices"
    for row in PRICES:
        ws.append(row)
    # A price computed by formula: the quotation must stop on this row.
    ws.append(("DEN-03", "Wooden night lamp", "=C3*0.9"))
    wb.properties.created = wb.properties.modified = datetime.datetime(2026, 1, 1)
    wb.save(here / "prices.xlsx")


def png(size=32):
    raw = b"".join(b"\x00" + bytes.fromhex(GREEN) * size for _ in range(size))
    def chunk(kind, data):
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def run(paragraph, text, size, color=GREEN, bold=False):
    r = paragraph.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor.from_string(color)
    return r


def split_run(paragraph, text, size, bold=False):
    """Add text as two runs so placeholders are split across runs."""
    cut = max(1, len(text) // 2) if text.startswith("{{") else len(text)
    run(paragraph, text[:cut], size, bold=bold)
    if cut < len(text):
        run(paragraph, text[cut:], size, bold=bold)


def shade(cell, fill):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(shd)


def write_docx():
    doc = Document()
    doc.core_properties.title = "Quotation before tax"
    doc.core_properties.author = "Example Lighting Co."
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Emu(7560310), Emu(10692130)

    head = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
    head.add_run().add_picture(BytesIO(png()), width=Emu(378000), height=Emu(378000))
    run(head, "  EXAMPLE LIGHTING CO.", 18, bold=True)
    run(head, "     /     INTERIOR LIGHTING", 10, COPPER)

    title = doc.add_paragraph()
    title.paragraph_format.space_before = Pt(32)
    run(title, "Quotation", 34, bold=True)

    hello = doc.add_paragraph()
    run(hello, "Dear ", 13)
    run(hello, "{{cust", 13, bold=True)
    run(hello, "omer}}", 13, bold=True)
    run(hello, ",", 13)
    run(doc.add_paragraph(), "Thank you for your interest in the products of Example Lighting Co.", 11)

    table = doc.add_table(rows=2, cols=5)
    widths = [1587, 2721, 1361, 1871, 2098]
    heads = ["SKU", "Product", "Quantity", "Unit price", "Amount"]
    fields = ["{{sku}}", "{{product}}", "{{quantity}}", "{{unit_price}}", "{{amount}}"]
    for i, w in enumerate(widths):
        for r, (text, fill, color) in enumerate(((heads[i], GREEN, "FFFFFF"), (fields[i], "ECF4EE", GREEN))):
            cell = table.cell(r, i)
            cell.width = Emu(w * 635)
            shade(cell, fill)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(9)
            if i >= 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if r == 0:
                run(p, text, 10, color, bold=True)
            elif i == 0:
                split_run(p, text, 10)  # {{s | ku}}
            else:
                run(p, text, 10, bold=(i == 4))

    total = doc.add_paragraph()
    total.paragraph_format.space_before = Pt(12)
    total.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run(total, "Total before tax    ", 11)
    run(total, "{{total}} {{currency}}", 16, COPPER, bold=True)
    run(doc.add_paragraph(), "Currency: {{currency}}. Prices exclude value-added tax.", 10)

    sign = doc.add_paragraph()
    sign.paragraph_format.space_before = Pt(32)
    run(sign, "Kind regards,", 11).add_break()
    run(sign, "Sales Team - Example Lighting Co.", 11, bold=True)

    footer = sec.footer.paragraphs[0]
    run(footer, "EXAMPLE LIGHTING CO.     /     SAMPLE ONLY - NOT FOR TRANSACTIONS", 9, COPPER)
    doc.save(here / "template.docx")


write_text()
write_xlsx()
write_docx()
