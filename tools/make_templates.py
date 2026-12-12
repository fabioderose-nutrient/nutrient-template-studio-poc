"""Generate the synthetic demo templates and their sample data.

Run with a Python that has python-docx and Pillow installed:
    python tools/make_templates.py
"""
import base64
import io
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
TEMPLATES = ROOT / "templates"

NAVY = RGBColor(0x12, 0x2B, 0x4A)
GREY = RGBColor(0x55, 0x5F, 0x6B)
BODY_FONT = "Calibri"


def logo_png() -> str:
    img = Image.new("RGB", (360, 96), "white")
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((4, 8, 84, 88), radius=18, fill=(18, 43, 74))
    d.polygon([(18, 72), (44, 26), (70, 72)], fill=(96, 170, 220))
    d.polygon([(34, 72), (52, 42), (70, 72)], fill=(255, 255, 255))
    try:
        font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial Bold.ttf", 30)
        small = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 18)
    except OSError:
        font = small = ImageFont.load_default()
    d.text((100, 18), "SUMMIT VALLEY", fill=(18, 43, 74), font=font)
    d.text((101, 56), "CREDIT UNION", fill=(85, 95, 107), font=small)
    buf = io.BytesIO()
    img.quantize(colors=16).save(buf, format="PNG", optimize=True)
    return base64.b64encode(buf.getvalue()).decode()


def set_base_styles(doc: Document, size: float = 10) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    normal.font.size = Pt(size)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.08
    for name, pts in (("Heading 1", 17), ("Heading 2", 11.5)):
        st = doc.styles[name]
        st.font.name = BODY_FONT
        st.font.size = Pt(pts)
        st.font.bold = True
        st.font.color.rgb = NAVY
        st.paragraph_format.space_before = Pt(10 if name == "Heading 2" else 0)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.keep_with_next = True
        rpr = st.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            rpr.insert(0, fonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            fonts.set(qn(attr), BODY_FONT)
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            fonts.attrib.pop(qn(attr), None)


def letter_page(doc: Document, margin: float = 0.85) -> None:
    for s in doc.sections:
        s.page_width, s.page_height = Inches(8.5), Inches(11)
        s.left_margin = s.right_margin = Inches(margin)
        s.top_margin, s.bottom_margin = Inches(0.9), Inches(0.8)
        s.header_distance, s.footer_distance = Inches(0.4), Inches(0.4)


def border_bottom(paragraph, color: str = "122B4A", size: int = 8) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", str(size)), ("w:space", "4"), ("w:color", color)):
        bottom.set(qn(k), v)
    bdr.append(bottom)
    ppr.append(bdr)


def add_field(paragraph, instr: str, size: float | None = None) -> None:
    def run_with(child):
        r = paragraph.add_run()
        if size:
            r.font.size = Pt(size)
        r._r.append(child)
        return r

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run_with(begin)
    text = OxmlElement("w:instrText")
    text.set(qn("xml:space"), "preserve")
    text.text = f" {instr} "
    run_with(text)
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    run_with(sep)
    r = paragraph.add_run("1")
    if size:
        r.font.size = Pt(size)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run_with(end)


def shade(cell, fill: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def cell_margins(table, top=50, bottom=50, left=90, right=90) -> None:
    tblpr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblpr.append(mar)


def table_borders(table, color: str = "9AA5B1", size: int = 4, inside: bool = True) -> None:
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    sides = ["top", "left", "bottom", "right"] + (["insideH", "insideV"] if inside else [])
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{side}")
        if side in sides:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(size))
            el.set(qn("w:color"), color)
        else:
            el.set(qn("w:val"), "nil")
        borders.append(el)
    tblpr.append(borders)


def no_borders(table) -> None:
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblpr.append(borders)


def repeat_header(row) -> None:
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    trpr.append(el)


def widths(table, inches: list[float]) -> None:
    """Set column widths on the cells and on the table grid, so that every reader gets the same widths.
    python-docx only sets the cell widths, and Word, Document Engine and Document Authoring
    then disagree on which value wins."""
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, inches):
            cell.width = Inches(w)
    for col, w in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), inches):
        col.set(qn("w:w"), str(int(round(w * 1440))))


def write(cell, text: str, bold: bool = False, size: float | None = None, color: RGBColor | None = None,
          align=None, italic: bool = False):
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    return p


def para(doc, text: str = "", size: float | None = None, bold: bool = False, color: RGBColor | None = None,
         italic: bool = False, align=None, after: float | None = None, style: str | None = None):
    p = doc.add_paragraph(style=style)
    if text:
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    if align is not None:
        p.alignment = align
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def rich(p, parts):
    for text, fmt in parts:
        r = p.add_run(text)
        r.bold = "b" in fmt
        r.italic = "i" in fmt
        r.underline = "u" in fmt
    return p


def right_tab(paragraph, section) -> None:
    stops = paragraph.paragraph_format.tab_stops
    right = section.page_width - section.left_margin - section.right_margin
    for pos in (Inches(3.25), Inches(6.5)):
        if pos != right:
            stops.add_tab_stop(pos, WD_TAB_ALIGNMENT.CLEAR)
    stops.add_tab_stop(right, WD_TAB_ALIGNMENT.RIGHT)


def header_footer(doc, left_header: str, right_header: str, footer_left: str) -> None:
    sec = doc.sections[0]
    hp = sec.header.paragraphs[0]
    right_tab(hp, sec)
    r = hp.add_run(left_header)
    r.bold, r.font.size, r.font.color.rgb = True, Pt(9), NAVY
    r = hp.add_run("\t" + right_header)
    r.font.size, r.font.color.rgb = Pt(9), GREY
    border_bottom(hp)
    fp = sec.footer.paragraphs[0]
    right_tab(fp, sec)
    r = fp.add_run(footer_left + "\t")
    r.font.size, r.font.color.rgb = Pt(8), GREY
    r = fp.add_run("Page ")
    r.font.size = Pt(8)
    add_field(fp, "PAGE", 8)
    r = fp.add_run(" of ")
    r.font.size = Pt(8)
    add_field(fp, "NUMPAGES", 8)


def private_loan_disclosure(logo: str):
    doc = Document()
    set_base_styles(doc)
    letter_page(doc)
    header_footer(doc, "{{creditUnion.name}}", "Private Education Loan · Approval Disclosure",
                  "Application {{applicationId}} · Issued {{noticeDate}}")

    para(doc, "{{%creditUnion.logo}}", after=6)
    doc.add_paragraph("Approval Disclosure", style="Heading 1")
    para(doc, "Private Education Loan · {{program.name}}", size=11, color=GREY, after=10)

    info = doc.add_table(rows=3, cols=4)
    no_borders(info)
    cell_margins(info, top=20, bottom=20, left=0, right=60)
    widths(info, [0.95, 2.95, 1.15, 1.75])
    rows = [("Notice date", "{{noticeDate}}", "Application", "{{applicationId}}"),
            ("Borrower", "{{borrower.fullName}}", "School", "{{school.name}}"),
            ("Address", "{{borrower.address.line1}}, {{borrower.address.city}}, {{borrower.address.state}} {{borrower.address.zip}}",
             "Academic period", "{{school.academicPeriod}}")]
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            write(info.cell(i, j), text, bold=(j % 2 == 0), size=9, color=GREY if j % 2 == 0 else None)

    para(doc, after=2)
    para(doc, "Dear {{borrower.firstName}},", after=6)
    rich(para(doc, after=6), [
        ("Congratulations. ", "b"),
        ("{{creditUnion.name}} has approved your application for a private education loan to attend "
         "{{school.name}} for the {{school.academicPeriod}} academic period. Review the terms below. "
         "The interest rate and terms are ", ""),
        ("guaranteed for 30 days", "b"),
        (" from the notice date. You must accept this offer by ", ""),
        ("{{acceptBy}}", "bu"),
        (".", ""),
    ])

    doc.add_paragraph("1. Loan cost summary", style="Heading 2")
    box = doc.add_table(rows=3, cols=4)
    table_borders(box, color="122B4A", size=8)
    cell_margins(box, top=60, bottom=60, left=80, right=80)
    widths(box, [1.7, 1.7, 1.7, 1.7])
    labels = [("ANNUAL PERCENTAGE RATE (APR)", "The cost of your loan as a yearly rate.", "{{terms.apr}}"),
              ("FINANCE CHARGE", "The dollar amount the credit will cost you.", "{{terms.financeCharge}}"),
              ("AMOUNT FINANCED", "The amount of credit provided to you or on your behalf.", "{{terms.amountFinanced}}"),
              ("TOTAL OF PAYMENTS", "What you will have paid after all scheduled payments.", "{{terms.totalOfPayments}}")]
    for j, (title, desc, value) in enumerate(labels):
        shade(box.cell(0, j), "E8EEF5")
        write(box.cell(0, j), title, bold=True, size=7.5, color=NAVY)
        write(box.cell(1, j), desc, size=7.5, color=GREY, italic=True)
        write(box.cell(2, j), value, bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph("2. Loan terms", style="Heading 2")
    terms = doc.add_table(rows=7, cols=2)
    table_borders(terms)
    cell_margins(terms)
    widths(terms, [2.8, 4.0])
    term_rows = [("Approved loan amount", "{{terms.loanAmount}}"),
                 ("Interest rate", "{{terms.interestRate}} ({{terms.rateType}})"),
                 ("Repayment term", "{{terms.repaymentTermMonths}} months"),
                 ("Repayment option", "{{terms.repaymentOption}}"),
                 ("Estimated monthly payment", "{{terms.monthlyPayment}}"),
                 ("Origination fee", "{{terms.originationFee}}"),
                 ("First payment due", "{{terms.firstPaymentDue}}")]
    for i, (k, v) in enumerate(term_rows):
        shade(terms.cell(i, 0), "F4F6F8")
        write(terms.cell(i, 0), k, bold=True, size=9.5)
        write(terms.cell(i, 1), v, size=9.5)

    doc.add_paragraph("3. Disbursement schedule", style="Heading 2")
    para(doc, "Funds are sent directly to {{school.name}} on the dates below, after the school certifies your enrollment.",
         size=9.5)
    sched = doc.add_table(rows=3, cols=3)
    table_borders(sched)
    cell_margins(sched)
    widths(sched, [2.2, 2.8, 1.8])
    for j, h in enumerate(["Disbursement date", "Academic term", "Amount"]):
        shade(sched.cell(0, j), "122B4A")
        write(sched.cell(0, j), h, bold=True, size=9, color=RGBColor(0xFF, 0xFF, 0xFF),
              align=WD_ALIGN_PARAGRAPH.RIGHT if j == 2 else None)
    repeat_header(sched.rows[0])
    write(sched.cell(1, 0), "{{#disbursements}}{{date}}", size=9.5)
    write(sched.cell(1, 1), "{{term}}", size=9.5)
    write(sched.cell(1, 2), "{{amount}}{{/disbursements}}", size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT)
    shade(sched.cell(2, 0), "F4F6F8")
    shade(sched.cell(2, 1), "F4F6F8")
    shade(sched.cell(2, 2), "F4F6F8")
    write(sched.cell(2, 0), "Total", bold=True, size=9.5)
    write(sched.cell(2, 2), "{{terms.amountFinanced}}", bold=True, size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT)

    doc.add_paragraph("4. Cosigner", style="Heading 2")
    rich(para(doc), [("{{#hasCosigner}}This loan is cosigned by ", ""), ("{{cosigner.fullName}}", "b"),
                     (" ({{cosigner.relationship}}). The cosigner is equally responsible for repaying the loan. "
                      "The cosigner may apply for release after {{program.cosignerReleaseMonths}} consecutive on-time payments."
                      "{{/hasCosigner}}", "")])
    para(doc, "{{^hasCosigner}}No cosigner is required for this loan. You are solely responsible for repaying it.{{/hasCosigner}}")

    doc.add_paragraph("5. Required disclosures", style="Heading 2").paragraph_format.page_break_before = True
    items = [
        [("Right to cancel. ", "b"), ("You may cancel this loan without penalty until ", ""), ("{{rightToCancelDeadline}}", "b"),
         (". No funds are disbursed before the cancellation period ends.", "")],
        [("School certification. ", "b"), ("Final approval depends on certification of your enrollment and cost of attendance by {{school.name}}.", "")],
        [("Federal aid. ", "b"), ("You may qualify for federal student loans, grants or work-study. Federal loans can offer income-driven "
                                  "repayment and forgiveness options that this private loan does not provide.", "")],
        [("Rate and fees. ", "b"), ("Your rate is ", ""), ("{{terms.rateType}}", "i"),
         (". The APR shown assumes all disbursements occur on the scheduled dates.", "")],
        [("Credit reporting. ", "b"), ("Late payments, missed payments or other defaults may be reported to consumer reporting agencies.", "")],
    ]
    for parts in items:
        rich(doc.add_paragraph(style="List Number"), parts)

    doc.add_paragraph("6. Before you accept", style="Heading 2")
    for text in ["☐  I reviewed the loan cost summary and the disbursement schedule.",
                 "☐  I understand that I can compare this offer with federal student loans.",
                 "☐  I confirm that my contact information above is correct."]:
        para(doc, text, after=2)

    para(doc, after=10)
    sig = doc.add_table(rows=4, cols=2)
    no_borders(sig)
    widths(sig, [4.2, 2.6])
    cell_margins(sig, top=0, bottom=0, left=0, right=200)
    write(sig.cell(0, 0), "_" * 48)
    write(sig.cell(0, 1), "_" * 26)
    write(sig.cell(1, 0), "{{borrower.fullName}}, Borrower", size=8.5, color=GREY)
    write(sig.cell(1, 1), "Date", size=8.5, color=GREY)
    write(sig.cell(2, 0), "{{#hasCosigner}}" + "_" * 48)
    write(sig.cell(2, 1), "_" * 26)
    write(sig.cell(3, 0), "{{cosigner.fullName}}, Cosigner", size=8.5, color=GREY)
    write(sig.cell(3, 1), "Date{{/hasCosigner}}", size=8.5, color=GREY)

    para(doc, after=8)
    para(doc, "{{creditUnion.name}} · {{creditUnion.address}} · {{creditUnion.supportPhone}} · {{creditUnion.website}}. "
              "Federally insured by NCUA. Equal Opportunity Lender. This document is a synthetic sample created for a software demonstration.",
         size=7.5, color=GREY, italic=True)

    data = {
        "noticeDate": "December 14, 2026",
        "acceptBy": "January 13, 2027",
        "rightToCancelDeadline": "January 16, 2027",
        "applicationId": "SV-2026-04819",
        "program": {"name": "Undergraduate Fixed Rate", "cosignerReleaseMonths": 24},
        "creditUnion": {
            "name": "Summit Valley Credit Union",
            "address": "100 Ridge Road, Madison, WI 53703",
            "supportPhone": "(800) 555-0194",
            "website": "summitvalley.example",
            "logo": {"_type": "image", "source": "base64", "format": "png", "sizing": "fit-width", "width": 180, "data": logo},
        },
        "borrower": {
            "firstName": "Jordan",
            "fullName": "Jordan A. Rivera",
            "address": {"line1": "742 Evergreen Terrace, Apt 4B", "city": "Madison", "state": "WI", "zip": "53703"},
        },
        "school": {"name": "Midwest State University", "academicPeriod": "Fall 2026 – Spring 2027"},
        "terms": {
            "apr": "6.62%",
            "financeCharge": "$5,312.40",
            "amountFinanced": "$14,500.00",
            "totalOfPayments": "$19,812.40",
            "loanAmount": "$14,500.00",
            "interestRate": "6.49%",
            "rateType": "fixed",
            "repaymentTermMonths": 120,
            "repaymentOption": "Immediate repayment",
            "monthlyPayment": "$164.61",
            "originationFee": "$0.00",
            "firstPaymentDue": "February 15, 2027",
        },
        "disbursements": [
            {"date": "January 12, 2027", "term": "Spring 2027", "amount": "$7,250.00"},
            {"date": "August 24, 2027", "term": "Fall 2027", "amount": "$7,250.00"},
        ],
        "hasCosigner": True,
        "cosigner": {"fullName": "Maria L. Rivera", "relationship": "parent"},
    }
    meta = {
        "order": 1,
        "name": "Private loan approval disclosure",
        "category": "Origination · Approval",
        "description": "Two-page approval disclosure with a cost summary box, a disbursement table loop, a conditional cosigner section and a logo image field.",
    }
    return doc, data, meta


def adverse_action_notice():
    doc = Document()
    set_base_styles(doc, 10.5)
    letter_page(doc, margin=1.0)
    header_footer(doc, "{{creditUnion.name}}", "{{creditUnion.address}}", "Notice {{noticeId}}")

    para(doc, "{{noticeDate}}", after=12)
    for line in ["{{applicant.fullName}}", "{{applicant.address.line1}}",
                 "{{applicant.address.city}}, {{applicant.address.state}} {{applicant.address.zip}}"]:
        para(doc, line, after=0)
    para(doc, after=10)
    rich(para(doc, after=10), [("Re: ", "b"), ("Your application for a {{product}} (application {{applicationId}})", "")])
    para(doc, "Dear {{applicant.fullName}},", after=8)
    para(doc, "Thank you for applying to {{creditUnion.name}}. After careful review, we are unable to approve your application "
              "at this time. The principal reasons for our decision are:", after=4)
    para(doc, "{{p#reasons}}{{text}}{{/reasons}}", style="List Bullet", after=2)
    para(doc, after=4)

    rich(para(doc, after=4), [("{{#creditScore.used}}Your credit score. ", "b"),
                              ("Our decision was based in whole or in part on information obtained in a report from the consumer "
                               "reporting agency listed below. The credit score we used is shown here.", "")])
    score = doc.add_table(rows=4, cols=2)
    table_borders(score)
    cell_margins(score)
    widths(score, [2.6, 3.9])
    rows = [("Credit score", "{{creditScore.value}}"),
            ("Scores range from", "{{creditScore.rangeLow}} to {{creditScore.rangeHigh}}"),
            ("Date of score", "{{creditScore.date}}"),
            ("Key factors that adversely affected the score", "{{p#creditScore.keyFactors}}\u2022  {{text}}{{/creditScore.keyFactors}}")]
    for i, (k, v) in enumerate(rows):
        shade(score.cell(i, 0), "F4F6F8")
        write(score.cell(i, 0), k, bold=True, size=9.5)
        write(score.cell(i, 1), v, size=9.5)
    para(doc, "{{/creditScore.used}}", after=4)

    rich(para(doc, after=4), [("Consumer reporting agency. ", "b"),
                              ("{{bureau.name}}, {{bureau.address}}, {{bureau.phone}}. The reporting agency did not make this "
                               "decision and cannot explain why it was made. You have the right to a free copy of your report "
                               "if you request it within 60 days, and to dispute any inaccurate information.", "")])
    para(doc, "{{#canReapply}}You may apply again after {{reapplyAfter}}. A cosigner with established credit can improve your "
              "chance of approval.{{/canReapply}}", after=8)
    para(doc, "Sincerely,", after=18)
    para(doc, "{{officer.name}}", bold=True, after=0)
    para(doc, "{{officer.title}}, {{creditUnion.name}}", after=14)

    notice = doc.add_table(rows=1, cols=1)
    table_borders(notice, color="9AA5B1", size=4, inside=False)
    cell_margins(notice, top=80, bottom=80, left=120, right=120)
    shade(notice.cell(0, 0), "F4F6F8")
    write(notice.cell(0, 0), "NOTICE: ", bold=True, size=8)
    notice.cell(0, 0).paragraphs[0].add_run(
        "The Federal Equal Credit Opportunity Act prohibits creditors from discriminating against credit applicants on "
        "the basis of race, color, religion, national origin, sex, marital status, age (provided the applicant has the "
        "capacity to enter into a binding contract), because all or part of the applicant's income derives from any public "
        "assistance program, or because the applicant has in good faith exercised any right under the Consumer Credit "
        "Protection Act. The federal agency that administers compliance with this law concerning this creditor is "
        "{{regulator}}.").font.size = Pt(8)

    data = {
        "noticeDate": "December 14, 2026",
        "noticeId": "AAN-2026-11873",
        "applicationId": "SV-2026-05102",
        "product": "private education loan",
        "creditUnion": {"name": "Summit Valley Credit Union", "address": "100 Ridge Road, Madison, WI 53703"},
        "applicant": {"fullName": "Taylor M. Brooks",
                      "address": {"line1": "18 Lakeview Drive", "city": "Middleton", "state": "WI", "zip": "53562"}},
        "reasons": [
            {"text": "Limited credit experience"},
            {"text": "Insufficient income for the total obligations requested"},
            {"text": "Length of employment"},
        ],
        "creditScore": {
            "used": True,
            "value": 612,
            "rangeLow": 300,
            "rangeHigh": 850,
            "date": "December 9, 2026",
            "keyFactors": [{"text": "Short length of credit history"},
                           {"text": "High balance compared to credit limits"},
                           {"text": "Number of recent inquiries"}],
        },
        "bureau": {"name": "Example Credit Bureau, Inc.", "address": "P.O. Box 1000, Springfield, IL 62701",
                   "phone": "(800) 555-0123"},
        "canReapply": True,
        "reapplyAfter": "March 1, 2027",
        "officer": {"name": "Elena Vance", "title": "VP of Student Lending"},
        "regulator": "the National Credit Union Administration, Office of Consumer Financial Protection, 1775 Duke Street, Alexandria, VA 22314",
    }
    meta = {
        "order": 2,
        "name": "Adverse action notice",
        "category": "Origination · Decline",
        "description": "One-page decline letter with a repeated list of reasons, a conditional credit score table and fixed regulatory text.",
    }
    return doc, data, meta


def repayment_schedule():
    doc = Document()
    set_base_styles(doc, 10)
    letter_page(doc)
    header_footer(doc, "{{creditUnion.name}}", "Repayment schedule · Loan {{loanNumber}}",
                  "Generated {{generatedOn}} for {{borrower.fullName}}")
    doc.add_paragraph("Your repayment schedule", style="Heading 1")
    para(doc, "Loan {{loanNumber}} · {{program.name}}", size=11, color=GREY, after=8)
    summary = doc.add_table(rows=2, cols=4)
    table_borders(summary, color="122B4A", size=6)
    cell_margins(summary, top=60, bottom=60)
    widths(summary, [1.7, 1.7, 1.7, 1.7])
    for j, (k, v) in enumerate([("Principal", "{{summary.principal}}"), ("Interest rate", "{{summary.rate}}"),
                                ("Monthly payment", "{{summary.monthlyPayment}}"), ("Payoff date", "{{summary.payoffDate}}")]):
        shade(summary.cell(0, j), "E8EEF5")
        write(summary.cell(0, j), k, bold=True, size=8, color=NAVY)
        write(summary.cell(1, j), v, bold=True, size=12)
    para(doc, after=4)
    para(doc, "The table lists every scheduled payment. Amounts assume you pay on time and do not make extra payments. "
              "The header row repeats on every page.", size=9, color=GREY)
    t = doc.add_table(rows=3, cols=6)
    table_borders(t)
    cell_margins(t, top=30, bottom=30)
    widths(t, [0.5, 1.4, 1.2, 1.2, 1.2, 1.3])
    heads = ["#", "Due date", "Payment", "Principal", "Interest", "Balance"]
    for j, h in enumerate(heads):
        shade(t.cell(0, j), "122B4A")
        write(t.cell(0, j), h, bold=True, size=8.5, color=RGBColor(0xFF, 0xFF, 0xFF),
              align=WD_ALIGN_PARAGRAPH.RIGHT if j >= 2 else None)
    repeat_header(t.rows[0])
    cells = ["{{#payments}}{{n}}", "{{due}}", "{{payment}}", "{{principal}}", "{{interest}}", "{{balance}}{{/payments}}"]
    for j, c in enumerate(cells):
        write(t.cell(1, j), c, size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT if j >= 2 else None)
    for j in range(6):
        shade(t.cell(2, j), "F4F6F8")
    write(t.cell(2, 0), "Totals", bold=True, size=8.5)
    write(t.cell(2, 2), "{{summary.totalPaid}}", bold=True, size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT)
    write(t.cell(2, 3), "{{summary.principal}}", bold=True, size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT)
    write(t.cell(2, 4), "{{summary.totalInterest}}", bold=True, size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT)
    para(doc, after=6)
    para(doc, "Questions about your schedule? Call {{creditUnion.supportPhone}}. Synthetic sample created for a software demonstration.",
         size=8, color=GREY, italic=True)

    principal, rate, n = 9800.00, 0.0589, 36
    r = rate / 12
    pay = round(principal * r / (1 - (1 + r) ** -n), 2)
    bal, rows, tot_int = principal, [], 0.0
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for i in range(n):
        interest = round(bal * r, 2)
        p = round(min(pay - interest, bal), 2)
        if i == n - 1:
            p = round(bal, 2)
        bal = round(bal - p, 2)
        tot_int += interest
        m, y = (i + 1) % 12, 2027 + (i + 1) // 12
        rows.append({"n": i + 1, "due": f"{months[m]} 15, {y}", "payment": f"${p + interest:,.2f}",
                     "principal": f"${p:,.2f}", "interest": f"${interest:,.2f}", "balance": f"${bal:,.2f}"})
    data = {
        "generatedOn": "December 14, 2026",
        "loanNumber": "SV-L-778201",
        "creditUnion": {"name": "Summit Valley Credit Union", "supportPhone": "(800) 555-0194"},
        "borrower": {"fullName": "Jordan A. Rivera"},
        "program": {"name": "Refinance · Fixed 3-year"},
        "summary": {"principal": f"${principal:,.2f}", "rate": "5.89% fixed", "monthlyPayment": f"${pay:,.2f}",
                    "payoffDate": rows[-1]["due"], "totalInterest": f"${tot_int:,.2f}",
                    "totalPaid": f"${principal + tot_int:,.2f}"},
        "payments": rows,
    }
    meta = {
        "order": 3,
        "name": "Repayment schedule",
        "category": "Servicing · Statements",
        "description": "Multi-page payment table built from a 36-item array, with a header row that repeats on each page.",
    }
    return doc, data, meta


def main() -> None:
    logo = logo_png()
    builders = {
        "private-loan-disclosure": lambda: private_loan_disclosure(logo),
        "adverse-action-notice": adverse_action_notice,
        "repayment-schedule": repayment_schedule,
    }
    for template_id, build in builders.items():
        doc, data, meta = build()
        folder = TEMPLATES / template_id
        folder.mkdir(parents=True, exist_ok=True)
        doc.core_properties.author = "Template Studio demo"
        doc.core_properties.title = meta["name"]
        doc.save(folder / "template.docx")
        (folder / "sample-data.json").write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n")
        (folder / "meta.json").write_text(json.dumps(meta, indent=2, ensure_ascii=False) + "\n")
        print("wrote", folder)


if __name__ == "__main__":
    main()
