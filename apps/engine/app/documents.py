"""Official-style document templates filled from table rows (v0.3).

Certificate / letter / simple minutes with an editable letterhead,
automatic numbering and Arabic PDF output (one combined file, one
document per page). These are helper templates for the user to review
and sign; the tool claims no legal or official status for them.
Placeholders in a custom body use {column header} and are filled from
the row; unknown placeholders stay visible so mistakes are obvious.
"""
import io
import re
from datetime import date

from .exporters import (PdfExportUnavailable, _paragraph_text,
                        _register_fonts)
from .schemas import DocumentRequest

TITLES = {"certificate": "شهادة", "letter": "مراسلة إدارية",
          "minutes": "محضر اجتماع"}

_DEFAULT_BODIES = {
    "certificate": (
        "يشهد الموقّع أسفله بأن السيد(ة): {الاسم الكامل}، "
        "الحامل(ة) لبطاقة التعريف الوطنية رقم: {رقم البطاقة الوطنية}، "
        "القاطن(ة) بـ: {العنوان}.\n"
        "وقد سُلّمت له(ها) هذه الشهادة بناءً على طلبه(ها) "
        "للإدلاء بها عند الحاجة."),
    "letter": (
        "سلام تام بوجود مولانا الإمام،\n"
        "وبعد، يشرفني أن أوافيكم بـ: {الموضوع}.\n"
        "وتفضلوا بقبول فائق عبارات التقدير والاحترام."),
    "minutes": (
        "انعقد اجتماع بتاريخ {التاريخ} بمقر الملحقة الإدارية، "
        "بحضور السيدات والسادة المذكورين في الجدول المرفق، "
        "وتم التداول في النقط المدرجة في جدول الأعمال.\n"
        "واختُتم الاجتماع بتسجيل التوصيات المتفق عليها."),
}


def _fill(template: str, headers: list[str], row: list) -> str:
    values = {h: ("" if i >= len(row) or row[i] is None else str(row[i]))
              for i, h in enumerate(headers)}
    # Friendly aliases so default bodies work with shorter headers too.
    for alias, targets in {
            "الاسم الكامل": ["الاسم", "الاسم والنسب"],
            "رقم البطاقة الوطنية": ["البطاقة الوطنية", "CIN"],
            "العنوان": ["الحي"]}.items():
        if alias not in values:
            for target in targets:
                if target in values:
                    values[alias] = values[target]
                    break
    return re.sub(r"\{([^{}]+)\}",
                  lambda m: values.get(m.group(1).strip(), m.group(0)),
                  template)


def build_documents_text(request: DocumentRequest) -> list[dict]:
    """Previewable text of every document (also what the PDF renders)."""
    sheet = request.plan.sheets[request.sheet_index]
    headers = [c.header for c in sheet.columns]
    indexes = list(range(len(sheet.rows))) if request.all_rows \
        else [i for i in request.row_indexes if 0 <= i < len(sheet.rows)]
    if not indexes:
        indexes = [0] if sheet.rows else []
    body_template = request.body.strip() or _DEFAULT_BODIES[request.template]
    today = date.today()
    documents = []
    for offset, row_idx in enumerate(indexes):
        row = sheet.rows[row_idx] if sheet.rows else []
        number = f"{request.start_number + offset:04d}/{today.year}"
        documents.append({
            "number": number,
            "title": TITLES[request.template],
            "subject": request.subject,
            "body": _fill(body_template, headers, row),
            "row_index": row_idx,
            "date": today.isoformat(),
        })
    return documents


def build_documents_pdf(request: DocumentRequest) -> bytes:
    fonts = _register_fonts()
    if fonts["arabic"] is None:
        raise PdfExportUnavailable(
            "تعذّر توليد PDF عربي لعدم توفر خط عربي في المحرك")
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate,
                                    Spacer)

    head = request.letterhead
    letterhead_lines = [line for line in
                        [head.kingdom, head.region, head.annex, head.service]
                        if line.strip()]

    def style(name, size, bold=False, align=TA_RIGHT, leading=None):
        return ParagraphStyle(
            name, fontName=fonts["arabic_bold" if bold else "arabic"],
            fontSize=size, leading=leading or size * 1.9, alignment=align)

    def para(text, st, bold=False):
        return Paragraph(_paragraph_text(text, fonts, bold), st)

    story = []
    documents = build_documents_text(request)
    for i, doc in enumerate(documents):
        if i:
            story.append(PageBreak())
        for line in letterhead_lines:
            story.append(para(line, style("lh", 13, bold=True,
                                          align=TA_CENTER), bold=True))
        story.append(Spacer(1, 6 * mm))
        meta = f"رقم: {doc['number']}"
        if head.city.strip():
            meta += f"    {head.city.strip()} في: {doc['date']}"
        else:
            meta += f"    التاريخ: {doc['date']}"
        story.append(para(meta, style("meta", 11)))
        story.append(Spacer(1, 4 * mm))
        story.append(para(doc["title"], style("title", 18, bold=True,
                                              align=TA_CENTER), bold=True))
        if doc["subject"].strip():
            story.append(Spacer(1, 2 * mm))
            story.append(para(f"الموضوع: {doc['subject']}",
                              style("subject", 12, bold=True), bold=True))
        story.append(Spacer(1, 6 * mm))
        for block in doc["body"].split("\n"):
            if block.strip():
                story.append(para(block.strip(), style("body", 13)))
                story.append(Spacer(1, 3 * mm))
        # Row details table-like lines help the signer verify the data.
        sheet = request.plan.sheets[request.sheet_index]
        row = sheet.rows[doc["row_index"]] if sheet.rows else []
        details = [f"{c.header}: {row[j]}" for j, c in enumerate(sheet.columns)
                   if j < len(row) and row[j] not in (None, "")]
        if details:
            story.append(Spacer(1, 4 * mm))
            for line in details:
                story.append(para(line, style("detail", 11)))
        story.append(Spacer(1, 12 * mm))
        signatory = request.signatory.strip() or "التوقيع"
        story.append(para(signatory, style("sign", 12, bold=True), bold=True))
        story.append(Spacer(1, 10 * mm))
        story.append(para(
            "وثيقة مُعدّة بمساعدة AI Excel Studio، تُراجع وتُوقّع من طرف "
            "المسؤول قبل أي استعمال رسمي.",
            style("note", 9)))

    buffer = io.BytesIO()
    SimpleDocTemplate(
        buffer, pagesize=A4, rightMargin=20 * mm, leftMargin=20 * mm,
        topMargin=18 * mm, bottomMargin=18 * mm,
        title=TITLES[request.template],
        author="AI Excel Studio").build(story)
    return buffer.getvalue()
