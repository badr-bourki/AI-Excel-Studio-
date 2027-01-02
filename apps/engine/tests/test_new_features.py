"""Tests for the 0.2.0 engine contract: templates with categories, edit
mode, xlsx import, image/PDF extraction, formula assistant, CSV/PDF
export, print settings, header colour, bold columns and real charts.
No network: the vision provider is faked at the _chat boundary."""
import io
import json
import zipfile

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app.main import app
from app.providers import OpenAICompatibleProvider
from app.schemas import ChartSpec, PrintSettings, WorkbookPlan
from app.templates import CATEGORIES, employees_plan, invoice_plan

client = TestClient(app)

PNG_1PX = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000a49444154789c6360000000020001e221bc330000000049454e44ae426082")

VALID_PLAN = {
    "operation": "create_workbook",
    "title": "جدول من صورة",
    "language": "ar",
    "sheets": [{
        "name": "البيانات",
        "columns": [
            {"header": "الاسم", "width": 24, "kind": "text", "options": None},
            {"header": "المبلغ", "width": 16, "kind": "currency",
             "options": None},
        ],
        "rows": [["أحمد", 1000], [None, None]],
        "rtl": True,
        "totals_columns": [1],
        "computed_columns": {},
        "totals_label": "المجموع",
    }],
}


# ------------------------------------------------------------ health/meta

def test_health_reports_version_and_vision(monkeypatch):
    monkeypatch.delenv("AI_PROVIDER", raising=False)
    body = client.get("/health").json()
    assert body["version"] == "0.3.1"
    assert body["vision"] is False
    monkeypatch.setenv("AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    assert client.get("/health").json()["vision"] is True


def test_templates_have_categories_covering_every_category():
    templates = client.get("/api/templates").json()["templates"]
    assert {t["category"] for t in templates} == set(CATEGORIES)
    ids = {t["id"] for t in templates}
    # Moroccan administration set + one per other category.
    assert {"complaints", "licenses", "meetings", "assets",
            "monthly_stats", "invoice", "student_grades", "sales_orders",
            "personal_budget", "project_tasks", "summary_report",
            "employees", "attendance", "correspondence",
            "inventory"} <= ids
    for template in templates:
        assert set(template) == {"id", "category", "name_ar",
                                 "description_ar", "keywords", "plan"}
        WorkbookPlan.model_validate(template["plan"])  # every plan is valid


def test_new_template_generates_real_xlsx():
    templates = client.get("/api/templates").json()["templates"]
    complaints = next(t for t in templates if t["id"] == "complaints")
    assert complaints["category"] == "administration"
    response = client.post("/api/workbooks/generate",
                           json=complaints["plan"])
    assert response.status_code == 200
    ws = load_workbook(io.BytesIO(response.content)).active
    assert ws["A1"].value == "تتبع الشكايات"
    # Processing-days computed column is a live formula.
    assert str(ws["J3"].value).startswith("=IF(")


# -------------------------------------------------------------- edit mode

def _edit(prompt, plan=None):
    plan = plan or employees_plan("ar").model_dump()
    return client.post("/api/plan", json={
        "prompt": prompt, "language": "ar", "current_plan": plan})


def test_local_edit_adds_named_column():
    response = _edit("أضف عمود رقم الحساب البنكي")
    assert response.status_code == 200
    body = response.json()
    headers = [c["header"] for c in body["plan"]["sheets"][0]["columns"]]
    assert headers[-1] == "رقم الحساب البنكي"
    assert body["planner"] == "local"


def test_local_edit_adds_explicit_columns_rows_and_renames():
    response = _edit("الأعمدة: البريد الإلكتروني، المبلغ الإضافي")
    headers = [c["header"]
               for c in response.json()["plan"]["sheets"][0]["columns"]]
    assert headers[-2:] == ["البريد الإلكتروني", "المبلغ الإضافي"]

    before = len(employees_plan("ar").sheets[0].rows)
    response = _edit("أضف 5 صفوف وغيّر العنوان إلى سجل الأعوان")
    body = response.json()
    assert body["plan"]["title"] == "سجل الأعوان"
    assert len(body["plan"]["sheets"][0]["rows"]) == before + 5


def test_local_edit_unknown_is_honest_and_unchanged():
    plan = employees_plan("ar").model_dump()
    response = _edit("رتّب الجدول حسب الأجر تنازليًا واحذف المكرر", plan)
    body = response.json()
    assert body["plan"]["title"] == plan["title"]
    assert body["plan"]["sheets"] == plan["sheets"]
    assert "لم يفهم" in body["explanation"]


def test_provider_edit_sends_current_plan(monkeypatch):
    monkeypatch.setenv("AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    captured = {}

    def fake_chat(self, messages):
        captured["messages"] = messages
        updated = json.loads(json.dumps(VALID_PLAN))
        updated["title"] = "جدول معدّل"
        return json.dumps(updated)

    monkeypatch.setattr(OpenAICompatibleProvider, "_chat", fake_chat)
    response = _edit("غيّر العنوان")
    assert response.status_code == 200
    assert response.json()["planner"] == "gemini"
    assert response.json()["plan"]["title"] == "جدول معدّل"
    user_content = captured["messages"][1]["content"]
    assert "سجل الموظفين" in user_content  # current plan was sent
    assert "غيّر العنوان" in user_content


# ------------------------------------------------------------- xlsx import

def _xlsx_bytes(build) -> bytes:
    wb = Workbook()
    build(wb)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def test_import_multi_sheet_with_title_row_and_formulas():
    def build(wb):
        ws = wb.active
        ws.title = "الموظفون"
        ws.merge_cells("A1:C1")
        ws["A1"] = "سجل تجريبي"
        for i, header in enumerate(["الاسم", "المبلغ", "المضاعف"], 1):
            ws.cell(row=2, column=i, value=header)
        ws.append(["أحمد", 1000, "=B3*2"])
        ws.append(["سارة", 500, "=B4*2"])
        ws2 = wb.create_sheet("ثانية")
        ws2.append(["المنتج", "الكمية"])
        ws2.append(["ورق", 10])

    response = client.post(
        "/api/workbooks/import",
        files={"file": ("test.xlsx", _xlsx_bytes(build),
                        "application/octet-stream")})
    assert response.status_code == 200
    plan = response.json()["plan"]
    assert plan["title"] == "سجل تجريبي"  # merged title row, not data
    assert [s["name"] for s in plan["sheets"]] == ["الموظفون", "ثانية"]
    first = plan["sheets"][0]
    assert [c["header"] for c in first["columns"]] == \
        ["الاسم", "المبلغ", "المضاعف"]
    assert first["rows"][0] == ["أحمد", 1000, "=B3*2"]  # formula kept as text
    assert first["columns"][1]["kind"] == "currency"
    assert plan["sheets"][1]["rows"] == [["ورق", 10]]


def test_import_roundtrip_recognises_totals_row():
    plan = employees_plan("ar")
    plan.sheets[0].rows = [[1, "أحمد", "AA1", "مصلحة", "منصب", "0600",
                            "2026-01-01", 5000, None]]
    generated = client.post("/api/workbooks/generate",
                            json=plan.model_dump())
    response = client.post(
        "/api/workbooks/import",
        files={"file": ("gen.xlsx", generated.content,
                        "application/octet-stream")})
    imported = response.json()["plan"]
    assert imported["title"] == "سجل الموظفين"
    assert len(imported["sheets"][0]["rows"]) == 1  # totals not duplicated
    assert imported["sheets"][0]["totals_columns"] == [7]


def test_import_rejects_non_xlsx():
    response = client.post(
        "/api/workbooks/import",
        files={"file": ("fake.xlsx", b"not a zip", "application/octet-stream")})
    assert response.status_code == 422
    assert response.json()["code"] == "invalid_workbook"


# --------------------------------------------------------- image extraction

def _post_image(data=PNG_1PX, consent="true", name="a.png"):
    return client.post(
        "/api/extract/image",
        files=[("files", (name, data, "image/png"))],
        data={"language": "ar", "consent": consent})


def test_image_requires_consent(monkeypatch):
    monkeypatch.delenv("AI_PROVIDER", raising=False)
    response = _post_image(consent="false")
    assert response.status_code == 422
    assert response.json()["code"] == "consent_required"


def test_image_without_vision_provider_is_honest_503(monkeypatch):
    monkeypatch.delenv("AI_PROVIDER", raising=False)
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    response = _post_image()
    assert response.status_code == 503
    body = response.json()
    assert body["code"] == "vision_not_configured"
    assert "Gemini" in body["message"]


def test_image_wrong_file_type_rejected(monkeypatch):
    monkeypatch.setenv("AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    response = _post_image(data=b"plain text, not an image", name="a.png")
    assert response.status_code == 422
    assert response.json()["code"] == "invalid_image"


def test_image_extraction_with_fake_provider(monkeypatch):
    monkeypatch.setenv("AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    captured = {}

    def fake_chat(self, messages):
        captured["messages"] = messages
        return json.dumps(VALID_PLAN)

    monkeypatch.setattr(OpenAICompatibleProvider, "_chat", fake_chat)
    response = _post_image()
    assert response.status_code == 200
    body = response.json()
    assert body["planner"] == "gemini"
    assert body["plan"]["title"] == "جدول من صورة"
    assert "فارغة" in body["explanation"]  # unreadable cells stay empty
    content = captured["messages"][1]["content"]
    image_parts = [p for p in content if p["type"] == "image_url"]
    assert len(image_parts) == 1
    assert image_parts[0]["image_url"]["url"].startswith(
        "data:image/png;base64,")


# ----------------------------------------------------------- pdf extraction

def _digital_pdf() -> bytes:
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer)
    table = Table([["Name", "Amount", "Rate"],
                   ["Ahmed", "1 234,56", "20%"],
                   ["Sara", "500", "10%"]])
    table.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
    doc.build([table])
    return buffer.getvalue()


def test_pdf_extract_digital_table():
    response = client.post(
        "/api/extract/pdf",
        files={"file": ("table.pdf", _digital_pdf(), "application/pdf")},
        data={"language": "en"})
    assert response.status_code == 200
    body = response.json()
    assert body["planner"] == "pdf-local"
    sheet = body["plan"]["sheets"][0]
    assert [c["header"] for c in sheet["columns"]] == \
        ["Name", "Amount", "Rate"]
    assert sheet["rows"] == [["Ahmed", 1234.56, 0.2], ["Sara", 500, 0.1]]


def test_pdf_extract_scanned_is_honest_422():
    from reportlab.pdfgen import canvas

    buffer = io.BytesIO()
    pdf = canvas.Canvas(buffer)
    pdf.rect(100, 100, 200, 100)  # drawing only: no text layer at all
    pdf.showPage()
    pdf.save()
    response = client.post(
        "/api/extract/pdf",
        files={"file": ("scan.pdf", buffer.getvalue(), "application/pdf")},
        data={"language": "ar"})
    assert response.status_code == 422
    body = response.json()
    assert body["code"] == "no_table_found"
    assert "صورة إلى Excel" in body["message"]


def test_pdf_extract_rejects_bad_signature_and_pages():
    response = client.post(
        "/api/extract/pdf",
        files={"file": ("x.pdf", b"not a pdf", "application/pdf")},
        data={"language": "ar"})
    assert response.status_code == 422
    assert response.json()["code"] == "invalid_pdf"

    response = client.post(
        "/api/extract/pdf",
        files={"file": ("table.pdf", _digital_pdf(), "application/pdf")},
        data={"language": "en", "pages": "9"})
    assert response.status_code == 422
    assert response.json()["code"] == "invalid_pages"


# --------------------------------------------------------- formula assistant

def _formula(prompt, columns=None, language="ar"):
    return client.post("/api/formula", json={
        "prompt": prompt, "language": language,
        "columns": columns or []}).json()


def test_formula_sum_uses_named_column():
    body = _formula("مجموع عمود الأجر الشهري",
                    ["الاسم الكامل", "الأجر الشهري (درهم)"])
    assert body["formula"] == "=SUM(B2:B100)"
    assert body["safe"] is True
    assert body["planner"] == "local"


def test_formula_vat_and_age_and_count_if():
    assert _formula("المبلغ مع ضريبة القيمة المضافة",
                    ["المبلغ"])["formula"] == "=ROUND(A2*1.2,2)"
    assert _formula("مبلغ الضريبة فقط بنسبة 10%",
                    ["المبلغ"])["formula"] == "=ROUND(A2*10%,2)"
    assert _formula("العمر من تاريخ الميلاد",
                    ["تاريخ الميلاد"])["formula"] == \
        '=DATEDIF(A2,TODAY(),"Y")'
    assert _formula("عدد بشرط الحالة «قيد المعالجة»",
                    ["الحالة"])["formula"] == \
        '=COUNTIF(A2:A100,"قيد المعالجة")'


def test_formula_dangerous_refused_and_unknown_honest():
    body = _formula("صيغة تجلب بيانات من رابط خارجي hyperlink")
    assert body["formula"] == ""
    assert body["safe"] is False
    body = _formula("شيء غامض تمامًا لا علاقة له")
    assert body["formula"] == ""
    assert body["explanation"]  # honest guidance instead of a guess


# ------------------------------------------------------- print/chart/style

def test_print_settings_header_color_and_bold_applied():
    plan = employees_plan("ar")
    plan.print_settings = PrintSettings(
        paper_size="A3", orientation="landscape", margin="narrow",
        repeat_headers=False, page_numbers=False, header_date=True,
        header_title=True)
    plan.sheets[0].header_color = "#1D4ED8"
    plan.sheets[0].bold_columns = [1]
    plan.sheets[0].rows = [[1, "أحمد"] + [None] * 7]
    response = client.post("/api/workbooks/generate",
                           json=plan.model_dump())
    assert response.status_code == 200
    ws = load_workbook(io.BytesIO(response.content)).active
    assert str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A3)
    assert ws.page_setup.orientation == "landscape"
    assert ws.page_setup.fitToWidth == 1
    assert ws.page_margins.left == 0.25
    assert ws.print_title_rows is None
    assert not (ws.oddFooter.center.text or "")
    assert ws.oddHeader.left.text  # header date present
    assert ws.oddHeader.center.text == "سجل الموظفين"
    assert ws["A2"].fill.fgColor.rgb.endswith("1D4ED8")
    assert ws["B3"].font.bold is True
    assert ws["A3"].font.bold is not True


def test_chart_written_into_xlsx():
    plan = employees_plan("ar")
    plan.sheets[0].rows = [
        [1, "أحمد", None, "الحالة المدنية", None, None, None, 5000, None],
        [2, "سارة", None, "التصديق", None, None, None, 4500, None],
    ]
    plan.chart = ChartSpec(sheet_index=0, type="bar", category_column=1,
                           value_column=7, title="الأجور")
    response = client.post("/api/workbooks/generate",
                           json=plan.model_dump())
    assert response.status_code == 200
    names = zipfile.ZipFile(io.BytesIO(response.content)).namelist()
    assert any(name.startswith("xl/charts/") for name in names)


# ------------------------------------------------------------------ exports

def test_csv_export_bom_headers_and_formula_text():
    plan = invoice_plan("ar")
    plan.sheets[0].rows = [["خدمة", 2, 1000, 0.2, None, None, None]]
    response = client.post("/api/workbooks/export/csv", json={
        "plan": plan.model_dump(), "sheet_index": 0})
    assert response.status_code == 200
    assert response.content.startswith(b"\xef\xbb\xbf")  # UTF-8 BOM
    text = response.content.decode("utf-8-sig")
    lines = text.strip().splitlines()
    assert lines[0].startswith("الوصف,الكمية")
    assert "خدمة,2,1000,0.2" in lines[1]
    assert "=IF(" in lines[1]  # computed formula kept as text
    assert lines[2].startswith("المجموع")
    assert "=SUM(E2:E2)" in lines[2]

    bad = client.post("/api/workbooks/export/csv", json={
        "plan": plan.model_dump(), "sheet_index": 5})
    assert bad.status_code == 422
    assert bad.json()["code"] == "invalid_sheet"


def test_pdf_export_real_pdf_with_computed_values():
    plan = invoice_plan("ar")
    plan.sheets[0].rows = [["خدمة", 2, 1000, 0.2, None, None, None]]
    response = client.post("/api/workbooks/export/pdf", json={
        "plan": plan.model_dump()})
    assert response.status_code == 200
    assert response.content.startswith(b"%PDF")
    import pdfplumber
    with pdfplumber.open(io.BytesIO(response.content)) as pdf:
        text = pdf.pages[0].extract_text() or ""
    # Computed TTC (2 x 1000 x 1.2) is shown as a value, not a formula.
    assert "2,400.00" in text
    assert "=IF" not in text
