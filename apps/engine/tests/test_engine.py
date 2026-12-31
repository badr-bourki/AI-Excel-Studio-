import io

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.main import app
from app.planner import plan_from_prompt
from app.security import FormulaRejected, validate_formula
from app.templates import employees_plan

client = TestClient(app)


def test_health():
    body = client.get("/health").json()
    assert body["status"] == "ok"
    assert body["planner"] == "local"


def test_arabic_attendance_prompt_matches_template():
    result = plan_from_prompt("اصنع جدول حضور الموظفين لهذا الشهر", "ar")
    assert result.matched_template == "attendance"
    assert result.planner == "local"
    sheet = result.plan.sheets[0]
    assert "5" in sheet.computed_columns  # absence formula


def test_explicit_columns_prompt():
    result = plan_from_prompt("جدول جديد، الأعمدة: الاسم، الهاتف، المبلغ", "ar")
    headers = [c.header for c in result.plan.sheets[0].columns]
    assert headers == ["الاسم", "الهاتف", "المبلغ"]
    assert result.plan.sheets[0].totals_columns == [2]


def test_generate_real_xlsx_with_formulas_rtl_and_print():
    plan = employees_plan("ar")
    plan.sheets[0].rows = [
        [1, "موظف تجريبي", "AA000000", "الحالة المدنية", "متصرف",
         "0600000000", "2026-01-01", 5000, None],
        [2, "موظفة تجريبية", "BB111111", "التصديق على الإمضاء", "تقني",
         "0611111111", "2026-01-01", 4500, None],
    ]
    response = client.post("/api/workbooks/generate", json=plan.model_dump())
    assert response.status_code == 200
    wb = load_workbook(io.BytesIO(response.content))
    ws = wb.active
    assert ws.sheet_view.rightToLeft is True
    assert ws.freeze_panes == "A3"
    assert ws["A1"].value == "سجل الموظفين"
    assert ws["H5"].value == "=SUM(H3:H4)"  # totals row, live formula
    assert str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
    assert ws.page_setup.fitToWidth == 1
    assert ws.print_title_rows == "$1:$2"
    assert "&P" in ws.oddFooter.center.text


def test_dangerous_formula_rejected():
    for bad in ['=WEBSERVICE("http://evil.example")',
                '=HYPERLINK("http://evil.example","x")',
                "=IMPORTXML(A1)", "=CMD|'/C calc'!A0", "=FOO(A1)"]:
        try:
            validate_formula(bad)
            raise AssertionError(f"accepted {bad}")
        except FormulaRejected:
            pass
    plan = employees_plan("ar")
    plan.sheets[0].rows = [[1, '=WEBSERVICE("http://evil.example")'] + [None] * 7]
    response = client.post("/api/workbooks/generate", json=plan.model_dump())
    assert response.status_code == 422


def test_analyze_detects_duplicates_and_missing():
    plan = employees_plan("ar")
    row = [1, "أحمد", "AA1", "مصلحة", "منصب", "0600", "2026-01-01", 5000, None]
    plan.sheets[0].rows = [row, list(row),
                           [2, "سارة", None, "مصلحة", "منصب", None,
                            "2026-01-01", 4000, None]]
    generated = client.post("/api/workbooks/generate", json=plan.model_dump())
    response = client.post(
        "/api/workbooks/analyze",
        files={"file": ("test.xlsx", generated.content,
                        "application/vnd.openxmlformats-officedocument"
                        ".spreadsheetml.sheet")},
    )
    assert response.status_code == 200
    sheet = response.json()["sheets"][0]
    assert sheet["duplicate_rows"] == 1
    assert sheet["missing_cells"] >= 2
    assert sheet["data_rows"] == 3
