"""v0.3: merge/match/clean, pivot/monthly, deadlines, documents, PWA files."""
import io
import json
from datetime import date
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app.data_tools import (clean_plan, deadline_report, match_plans,
                            merge_plans, monthly_report, normalize_phone_ma,
                            pivot_report)
from app.documents import build_documents_pdf, build_documents_text
from app.importer import import_csv
from app.main import app
from app.schemas import (ColumnSpec, DocumentRequest, Letterhead, SheetSpec,
                         WorkbookPlan)

client = TestClient(app)
ROOT = Path(__file__).resolve().parents[3]


def plan(rows, headers=("الاسم الكامل", "رقم الهاتف", "الحي", "المبلغ"),
         kinds=("text", "text", "text", "currency")):
    return WorkbookPlan(title="اختبار", language="ar", sheets=[SheetSpec(
        name="البيانات", rtl=True,
        columns=[ColumnSpec(header=h, kind=k)
                 for h, k in zip(headers, kinds)],
        rows=rows)])


def xlsx_bytes(headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def test_merge_aligns_synonym_columns_and_source():
    a = plan([["أحمد", "0612345678", "السلام", 100]])
    b = WorkbookPlan(title="ب", language="ar", sheets=[SheetSpec(
        name="ورقة", rtl=True,
        columns=[ColumnSpec(header="الاسم"), ColumnSpec(header="الهاتف"),
                 ColumnSpec(header="الحالة")],
        rows=[["سارة", "0698765432", "قيد المعالجة"]])])
    merged, report = merge_plans([("a.xlsx", a), ("b.xlsx", b)])
    headers = [c.header for c in merged.sheets[0].columns]
    assert headers == ["الاسم الكامل", "رقم الهاتف", "الحي", "المبلغ",
                       "الحالة", "المصدر"]
    assert report["total_rows"] == 2
    assert merged.sheets[0].rows[1][0] == "سارة"
    assert merged.sheets[0].rows[1][5] == "b.xlsx"


def test_merge_endpoint_xlsx_and_csv():
    res = client.post("/api/data/merge", files=[
        ("files", ("a.xlsx", xlsx_bytes(
            ["الاسم", "الهاتف"], [["أحمد", "0612345678"]]),
         "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
        ("files", ("b.csv", "الاسم الكامل;رقم الهاتف\nسارة;0698765432\n"
                             .encode("utf-8"), "text/csv")),
    ])
    assert res.status_code == 200
    body = res.json()
    assert body["report"]["total_rows"] == 2
    assert len(body["plan"]["sheets"][0]["rows"]) == 2


def test_import_csv_semicolon_and_numbers():
    imported = import_csv("الاسم;المبلغ\nأحمد;150,5\n".encode("utf-8"),
                          filename="x.csv")
    assert imported.sheets[0].rows[0] == ["أحمد", 150.5]


def test_match_adds_columns_and_reports_unmatched():
    main = plan([["أحمد", "0612345678", "السلام", 100],
                 ["خالد", "0600000000", "النور", 50]])
    lookup = WorkbookPlan(title="مرجع", language="ar", sheets=[SheetSpec(
        name="مرجع", rtl=True,
        columns=[ColumnSpec(header="الهاتف"), ColumnSpec(header="الحالة")],
        rows=[["06 12 34 56 78", "منجز"]])])
    out, report = match_plans(main, 0, lookup, 0, key_column=1,
                              lookup_key_column=0)
    assert report["matched_rows"] == 1
    assert report["unmatched_keys"] == ["0600000000"]
    assert out.sheets[0].columns[-1].header == "الحالة"
    assert out.sheets[0].rows[0][-1] == "منجز"


def test_clean_phone_date_dedupe_and_cin_warning():
    dirty = WorkbookPlan(title="قذر", language="ar", sheets=[SheetSpec(
        name="بيانات", rtl=True,
        columns=[ColumnSpec(header="الاسم الكامل"),
                 ColumnSpec(header="رقم الهاتف"),
                 ColumnSpec(header="رقم البطاقة الوطنية"),
                 ColumnSpec(header="تاريخ الإيداع", kind="date")],
        rows=[["  أحمد   العلوي ", "+212612345678", "AB123456",
               "05/01/2026"],
              ["أحمد العلوي", "0612345678", "AB123456", "2026-01-05"],
              ["سارة", "123", "XYZ", "غير تاريخ"]])])
    out, report = clean_plan(dirty, 0)
    rows = out.sheets[0].rows
    assert rows[0] == ["أحمد العلوي", "0612345678", "AB123456",
                       "2026-01-05"]
    assert report["duplicates_removed"] == 1
    assert len(rows) == 2
    assert report["invalid_phones"][0]["value"] == "123"
    assert report["suspicious_cin"][0]["value"] == "XYZ"
    assert report["invalid_dates"]
    assert normalize_phone_ma("00212612345678") == ("0612345678", True)


def test_pivot_counts_sums_and_report_sheet():
    data = plan([["أ", "06", "السلام", 100], ["ب", "06", "السلام", 300],
                 ["ج", "06", "النور", 50]])
    report = pivot_report(data, 0, group_column=2, value_column=3)
    top = report["groups"][0]
    assert top == {"label": "السلام", "count": 2, "percent": 66.7,
                   "sum": 400.0, "average": 200.0}
    assert report["report_sheet"]["name"].startswith("تقرير")
    assert report["report_sheet"]["rows"][0][1] == 2


def test_monthly_summary():
    data = WorkbookPlan(title="شهري", language="ar", sheets=[SheetSpec(
        name="بيانات", rtl=True,
        columns=[ColumnSpec(header="تاريخ الإيداع", kind="date"),
                 ColumnSpec(header="المبلغ", kind="currency")],
        rows=[["2026-01-05", 100], ["15/01/2026", 200],
              ["2026-02-01", 50], ["خاطئ", 10]])])
    report = monthly_report(data, 0, date_column=0, value_column=1)
    assert [g["label"] for g in report["groups"]] == ["2026-01", "2026-02"]
    assert report["groups"][0]["sum"] == 300.0
    assert report["invalid_dates"] == 1


def test_deadlines_statuses_colors_and_todo_order():
    data = WorkbookPlan(title="آجال", language="ar", sheets=[SheetSpec(
        name="طلبات", rtl=True,
        columns=[ColumnSpec(header="رقم الطلب"),
                 ColumnSpec(header="تاريخ الإيداع", kind="date"),
                 ColumnSpec(header="الحالة")],
        rows=[["1", "2026-01-01", "قيد المعالجة"],
              ["2", "2026-01-19", "قيد المعالجة"],
              ["3", "2026-01-01", "منجز"],
              ["4", "2026-01-25", "قيد المعالجة"]])])
    out, report = deadline_report(data, 0, date_column=1, days=15,
                                  status_column=2, warn_days=3,
                                  today=date(2026, 1, 31))
    sheet = out.sheets[0]
    states = [r[-1] for r in sheet.rows]
    assert states == ["متأخر", "قريب", "منجز", "في الأجل"]
    assert sheet.row_fills[0] == "FEE2E2"
    assert sheet.row_fills[1] == "FEF3C7"
    assert sheet.row_fills[2] == "D1FAE5"
    assert [i["label"] for i in report["todo"]] == ["1", "2", "4"]
    assert sheet.rows[0][-3] == "2026-01-16"
    assert sheet.rows[0][-2] == -15


def test_deadline_colors_survive_xlsx_export():
    data = WorkbookPlan(title="آجال", language="ar", sheets=[SheetSpec(
        name="طلبات", rtl=True,
        columns=[ColumnSpec(header="رقم الطلب"),
                 ColumnSpec(header="تاريخ الإيداع", kind="date")],
        rows=[["1", "2026-01-01"]])])
    out, _report = deadline_report(data, 0, date_column=1, days=15,
                                   today=date(2026, 1, 31))
    res = client.post("/api/workbooks/generate", json=out.model_dump())
    assert res.status_code == 200
    wb = load_workbook(io.BytesIO(res.content))
    fill = wb.active.cell(row=3, column=1).fill
    assert fill.fgColor.rgb.endswith("FEE2E2")


def _document_request(**kwargs):
    data = WorkbookPlan(title="شهادات", language="ar", sheets=[SheetSpec(
        name="بيانات", rtl=True,
        columns=[ColumnSpec(header="الاسم الكامل"),
                 ColumnSpec(header="رقم البطاقة الوطنية"),
                 ColumnSpec(header="العنوان")],
        rows=[["أحمد العلوي", "AB123456", "حي السلام"],
              ["سارة بناني", "CD789012", "حي النور"]])])
    return DocumentRequest(
        plan=data, template="certificate",
        letterhead=Letterhead(region="عمالة الدار البيضاء",
                              annex="الملحقة الإدارية السلام",
                              city="الدار البيضاء"),
        **kwargs)


def test_document_preview_fills_fields_and_numbers():
    docs = build_documents_text(_document_request(all_rows=True,
                                                  start_number=7))
    assert len(docs) == 2
    assert docs[0]["number"].startswith("0007/")
    assert docs[1]["number"].startswith("0008/")
    assert "أحمد العلوي" in docs[0]["body"]
    assert "AB123456" in docs[0]["body"]


def test_document_pdf_is_real_pdf():
    pdf = build_documents_pdf(_document_request(all_rows=True))
    assert pdf.startswith(b"%PDF")
    assert len(pdf) > 3000
    res = client.post("/api/documents/generate",
                      json=_document_request(row_indexes=[0]).model_dump())
    assert res.status_code == 200
    assert res.content.startswith(b"%PDF")


def test_pwa_manifest_and_icons_exist():
    manifest = json.loads(
        (ROOT / "apps/web/public/manifest.webmanifest")
        .read_text(encoding="utf-8"))
    assert manifest["name"] == "AI Excel Studio"
    sizes = {icon["sizes"] for icon in manifest["icons"]}
    assert {"192x192", "512x512"} <= sizes
    for icon in manifest["icons"]:
        path = ROOT / "apps/web/public" / icon["src"].lstrip("/")
        assert path.is_file() and path.stat().st_size > 500
    sw = (ROOT / "apps/web/public/sw.js").read_text(encoding="utf-8")
    assert "/api/" in sw  # API responses are explicitly never cached


def test_health_reports_v03():
    body = client.get("/health").json()
    assert body["version"] == "0.3.2"


# ------------------------------------------------------- Badr's additions

def test_formula_explain_and_diagnose_errors():
    from app.formula_assistant import explain_formula

    res = explain_formula("=VLOOKUP(A2,الحالات!A:B,2) #N/A", "ar", [],
                          ["الطلبات"])
    assert "#N/A" in res.explanation
    assert "FALSE" in res.explanation
    assert res.formula.startswith("=IFERROR(VLOOKUP")
    res2 = explain_formula("=SUM(B2:B10)/COUNT(B2:B10)", "ar")
    assert "SUM" in res2.explanation and "IFERROR" in res2.formula
    res3 = explain_formula("=A2/B2 #DIV/0!", "ar")
    assert "قسمة على صفر" in res3.explanation or "#DIV/0!" in res3.explanation
    res4 = explain_formula("=SUM(B2;B10)", "ar")
    assert "فاصلة منقوطة" in res4.explanation


def test_countif_numeric_condition_and_lookup_suggestion():
    from app.formula_assistant import suggest_formula

    res = suggest_formula("عدد الموظفين الذين راتبهم أكبر من 4000", "ar",
                          ["الاسم", "الراتب"])
    assert res.formula == '=COUNTIF(B2:B100,">4000")'
    res2 = suggest_formula("ابحث في ورقة أخرى عن الحالة برقم الطلب", "ar",
                           ["رقم الطلب"], ["الطلبات", "الحالات"])
    assert res2.formula.startswith("=XLOOKUP(A2,'الحالات'!")
    res3 = suggest_formula("VLOOKUP للحالة من ورقة أخرى", "ar",
                           ["رقم الطلب"], ["الطلبات", "الحالات"])
    assert "VLOOKUP" in res3.formula and "IFERROR" in res3.formula


def test_print_area_footer_and_sheet_protection():
    data = plan([["أحمد", "0612345678", "السلام", 100]])
    from app.schemas import PrintSettings
    data.print_settings = PrintSettings(
        print_area="A1:D5", institution_footer="الملحقة الإدارية السلام")
    data.sheets[0].protected = True
    res = client.post("/api/workbooks/generate", json=data.model_dump())
    assert res.status_code == 200
    wb = load_workbook(io.BytesIO(res.content))
    ws = wb.active
    assert ws.print_area == "'البيانات'!$A$1:$D$5" or "A1" in str(ws.print_area)
    assert "الملحقة" in (ws.oddFooter.right.text or "")
    assert ws.protection.sheet is True


def test_split_by_column_sheets_and_zip():
    import zipfile

    data = plan([["أ", "06", "السلام", 100], ["ب", "06", "النور", 50],
                 ["ج", "06", "السلام", 70]])
    res = client.post("/api/data/split", json={
        "plan": data.model_dump(), "sheet_index": 0, "column": 2,
        "mode": "sheets"})
    assert res.status_code == 200
    wb = load_workbook(io.BytesIO(res.content))
    assert set(wb.sheetnames) == {"السلام", "النور"}
    res2 = client.post("/api/data/split", json={
        "plan": data.model_dump(), "sheet_index": 0, "column": 2,
        "mode": "zip"})
    assert res2.status_code == 200
    names = zipfile.ZipFile(io.BytesIO(res2.content)).namelist()
    assert len(names) == 2 and all(n.endswith(".xlsx") for n in names)


def test_new_templates_exist_and_compute():
    from app.templates import TEMPLATES

    for key in ("payroll", "leaves", "contracts", "procurement"):
        assert key in TEMPLATES
        built = TEMPLATES[key]["builder"]("ar")
        assert built.sheets[0].rows
    payroll = TEMPLATES["payroll"]["builder"]("ar")
    assert "6" in payroll.sheets[0].computed_columns
    res = client.get("/api/templates?language=ar")
    assert len(res.json()["templates"]) == 177
