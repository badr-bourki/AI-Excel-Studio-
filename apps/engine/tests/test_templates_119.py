"""v0.3.2: 177 templates; Moroccan admin split by level + certificates."""
import io
from collections import Counter

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.excel_engine import build_workbook
from app.main import app
from app.schemas import WorkbookPlan
from app.security import validate_formula
from app.templates import CATEGORIES, TEMPLATES
from app.templates_admin import SPECS as ADMIN_SPECS
from app.templates_extra import SPECS

client = TestClient(app)

EXPECTED_NEW = {
    "administration": 25, "hr": 12, "accounting": 15, "inventory": 6,
    "sales": 6, "education": 12, "health": 6, "real_estate": 8,
    "projects": 6, "personal_finance": 4,
}
EXPECTED_ADMIN_NEW = {
    "admin_shared": 3, "annexe": 8, "arrondissement": 12,
    "prefecture": 13, "pachalik": 11, "certificates": 11,
}
EXPECTED_TOTAL_BY_CATEGORY = {
    "admin_shared": 11, "annexe": 13, "arrondissement": 19,
    "prefecture": 16, "pachalik": 13, "certificates": 16,
    "hr": 15, "accounting": 17, "education": 13, "inventory": 8,
    "sales": 7, "personal_finance": 5, "projects": 7,
    "attendance": 1, "reports": 2, "health": 6, "real_estate": 8,
}


def test_exactly_177_templates_unique_ids_and_names():
    assert len(SPECS) == 100
    assert len(ADMIN_SPECS) == 58
    assert len(TEMPLATES) == 177
    assert Counter(s[1] for s in ADMIN_SPECS) == EXPECTED_ADMIN_NEW
    assert Counter(m["category"] for m in TEMPLATES.values()) == \
        EXPECTED_TOTAL_BY_CATEGORY
    # the five level categories + certificates exist, old bucket is gone
    assert {"annexe", "arrondissement", "prefecture", "pachalik",
            "certificates"} <= set(CATEGORIES)
    assert "administration" not in CATEGORIES
    names = [m["name_ar"] for m in TEMPLATES.values()]
    assert len(names) == len(set(names))
    assert Counter(s[1] for s in SPECS) == EXPECTED_NEW
    assert {m["category"] for m in TEMPLATES.values()} == set(CATEGORIES)


def test_every_template_plan_valid_and_formulas_safe():
    for key, meta in TEMPLATES.items():
        plan = meta["builder"]("ar")
        WorkbookPlan.model_validate(plan.model_dump())
        sheet = plan.sheets[0]
        assert sheet.columns and sheet.rows, key
        assert all(len(r) == len(sheet.columns) for r in sheet.rows), key
        for formula in sheet.computed_columns.values():
            validate_formula(formula.replace("{row}", "3"))
        for idx in sheet.totals_columns:
            assert 0 <= idx < len(sheet.columns), key
        assert meta["description_ar"].strip(), key


def test_no_duplicate_topic_with_same_columns():
    seen = {}
    for key, meta in TEMPLATES.items():
        headers = tuple(c.header for c in meta["builder"]("ar").sheets[0].columns)
        assert headers not in seen, f"{key} duplicates {seen.get(headers)}"
        seen[headers] = key


def test_one_template_per_category_generates_real_xlsx():
    by_category = {}
    for key, meta in TEMPLATES.items():
        by_category.setdefault(meta["category"], key)
    assert set(by_category) == set(CATEGORIES)
    for category, key in by_category.items():
        plan = TEMPLATES[key]["builder"]("ar")
        data = build_workbook(plan)
        ws = load_workbook(io.BytesIO(data)).active
        assert ws["A1"].value == plan.title, category


def test_api_templates_count_categories_and_keywords():
    res = client.get("/api/templates?language=ar")
    assert res.status_code == 200
    templates = res.json()["templates"]
    assert len(templates) == 177
    assert {t["category"] for t in templates} == set(CATEGORIES)
    for t in templates:
        assert set(t) == {"id", "category", "name_ar", "description_ar",
                          "keywords", "plan"}
    new = [t for t in templates if t["id"] in {s[0] for s in SPECS}]
    assert len(new) == 100
    assert all(t["keywords"].strip() for t in new)
    admin_new = [t for t in templates
                 if t["id"] in {s[0] for s in ADMIN_SPECS}]
    assert len(admin_new) == 58
    assert all(t["keywords"].strip() for t in admin_new)
    certs = [t for t in templates if t["category"] == "certificates"]
    assert len(certs) == 16
    for t in certs:
        headers = [c["header"] for c in t["plan"]["sheets"][0]["columns"]]
        assert "أيام المعالجة" in headers or "تصحيح" in t["name_ar"] \
            or "مطابقة" in t["name_ar"] or "عقود" in t["name_ar"], t["id"]
