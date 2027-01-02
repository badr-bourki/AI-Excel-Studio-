"""v0.3.1: 119 templates (19 existing + 100 new), all real and safe."""
import io
from collections import Counter

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.excel_engine import build_workbook
from app.main import app
from app.schemas import WorkbookPlan
from app.security import validate_formula
from app.templates import CATEGORIES, TEMPLATES
from app.templates_extra import SPECS

client = TestClient(app)

EXPECTED_NEW = {
    "administration": 25, "hr": 12, "accounting": 15, "inventory": 6,
    "sales": 6, "education": 12, "health": 6, "real_estate": 8,
    "projects": 6, "personal_finance": 4,
}


def test_exactly_119_templates_unique_ids_and_names():
    assert len(SPECS) == 100
    assert len(TEMPLATES) == 119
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
    assert len(templates) == 119
    assert {t["category"] for t in templates} == set(CATEGORIES)
    for t in templates:
        assert set(t) == {"id", "category", "name_ar", "description_ar",
                          "keywords", "plan"}
    new = [t for t in templates if t["id"] in {s[0] for s in SPECS}]
    assert len(new) == 100
    assert all(t["keywords"].strip() for t in new)
