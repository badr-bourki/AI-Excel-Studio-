import json

from app.providers import (GEMINI_BASE_URL, OpenAICompatibleProvider,
                           _extract_json, get_provider)

VALID_PLAN = {
    "operation": "create_workbook",
    "title": "جدول تجريبي",
    "language": "ar",
    "sheets": [{
        "name": "البيانات",
        "columns": [
            {"header": "الاسم", "width": 24, "kind": "text", "options": None},
            {"header": "المبلغ", "width": 16, "kind": "currency", "options": None},
        ],
        "rows": [["", None]],
        "rtl": True,
        "totals_columns": [1],
        "computed_columns": {},
        "totals_label": "المجموع",
    }],
}


def _provider():
    return OpenAICompatibleProvider("gemini", GEMINI_BASE_URL, "test-key",
                                    "gemini-3.5-flash-lite")


def test_extract_json_from_fence_and_prose():
    assert json.loads(_extract_json("```json\n{\"a\": 1}\n```")) == {"a": 1}
    assert json.loads(_extract_json("Here: {\"a\": 2} done")) == {"a": 2}


def test_gemini_preset_selection(monkeypatch):
    monkeypatch.setenv("AI_PROVIDER", "gemini")
    monkeypatch.setenv("GEMINI_API_KEY", "test-key")
    monkeypatch.delenv("AI_MODEL", raising=False)
    monkeypatch.delenv("AI_BASE_URL", raising=False)
    provider = get_provider()
    assert provider.name == "gemini"
    assert provider.base_url == GEMINI_BASE_URL
    assert provider.model == "gemini-3.5-flash-lite"


def test_local_is_default(monkeypatch):
    monkeypatch.delenv("AI_PROVIDER", raising=False)
    assert get_provider().name == "local"


def test_valid_model_json_becomes_plan(monkeypatch):
    provider = _provider()
    monkeypatch.setattr(provider, "_chat",
                        lambda messages: json.dumps(VALID_PLAN))
    result = provider.plan("اصنع جدول مبالغ", "ar")
    assert result.planner == "gemini"
    assert result.plan.title == "جدول تجريبي"


def test_invalid_json_is_repaired_once(monkeypatch):
    provider = _provider()
    replies = iter(["not json at all", json.dumps(VALID_PLAN)])
    monkeypatch.setattr(provider, "_chat", lambda messages: next(replies))
    result = provider.plan("اصنع جدول مبالغ", "ar")
    assert result.planner == "gemini"


def test_provider_failure_falls_back_to_local_honestly(monkeypatch):
    provider = _provider()

    def boom(messages):
        raise OSError("network down")

    monkeypatch.setattr(provider, "_chat", boom)
    result = provider.plan("اصنع جدول حضور الموظفين", "ar")
    assert result.planner == "local-fallback"
    assert result.plan.sheets  # local planner still produced a workbook
