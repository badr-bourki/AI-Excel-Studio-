"""AI provider abstraction.

Default: the honest local planner (no network, documents never leave the
machine). An external provider is enabled only through environment
variables; even then it may only return a JSON WorkbookPlan, which is
validated by Pydantic and the formula whitelist before execution.

Presets:
- AI_PROVIDER=gemini + GEMINI_API_KEY  -> Google Gemini free tier through
  its OpenAI-compatible endpoint (model overridable with AI_MODEL).
- AI_PROVIDER=openai-compatible + AI_BASE_URL + AI_API_KEY + AI_MODEL
  -> any OpenAI-compatible provider (Adaption, DeepSeek, OpenRouter...).

Enabling a provider means the user's text prompt is sent to it -- a
deliberate, documented choice, never a silent default. Workbook files
themselves are never sent. Images are sent only through the explicit
image-extraction endpoint, which requires the user's consent flag first.
If the provider fails (quota, network, invalid JSON after one repair
attempt), planning falls back to the local planner and says so honestly
in the response. Image extraction has no local fallback -- it fails
honestly instead of pretending to read the image.
"""
import base64
import json
import os
import re
import urllib.error
import urllib.request
from typing import Optional

from .planner import edit_plan_local, plan_from_prompt
from .schemas import PlanResponse, WorkbookPlan

GEMINI_BASE_URL = "https://generativelanguage.googleapis.com/v1beta/openai"
GEMINI_DEFAULT_MODEL = "gemini-3.5-flash-lite"

SYSTEM_PROMPT = """You are the planning brain of "AI Excel Studio", a tool
for Moroccan administrative office work (district / annex administration).
Turn the user's request into ONE JSON WorkbookPlan. Return ONLY JSON.
No markdown, no code fences, no commentary.

Rules:
- operation is always "create_workbook".
- language: use the language code given by the user message.
- Sheet/column names and title in the user's language. Arabic sheets: rtl=true.
- columns: header, width (8-60), kind (text|number|currency|percent|date),
  options (list of allowed values for status-like columns, else null).
- rows: only data the user actually gave. NEVER invent names, national IDs,
  phone numbers or amounts. If no data was given, return a few empty rows.
- totals_columns: indexes of numeric columns that deserve a SUM total row.
- computed_columns: {"<column index>": "=FORMULA with {row} placeholder"}
  using only safe functions (SUM, AVERAGE, COUNT, COUNTA, COUNTIF, IF,
  ROUND, ABS, MIN, MAX). Example: "=IF(C{row}=\\"\\",\\"\\",C{row}-D{row})".
  Never use HYPERLINK, WEBSERVICE, IMPORT*, INDIRECT or external links.
- totals_label in the user's language.
- Optional print_settings {paper_size A4|A3|Letter, orientation
  portrait|landscape, fit_to_width, fit_to_height, margin
  narrow|normal|wide, repeat_headers, page_numbers, header_date,
  header_title} and chart {sheet_index, type bar|line|pie|area,
  category_column, value_column, title} when the user asks for them.
- Optional per-sheet header_color (6 hex digits) and bold_columns
  (column indexes) when the user asks for styling.
- Design like a professional administrative register: clear headers,
  a status column with options when the workflow has states, sensible widths.

JSON schema:
"""

EDIT_ADDENDUM = """
EDIT MODE: the user message contains the CURRENT WorkbookPlan JSON and an
edit request. Return the FULL updated WorkbookPlan JSON (not a diff).
Preserve all existing sheets, columns and data unless the edit request
explicitly changes them. Never invent new data rows.
"""

VISION_PROMPT = """You extract tables from images for "AI Excel Studio".
Look at the attached image(s) and return ONE JSON WorkbookPlan that
reproduces the table(s) exactly as written. Return ONLY JSON.
No markdown, no code fences, no commentary.

Rules:
- operation is always "create_workbook".
- language: use the language code given by the user message.
- First row of each table becomes the column headers. Keep the original
  header wording and column order. Arabic tables: rtl=true.
- Copy cell values exactly as they appear. Numbers as JSON numbers,
  dates as "yyyy-mm-dd" strings when unambiguous, other text as strings.
- A value you cannot read with confidence MUST be null (empty cell).
  NEVER guess or invent names, national IDs, phone numbers or amounts.
- If several images show parts of one table, merge them into one sheet;
  if they show different tables, use one sheet per table.
- columns: header, width (8-60), kind (text|number|currency|percent|date),
  options null unless the column clearly has a fixed set of states.
- totals_columns: numeric columns that deserve a SUM total row, else [].
- computed_columns: {} unless a column is clearly computed from others.

JSON schema:
"""


class VisionError(RuntimeError):
    """Image extraction failed at the provider; message is user-facing."""


class LocalProvider:
    name = "local"

    def plan(self, prompt: str, language: str,
             current_plan: Optional[WorkbookPlan] = None) -> PlanResponse:
        if current_plan is not None:
            return edit_plan_local(current_plan, prompt, language)
        return plan_from_prompt(prompt, language)


def _extract_json(text: str) -> str:
    """Accept raw JSON, fenced JSON, or JSON surrounded by prose."""
    text = text.strip()
    fence = re.search(r"```(?:json)?\s*(.*?)```", text, re.DOTALL)
    if fence:
        text = fence.group(1).strip()
    start, end = text.find("{"), text.rfind("}")
    if start >= 0 and end > start:
        text = text[start:end + 1]
    return text


class OpenAICompatibleProvider:
    def __init__(self, name: str, base_url: str, api_key: str, model: str):
        self.name = name
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.model = model

    def _chat(self, messages: list[dict]) -> str:
        body = json.dumps({
            "model": self.model,
            "messages": messages,
            "temperature": 0.1,
        }).encode()
        request = urllib.request.Request(
            f"{self.base_url}/chat/completions", data=body,
            headers={"Content-Type": "application/json",
                     "Authorization": f"Bearer {self.api_key}"},
        )
        with urllib.request.urlopen(request, timeout=60) as response:
            payload = json.loads(response.read())
        return payload["choices"][0]["message"]["content"]

    def _validated_plan(self, messages: list[dict]) -> WorkbookPlan:
        """Chat, validate against the schema, repair exactly once."""
        content = self._chat(messages)
        try:
            return WorkbookPlan.model_validate_json(_extract_json(content))
        except Exception as first_error:
            # One repair round: show the model its own invalid output.
            messages = messages + [
                {"role": "assistant", "content": content[:4000]},
                {"role": "user", "content":
                 f"That JSON failed validation: {first_error}. "
                 "Return corrected JSON only, matching the schema."},
            ]
            content = self._chat(messages)
            return WorkbookPlan.model_validate_json(_extract_json(content))

    def plan(self, prompt: str, language: str,
             current_plan: Optional[WorkbookPlan] = None) -> PlanResponse:
        schema_hint = json.dumps(WorkbookPlan.model_json_schema())[:6000]
        system = SYSTEM_PROMPT + schema_hint
        if current_plan is not None:
            system += EDIT_ADDENDUM
            user_content = (
                f"language={language}\n"
                f"Current plan JSON:\n{current_plan.model_dump_json()}\n"
                f"Edit request: {prompt}")
        else:
            user_content = f"language={language}\nRequest: {prompt}"
        messages = [
            {"role": "system", "content": system},
            {"role": "user", "content": user_content},
        ]
        try:
            plan = self._validated_plan(messages)
        except Exception:
            # Quota, network, auth or still-invalid JSON: stay useful and
            # honest instead of failing the user's request outright.
            if current_plan is not None:
                fallback = edit_plan_local(current_plan, prompt, language)
            else:
                fallback = plan_from_prompt(prompt, language)
            fallback.planner = "local-fallback"
            fallback.explanation = (
                "تعذّر الوصول إلى نموذج الذكاء الآن، فتولّى المخطط المحلي "
                "الأمر بدلًا منه. " + fallback.explanation)
            return fallback
        plan.language = language  # the UI language wins over the model
        if current_plan is not None:
            explanation = ("عدّل نموذج الذكاء جدولك الحالي حسب طلبك، وتحقّق "
                           "المحرك من المخطط المحدّث قبل التنفيذ. راجع "
                           "التعديل في المعاينة قبل الحفظ.")
        else:
            explanation = ("جهّز نموذج الذكاء هذا الجدول من وصفك، وتحقّق "
                           "المحرك من مخططه قبل التنفيذ. راجعه وعدّله مباشرة.")
        return PlanResponse(plan=plan, planner=self.name,
                            explanation=explanation)

    def extract_images(self, images: list[tuple[bytes, str]],
                       language: str) -> PlanResponse:
        """images: [(raw bytes, mime type)]. Raises VisionError on failure;
        there is no honest local fallback for reading an image."""
        schema_hint = json.dumps(WorkbookPlan.model_json_schema())[:6000]
        content: list[dict] = [{
            "type": "text",
            "text": f"language={language}\nExtract the table(s) from "
                    f"the attached image(s) into one WorkbookPlan JSON.",
        }]
        for data, mime in images:
            encoded = base64.b64encode(data).decode("ascii")
            content.append({
                "type": "image_url",
                "image_url": {"url": f"data:{mime};base64,{encoded}"},
            })
        messages = [
            {"role": "system", "content": VISION_PROMPT + schema_hint},
            {"role": "user", "content": content},
        ]
        try:
            plan = self._validated_plan(messages)
        except Exception as exc:
            raise VisionError(
                "تعذّر استخراج الجدول من الصورة الآن (قد يكون السبب "
                "انقطاع الشبكة أو نفاد حصة النموذج أو صورة غير واضحة). "
                "جرّب صورة أوضح أو أعد المحاولة بعد قليل."
            ) from exc
        plan.language = language
        return PlanResponse(
            plan=plan, planner=self.name,
            explanation=(
                "استخرج نموذج الذكاء هذا الجدول من صورتك. الخلايا التي "
                "لم يستطع قراءتها بثقة تركها فارغة ولم يخمّن قيمتها؛ "
                "راجع كل القيم في المعاينة وصحّحها قبل الحفظ، خصوصًا "
                "الأرقام وأرقام البطائق والهواتف."
            ),
        )


def get_provider():
    provider = os.environ.get("AI_PROVIDER", "").lower()
    if provider == "gemini" and os.environ.get("GEMINI_API_KEY"):
        return OpenAICompatibleProvider(
            name="gemini",
            base_url=os.environ.get("AI_BASE_URL", GEMINI_BASE_URL),
            api_key=os.environ["GEMINI_API_KEY"],
            model=os.environ.get("AI_MODEL", GEMINI_DEFAULT_MODEL))
    if provider == "openai-compatible" \
            and os.environ.get("AI_BASE_URL") and os.environ.get("AI_API_KEY"):
        return OpenAICompatibleProvider(
            name="openai-compatible",
            base_url=os.environ["AI_BASE_URL"],
            api_key=os.environ["AI_API_KEY"],
            model=os.environ.get("AI_MODEL", ""))
    return LocalProvider()


def get_vision_provider() -> Optional[OpenAICompatibleProvider]:
    """The configured external provider, if any. Vision needs a real model:
    the local planner cannot read images and never pretends to."""
    provider = get_provider()
    return provider if isinstance(provider, OpenAICompatibleProvider) else None


def vision_configured() -> bool:
    return get_vision_provider() is not None
