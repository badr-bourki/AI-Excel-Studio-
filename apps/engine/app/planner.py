"""Honest local planner.

No external AI model is configured yet, so this planner understands common
Arabic/French/English/German administrative requests by keywords, explicit
column lists, and the built-in templates. It says so in every response.
When an AI provider is configured (see providers.py) it replaces this
planner, but its output must still pass the same Pydantic schema.

Edit mode (current_plan given): the local planner only applies simple,
deterministic edits it truly understands -- adding named columns, adding
blank rows, renaming the title. Anything else returns the plan unchanged
with an honest explanation and suggested phrasing. It never invents data.
"""
import re

from .schemas import ColumnSpec, PlanResponse, SheetSpec, WorkbookPlan
from .templates import TEMPLATES

KEYWORDS = {
    "complaints": ["شكاي", "شكاوى", "plainte", "réclamation", "reclamation",
                   "complaint", "beschwerde"],
    "licenses": ["رخص", "ترخيص", "permis", "autorisation", "license",
                 "licence", "genehmigung"],
    "meetings": ["اجتماع", "محضر", "محاضر", "réunion", "reunion", "meeting",
                 "besprechung", "sitzung"],
    "assets": ["عتاد", "ممتلكات", "équipement", "equipement", "assets",
               "ausstattung"],
    "monthly_stats": ["إحصائيات", "احصائيات", "statistiques", "statistics",
                      "statistik"],
    "invoice": ["فاتورة", "facture", "invoice", "rechnung"],
    "student_grades": ["نقط التلاميذ", "نقط", "تلاميذ", "notes des élèves",
                       "grades", "noten"],
    "sales_orders": ["طلبات بيع", "طلبات البيع", "commandes", "sales orders",
                     "verkaufsaufträge"],
    "personal_budget": ["ميزانية شخصية", "ميزانيتي", "budget personnel",
                        "personal budget", "persönliches budget"],
    "project_tasks": ["مهام مشروع", "مهام المشروع", "tâches du projet",
                      "project tasks", "projektaufgaben"],
    "summary_report": ["تقرير ملخص", "rapport résumé", "summary report",
                       "zusammenfassung"],
    "attendance": ["حضور", "غياب", "attendance", "présence", "presence",
                   "anwesenheit", "pointage"],
    "correspondence": ["مراسل", "ملفات إدارية", "correspondence", "courrier",
                       "akten", "بريد وارد", "بريد صادر"],
    "inventory": ["جرد", "مخزون", "inventory", "stock", "inventar", "مواد"],
    "employees": ["موظف", "employee", "employé", "employe", "mitarbeiter",
                  "أعوان", "العاملين"],
}

NUMBER_HINTS = ["مبلغ", "ثمن", "سعر", "أجر", "راتب", "كمية", "عدد", "مجموع",
                "قيمة", "amount", "price", "salary", "quantity", "montant",
                "betrag"]


def _explicit_columns(prompt: str) -> list[str]:
    """Parse 'الأعمدة: الاسم، الهاتف، المبلغ' / 'columns: name, phone'."""
    match = re.search(r"(?:الأعمدة|اعمدة|columns|colonnes|spalten)\s*[:：]\s*(.+)",
                      prompt, flags=re.IGNORECASE)
    if not match:
        return []
    parts = re.split(r"[،,؛;/|]|\s+و\s+", match.group(1))
    return [p.strip(" .") for p in parts if 1 < len(p.strip()) <= 60][:30]


def _column_for(header: str) -> ColumnSpec:
    is_number = any(h in header.lower() for h in NUMBER_HINTS)
    return ColumnSpec(header=header, width=20,
                      kind="number" if is_number else "text")


def _generic_plan(prompt: str, language: str) -> WorkbookPlan:
    headers = _explicit_columns(prompt)
    if not headers:
        headers = ["الرقم الترتيبي", "الاسم", "المصلحة", "التاريخ",
                   "العدد / المبلغ", "ملاحظات"]
    columns, totals = [], []
    for i, header in enumerate(headers):
        column = _column_for(header)
        columns.append(column)
        if column.kind == "number":
            totals.append(i)
    title = re.sub(r"\s+", " ", prompt).strip()[:70] or "جدول جديد"
    return WorkbookPlan(
        title=title, language=language,
        sheets=[SheetSpec(name="الجدول", columns=columns,
                          rows=[[None] * len(columns) for _ in range(15)],
                          rtl=(language == "ar"), totals_columns=totals)],
    )


def plan_from_prompt(prompt: str, language: str = "ar") -> PlanResponse:
    lowered = prompt.lower()
    for key, words in KEYWORDS.items():
        if any(w in lowered for w in words):
            plan = TEMPLATES[key]["builder"](language)
            return PlanResponse(
                plan=plan, planner="local", matched_template=key,
                explanation=(
                    f"فهم المخطط المحلي أنك تريد «{TEMPLATES[key]['name_ar']}»، "
                    "فجهّز القالب الإداري المناسب بصيغه وتنسيقه. عدّل الخلايا "
                    "مباشرة في المعاينة، أو اطلب تعديلًا آخر بالكتابة."
                ),
            )
    plan = _generic_plan(prompt, language)
    headers = "، ".join(c.header for c in plan.sheets[0].columns)
    return PlanResponse(
        plan=plan, planner="local", matched_template=None,
        explanation=(
            f"بنى المخطط المحلي جدولًا بالأعمدة: {headers}. "
            "لأعمدة محددة اكتب مثلًا: الأعمدة: الاسم، الهاتف، المبلغ."
        ),
    )


# ------------------------------------------------------------- edit mode

_ARABIC_NUMBERS = {
    "واحد": 1, "صف": 1, "اثنان": 2, "اثنين": 2, "ثلاثة": 3, "ثلاث": 3,
    "أربعة": 4, "أربع": 4, "خمسة": 5, "خمس": 5, "ستة": 6, "ست": 6,
    "سبعة": 7, "سبع": 7, "ثمانية": 8, "ثماني": 8, "تسعة": 9, "تسع": 9,
    "عشرة": 10, "عشر": 10, "عشرون": 20, "عشرين": 20, "ثلاثون": 30,
    "خمسون": 50, "مئة": 100, "مائة": 100,
}

_ADD_COLUMN_PATTERNS = [
    # أضف عمودًا اسمه «الهاتف» / أضف عمود الهاتف / زد عمودًا للملاحظات
    r"(?:أضف|اضف|زد|أضيفي)\s+(?:عمودًا|عمودا|عمود)\s+"
    r"(?:اسمه|باسم|بعنوان|عنوانه)?\s*[«\"“']?([^»\"”'،,.؛:]+)",
    r"(?:add|ajoute[rz]?|hinzufügen)\s+(?:a\s+|une\s+|eine\s+)?"
    r"(?:column|colonne|spalte)\s+(?:named|called|nommée|namens)?\s*"
    r"[«\"“']?([^»\"”',.;:]+)",
    r"(?:spalte)\s+[«\"“']?([^»\"”',.;:]+?)\s+hinzufügen",
]

_RENAME_PATTERNS = [
    r"(?:غيّر|غير|بدّل|بدل)\s+(?:العنوان|عنوان الجدول|اسم الجدول)\s+"
    r"(?:إلى|الى)\s*[«\"“']?([^»\"”'،,.؛]+)",
    r"(?:سمِّ|سمّ|سم)\s+(?:الجدول|المصنف)\s*[«\"“']?([^»\"”'،,.؛]+)",
    r"(?:rename|retitle)\s+(?:the\s+)?(?:title|workbook|table)\s+to\s+"
    r"[«\"“']?([^»\"”',.;]+)",
    r"(?:renomme[rz]?|titre)\s*(?:le\s+tableau\s+)?(?:en|:)\s*"
    r"[«\"“']?([^»\"”',.;]+)",
    r"(?:titel|überschrift)\s*(?:in|:)\s*[«\"“']?([^»\"”',.;]+)",
]

_ROWS_RE = re.compile(
    r"(أضف|اضف|زد|add|ajoute[rz]?|hinzufügen)?\s*"
    r"(\d+|" + "|".join(_ARABIC_NUMBERS) + r")?\s*"
    r"(?:صفوف|صفًا|صفا|صف|أسطر|اسطر|سطرًا|سطر|rows?|lignes?|zeilen?)"
    r"(?![\u0621-\u064A])",
    flags=re.IGNORECASE)


def _clean_name(raw: str) -> str:
    # Combined requests: "أضف عمود الملاحظات و3 صفوف" -> "الملاحظات".
    raw = re.split(r"\s+و\s*(?:\d+|صف|صفوف|سطر|أسطر)\b|\s+ثم\s+", raw)[0]
    name = raw.strip(" «»\"“”'.,،؛:()")
    # Drop a leading preposition left over from "عمود للهاتف".
    name = re.sub(r"^ل(?=[\u0600-\u06FF])", "", name) if len(name) > 3 else name
    return name[:60].strip()


def edit_plan_local(current: WorkbookPlan, prompt: str,
                    language: str = "ar") -> PlanResponse:
    """Apply only the simple edits the local planner truly understands."""
    plan = current.model_copy(deep=True)
    plan.language = language
    sheet = plan.sheets[0]
    done: list[str] = []

    # 1) Explicit column list: add the ones that are not already there.
    explicit = _explicit_columns(prompt)
    if explicit:
        existing = {c.header.strip() for c in sheet.columns}
        added = []
        for header in explicit:
            if header in existing or len(sheet.columns) >= 30:
                continue
            column = _column_for(header)
            if column.kind == "number":
                sheet.totals_columns.append(len(sheet.columns))
            sheet.columns.append(column)
            existing.add(header)
            added.append(header)
        if added:
            for row in sheet.rows:
                row.extend([None] * (len(sheet.columns) - len(row)))
            done.append("أضفت الأعمدة: " + "، ".join(added))
        else:
            done.append("الأعمدة المطلوبة موجودة أصلًا في الجدول، "
                        "فلم أضف شيئًا مكررًا")

    # 2) One named column: "أضف عمود الهاتف".
    if not explicit:
        for pattern in _ADD_COLUMN_PATTERNS:
            match = re.search(pattern, prompt, flags=re.IGNORECASE)
            if not match:
                continue
            header = _clean_name(match.group(1))
            if not header or len(header) < 2:
                continue
            def _norm(h: str) -> str:
                h = h.strip()
                return h[2:] if h.startswith("ال") and len(h) > 4 else h
            if any(_norm(c.header) == _norm(header) for c in sheet.columns):
                done.append(f"عمود «{header}» موجود أصلًا، فلم أكرّره")
            elif len(sheet.columns) >= 30:
                done.append("بلغ الجدول الحد الأقصى (30 عمودًا)، "
                            "فلم أستطع إضافة عمود جديد")
            else:
                column = _column_for(header)
                if column.kind == "number":
                    sheet.totals_columns.append(len(sheet.columns))
                sheet.columns.append(column)
                for row in sheet.rows:
                    row.extend([None] * (len(sheet.columns) - len(row)))
                done.append(f"أضفت عمود «{header}» في نهاية الجدول")
            break

    # 3) Blank rows: "أضف 10 صفوف".
    rows_match = _ROWS_RE.search(prompt)
    # Require an add-verb or an explicit count, so a word merely containing
    # "صف" (like الوصف) never adds rows by accident.
    if rows_match and (rows_match.group(1) or rows_match.group(2)):
        token = rows_match.group(2)
        count = int(token) if token and token.isdigit() \
            else _ARABIC_NUMBERS.get(token or "", 1)
        count = max(1, min(count, 5000 - len(sheet.rows)))
        if count > 0:
            sheet.rows.extend(
                [[None] * len(sheet.columns) for _ in range(count)])
            done.append(f"أضفت {count} صفًا فارغًا في نهاية الجدول")

    # 4) Rename the title.
    for pattern in _RENAME_PATTERNS:
        match = re.search(pattern, prompt, flags=re.IGNORECASE)
        if match:
            new_title = _clean_name(match.group(1))[:160]
            if new_title:
                plan.title = new_title
                done.append(f"غيّرت العنوان إلى «{new_title}»")
            break

    if not done:
        return PlanResponse(
            plan=plan, planner="local", matched_template=None,
            explanation=(
                "لم يفهم المخطط المحلي هذا التعديل، فأبقى الجدول كما هو "
                "دون أي تغيير. التعديلات التي يفهمها محليًا: «أضف عمود "
                "الهاتف»، «الأعمدة: الاسم، المبلغ»، «أضف 10 صفوف»، "
                "«غيّر العنوان إلى سجل جديد». ويمكنك أيضًا التعديل "
                "مباشرة في المعاينة. لتعديلات أعقد فعّل مزود ذكاء خارجيًا "
                "مثل Gemini."
            ),
        )
    return PlanResponse(
        plan=plan, planner="local", matched_template=None,
        explanation="عدّل المخطط المحلي الجدول: " + "؛ ".join(done) + ".",
    )
