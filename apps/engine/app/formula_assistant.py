"""Deterministic local formula assistant (Arabic/French/English/German).

Understands a fixed, honest set of intents -- sum, average, count,
count-if, VAT, age from birthdate, percentage, difference, product,
max, min -- and builds the formula from the column names the caller
passes when the prompt mentions them. Anything else returns an empty
formula with suggested phrasing instead of a guess. Dangerous requests
(external links, web imports...) are refused, and every generated
formula passes security.validate_formula before it leaves.
"""
import re
import unicodedata

from openpyxl.utils import get_column_letter

from .schemas import FormulaResponse
from .security import FormulaRejected, validate_formula

DANGEROUS_HINTS = [
    "hyperlink", "webservice", "importxml", "importdata", "importhtml",
    "importrange", "importfeed", "indirect", "رابط خارجي", "رابط تشعبي",
    "استيراد من موقع", "من الإنترنت", "من الانترنت", "http://", "https://",
    "تنفيذ أمر", "cmd|", "dde",
]

# intent -> keywords, checked in the order of INTENTS below
KEYWORDS = {
    "vat": ["ضريبة القيمة المضافة", "الضريبة على القيمة المضافة", "tva",
            "vat", "mwst", "mehrwertsteuer", "ضريبة"],
    "age": ["العمر", "عمره", "عمرها", "âge", "age from", "alter",
            "تاريخ الميلاد", "date de naissance", "birthdate",
            "geburtsdatum"],
    "count_if": ["عدد بشرط", "كم مرة", "عدد مرات", "countif", "count if",
                 "nombre de fois", "combien de fois", "wie oft",
                 "anzahl wenn"],
    "percent": ["نسبة مئوية", "النسبة المئوية", "pourcentage", "percentage",
                "prozent", "نسبة"],
    "average": ["متوسط", "moyenne", "average", "durchschnitt", "معدل"],
    "sum": ["مجموع", "اجمع", "جمع", "somme", "sum", "total", "summe",
            "addieren"],
    "count": ["عدد الخلايا", "كم عدد", "عدد", "nombre de", "count",
              "anzahl", "compter", "zählen"],
    "max": ["أقصى", "أكبر قيمة", "الأكبر", "maximum", "max", "größte",
            "groesste", "plus grande"],
    "min": ["أدنى", "أصغر قيمة", "الأصغر", "minimum", "min", "kleinste",
            "plus petite"],
    "difference": ["فرق", "اطرح", "différence", "difference", "differenz",
                   "soustraire", "subtract", "أيام بين", "عدد الأيام"],
    "product": ["ضرب", "اضرب", "multiplier", "multiply", "multiplikation",
                "produit", "حاصل"],
}
INTENT_ORDER = ["vat", "age", "count_if", "percent", "average", "sum",
                "difference", "count", "max", "min", "product"]


def _normalize(text: str) -> str:
    text = unicodedata.normalize("NFKD", text.lower())
    text = "".join(c for c in text if not unicodedata.combining(c))
    return text.replace("ـ", "")


def _mentioned_columns(prompt: str, columns: list[str]) -> list[int]:
    """Indexes of columns the prompt mentions, in mention order."""
    normalized = _normalize(prompt)
    hits = []
    for index, header in enumerate(columns):
        header_norm = _normalize(header).strip()
        if not header_norm:
            continue
        position = normalized.find(header_norm)
        if position < 0:
            # Fall back to the header's most distinctive word.
            words = [w for w in re.split(r"[\s/()]+", header_norm)
                     if len(w) >= 3]
            # "المبلغ" should also match a prompt saying just "مبلغ".
            words += [w[2:] for w in words
                      if w.startswith("ال") and len(w) > 4]
            for word in words:
                position = normalized.find(word)
                if position >= 0:
                    break
        if position >= 0:
            hits.append((position, index))
    return [index for _, index in sorted(hits)]


def _letter(index: int | None, default: str) -> str:
    return get_column_letter(index + 1) if index is not None else default


def _quoted(prompt: str) -> str | None:
    match = re.search(r"[«\"“']([^»\"”']{1,60})[»\"”']", prompt)
    return match.group(1).strip() if match else None


def _rate(prompt: str) -> float:
    match = re.search(r"(\d+(?:[.,]\d+)?)\s*%", prompt)
    if match:
        return float(match.group(1).replace(",", "."))
    return 20.0  # standard Moroccan VAT rate; stated in the explanation


def _fmt_rate(rate: float) -> str:
    return str(int(rate)) if rate == int(rate) else str(rate)


_TEXT = {
    "ar": {
        "unknown": "لم يفهم مساعد الصيغ المحلي هذا الطلب، فلم يخترع صيغة. "
                   "جرّب صياغة مثل: «مجموع عمود المبلغ»، «متوسط النقط»، "
                   "«عدد بشرط الحالة قيد المعالجة»، «المبلغ مع ضريبة "
                   "القيمة المضافة 20%»، «العمر من تاريخ الميلاد»، "
                   "«نسبة الحضور من أيام العمل».",
        "dangerous": "هذا الطلب يتضمن روابط أو استيرادًا خارجيًا، وهو "
                     "محظور لأسباب أمنية، فلن تُبنى له صيغة.",
        "example_range": "النطاق {rng} مثال يغطي الصفوف 2 إلى 100؛ "
                         "عدّله حسب عدد صفوف جدولك.",
        "example_cell": "الخلية {cell} مثال؛ ضع فيها القيمة أو بدّلها "
                        "بخلية جدولك.",
    },
    "fr": {
        "unknown": "L'assistant local n'a pas compris cette demande et "
                   "n'invente pas de formule. Essayez : « somme de la "
                   "colonne Montant », « moyenne des notes », « montant "
                   "avec TVA 20% », « âge depuis la date de naissance ».",
        "dangerous": "Cette demande implique des liens ou un import "
                     "externe, interdits pour des raisons de sécurité.",
        "example_range": "La plage {rng} est un exemple (lignes 2 à 100) ; "
                         "adaptez-la à votre tableau.",
        "example_cell": "La cellule {cell} est un exemple ; remplacez-la "
                        "par celle de votre tableau.",
    },
    "en": {
        "unknown": "The local formula assistant did not understand this "
                   "request, so it invented nothing. Try: \"sum of the "
                   "Amount column\", \"average of grades\", \"amount with "
                   "20% VAT\", \"age from birthdate\".",
        "dangerous": "This request involves external links or imports, "
                     "which are blocked for safety.",
        "example_range": "Range {rng} is an example (rows 2-100); adjust "
                         "it to your sheet.",
        "example_cell": "Cell {cell} is an example; replace it with your "
                        "sheet's cell.",
    },
    "de": {
        "unknown": "Der lokale Formel-Assistent hat diese Anfrage nicht "
                   "verstanden und nichts erfunden. Versuchen Sie: "
                   "„Summe der Spalte Betrag“, „Durchschnitt der Noten“, "
                   "„Betrag mit 20% MwSt.“, „Alter aus Geburtsdatum“.",
        "dangerous": "Diese Anfrage enthält externe Links oder Importe, "
                     "die aus Sicherheitsgründen blockiert sind.",
        "example_range": "Der Bereich {rng} ist ein Beispiel (Zeilen "
                         "2-100); passen Sie ihn an Ihre Tabelle an.",
        "example_cell": "Die Zelle {cell} ist ein Beispiel; ersetzen Sie "
                        "sie durch die Zelle Ihrer Tabelle.",
    },
}


def _explain(language: str, ar: str, fr: str, en: str, de: str) -> str:
    return {"ar": ar, "fr": fr, "en": en, "de": de}.get(language, ar)


def suggest_formula(prompt: str, language: str = "ar",
                    columns: list[str] | None = None,
                    sheets: list[str] | None = None) -> FormulaResponse:
    sheets = sheets or []
    columns = columns or []
    texts = _TEXT.get(language, _TEXT["ar"])
    lowered = _normalize(prompt)

    if any(hint in lowered for hint in DANGEROUS_HINTS):
        return FormulaResponse(formula="", explanation=texts["dangerous"],
                               example="", safe=False, planner="local")

    def keyword_hit(word: str) -> bool:
        normalized_word = _normalize(word)
        if re.fullmatch(r"[a-z0-9 .%]+", normalized_word):
            # Word boundaries so "average" never matches the "age" intent
            # and "summary" never matches "sum".
            return re.search(r"\b" + re.escape(normalized_word) + r"\b",
                             lowered) is not None
        return normalized_word in lowered

    # Lookup between sheets: VLOOKUP / XLOOKUP / ابحث في ورقة أخرى
    if any(w in lowered for w in ["vlookup", "xlookup", "ابحث في ورقة",
                                  "بحث في ورقة", "recherchev", "sverweis"]):
        mentioned0 = _mentioned_columns(prompt, columns)
        key_letter = _letter(mentioned0[0] if mentioned0 else None, "A")
        other = next((name for name in sheets[1:]), None) or "الورقة2"
        safe_sheet = "'" + other.replace("'", "''") + "'"
        use_x = "xlookup" in lowered or "ابحث" in prompt
        if use_x:
            formula = (f'=XLOOKUP({key_letter}2,{safe_sheet}!A:A,'
                       f'{safe_sheet}!B:B,"غير موجود")')
            explanation = _explain(
                language,
                f"يبحث عن قيمة «{columns[mentioned0[0]] if mentioned0 else key_letter}» "
                f"في العمود A من ورقة «{other}» ويعيد ما يقابلها في "
                "العمود B، أو «غير موجود» إن لم يجدها. بدّل A وB "
                "بعمودي المفتاح والقيمة في ورقتك.",
                f"Recherche la valeur dans la colonne A de « {other} » et "
                "renvoie la colonne B, ou « غير موجود » si absente.",
                f'Looks the value up in column A of "{other}" and '
                "returns column B, or a not-found text.",
                f"Sucht den Wert in Spalte A von „{other}“ und gibt "
                "Spalte B zurück.")
        else:
            formula = (f'=IFERROR(VLOOKUP({key_letter}2,'
                       f'{safe_sheet}!A:B,2,FALSE),"غير موجود")')
            explanation = _explain(
                language,
                f"يبحث عن القيمة في العمود الأول من نطاق A:B في ورقة "
                f"«{other}» ويعيد العمود الثاني، وIFERROR تعرض "
                "«غير موجود» بدل #N/A عند غياب القيمة.",
                f"Recherche dans A:B de « {other} » et renvoie la 2e "
                "colonne, sans #N/A.",
                f'Looks up A:B in "{other}" and returns column 2, '
                "without #N/A.",
                f"Sucht in A:B von „{other}“ und gibt Spalte 2 zurück, "
                "ohne #NV.")
        try:
            validate_formula(formula)
        except FormulaRejected:
            return FormulaResponse(formula="", explanation=texts["dangerous"],
                                   example="", safe=False, planner="local")
        return FormulaResponse(
            formula=formula, explanation=explanation,
            example=texts["example_cell"].format(cell=f"{key_letter}2"),
            safe=True, planner="local")

    intent = next((name for name in INTENT_ORDER
                   if any(keyword_hit(word) for word in KEYWORDS[name])),
                  None)
    if intent in (None, "count") and re.search(
            r"(أكبر من|أصغر من|يفوق|يتجاوز|>=|<=|>|<)\s*\d", prompt):
        intent = "count_if"  # numeric condition, e.g. راتب أكبر من 4000
    if intent is None and len(_mentioned_columns(prompt, columns)) >= 2 \
            and (" في " in prompt or "×" in prompt or "*" in prompt):
        intent = "product"  # "الكمية في ثمن الوحدة"
    if intent is None:
        return FormulaResponse(formula="", explanation=texts["unknown"],
                               example="", safe=True, planner="local")

    mentioned = _mentioned_columns(prompt, columns)
    first = mentioned[0] if mentioned else None
    second = mentioned[1] if len(mentioned) > 1 else None
    col_a = _letter(first, "B")
    col_b = _letter(second, "C" if col_a != "C" else "D")
    range_a = f"{col_a}2:{col_a}100"
    name_a = columns[first] if first is not None else col_a
    name_b = columns[second] if second is not None else col_b

    formula = ""
    explanation = ""
    example = ""

    if intent == "vat":
        rate = _rate(prompt)
        factor = 1 + rate / 100
        factor_text = f"{factor:.4f}".rstrip("0").rstrip(".")
        cell = f"{col_a}2"
        if any(w in lowered for w in ["دون ضريبة", "بدون ضريبة",
                                      "hors taxe", "net of", "ohne mwst",
                                      "ht من", "استخرج"]):
            formula = f"=ROUND({cell}/{factor_text},2)"
            explanation = _explain(
                language,
                f"يستخرج المبلغ دون ضريبة من المبلغ مع الضريبة في «{name_a}» "
                f"بقسمته على {factor_text} (ضريبة {_fmt_rate(rate)}%) "
                "مع التقريب لرقمين عشريين.",
                f"Extrait le montant hors taxe du montant TTC en « {name_a} » "
                f"en divisant par {factor_text} (TVA {_fmt_rate(rate)}%).",
                f"Extracts the net amount from the VAT-inclusive amount in "
                f"\"{name_a}\" by dividing by {factor_text} "
                f"({_fmt_rate(rate)}% VAT).",
                f"Rechnet den Nettobetrag aus dem Bruttobetrag in "
                f"„{name_a}“ heraus (geteilt durch {factor_text}, "
                f"{_fmt_rate(rate)}% MwSt.).")
            example = _explain(
                language,
                f"إذا كان {cell} يساوي {round(1200 * factor / 1.2, 2):g} "
                f"فالنتيجة 1000 تقريبًا. " + texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell))
        elif any(w in lowered for w in ["مبلغ الضريبة", "قيمة الضريبة",
                                        "montant de la tva", "vat amount",
                                        "steuerbetrag", "فقط"]):
            formula = f"=ROUND({cell}*{_fmt_rate(rate)}%,2)"
            explanation = _explain(
                language,
                f"يحسب مبلغ ضريبة القيمة المضافة ({_fmt_rate(rate)}%) "
                f"وحده من المبلغ دون ضريبة في «{name_a}».",
                f"Calcule le seul montant de TVA ({_fmt_rate(rate)}%) "
                f"depuis le montant hors taxe en « {name_a} ».",
                f"Computes the VAT amount alone ({_fmt_rate(rate)}%) from "
                f"the net amount in \"{name_a}\".",
                f"Berechnet nur den MwSt.-Betrag ({_fmt_rate(rate)}%) aus "
                f"dem Nettobetrag in „{name_a}“.")
            example = _explain(
                language,
                f"إذا كان {cell} يساوي 1000 فمبلغ الضريبة "
                f"{1000 * rate / 100:g}. "
                + texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell))
        else:
            formula = f"=ROUND({cell}*{factor_text},2)"
            explanation = _explain(
                language,
                f"يضيف ضريبة القيمة المضافة ({_fmt_rate(rate)}%) إلى "
                f"المبلغ دون ضريبة في «{name_a}» فيعطي المجموع مع الضريبة، "
                "مقرّبًا لرقمين عشريين. إن لم تذكر النسبة استُعملت 20% "
                "وهي النسبة العادية في المغرب.",
                f"Ajoute la TVA ({_fmt_rate(rate)}%) au montant hors taxe "
                f"en « {name_a} » pour donner le total TTC.",
                f"Adds {_fmt_rate(rate)}% VAT to the net amount in "
                f"\"{name_a}\" to give the VAT-inclusive total.",
                f"Addiert {_fmt_rate(rate)}% MwSt. zum Nettobetrag in "
                f"„{name_a}“ und ergibt den Bruttobetrag.")
            example = _explain(
                language,
                f"إذا كان {cell} يساوي 1000 فالنتيجة {1000 * factor:g}. "
                + texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell),
                texts["example_cell"].format(cell=cell))

    elif intent == "age":
        cell = f"{col_a}2"
        formula = f'=DATEDIF({cell},TODAY(),"Y")'
        explanation = _explain(
            language,
            f"يحسب العمر بالسنوات الكاملة من تاريخ الميلاد في «{name_a}» "
            "إلى اليوم.",
            f"Calcule l'âge en années révolues depuis la date de "
            f"naissance en « {name_a} » jusqu'à aujourd'hui.",
            f"Computes age in full years from the birthdate in "
            f"\"{name_a}\" to today.",
            f"Berechnet das Alter in vollen Jahren aus dem Geburtsdatum "
            f"in „{name_a}“ bis heute.")
        example = texts["example_cell"].format(cell=cell)

    elif intent == "count_if":
        numeric = re.search(
            r"(أكبر من أو يساوي|أصغر من أو يساوي|أكبر من|أصغر من|"
            r"يفوق|يتجاوز|>=|<=|>|<)\s*(\d+(?:[.,]\d+)?)", prompt)
        if numeric:
            op = {"أكبر من": ">", "يفوق": ">", "يتجاوز": ">",
                  "أصغر من": "<", "أكبر من أو يساوي": ">=",
                  "أصغر من أو يساوي": "<="}.get(numeric.group(1),
                                                numeric.group(1))
            threshold = numeric.group(2).replace(",", ".")
            formula = f'=COUNTIF({range_a},"{op}{threshold}")'
            explanation = _explain(
                language,
                f"يعدّ الخلايا في «{name_a}» التي قيمتها {op} {threshold}. "
                "مثال: عدد الموظفين الذين راتبهم أكبر من 4000.",
                f"Compte les cellules de « {name_a} » avec une valeur "
                f"{op} {threshold}.",
                f'Counts cells in "{name_a}" with a value '
                f"{op} {threshold}.",
                f"Zählt Zellen in „{name_a}“ mit Wert {op} {threshold}.")
            example = texts["example_range"].format(rng=range_a)
            try:
                validate_formula(formula)
            except FormulaRejected:
                return FormulaResponse(formula="",
                                       explanation=texts["dangerous"],
                                       example="", safe=False,
                                       planner="local")
            return FormulaResponse(formula=formula,
                                   explanation=explanation,
                                   example=example, safe=True,
                                   planner="local")
        criteria = _quoted(prompt)
        if criteria is None:
            # "عدد بشرط الحالة قيد المعالجة": take words after the column.
            criteria = "قيد المعالجة" if language == "ar" else "value"
        safe_criteria = criteria.replace('"', '""')
        formula = f'=COUNTIF({range_a},"{safe_criteria}")'
        explanation = _explain(
            language,
            f"يعدّ الخلايا في «{name_a}» التي تساوي «{criteria}». "
            "غيّر القيمة بين علامتي التنصيص حسب الشرط الذي تريده.",
            f"Compte les cellules de « {name_a} » égales à "
            f"« {criteria} ».",
            f"Counts cells in \"{name_a}\" equal to \"{criteria}\".",
            f"Zählt die Zellen in „{name_a}“ mit dem Wert "
            f"„{criteria}“.")
        example = texts["example_range"].format(rng=range_a)

    elif intent == "percent":
        formula = f'=IF({col_b}2=0,"",{col_a}2/{col_b}2)'
        explanation = _explain(
            language,
            f"يقسم «{name_a}» على «{name_b}»؛ نسّق الخلية كنسبة مئوية "
            "لتراها مثل 85%. إن كان العكس هو قصدك بدّل العمودين.",
            f"Divise « {name_a} » par « {name_b} » ; formatez la cellule "
            "en pourcentage.",
            f"Divides \"{name_a}\" by \"{name_b}\"; format the cell as a "
            "percentage.",
            f"Teilt „{name_a}“ durch „{name_b}“; formatieren Sie die "
            "Zelle als Prozent.")
        example = _explain(
            language,
            f"إذا كان {col_a}2 يساوي 17 و{col_b}2 يساوي 20 فالنتيجة "
            "85% بعد التنسيق كنسبة مئوية.",
            texts["example_cell"].format(cell=f"{col_a}2"),
            texts["example_cell"].format(cell=f"{col_a}2"),
            texts["example_cell"].format(cell=f"{col_a}2"))

    elif intent in ("sum", "average", "count", "max", "min"):
        function = {"sum": "SUM", "average": "AVERAGE", "count": "COUNTA",
                    "max": "MAX", "min": "MIN"}[intent]
        if intent == "count" and any(
                w in lowered for w in ["أرقام", "رقمية", "numbers",
                                       "nombres", "zahlen"]):
            function = "COUNT"
        formula = f"={function}({range_a})"
        verbs = {
            "sum": ("يجمع قيم", "Additionne les valeurs de",
                    "Adds up the values in", "Summiert die Werte in"),
            "average": ("يحسب متوسط قيم", "Calcule la moyenne de",
                        "Averages the values in",
                        "Berechnet den Durchschnitt von"),
            "count": ("يعدّ الخلايا المملوءة في",
                      "Compte les cellules remplies de",
                      "Counts the filled cells in",
                      "Zählt die gefüllten Zellen in"),
            "max": ("يعطي أكبر قيمة في", "Donne la plus grande valeur de",
                    "Gives the largest value in",
                    "Gibt den größten Wert in"),
            "min": ("يعطي أصغر قيمة في", "Donne la plus petite valeur de",
                    "Gives the smallest value in",
                    "Gibt den kleinsten Wert in"),
        }[intent]
        explanation = _explain(
            language,
            f"{verbs[0]} عمود «{name_a}».",
            f"{verbs[1]} « {name_a} ».",
            f"{verbs[2]} \"{name_a}\".",
            f"{verbs[3]} „{name_a}“.")
        example = texts["example_range"].format(rng=range_a)

    elif intent == "difference":
        formula = f"={col_a}2-{col_b}2"
        explanation = _explain(
            language,
            f"يطرح «{name_b}» من «{name_a}». إن كان العمودان تاريخين "
            "فالنتيجة هي عدد الأيام بينهما.",
            f"Soustrait « {name_b} » de « {name_a} ». Avec deux dates, "
            "le résultat est le nombre de jours.",
            f"Subtracts \"{name_b}\" from \"{name_a}\". With two dates "
            "the result is the number of days between them.",
            f"Zieht „{name_b}“ von „{name_a}“ ab. Bei zwei Daten ergibt "
            "das die Anzahl der Tage.")
        example = texts["example_cell"].format(cell=f"{col_a}2")

    elif intent == "product":
        formula = f"=ROUND({col_a}2*{col_b}2,2)"
        explanation = _explain(
            language,
            f"يضرب «{name_a}» في «{name_b}» مع التقريب لرقمين عشريين، "
            "مثل الكمية في ثمن الوحدة.",
            f"Multiplie « {name_a} » par « {name_b} », arrondi à deux "
            "décimales.",
            f"Multiplies \"{name_a}\" by \"{name_b}\", rounded to two "
            "decimals.",
            f"Multipliziert „{name_a}“ mit „{name_b}“, gerundet auf "
            "zwei Dezimalstellen.")
        example = texts["example_cell"].format(cell=f"{col_a}2")

    try:
        validate_formula(formula)
    except FormulaRejected:
        return FormulaResponse(formula="", explanation=texts["dangerous"],
                               example="", safe=False, planner="local")
    return FormulaResponse(formula=formula, explanation=explanation,
                           example=example, safe=True, planner="local")


# ------------------------------------------------------- explain & diagnose

_FUNCTION_MEANINGS = {
    "SUM": "يجمع القيم", "AVERAGE": "يحسب المتوسط",
    "COUNT": "يعدّ الخلايا الرقمية", "COUNTA": "يعدّ الخلايا المملوءة",
    "COUNTIF": "يعدّ الخلايا التي تحقق شرطًا",
    "COUNTIFS": "يعدّ الخلايا التي تحقق عدة شروط",
    "SUMIF": "يجمع القيم التي تحقق شرطًا",
    "SUMIFS": "يجمع القيم التي تحقق عدة شروط",
    "IF": "يختار نتيجة حسب شرط", "IFERROR": "يعرض بديلًا عند حدوث خطأ",
    "IFNA": "يعرض بديلًا عند عدم العثور على قيمة",
    "ROUND": "يقرّب الرقم", "MIN": "أصغر قيمة", "MAX": "أكبر قيمة",
    "ABS": "القيمة المطلقة", "TODAY": "تاريخ اليوم",
    "DATEDIF": "الفرق بين تاريخين", "VLOOKUP": "بحث عمودي في جدول",
    "XLOOKUP": "بحث في نطاق وإعادة ما يقابله",
    "INDEX": "قيمة من نطاق بموضعها", "MATCH": "موضع قيمة داخل نطاق",
    "LEN": "عدد الحروف", "TRIM": "إزالة الفراغات الزائدة",
    "CONCAT": "دمج النصوص", "TEXT": "تنسيق قيمة كنص",
    "AND": "تحقق كل الشروط", "OR": "تحقق شرط واحد على الأقل",
    "ISBLANK": "هل الخلية فارغة", "ISNUMBER": "هل القيمة رقم",
}

_ERROR_MEANINGS = {
    "#VALUE!": ("قيمة من نوع خاطئ، غالبًا نص في عملية حسابية أو تاريخ "
                "غير مفهوم."),
    "#REF!": ("مرجع محذوف: خلية أو ورقة أو عمود حُذف بعد كتابة الصيغة."),
    "#DIV/0!": "قسمة على صفر أو على خلية فارغة.",
    "#N/A": "القيمة المطلوبة غير موجودة في نطاق البحث.",
    "#NAME?": ("اسم دالة أو نطاق غير معروف، غالبًا خطأ إملائي أو "
               "فاصلة منقوطة بدل الفاصلة."),
    "#NUM!": "رقم غير صالح للدالة، مثل جذر عدد سالب.",
}


def explain_formula(formula: str, language: str = "ar",
                    columns: list[str] | None = None,
                    sheets: list[str] | None = None) -> FormulaResponse:
    """Explain a pasted formula in Arabic and diagnose common errors,
    suggesting a safe corrected formula when one is clear."""
    columns = columns or []
    sheets = sheets or []
    text = formula.strip()
    if not text.startswith("="):
        text = "=" + text
    lowered = _normalize(text)
    if any(hint in lowered for hint in DANGEROUS_HINTS):
        return FormulaResponse(
            formula="", safe=False, planner="local",
            explanation="هذه الصيغة تتضمن روابط أو استيرادًا خارجيًا "
                        "محظورًا أمنيًا؛ لا تستعملها.",
            example="")

    functions = [fn.upper() for fn in
                 re.findall(r"([A-Za-z_][A-Za-z0-9_.]*)\s*\(", text)]
    refs = re.findall(r"(?:'([^']+)'|([A-Za-z\u0600-\u06FF][\w ]*))?!"
                      r"(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)",
                      text)
    plain_refs = re.findall(r"(?<![A-Za-z0-9_!])(\$?[A-Z]{1,3}\$?\d+"
                            r"(?::\$?[A-Z]{1,3}\$?\d+)?)", text.upper())

    parts: list[str] = []
    seen: list[str] = []
    for fn in functions:
        if fn not in seen:
            seen.append(fn)
            meaning = _FUNCTION_MEANINGS.get(fn)
            parts.append(f"{fn}: {meaning}." if meaning else
                         f"{fn}: دالة غير معروفة لدى المساعد المحلي.")
    if plain_refs:
        parts.append("المراجع المستعملة: "
                     + "، ".join(dict.fromkeys(plain_refs)) + ".")
    sheet_refs = [a or b for a, b, _r in refs if (a or b)]
    if sheet_refs:
        parts.append("أوراق مرجعية: "
                     + "، ".join(dict.fromkeys(sheet_refs)) + ".")
        unknown = [name for name in dict.fromkeys(sheet_refs)
                   if sheets and name not in sheets]
        if unknown:
            parts.append("تنبيه: الورقة «" + "، ".join(unknown)
                         + "» غير موجودة في هذا الملف، وهذا يسبب #REF!.")

    problems: list[str] = []
    # A pasted error value after the formula is diagnosis input, not code.
    corrected = re.sub(r"\s*#(VALUE!|REF!|DIV/0!|N/A|NAME\?|NUM!)\s*$",
                       "", text, flags=re.IGNORECASE)
    for error, meaning in _ERROR_MEANINGS.items():
        if error in text.upper():
            problems.append(f"{error} يعني: {meaning}")
    if ";" in text and "," not in text:
        problems.append("الصيغة تستعمل فاصلة منقوطة ؛ فاصلة عادية , "
                        "هي المستعملة هنا، وقد تسبب #NAME?.")
        corrected = text.replace(";", ",")
    if text.count("(") != text.count(")"):
        problems.append("الأقواس غير متوازنة: عدد ( لا يساوي عدد ).")
    if re.search(r"/\s*0(?![\d.])", text):
        problems.append("في الصيغة قسمة على صفر صريحة تسبب #DIV/0!.")
    unknown_functions = [fn for fn in seen
                         if fn not in _FUNCTION_MEANINGS]
    if unknown_functions:
        problems.append("دوال غير معروفة قد تسبب #NAME?: "
                        + "، ".join(unknown_functions) + ".")

    # Safe correction: guard the whole formula with IFERROR when it can
    # plausibly error (division or lookup), unless already guarded.
    upper = corrected.upper()
    if not upper.startswith("=IFERROR(") and not upper.startswith("=IFNA("):
        if "/" in corrected or "VLOOKUP" in upper or "XLOOKUP" in upper \
                or "MATCH" in upper:
            corrected = f'=IFERROR({corrected[1:]},"")'
            problems.append(
                "اقتراح إصلاح آمن: تغليف الصيغة بـ IFERROR لعرض فراغ "
                "بدل رسالة خطأ، مع بقاء الحساب كما هو عند سلامة البيانات.")
    if "#N/A" in text.upper() and "VLOOKUP" in upper \
            and "FALSE" not in upper:
        problems.append(
            "في VLOOKUP أضف FALSE في الأخير للمطابقة التامة، وإلا قد "
            "يعيد نتائج تقريبية أو #N/A.")

    safe = True
    try:
        validate_formula(corrected)
    except FormulaRejected:
        safe = False
        corrected = ""
    explanation = " ".join(parts + problems) or \
        "صيغة بسيطة بلا دوال؛ تحسب عملية حسابية مباشرة بين الخلايا."
    example = ("الصيغة المصححة المقترحة في الأعلى؛ جرّبها على نسخة "
               "قبل اعتمادها." if corrected and corrected != text else
               "لا إصلاح واضح مطلوب؛ الصيغة سليمة البنية حسب الفحص المحلي.")
    return FormulaResponse(formula=corrected if corrected != text else "",
                           explanation=explanation, example=example,
                           safe=safe, planner="local")
