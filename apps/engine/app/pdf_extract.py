"""Extract tables from a digital PDF locally with pdfplumber.

One sheet per table (named by page), first row as headers. This only
works on PDFs that carry real text/tables; a scanned PDF has neither,
and we say so honestly (422) and point at the image-to-Excel route
instead of returning an empty or invented table. Arabic text embedded
as presentation forms (how many Arabic PDFs store it) is restored to
normal logical-order Arabic when that is clearly what happened.
"""
import io
import re
import unicodedata

from .schemas import ColumnSpec, PlanResponse, SheetSpec, WorkbookPlan

MAX_PDF_BYTES = 15 * 1024 * 1024
MAX_SHEETS = 10
MAX_COLUMNS = 30
MAX_ROWS = 5000

_PRESENTATION_RE = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]")
_ARABIC_RE = re.compile(r"[\u0600-\u06FF]")
# Lam-alef ligatures expand in logical order under NFKC; pre-reversing
# them keeps the whole-string reversal below correct ("الاسم", not "االسم").
_LIGATURES = {"\uFEFB": "ال", "\uFEF7": "أل", "\uFEF9": "إل", "\uFEF5": "آل"}
_NUMBER_RE = re.compile(r"^[+-]?[\d\s\u00A0\u202F]+(?:[.,]\d+)?%?$")


class PdfExtractError(ValueError):
    def __init__(self, code: str, message: str, status: int = 422):
        super().__init__(message)
        self.code = code
        self.message = message
        self.status = status


def restore_arabic(text: str) -> str:
    """Undo presentation-form visual-order Arabic from PDF text layers."""
    if not _PRESENTATION_RE.search(text):
        return text
    for ligature, pair in _LIGATURES.items():
        text = text.replace(ligature, pair)
    restored = unicodedata.normalize("NFKC", text)[::-1]
    return restored.strip()


def parse_pages(spec: str | None, total: int) -> list[int]:
    """'1,3-5' -> [0, 2, 3, 4] (0-based). Empty spec means all pages."""
    if not spec or not spec.strip():
        return list(range(total))
    pages: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        match = re.fullmatch(r"(\d+)(?:\s*-\s*(\d+))?", part)
        if not match:
            raise PdfExtractError(
                "invalid_pages",
                "صيغة الصفحات غير صحيحة؛ اكتب مثلًا: 1,3-5")
        start = int(match.group(1))
        end = int(match.group(2)) if match.group(2) else start
        if start < 1 or end < start or end > total:
            raise PdfExtractError(
                "invalid_pages",
                f"أرقام الصفحات خارج النطاق؛ الملف فيه {total} صفحة")
        pages.update(range(start - 1, end))
    return sorted(pages)


def _parse_value(text: str):
    """Numbers (incl. French '1 234,56' and '20%') become real numbers;
    everything else stays text exactly as extracted."""
    cleaned = text.strip()
    if not cleaned:
        return None
    if _NUMBER_RE.match(cleaned) and any(c.isdigit() for c in cleaned):
        percent = cleaned.endswith("%")
        numeric = re.sub(r"[\s\u00A0\u202F%]", "", cleaned)
        if "," in numeric and "." in numeric:
            numeric = numeric.replace(",", "") \
                if numeric.rfind(".") > numeric.rfind(",") \
                else numeric.replace(".", "").replace(",", ".")
        elif "," in numeric:
            numeric = numeric.replace(",", ".")
        try:
            value = float(numeric)
        except ValueError:
            return cleaned
        if percent:
            value = value / 100
        return int(value) if value == int(value) and "." not in numeric \
            and not percent else value
    return cleaned


def _clean_table(table: list[list]) -> list[list[str]]:
    rows = []
    for row in table:
        cells = [restore_arabic((cell or "").replace("\x00", " ")).strip()
                 for cell in row]
        if any(cells):
            rows.append(cells)
    return rows


def _sheet_from_rows(name: str, rows: list[list[str]],
                     language: str) -> SheetSpec | None:
    if len(rows) < 1:
        return None
    ncols = min(max(len(r) for r in rows), MAX_COLUMNS)
    if ncols < 1:
        return None
    headers = []
    for i in range(ncols):
        header = rows[0][i].strip()[:120] if i < len(rows[0]) else ""
        headers.append(header or f"عمود {i + 1}")
    data = [[_parse_value(row[i]) if i < len(row) else None
             for i in range(ncols)] for row in rows[1:MAX_ROWS + 1]]

    columns = []
    for i, header in enumerate(headers):
        values = [r[i] for r in data if r[i] is not None]
        if values and all(isinstance(v, (int, float)) for v in values):
            kind = "percent" if "%" in header or "نسبة" in header \
                else "currency" if "درهم" in header or "مبلغ" in header \
                else "number"
        elif values and all(isinstance(v, str)
                            and re.match(r"^\d{4}-\d{2}-\d{2}", v)
                            for v in values):
            kind = "date"
        else:
            kind = "text"
        columns.append(ColumnSpec(header=header, width=20, kind=kind))
    rtl = language == "ar" or any(_ARABIC_RE.search(h) for h in headers)
    return SheetSpec(name=name[:31], columns=columns, rows=data, rtl=rtl)


def _text_table(page) -> list[list[str]] | None:
    """Fallback for borderless tables: lines split on wide gaps."""
    text = page.extract_text() or ""
    rows = []
    for line in text.splitlines():
        parts = [p.strip() for p in re.split(r"\t|\s{2,}", line.strip())
                 if p.strip()]
        if len(parts) >= 2:
            rows.append([restore_arabic(p) for p in parts])
    if len(rows) >= 2:
        width = max(len(r) for r in rows)
        if sum(1 for r in rows if len(r) == width) >= 2:
            return rows
    return None


def extract_pdf(data: bytes, language: str = "ar",
                pages: str | None = None,
                filename: str = "") -> PlanResponse:
    if len(data) > MAX_PDF_BYTES:
        raise PdfExtractError(
            "file_too_large", "ملف PDF كبير جدًا (الحد الأقصى 15MB)")
    if not data.startswith(b"%PDF"):
        raise PdfExtractError(
            "invalid_pdf", "هذا الملف ليس ملف PDF صحيحًا")

    try:
        import pdfplumber
    except ImportError as exc:  # pragma: no cover - dependency missing
        raise PdfExtractError(
            "pdf_unavailable",
            "مكتبة قراءة PDF غير مثبتة في المحرك حاليًا", status=501) from exc

    sheets: list[SheetSpec] = []
    tables_found = 0
    any_text = False
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            total_pages = len(pdf.pages)
            selected = parse_pages(pages, total_pages)
            for page_index in selected:
                if len(sheets) >= MAX_SHEETS:
                    break
                page = pdf.pages[page_index]
                if (page.extract_text() or "").strip():
                    any_text = True
                page_tables = []
                for table in page.extract_tables() or []:
                    cleaned = _clean_table(table)
                    if len(cleaned) >= 2 and \
                            max(len(r) for r in cleaned) >= 2:
                        page_tables.append(cleaned)
                if not page_tables:
                    fallback = _text_table(page)
                    if fallback:
                        page_tables = [fallback]
                for table_index, rows in enumerate(page_tables):
                    if len(sheets) >= MAX_SHEETS:
                        break
                    name = f"صفحة {page_index + 1}" if len(page_tables) == 1 \
                        else f"صفحة {page_index + 1} جدول {table_index + 1}"
                    sheet = _sheet_from_rows(name, rows, language)
                    if sheet is not None:
                        sheets.append(sheet)
                        tables_found += 1
    except PdfExtractError:
        raise
    except Exception as exc:
        raise PdfExtractError(
            "invalid_pdf",
            "تعذّر قراءة ملف PDF؛ قد يكون تالفًا أو محميًا بكلمة سر") from exc

    if not sheets:
        if not any_text:
            message = ("لم نجد أي نص أو جدول في هذا الملف؛ يبدو أنه PDF "
                       "ممسوح ضوئيًا (صور فقط). حوّل صفحاته إلى صور "
                       "واستعمل «صورة إلى Excel» لاستخراج الجدول منها.")
        else:
            message = ("وجدنا نصًا في الملف لكن دون جدول واضح يمكن "
                       "استخراجه محليًا. جرّب تحويل الصفحة إلى صورة "
                       "واستعمال «صورة إلى Excel».")
        raise PdfExtractError("no_table_found", message)

    stem = re.sub(r"\.pdf$", "", filename or "", flags=re.IGNORECASE)
    title = stem.strip()[:160] or "جدول مستخرج من PDF"
    plan = WorkbookPlan(title=title, language=language, sheets=sheets)
    return PlanResponse(
        plan=plan, planner="pdf-local", matched_template=None,
        explanation=(
            f"استخرج المحرك محليًا {tables_found} جدولًا من ملف PDF "
            "دون إرساله إلى أي خدمة خارجية. راجع القيم في المعاينة "
            "قبل الحفظ، فقد تختلف محاذاة بعض الخلايا عن الأصل."
        ),
    )
