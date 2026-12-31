"""Import an uploaded .xlsx back into an editable WorkbookPlan.

Every sheet becomes a SheetSpec: headers from the first real header row
(a merged title row above it, as our own generator writes, is detected
and becomes the plan title instead of fake data), data rows below it,
formulas preserved as cell text, column kinds inferred simply from the
values. A trailing totals row made of SUM formulas (again, as our
generator writes) is recognised and turned back into totals_columns
instead of being duplicated as data. Nothing is invented: empty cells
stay empty.
"""
import io
import re
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .analyzer import MAX_UPLOAD_BYTES, InvalidWorkbook
from .schemas import ColumnSpec, SheetSpec, WorkbookPlan

MAX_SHEETS = 10
MAX_COLUMNS = 30
MAX_ROWS = 5000
_TOTALS_LABELS = {"المجموع", "total", "totaux", "summe", "gesamt"}
_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}")
_ARABIC_RE = re.compile(r"[\u0600-\u06FF]")


def _is_empty(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _cell_value(value):
    if value is None or isinstance(value, (str, int, float, bool)):
        if isinstance(value, str) and len(value) > 2000:
            return value[:2000]
        return value
    if isinstance(value, (datetime, date)):
        return value.date().isoformat() if isinstance(value, datetime) \
            else value.isoformat()
    return str(value)[:2000]


def _find_header(rows: list[list]) -> tuple[int, str | None]:
    """Return (header row index, title or None).

    A first non-empty row holding a single text cell with a fuller row
    right below it is a merged title row (our generator's layout, and a
    common hand-made one), not headers.
    """
    first = next((i for i, r in enumerate(rows)
                  if any(not _is_empty(v) for v in r)), None)
    if first is None:
        return 0, None
    filled = [v for v in rows[first] if not _is_empty(v)]
    if len(filled) == 1 and isinstance(filled[0], str):
        for nxt in range(first + 1, min(first + 3, len(rows))):
            below = [v for v in rows[nxt] if not _is_empty(v)]
            if len(below) >= 2:
                return nxt, filled[0].strip()[:160]
            if below:
                break
    return first, None


def _infer_kind(header: str, values: list) -> str:
    present = [v for v in values if not _is_empty(v)
               and not (isinstance(v, str) and v.startswith("="))]
    if not present:
        return "text"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool)
           for v in present):
        if "%" in header or "نسبة" in header:
            return "percent"
        if "درهم" in header or "مبلغ" in header or "أجر" in header:
            return "currency"
        return "number"
    if all(isinstance(v, str) and _ISO_DATE_RE.match(v.strip())
           for v in present):
        return "date"
    return "text"


def _sheet_plan(ws) -> tuple[SheetSpec, str | None]:
    max_col = min(ws.max_column or 1, MAX_COLUMNS)
    raw_rows = []
    for row in ws.iter_rows(min_row=1, max_row=MAX_ROWS + 5,
                            max_col=max_col, values_only=True):
        raw_rows.append(list(row))
        if len(raw_rows) > MAX_ROWS + 5:
            break
    header_idx, title = _find_header(raw_rows)
    header_row = raw_rows[header_idx] if raw_rows else []

    data_rows = raw_rows[header_idx + 1:]
    # Drop trailing fully-empty rows; keep internal blanks as they are.
    while data_rows and all(_is_empty(v) for v in data_rows[-1]):
        data_rows.pop()
    data_rows = data_rows[:MAX_ROWS]

    # Column count: widest extent of headers or data, at least 1.
    ncols = 1
    for row in [header_row] + data_rows:
        for i, value in enumerate(row):
            if not _is_empty(value):
                ncols = max(ncols, i + 1)
    ncols = min(ncols, MAX_COLUMNS)

    headers = []
    for i in range(ncols):
        value = header_row[i] if i < len(header_row) else None
        header = str(value).strip()[:120] if not _is_empty(value) \
            else f"عمود {i + 1}"
        headers.append(header)

    rows = [[_cell_value(row[i]) if i < len(row) else None
             for i in range(ncols)] for row in data_rows]

    # Recognise our generator's totals row so it is not duplicated.
    totals_columns: list[int] = []
    totals_label = "المجموع"
    if rows:
        last = rows[-1]
        label = str(last[0]).strip().lower() if last and last[0] else ""
        sum_cols = [i for i, v in enumerate(last)
                    if isinstance(v, str)
                    and re.match(r"=SUM\([A-Z]+\d+:[A-Z]+\d+\)$",
                                 v.strip().upper())]
        if label in _TOTALS_LABELS and sum_cols:
            totals_columns = sum_cols
            totals_label = str(last[0]).strip()[:60]
            rows = rows[:-1]

    columns = []
    for i, header in enumerate(headers):
        width = 18.0
        dimension = ws.column_dimensions.get(get_column_letter(i + 1))
        if dimension is not None and dimension.width:
            width = max(8.0, min(60.0, float(dimension.width)))
        columns.append(ColumnSpec(
            header=header, width=width,
            kind=_infer_kind(header, [r[i] for r in rows])))

    rtl = ws.sheet_view.rightToLeft
    if rtl is None:
        rtl = any(_ARABIC_RE.search(h) for h in headers)
    name = re.sub(r"[\[\]:*?/\\]", "-", ws.title).strip()[:31] or "ورقة"
    return SheetSpec(
        name=name, columns=columns, rows=rows, rtl=bool(rtl),
        totals_columns=totals_columns, totals_label=totals_label), title


def import_workbook(data: bytes, filename: str = "",
                    language: str | None = None) -> WorkbookPlan:
    if len(data) > MAX_UPLOAD_BYTES:
        raise InvalidWorkbook("الملف كبير جدًا (الحد الأقصى 10MB)")
    if not data.startswith(b"PK\x03\x04"):  # xlsx is a zip archive
        raise InvalidWorkbook("هذا الملف ليس ملف Excel بصيغة xlsx")
    try:
        wb = load_workbook(io.BytesIO(data), data_only=False)
    except Exception as exc:  # corrupted archive etc.
        raise InvalidWorkbook(
            "تعذّر فتح ملف Excel؛ قد يكون تالفًا أو محميًا بكلمة سر") from exc

    sheets: list[SheetSpec] = []
    title: str | None = None
    seen_names: set[str] = set()
    for ws in wb.worksheets[:MAX_SHEETS]:
        sheet, sheet_title = _sheet_plan(ws)
        if title is None and sheet_title:
            title = sheet_title
        base, suffix = sheet.name, 2
        while sheet.name in seen_names:
            sheet.name = f"{base[:28]} {suffix}"
            suffix += 1
        seen_names.add(sheet.name)
        sheets.append(sheet)
    wb.close()

    if not sheets:
        sheets = [SheetSpec(name="الجدول",
                            columns=[ColumnSpec(header="عمود 1")], rows=[])]
    if not title:
        stem = re.sub(r"\.xlsx$", "", filename or "", flags=re.IGNORECASE)
        title = stem.strip()[:160] or "مصنف مستورد"
    if language not in ("ar", "fr", "en", "de"):
        language = "ar" if any(
            _ARABIC_RE.search(c.header)
            for s in sheets for c in s.columns) else "en"
    return WorkbookPlan(title=title, language=language, sheets=sheets)


def import_csv(data: bytes, filename: str = "",
               language: str | None = None) -> WorkbookPlan:
    """Import a .csv (UTF-8 or Windows-1256, comma/semicolon/tab)."""
    import csv as _csv

    if len(data) > MAX_UPLOAD_BYTES:
        raise InvalidWorkbook("الملف كبير جدًا (الحد الأقصى 10MB)")
    text = None
    for encoding in ("utf-8-sig", "cp1256", "latin-1"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None or "\x00" in text:
        raise InvalidWorkbook("هذا الملف ليس ملف CSV نصيًا صحيحًا")
    sample = text[:4096]
    try:
        dialect = _csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except _csv.Error:
        delimiter = ";" if sample.count(";") > sample.count(",") else ","
    rows = [row for row in _csv.reader(io.StringIO(text),
                                       delimiter=delimiter)]
    rows = [r for r in rows if any(str(v).strip() for v in r)]
    if not rows:
        raise InvalidWorkbook("ملف CSV فارغ")
    headers = [str(v).strip()[:120] or f"عمود {i + 1}"
               for i, v in enumerate(rows[0][:MAX_COLUMNS])]
    ncols = len(headers)
    data_rows: list[list] = []
    for row in rows[1:MAX_ROWS + 1]:
        cells: list = []
        for i in range(ncols):
            raw = row[i].strip() if i < len(row) else ""
            if raw == "":
                cells.append(None)
                continue
            try:
                num = float(raw.replace(",", ".")
                            if re.fullmatch(r"-?\d+,\d+", raw) else raw)
                cells.append(int(num) if num == int(num)
                             and "." not in raw and "," not in raw else num)
            except ValueError:
                cells.append(raw[:2000])
        data_rows.append(cells)
    columns = [ColumnSpec(
        header=h, kind=_infer_kind(h, [r[i] for r in data_rows]))
        for i, h in enumerate(headers)]
    stem = re.sub(r"\.csv$", "", filename or "", flags=re.IGNORECASE)
    title = stem.strip()[:160] or "جدول CSV"
    if language not in ("ar", "fr", "en", "de"):
        language = "ar" if any(_ARABIC_RE.search(h) for h in headers) \
            else "en"
    sheet = SheetSpec(name="البيانات", columns=columns, rows=data_rows,
                      rtl=language == "ar")
    return WorkbookPlan(title=title, language=language, sheets=[sheet])


def import_any(data: bytes, filename: str = "",
               language: str | None = None) -> WorkbookPlan:
    name = (filename or "").lower()
    if name.endswith(".csv"):
        return import_csv(data, filename=filename, language=language)
    if name.endswith(".xlsx"):
        return import_workbook(data, filename=filename, language=language)
    raise InvalidWorkbook("يُقبل فقط ملف Excel بصيغة xlsx أو ملف CSV")
