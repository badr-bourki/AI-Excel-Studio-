"""CSV and PDF export of a WorkbookPlan.

CSV: UTF-8 with BOM (so Excel opens Arabic correctly), headers + rows of
the chosen sheet, formulas kept as text exactly as in the plan.

PDF: a real PDF rendered by the engine with reportlab. Arabic is shaped
with arabic-reshaper + python-bidi and set in Noto Sans Arabic when the
system provides it, with DejaVu Sans as fallback for Latin letters and
punctuation that Noto Sans Arabic lacks. This was verified visually
during development: Arabic words join and order correctly. If Arabic
text is present but no Arabic font/shaper is available, we refuse with
PdfExportUnavailable (HTTP 501) and point at browser printing instead
of emitting a garbled PDF. Formula cells are shown as computed values
via a small safe evaluator (arithmetic + the whitelisted functions our
templates use); anything it cannot evaluate is left blank, never guessed.
"""
import csv
import glob
import io
import os
import re
from datetime import date
from xml.sax.saxutils import escape as xml_escape

from openpyxl.utils import column_index_from_string, get_column_letter

from .schemas import SheetSpec, WorkbookPlan

ARABIC_RE = re.compile(r"[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]")


class PdfExportUnavailable(RuntimeError):
    pass


# ------------------------------------------------------------------- CSV

def build_csv(plan: WorkbookPlan, sheet_index: int) -> bytes:
    sheet = plan.sheets[sheet_index]
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\r\n")
    writer.writerow([c.header for c in sheet.columns])
    for row_index, row in enumerate(sheet.rows):
        cells = []
        for col_index in range(len(sheet.columns)):
            template = sheet.computed_columns.get(str(col_index))
            if template:
                # CSV data starts at row 2 (header is row 1).
                cells.append(template.format(row=row_index + 2))
            else:
                value = row[col_index] if col_index < len(row) else None
                cells.append("" if value is None else value)
        writer.writerow(cells)
    if sheet.totals_columns:
        totals = [""] * len(sheet.columns)
        totals[0] = sheet.totals_label
        first, last = 2, len(sheet.rows) + 1
        for col_index in sheet.totals_columns:
            if col_index < len(sheet.columns) and sheet.rows:
                letter = get_column_letter(col_index + 1)
                totals[col_index] = f"=SUM({letter}{first}:{letter}{last})"
        writer.writerow(totals)
    return b"\xef\xbb\xbf" + buffer.getvalue().encode("utf-8")


# ------------------------------------------------- safe formula evaluator
# Only for displaying values in the PDF. Supports arithmetic, comparisons,
# cell refs/ranges and the whitelisted functions our templates use.

_TOKEN_RE = re.compile(r"""
    \s*(?:(?P<number>\d+(?:\.\d+)?%?)
    |(?P<string>"(?:[^"]|"")*")
    |(?P<ref>\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)
    |(?P<name>[A-Za-z_][A-Za-z0-9_.]*)
    |(?P<op><=|>=|<>|[+\-*/(),:=<>%]))
""", re.VERBOSE)


class _EvalError(ValueError):
    pass


class _Evaluator:
    def __init__(self, sheet: SheetSpec):
        self.sheet = sheet
        self.tokens: list[tuple[str, str]] = []
        self.pos = 0
        self.depth = 0

    def cell_value(self, col: int, excel_row: int):
        """Value of a cell addressed Excel-style (title row 1, headers 2)."""
        row_index = excel_row - 3
        if col >= len(self.sheet.columns) or row_index < 0 \
                or row_index >= len(self.sheet.rows):
            return None
        template = self.sheet.computed_columns.get(str(col))
        if template:
            return self.evaluate(template.format(row=excel_row))
        row = self.sheet.rows[row_index]
        value = row[col] if col < len(row) else None
        if isinstance(value, str) and value.startswith("="):
            return self.evaluate(value)
        return value

    def evaluate(self, formula: str):
        if self.depth > 20:
            raise _EvalError("too deep")
        self.depth += 1
        try:
            text = formula[1:] if formula.startswith("=") else formula
            outer_tokens, outer_pos = self.tokens, self.pos
            self.tokens = self._tokenize(text)
            self.pos = 0
            value = self._parse_expr()
            if self.pos != len(self.tokens):
                raise _EvalError("trailing tokens")
            self.tokens, self.pos = outer_tokens, outer_pos
            return value
        finally:
            self.depth -= 1

    def _tokenize(self, text: str) -> list[tuple[str, str]]:
        tokens, pos = [], 0
        while pos < len(text):
            if text[pos].isspace():
                pos += 1
                continue
            match = _TOKEN_RE.match(text, pos)
            if not match or match.end() == pos:
                raise _EvalError(f"bad token at {pos}")
            kind = match.lastgroup
            tokens.append((kind, match.group(kind)))
            pos = match.end()
        return tokens

    def _peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) \
            else (None, None)

    def _next(self):
        token = self._peek()
        self.pos += 1
        return token

    def _expect_op(self, op: str):
        kind, value = self._next()
        if kind != "op" or value != op:
            raise _EvalError(f"expected {op}")

    def _parse_expr(self):
        return self._parse_comparison()

    def _parse_comparison(self):
        left = self._parse_additive()
        kind, value = self._peek()
        if kind == "op" and value in ("=", "<>", "<", ">", "<=", ">="):
            self._next()
            right = self._parse_additive()
            return self._compare(left, value, right)
        return left

    @staticmethod
    def _compare(left, op, right):
        if op in ("=", "<>"):
            equal = (left in (None, "") and right in (None, "")) or \
                left == right
            return equal if op == "=" else not equal
        if left is None or right is None:
            raise _EvalError("compare empty")
        return {"<": left < right, ">": left > right,
                "<=": left <= right, ">=": left >= right}[op]

    def _parse_additive(self):
        value = self._parse_term()
        while self._peek()[1] in ("+", "-") and self._peek()[0] == "op":
            op = self._next()[1]
            right = self._parse_term()
            value = self._arith(value, op, right)
        return value

    def _parse_term(self):
        value = self._parse_factor()
        while self._peek()[1] in ("*", "/") and self._peek()[0] == "op":
            op = self._next()[1]
            right = self._parse_factor()
            value = self._arith(value, op, right)
        return value

    @staticmethod
    def _arith(left, op, right):
        if isinstance(left, bool) or isinstance(right, bool):
            raise _EvalError("bool arithmetic")
        left = 0 if left in (None, "") else left
        right = 0 if right in (None, "") else right
        if not isinstance(left, (int, float)) \
                or not isinstance(right, (int, float)):
            raise _EvalError("non-numeric arithmetic")
        if op == "+":
            return left + right
        if op == "-":
            return left - right
        if op == "*":
            return left * right
        if right == 0:
            raise _EvalError("division by zero")
        return left / right

    def _parse_factor(self):
        kind, value = self._peek()
        if kind == "op" and value in ("+", "-"):
            self._next()
            operand = self._parse_factor()
            if not isinstance(operand, (int, float)):
                raise _EvalError("unary on non-number")
            return operand if value == "+" else -operand
        return self._parse_atom()

    def _parse_atom(self):
        kind, value = self._next()
        if kind == "number":
            if value.endswith("%"):
                return float(value[:-1]) / 100
            return float(value) if "." in value else int(value)
        if kind == "string":
            return value[1:-1].replace('""', '"')
        if kind == "op" and value == "(":
            inner = self._parse_expr()
            self._expect_op(")")
            return inner
        if kind == "ref":
            return self._ref_value(value)
        if kind == "name":
            return self._call(value.upper())
        raise _EvalError(f"unexpected {kind} {value}")

    def _ref_value(self, ref: str):
        ref = ref.replace("$", "").upper()
        if ":" in ref:
            start, end = ref.split(":")
            match_a = re.fullmatch(r"([A-Z]+)(\d+)", start)
            match_b = re.fullmatch(r"([A-Z]+)(\d+)", end)
            if not match_a or not match_b:
                raise _EvalError("bad range")
            col_a = column_index_from_string(match_a.group(1)) - 1
            col_b = column_index_from_string(match_b.group(1)) - 1
            row_a, row_b = int(match_a.group(2)), int(match_b.group(2))
            values = []
            for row in range(min(row_a, row_b), max(row_a, row_b) + 1):
                for col in range(min(col_a, col_b), max(col_a, col_b) + 1):
                    values.append(self.cell_value(col, row))
            return values
        match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        if not match:
            raise _EvalError("bad ref")
        col = column_index_from_string(match.group(1)) - 1
        return self.cell_value(col, int(match.group(2)))

    def _call(self, name: str):
        self._expect_op("(")
        args = []
        if self._peek() != ("op", ")"):
            while True:
                args.append(self._parse_expr())
                if self._peek() == ("op", ","):
                    self._next()
                    continue
                break
        self._expect_op(")")

        def numbers():
            flat = []
            for arg in args:
                flat.extend(arg if isinstance(arg, list) else [arg])
            return [v for v in flat
                    if isinstance(v, (int, float))
                    and not isinstance(v, bool)]

        if name == "IF":
            if len(args) not in (2, 3):
                raise _EvalError("IF args")
            return args[1] if args[0] else (args[2] if len(args) == 3
                                             else False)
        if name == "IFERROR":
            return args[0]
        if name == "OR":
            return any(bool(a) for a in args)
        if name == "AND":
            return all(bool(a) for a in args)
        if name == "NOT":
            return not bool(args[0])
        if name == "SUM":
            return sum(numbers())
        if name == "AVERAGE":
            nums = numbers()
            if not nums:
                raise _EvalError("average of nothing")
            return sum(nums) / len(nums)
        if name == "COUNT":
            return len(numbers())
        if name == "COUNTA":
            flat = []
            for arg in args:
                flat.extend(arg if isinstance(arg, list) else [arg])
            return sum(1 for v in flat if v not in (None, ""))
        if name == "COUNTIF":
            values = args[0] if isinstance(args[0], list) else [args[0]]
            return sum(1 for v in values if v == args[1])
        if name == "MIN":
            return min(numbers())
        if name == "MAX":
            return max(numbers())
        if name == "ABS":
            return abs(args[0])
        if name == "ROUND":
            return round(float(args[0]), int(args[1]) if len(args) > 1 else 0)
        if name == "TODAY":
            return date.today().isoformat()
        if name == "ISBLANK":
            return args[0] in (None, "")
        if name == "ISNUMBER":
            return isinstance(args[0], (int, float)) \
                and not isinstance(args[0], bool)
        raise _EvalError(f"unsupported function {name}")


def display_value(sheet: SheetSpec, row_index: int, col_index: int):
    """The value a PDF should show for a cell (formulas evaluated)."""
    evaluator = _Evaluator(sheet)
    try:
        return evaluator.cell_value(col_index, row_index + 3)
    except Exception:
        return None


# ------------------------------------------------------------------- PDF

_BUNDLED_FONTS = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                              "fonts")
_FONT_CANDIDATES = {
    "arabic": [
        os.environ.get("ENGINE_ARABIC_FONT", ""),
        os.path.join(_BUNDLED_FONTS, "NotoSansArabic-Regular.ttf"),
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoKufiArabic-Regular.ttf",
    ],
    "arabic_bold": [
        os.environ.get("ENGINE_ARABIC_FONT_BOLD", ""),
        os.path.join(_BUNDLED_FONTS, "NotoSansArabic-Bold.ttf"),
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Bold.ttf",
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Bold.ttf",
        "/usr/share/fonts/truetype/noto/NotoKufiArabic-Bold.ttf",
    ],
    "fallback": [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ],
    "fallback_bold": [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    ],
}
_registered: set[str] = set()


def _materialize_bundled_font(filename: str) -> str | None:
    """Decode a base64-bundled font to /tmp (repo stays text-only)."""
    src = os.path.join(_BUNDLED_FONTS, filename + ".b64")
    if not os.path.isfile(src):
        return None
    import base64
    import tempfile

    dest = os.path.join(tempfile.gettempdir(), "ai-excel-studio-" + filename)
    try:
        if not os.path.isfile(dest):
            with open(src, "rb") as fh:
                data = base64.b64decode(fh.read())
            with open(dest, "wb") as fh:
                fh.write(data)
        return dest
    except Exception:
        return None


def _find_font(kind: str) -> str | None:
    for candidate in _FONT_CANDIDATES[kind]:
        if candidate and os.path.isfile(candidate):
            return candidate
    bundled = {"arabic": "NotoSansArabic-Regular.ttf",
               "arabic_bold": "NotoSansArabic-Bold.ttf"}.get(kind)
    if bundled:
        path = _materialize_bundled_font(bundled)
        if path:
            return path
    patterns = {
        "arabic": "**/NotoSansArabic-Regular.ttf",
        "arabic_bold": "**/NotoSansArabic-Bold.ttf",
        "fallback": "**/DejaVuSans.ttf",
        "fallback_bold": "**/DejaVuSans-Bold.ttf",
    }
    for root in ("/usr/share/fonts", "/usr/local/share/fonts"):
        hits = glob.glob(os.path.join(root, patterns[kind]), recursive=True)
        if hits:
            return hits[0]
    return None


def _register_fonts() -> dict[str, str | None]:
    """Register TTFs with reportlab once; returns font names by role."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    names: dict[str, str | None] = {}
    for role, font_name in [("arabic", "EngineArabic"),
                            ("arabic_bold", "EngineArabic-Bold"),
                            ("fallback", "EngineFallback"),
                            ("fallback_bold", "EngineFallback-Bold")]:
        path = _find_font(role)
        if path is None:
            names[role] = None
            continue
        if font_name not in _registered:
            pdfmetrics.registerFont(TTFont(font_name, path))
            _registered.add(font_name)
        names[role] = font_name
    # Bold falls back to regular of the same family when missing.
    names["arabic_bold"] = names["arabic_bold"] or names["arabic"]
    names["fallback_bold"] = names["fallback_bold"] or names["fallback"]
    return names


def _shape(text: str) -> str:
    """Logical-order text -> visual-order shaped text for reportlab."""
    if not ARABIC_RE.search(text):
        return text
    import arabic_reshaper
    from bidi.algorithm import get_display

    # Keep Latin/digit runs (dates, codes, amounts) in their own order.
    text = re.sub(r"[A-Za-z0-9][A-Za-z0-9 ._/%()+\-]*[A-Za-z0-9%]|[A-Za-z0-9]",
                  lambda m: "\u202a" + m.group(0) + "\u202c", text)
    return get_display(arabic_reshaper.reshape(text))


# Characters Noto Sans Arabic actually contains besides Arabic itself.
_ARABIC_FONT_EXTRA = set("0123456789 .,:-")


def _paragraph_text(text: str, fonts: dict, bold: bool) -> str:
    """Shaped text as reportlab Paragraph markup with font fallback runs."""
    shaped = _shape(text)
    arabic_font = fonts["arabic_bold" if bold else "arabic"]
    fallback_font = fonts["fallback_bold" if bold else "fallback"] \
        or "Helvetica-Bold" if bold else \
        (fonts["fallback"] or "Helvetica")
    if arabic_font is None:
        return xml_escape(shaped)
    parts, run, run_is_arabic = [], "", None

    def flush():
        if run:
            escaped = xml_escape(run)
            if run_is_arabic:
                parts.append(f'<font name="{arabic_font}">{escaped}</font>')
            else:
                parts.append(f'<font name="{fallback_font}">{escaped}</font>')

    for char in shaped:
        is_arabic = bool(ARABIC_RE.match(char)) or char in _ARABIC_FONT_EXTRA
        if run_is_arabic is None or is_arabic == run_is_arabic:
            run += char
            run_is_arabic = is_arabic
        else:
            flush()
            run, run_is_arabic = char, is_arabic
    flush()
    return "".join(parts)


def _format_value(value, kind: str) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, bool):
        return "نعم" if value else "لا"
    if isinstance(value, (int, float)):
        if kind == "percent":
            return f"{value * 100:.1f}%"
        if kind == "currency":
            return f"{value:,.2f} د.م."
        if float(value) == int(value):
            return f"{int(value):,}"
        return f"{value:,.2f}"
    return str(value)


def build_pdf(plan: WorkbookPlan) -> bytes:
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
        from reportlab.lib.pagesizes import A3, A4, LETTER, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import inch
        from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate,
                                        Spacer, Table, TableStyle)
    except ImportError as exc:
        raise PdfExportUnavailable(
            "مكتبة إنشاء PDF غير مثبتة في المحرك حاليًا") from exc

    has_arabic = bool(ARABIC_RE.search(plan.title)) or any(
        ARABIC_RE.search(c.header) or ARABIC_RE.search(str(v or ""))
        for s in plan.sheets for c in s.columns for v in [c.header]) or any(
        ARABIC_RE.search(str(cell))
        for s in plan.sheets for row in s.rows for cell in row
        if isinstance(cell, str))
    fonts = _register_fonts()
    if has_arabic:
        if fonts["arabic"] is None:
            raise PdfExportUnavailable(
                "لا يوجد خط عربي في نظام المحرك، فلن ننتج PDF بعربية "
                "مشوهة. استعمل طباعة المتصفح من الواجهة لتصدير PDF.")
        try:
            import arabic_reshaper  # noqa: F401
            from bidi.algorithm import get_display  # noqa: F401
        except ImportError as exc:
            raise PdfExportUnavailable(
                "أدوات تشكيل العربية غير مثبتة في المحرك، فلن ننتج PDF "
                "بعربية مشوهة. استعمل طباعة المتصفح من الواجهة.") from exc

    ps = plan.print_settings
    page_size = {"A4": A4, "A3": A3, "Letter": LETTER}[
        ps.paper_size if ps else "A4"]
    orientation = ps.orientation if ps else (
        "landscape" if max(len(s.columns) for s in plan.sheets) > 6
        else "portrait")
    if orientation == "landscape":
        page_size = landscape(page_size)
    margin = {"narrow": 0.35, "normal": 0.55, "wide": 0.9}[
        ps.margin if ps else "normal"] * inch

    base_font = fonts["arabic"] or fonts["fallback"] or "Helvetica"
    bold_font = fonts["arabic_bold"] or fonts["fallback_bold"] \
        or "Helvetica-Bold"

    def style(name, size, bold=False, align=TA_LEFT, color=None, leading=None):
        return ParagraphStyle(
            name, fontName=bold_font if bold else base_font, fontSize=size,
            leading=leading or size * 1.45, alignment=align,
            textColor=color or colors.HexColor("#1F2937"))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=page_size, leftMargin=margin, rightMargin=margin,
        topMargin=margin, bottomMargin=margin,
        title=plan.title, author="AI Excel Studio")
    available = page_size[0] - 2 * margin
    story = [Paragraph(_paragraph_text(plan.title, fonts, bold=True),
                       style("title", 16, bold=True, align=TA_CENTER)),
             Spacer(1, 10)]

    for sheet_index, sheet in enumerate(plan.sheets):
        if sheet_index > 0:
            story.append(PageBreak())
            story.append(Paragraph(
                _paragraph_text(sheet.name, fonts, bold=True),
                style(f"sheet{sheet_index}", 13, bold=True, align=TA_CENTER)))
            story.append(Spacer(1, 8))
        align = TA_RIGHT if sheet.rtl else TA_LEFT
        header_style = style(f"h{sheet_index}", 10, bold=True, align=align,
                             color=colors.white)
        cell_style = style(f"c{sheet_index}", 10, align=align)
        total_style = style(f"t{sheet_index}", 10, bold=True, align=align,
                            color=colors.HexColor("#115E59"))

        header = [Paragraph(_paragraph_text(c.header, fonts, bold=True),
                            header_style) for c in sheet.columns]
        rows = []
        numeric_sums = {i: 0.0 for i in sheet.totals_columns}
        for row_index, _row in enumerate(sheet.rows):
            cells = []
            for col_index, column in enumerate(sheet.columns):
                value = display_value(sheet, row_index, col_index)
                if col_index in numeric_sums and \
                        isinstance(value, (int, float)) \
                        and not isinstance(value, bool):
                    numeric_sums[col_index] += value
                cells.append(Paragraph(
                    _paragraph_text(_format_value(value, column.kind),
                                    fonts, bold=False), cell_style))
            rows.append(cells)
        data = [header] + rows
        if sheet.totals_columns:
            totals = []
            for col_index, column in enumerate(sheet.columns):
                if col_index == 0:
                    text = sheet.totals_label
                elif col_index in numeric_sums:
                    text = _format_value(numeric_sums[col_index], column.kind)
                else:
                    text = ""
                totals.append(Paragraph(
                    _paragraph_text(text, fonts, bold=True), total_style))
            data.append(totals)
        if sheet.rtl:
            data = [list(reversed(row)) for row in data]

        widths = [c.width for c in sheet.columns]
        if sheet.rtl:
            widths = list(reversed(widths))
        scale = available / sum(widths)
        col_widths = [w * scale for w in widths]
        table = Table(data, colWidths=col_widths, repeatRows=1)
        header_bg = colors.HexColor(
            "#" + (sheet.header_color or "0F766E"))
        table_style = [
            ("BACKGROUND", (0, 0), (-1, 0), header_bg),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ]
        if len(data) > 2:
            table_style.append(
                ("ROWBACKGROUNDS", (0, 1), (-1, -2 if sheet.totals_columns
                                               else -1),
                 [colors.white, colors.HexColor("#ECFDF5")]))
        if sheet.totals_columns and len(data) > 1:
            table_style.append(
                ("BACKGROUND", (0, -1), (-1, -1),
                 colors.HexColor("#CCFBF1")))
        table.setStyle(TableStyle(table_style))
        story.append(table)

    show_pages = ps.page_numbers if ps else True
    show_date = ps.header_date if ps else True
    show_title = ps.header_title if ps else True

    def on_page(canvas, doc_):
        canvas.saveState()
        canvas.setFont(base_font, 9)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        if show_title:
            canvas.drawCentredString(
                page_size[0] / 2, page_size[1] - margin * 0.65,
                _shape(plan.title))
        if show_date:
            canvas.drawString(margin, margin * 0.55,
                              date.today().isoformat())
        if show_pages:
            canvas.drawCentredString(
                page_size[0] / 2, margin * 0.55,
                _shape(f"صفحة {doc_.page}"))
        canvas.restoreState()

    doc.build(story, onFirstPage=on_page, onLaterPages=on_page)
    return buffer.getvalue()
