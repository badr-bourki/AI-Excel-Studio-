"""Strict Pydantic schemas: the only contract between planner/AI and the Excel engine.

The planner (local today, an AI provider later) may only emit these JSON
operations. It never emits code, and nothing outside this schema executes.
"""
import re
from typing import Literal, Optional, Union

from pydantic import BaseModel, Field, field_validator, model_validator

CellValue = Union[str, int, float, bool, None]
Language = Literal["ar", "fr", "en", "de"]
ColumnKind = Literal["text", "number", "currency", "percent", "date"]

FORBIDDEN_SHEET_CHARS = set("[]:*?/\\")
_HEX6_RE = re.compile(r"^#?[0-9A-Fa-f]{6}$")


class ColumnSpec(BaseModel):
    header: str = Field(min_length=1, max_length=120)
    width: float = Field(default=18, ge=8, le=60)
    kind: ColumnKind = "text"
    options: Optional[list[str]] = Field(default=None, max_length=30)


class SheetSpec(BaseModel):
    name: str = Field(min_length=1, max_length=31)
    columns: list[ColumnSpec] = Field(min_length=1, max_length=30)
    rows: list[list[CellValue]] = Field(default_factory=list, max_length=5000)
    rtl: bool = True
    totals_columns: list[int] = Field(default_factory=list, max_length=30)
    # column index (as string in JSON) -> formula template using {row}, e.g. "=IF(C{row}=\"\",\"\",C{row}-D{row})"
    computed_columns: dict[str, str] = Field(default_factory=dict)
    totals_label: str = Field(default="المجموع", max_length=60)
    # Optional header fill colour as 6 hex digits (a leading "#" is accepted
    # and stripped). None keeps the engine's default emerald.
    header_color: Optional[str] = None
    # Column indexes whose data cells are rendered bold.
    bold_columns: list[int] = Field(default_factory=list, max_length=30)
    # Per-row fill colour (6 hex digits) or None; used by deadline alerts.
    row_fills: list[Optional[str]] = Field(default_factory=list,
                                           max_length=5000)
    # Ordinary Excel sheet protection on export (no password; it only
    # discourages accidental edits, it is not strong security).
    protected: bool = False

    @field_validator("name")
    @classmethod
    def _valid_sheet_name(cls, v: str) -> str:
        if FORBIDDEN_SHEET_CHARS & set(v):
            raise ValueError("sheet name contains forbidden characters")
        return v.strip()

    @field_validator("header_color")
    @classmethod
    def _valid_header_color(cls, v: Optional[str]) -> Optional[str]:
        if v is None:
            return None
        v = v.strip()
        if not _HEX6_RE.match(v):
            raise ValueError("header_color must be 6 hex digits")
        return v.lstrip("#").upper()

    @field_validator("rows")
    @classmethod
    def _row_widths(cls, rows):
        for row in rows:
            if len(row) > 30:
                raise ValueError("row has too many cells")
            for cell in row:
                if isinstance(cell, str) and len(cell) > 2000:
                    raise ValueError("cell text too long")
        return rows


class PrintSettings(BaseModel):
    """Page setup applied by the Excel engine and the PDF exporter."""
    paper_size: Literal["A4", "A3", "Letter"] = "A4"
    orientation: Literal["portrait", "landscape"] = "portrait"
    fit_to_width: bool = True
    fit_to_height: bool = False
    margin: Literal["narrow", "normal", "wide"] = "normal"
    repeat_headers: bool = True
    page_numbers: bool = True
    header_date: bool = True
    header_title: bool = True
    # Optional print area in A1 notation, e.g. "A1:F40". Empty = whole sheet.
    print_area: str = Field(default="", max_length=40)
    # Institution name printed in the page footer.
    institution_footer: str = Field(default="", max_length=120)


class ChartSpec(BaseModel):
    """One real openpyxl chart drawn from a sheet's data columns."""
    sheet_index: int = Field(default=0, ge=0, le=9)
    type: Literal["bar", "line", "pie", "area"] = "bar"
    category_column: int = Field(ge=0, le=29)
    value_column: int = Field(ge=0, le=29)
    title: str = Field(default="", max_length=120)


class WorkbookPlan(BaseModel):
    operation: Literal["create_workbook"] = "create_workbook"
    title: str = Field(min_length=1, max_length=160)
    language: Language = "ar"
    sheets: list[SheetSpec] = Field(min_length=1, max_length=10)
    # None keeps the engine's legacy automatic page setup (A4, orientation
    # by column count, fit to width, repeating rows, page numbers).
    print_settings: Optional[PrintSettings] = None
    chart: Optional[ChartSpec] = None

    @model_validator(mode="after")
    def _chart_within_plan(self) -> "WorkbookPlan":
        if self.chart is not None:
            if self.chart.sheet_index >= len(self.sheets):
                raise ValueError("chart sheet_index out of range")
            ncols = len(self.sheets[self.chart.sheet_index].columns)
            if self.chart.category_column >= ncols \
                    or self.chart.value_column >= ncols:
                raise ValueError("chart column out of range")
        return self


class PlanRequest(BaseModel):
    prompt: str = Field(min_length=3, max_length=2000)
    language: Language = "ar"
    # When present, the prompt is an edit request against this plan instead
    # of a request for a brand-new workbook.
    current_plan: Optional[WorkbookPlan] = None


class PlanResponse(BaseModel):
    plan: WorkbookPlan
    explanation: str
    planner: str  # "local" today; an AI provider name later. Never hidden.
    matched_template: Optional[str] = None


class FormulaRequest(BaseModel):
    prompt: str = Field(min_length=2, max_length=1000)
    language: Language = "ar"
    columns: list[str] = Field(default_factory=list, max_length=30)
    sheets: list[str] = Field(default_factory=list, max_length=10)


class FormulaExplainRequest(BaseModel):
    formula: str = Field(min_length=2, max_length=2000)
    language: Language = "ar"
    columns: list[str] = Field(default_factory=list, max_length=30)
    sheets: list[str] = Field(default_factory=list, max_length=10)


class SplitRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    column: int = Field(ge=0, le=29)
    mode: Literal["sheets", "zip"] = "sheets"


class FormulaResponse(BaseModel):
    formula: str  # "" when the request was not understood or was refused
    explanation: str
    example: str
    safe: bool
    planner: str


class CsvExportRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)


class PdfExportRequest(BaseModel):
    plan: WorkbookPlan


# ------------------------------------------------------------ v0.3 tools

class CleanRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    trim: bool = True
    phones: bool = True
    dates: bool = True
    dedupe: bool = True


class MatchRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    lookup_plan: WorkbookPlan
    lookup_sheet_index: int = Field(default=0, ge=0, le=9)
    key_column: int = Field(ge=0, le=29)
    lookup_key_column: int = Field(ge=0, le=29)
    add_columns: Optional[list[int]] = Field(default=None, max_length=30)


class PivotRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    group_column: int = Field(ge=0, le=29)
    value_column: Optional[int] = Field(default=None, ge=0, le=29)


class MonthlyRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    date_column: int = Field(ge=0, le=29)
    value_column: Optional[int] = Field(default=None, ge=0, le=29)


class DeadlineRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    date_column: int = Field(ge=0, le=29)
    days: int = Field(ge=0, le=3650)
    status_column: Optional[int] = Field(default=None, ge=0, le=29)
    warn_days: int = Field(default=3, ge=0, le=365)
    today: Optional[str] = Field(default=None, max_length=10)


class Letterhead(BaseModel):
    kingdom: str = Field(default="المملكة المغربية", max_length=120)
    region: str = Field(default="", max_length=160)   # عمالة / إقليم / مقاطعة
    annex: str = Field(default="", max_length=160)    # الملحقة الإدارية
    service: str = Field(default="", max_length=160)  # المصلحة
    city: str = Field(default="", max_length=80)


class DocumentRequest(BaseModel):
    plan: WorkbookPlan
    sheet_index: int = Field(default=0, ge=0, le=9)
    template: Literal["certificate", "letter", "minutes"] = "certificate"
    letterhead: Letterhead = Field(default_factory=Letterhead)
    row_indexes: list[int] = Field(default_factory=list, max_length=500)
    all_rows: bool = False
    start_number: int = Field(default=1, ge=0, le=999999)
    subject: str = Field(default="", max_length=200)
    body: str = Field(default="", max_length=6000)
    signatory: str = Field(default="", max_length=120)
