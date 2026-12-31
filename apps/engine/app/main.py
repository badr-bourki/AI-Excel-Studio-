"""AI Excel Studio engine API. Local-first: no document leaves this machine
unless the operator explicitly configures an external AI provider. Images
leave only through /api/extract/image with the user's consent flag set.

All errors are flat {"code": ..., "message": ...} JSON with a message the
user can understand; stack traces never leave the engine.
"""
import io
import os
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from starlette.exceptions import HTTPException as StarletteHTTPException

from . import providers
from .analyzer import MAX_UPLOAD_BYTES, InvalidWorkbook, analyze_workbook
from .excel_engine import build_workbook
from .exporters import PdfExportUnavailable, build_csv, build_pdf
from .formula_assistant import suggest_formula
from .importer import import_workbook
from .pdf_extract import MAX_PDF_BYTES, PdfExtractError, extract_pdf
from .schemas import (CsvExportRequest, FormulaRequest, FormulaResponse,
                      PdfExportRequest, PlanRequest, PlanResponse, WorkbookPlan)
from .security import FormulaRejected, safe_filename
from .templates import TEMPLATES

VERSION = "0.2.0"
MAX_IMAGE_BYTES = 8 * 1024 * 1024
MAX_IMAGES = 4
LANGUAGES = ("ar", "fr", "en", "de")

app = FastAPI(title="AI Excel Studio Engine", version=VERSION)
app.add_middleware(
    CORSMiddleware,
    allow_origins=os.environ.get(
        "WEB_ORIGIN", "http://localhost:3000").split(","),
    allow_methods=["GET", "POST"],
    allow_headers=["Content-Type"],
)


def _error(status: int, code: str, message: str) -> HTTPException:
    return HTTPException(status_code=status,
                         detail={"code": code, "message": message})


@app.exception_handler(StarletteHTTPException)
async def http_exception_handler(request: Request,
                                 exc: StarletteHTTPException):
    if isinstance(exc.detail, dict) and "code" in exc.detail:
        return JSONResponse(status_code=exc.status_code, content=exc.detail)
    return JSONResponse(status_code=exc.status_code, content={
        "code": "error", "message": str(exc.detail)})


@app.exception_handler(RequestValidationError)
async def validation_handler(request: Request, exc: RequestValidationError):
    return JSONResponse(status_code=422, content={
        "code": "validation_error",
        "message": "البيانات المرسلة غير صالحة؛ تحقق من الحقول وحاول مجددًا"})


@app.exception_handler(Exception)
async def unhandled_handler(request: Request, exc: Exception):
    return JSONResponse(status_code=500, content={
        "code": "internal_error",
        "message": "حدث خطأ داخلي في المحرك؛ حاول مجددًا"})


def _language(value: str) -> str:
    return value if value in LANGUAGES else "ar"


def _download(data: bytes, media_type: str, filename: str,
              fallback_name: str) -> StreamingResponse:
    return StreamingResponse(
        io.BytesIO(data), media_type=media_type,
        headers={"Content-Disposition":
                 f'attachment; filename="{fallback_name}"; '
                 f"filename*=UTF-8''{quote(filename)}"})


@app.get("/health")
def health() -> dict:
    return {"status": "ok", "service": "ai-excel-studio-engine",
            "version": VERSION, "planner": providers.get_provider().name,
            "vision": providers.vision_configured()}


@app.post("/api/plan", response_model=PlanResponse)
def plan(request: PlanRequest) -> PlanResponse:
    return providers.get_provider().plan(
        request.prompt, request.language, request.current_plan)


@app.get("/api/templates")
def templates(language: str = "ar") -> dict:
    lang = _language(language)
    return {"templates": [
        {"id": key, "category": meta["category"],
         "name_ar": meta["name_ar"],
         "description_ar": meta["description_ar"],
         "plan": meta["builder"](lang).model_dump()}
        for key, meta in TEMPLATES.items()
    ]}


@app.post("/api/workbooks/generate")
def generate(plan_body: WorkbookPlan) -> StreamingResponse:
    try:
        data = build_workbook(plan_body)
    except FormulaRejected as exc:
        raise _error(422, "formula_rejected", str(exc)) from exc
    return _download(
        data,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        safe_filename(plan_body.title), "workbook.xlsx")


@app.post("/api/workbooks/analyze")
async def analyze(file: UploadFile = File(...)) -> dict:
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise _error(422, "invalid_file",
                     "يُقبل فقط ملف Excel بصيغة xlsx")
    data = await file.read(MAX_UPLOAD_BYTES + 1)
    try:
        return analyze_workbook(data)
    except InvalidWorkbook as exc:
        raise _error(422, "invalid_workbook", str(exc)) from exc


@app.post("/api/workbooks/import")
async def import_xlsx(file: UploadFile = File(...),
                      language: str = Form("")) -> dict:
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise _error(422, "invalid_file",
                     "يُقبل فقط ملف Excel بصيغة xlsx")
    data = await file.read(MAX_UPLOAD_BYTES + 1)
    try:
        plan = import_workbook(data, filename=file.filename or "",
                               language=language or None)
    except InvalidWorkbook as exc:
        raise _error(422, "invalid_workbook", str(exc)) from exc
    return {"plan": plan.model_dump()}


def _sniff_image(data: bytes) -> str | None:
    """Real image type from magic bytes, never from the filename."""
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png"
    if data.startswith(b"\xff\xd8\xff"):
        return "image/jpeg"
    if len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "image/webp"
    return None


@app.post("/api/extract/image", response_model=PlanResponse)
async def extract_image(files: list[UploadFile] = File(...),
                        language: str = Form("ar"),
                        consent: bool = Form(False)) -> PlanResponse:
    if not consent:
        raise _error(
            422, "consent_required",
            "لاستخراج جدول من صورة يجب أن توافق أولًا على إرسال الصورة "
            "إلى مزود الذكاء المهيأ (مثل Gemini)؛ بدون موافقتك لا تغادر "
            "الصورة جهازك.")
    if not files or len(files) > MAX_IMAGES:
        raise _error(422, "too_many_images",
                     f"يمكن إرسال من صورة واحدة إلى {MAX_IMAGES} صور في المرة")
    images: list[tuple[bytes, str]] = []
    for file in files:
        data = await file.read(MAX_IMAGE_BYTES + 1)
        if len(data) > MAX_IMAGE_BYTES:
            raise _error(422, "image_too_large",
                         "إحدى الصور كبيرة جدًا (الحد الأقصى 8MB للصورة)")
        mime = _sniff_image(data)
        if mime is None:
            raise _error(422, "invalid_image",
                         "يُقبل فقط صور PNG أو JPG أو WebP صحيحة")
        images.append((data, mime))
    provider = providers.get_vision_provider()
    if provider is None:
        raise _error(
            503, "vision_not_configured",
            "قراءة الصور تحتاج مزود رؤية مهيأً، وهو غير مهيأ حاليًا. "
            "فعّل Gemini بمفتاح مجاني (AI_PROVIDER=gemini مع "
            "GEMINI_API_KEY) أو أي مزود متوافق مع OpenAI يدعم الصور، "
            "ثم أعد المحاولة. المخطط المحلي لا يستطيع قراءة الصور.")
    try:
        return provider.extract_images(images, _language(language))
    except providers.VisionError as exc:
        raise _error(502, "vision_failed", str(exc)) from exc


@app.post("/api/extract/pdf", response_model=PlanResponse)
async def extract_pdf_endpoint(file: UploadFile = File(...),
                               language: str = Form("ar"),
                               pages: str = Form("")) -> PlanResponse:
    data = await file.read(MAX_PDF_BYTES + 1)
    try:
        return extract_pdf(data, language=_language(language),
                           pages=pages or None,
                           filename=file.filename or "")
    except PdfExtractError as exc:
        raise _error(exc.status, exc.code, exc.message) from exc


@app.post("/api/formula", response_model=FormulaResponse)
def formula(request: FormulaRequest) -> FormulaResponse:
    return suggest_formula(request.prompt, request.language,
                           request.columns)


@app.post("/api/workbooks/export/csv")
def export_csv(request: CsvExportRequest) -> StreamingResponse:
    if request.sheet_index >= len(request.plan.sheets):
        raise _error(422, "invalid_sheet", "رقم الورقة المطلوبة غير موجود")
    data = build_csv(request.plan, request.sheet_index)
    sheet = request.plan.sheets[request.sheet_index]
    filename = safe_filename(f"{request.plan.title}-{sheet.name}", "csv")
    return _download(data, "text/csv; charset=utf-8", filename, "sheet.csv")


@app.post("/api/workbooks/export/pdf")
def export_pdf(request: PdfExportRequest) -> StreamingResponse:
    try:
        data = build_pdf(request.plan)
    except PdfExportUnavailable as exc:
        raise _error(501, "pdf_unavailable", str(exc)) from exc
    except FormulaRejected as exc:
        raise _error(422, "formula_rejected", str(exc)) from exc
    return _download(data, "application/pdf",
                     safe_filename(request.plan.title, "pdf"),
                     "workbook.pdf")
