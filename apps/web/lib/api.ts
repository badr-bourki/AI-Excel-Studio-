import type {
  AnalysisResult, DataToolResult, DocumentPreviewItem, FormulaResponse,
  Health, Lang, Letterhead, PivotResult, PlanResponse, TemplateItem,
  WorkbookPlan,
} from "./types";

// Production (Vercel single project): engine is same-origin under /api.
// Local dev: FastAPI runs separately on :8000 unless overridden.
const ENGINE = process.env.NEXT_PUBLIC_ENGINE_URL
  ?? (process.env.NODE_ENV === "development" ? "http://localhost:8000" : "");

export class ApiError extends Error {
  status: number;
  code: string;
  constructor(message: string, status: number, code = "") {
    super(message);
    this.status = status;
    this.code = code;
  }
}

async function errorFrom(res: Response): Promise<ApiError> {
  const body = await res.json().catch(() => null);
  const detail = body?.detail ?? body;
  let message = `HTTP ${res.status}`;
  let code = "";
  if (typeof detail === "string") message = detail;
  else if (detail && typeof detail === "object") {
    message = detail.message ?? detail.error ?? message;
    code = detail.code ?? detail.error_code ?? "";
    if (Array.isArray(detail)) message = detail.map((d: { msg?: string }) => d.msg ?? "").filter(Boolean).join("؛ ") || message;
  }
  if (body?.message) message = body.message;
  if (body?.code) code = body.code;
  return new ApiError(message, res.status, code);
}

async function jsonOrThrow<T>(res: Response): Promise<T> {
  if (!res.ok) throw await errorFrom(res);
  return res.json() as Promise<T>;
}

async function fetchOrThrow(input: string, init?: RequestInit): Promise<Response> {
  try {
    return await fetch(input, init);
  } catch {
    throw new ApiError("تعذر الاتصال بالمحرك. تأكد أنه يعمل ثم حاول مجددًا.", 0, "network");
  }
}

function saveBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function filenameFrom(res: Response, fallback: string): string {
  const cd = res.headers.get("content-disposition") ?? "";
  const utf = cd.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf) { try { return decodeURIComponent(utf[1]); } catch { /* ignore */ } }
  const plain = cd.match(/filename="?([^";]+)"?/i);
  return plain ? plain[1] : fallback;
}

const safeName = (title: string) => title.replace(/[^\w\u0600-\u06FF-]+/g, "-").replace(/^-+|-+$/g, "") || "jadwal-pro";

export async function checkHealth(): Promise<Health> {
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/health`));
}

export async function requestPlan(
  prompt: string, language: Lang, currentPlan?: WorkbookPlan | null,
): Promise<PlanResponse> {
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/plan`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      prompt, language,
      ...(currentPlan ? { current_plan: currentPlan } : {}),
    }),
  }));
}

export async function fetchTemplates(language: Lang): Promise<TemplateItem[]> {
  const data = await jsonOrThrow<{ templates: TemplateItem[] }>(
    await fetchOrThrow(`${ENGINE}/api/templates?language=${language}`),
  );
  return data.templates ?? [];
}

export async function downloadWorkbook(plan: WorkbookPlan): Promise<void> {
  const res = await fetchOrThrow(`${ENGINE}/api/workbooks/generate`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(plan),
  });
  if (!res.ok) throw await errorFrom(res);
  saveBlob(await res.blob(), filenameFrom(res, `${safeName(plan.title)}.xlsx`));
}

export async function downloadCsv(plan: WorkbookPlan, sheetIndex: number): Promise<void> {
  const res = await fetchOrThrow(`${ENGINE}/api/workbooks/export/csv`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ plan, sheet_index: sheetIndex }),
  });
  if (!res.ok) throw await errorFrom(res);
  saveBlob(await res.blob(), filenameFrom(res, `${safeName(plan.title)}.csv`));
}

/** Throws ApiError with status 501 when the engine has no PDF exporter. */
export async function downloadPdf(plan: WorkbookPlan): Promise<void> {
  const res = await fetchOrThrow(`${ENGINE}/api/workbooks/export/pdf`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ plan }),
  });
  if (!res.ok) throw await errorFrom(res);
  saveBlob(await res.blob(), filenameFrom(res, `${safeName(plan.title)}.pdf`));
}

export async function analyzeWorkbook(file: File): Promise<AnalysisResult> {
  const form = new FormData();
  form.append("file", file);
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/workbooks/analyze`, { method: "POST", body: form }));
}

export async function importWorkbook(file: File): Promise<WorkbookPlan> {
  const form = new FormData();
  form.append("file", file);
  const data = await jsonOrThrow<{ plan: WorkbookPlan }>(
    await fetchOrThrow(`${ENGINE}/api/workbooks/import`, { method: "POST", body: form }),
  );
  return data.plan;
}

export async function extractImage(files: File[], language: Lang): Promise<PlanResponse> {
  const form = new FormData();
  for (const f of files) form.append("files", f);
  form.append("language", language);
  form.append("consent", "true");
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/extract/image`, { method: "POST", body: form }));
}

export async function extractPdf(file: File, language: Lang, pages?: string): Promise<PlanResponse> {
  const form = new FormData();
  form.append("file", file);
  form.append("language", language);
  if (pages && pages.trim()) form.append("pages", pages.trim());
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/extract/pdf`, { method: "POST", body: form }));
}

export async function requestFormula(
  prompt: string, language: Lang, columns: string[], sheets: string[] = [],
): Promise<FormulaResponse> {
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/formula`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ prompt, language, columns, sheets }),
  }));
}

// ------------------------------------------------------------ v0.3 tools

async function postJson<T>(path: string, body: unknown): Promise<T> {
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}${path}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  }));
}

export async function mergeFiles(files: File[], includeSource: boolean): Promise<DataToolResult> {
  const form = new FormData();
  for (const f of files) form.append("files", f);
  form.append("include_source", String(includeSource));
  return jsonOrThrow(await fetchOrThrow(`${ENGINE}/api/data/merge`,
    { method: "POST", body: form }));
}

export function matchPlans(body: Record<string, unknown>): Promise<DataToolResult> {
  return postJson("/api/data/match", body);
}

export function cleanPlan(body: Record<string, unknown>): Promise<DataToolResult> {
  return postJson("/api/data/clean", body);
}

export function pivotReport(body: Record<string, unknown>): Promise<PivotResult> {
  return postJson("/api/reports/pivot", body);
}

export function monthlyReport(body: Record<string, unknown>): Promise<PivotResult> {
  return postJson("/api/reports/monthly", body);
}

export function deadlineReport(body: Record<string, unknown>): Promise<DataToolResult> {
  return postJson("/api/deadlines", body);
}

export interface DocumentRequestBody {
  plan: WorkbookPlan; sheet_index: number;
  template: "certificate" | "letter" | "minutes";
  letterhead: Letterhead; row_indexes: number[]; all_rows: boolean;
  start_number: number; subject: string; body: string; signatory: string;
}

export async function previewDocuments(
  body: DocumentRequestBody,
): Promise<DocumentPreviewItem[]> {
  const data = await postJson<{ documents: DocumentPreviewItem[] }>(
    "/api/documents/preview", body);
  return data.documents ?? [];
}

export async function downloadDocuments(body: DocumentRequestBody): Promise<void> {
  const res = await fetchOrThrow(`${ENGINE}/api/documents/generate`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!res.ok) throw await errorFrom(res);
  saveBlob(await res.blob(), filenameFrom(res, "documents.pdf"));
}

export function explainFormula(
  formula: string, language: Lang, columns: string[], sheets: string[],
): Promise<FormulaResponse> {
  return postJson("/api/formula/explain",
                  { formula, language, columns, sheets });
}

export async function downloadSplit(
  plan: WorkbookPlan, sheetIndex: number, column: number,
  mode: "sheets" | "zip",
): Promise<void> {
  const res = await fetchOrThrow(`${ENGINE}/api/data/split`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ plan, sheet_index: sheetIndex, column, mode }),
  });
  if (!res.ok) throw await errorFrom(res);
  saveBlob(await res.blob(),
           filenameFrom(res, mode === "zip" ? "split.zip" : "split.xlsx"));
}
