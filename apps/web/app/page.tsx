"use client";

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle, ArrowDownWideNarrow, BarChart3, Bold, CalendarCheck, CheckCircle2,
  Copy, Download, FileSpreadsheet, FileText, FileUp, FolderOpen, History, Home as HomeIcon,
  ImageUp, Languages, LayoutGrid, Loader2, Mail, Package, Pencil, Plus, Printer,
  Redo2, RefreshCw, Save, Search, Settings, ShieldCheck, Sigma, Sparkles, Table2,
  Trash2, Undo2, Users, X,
} from "lucide-react";
import { z } from "zod";
import { CATEGORIES, EXAMPLES, categoryId, categoryLabel, t } from "../lib/i18n";
import {
  ApiError, analyzeWorkbook, checkHealth, downloadCsv, downloadPdf, downloadWorkbook,
  explainFormula, extractImage, extractPdf, fetchTemplates, importWorkbook,
  requestFormula, requestPlan,
} from "../lib/api";
import DataTools from "./data-tools";
import type {
  AnalysisResult, ChartSpec, FormulaResponse, Health, Lang, PrintSettings,
  SheetSpec, TemplateItem, WorkbookPlan,
} from "../lib/types";
import { DEFAULT_PRINT } from "../lib/types";

type View = "home" | "workspace" | "templates" | "files" | "settings";
type Tool = "edit" | "ai" | "formula" | "chart" | "extract" | "print" | "data";

interface ProjectVersion { id: string; createdAt: number; plan: WorkbookPlan }
interface Project {
  id: string; name: string; updatedAt: number; plan: WorkbookPlan;
  versions: ProjectVersion[];
}

const LANGS: { id: Lang; label: string }[] = [
  { id: "ar", label: "العربية" }, { id: "fr", label: "Français" },
  { id: "en", label: "English" }, { id: "de", label: "Deutsch" },
];
const promptSchema = z.string().trim().min(3);
const PROJECTS_KEY = "jadwal-projects-v1";
const HEADER_COLORS = ["#0f766e", "#1d4ed8", "#7c3aed", "#b45309", "#be123c", "#334155", "#15803d", "#0e7490"];
const CHART_COLORS = ["#0f766e", "#1d4ed8", "#f59e0b", "#e11d48", "#7c3aed", "#0891b2", "#65a30d", "#db2777", "#475569", "#ea580c"];

const clone = <T,>(v: T): T => JSON.parse(JSON.stringify(v)) as T;
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36);

function normalizePlan(plan: WorkbookPlan): WorkbookPlan {
  const p = clone(plan);
  p.print_settings = { ...DEFAULT_PRINT, ...(p.print_settings ?? {}) };
  if (p.chart === undefined) p.chart = null;
  for (const s of p.sheets) {
    s.totals_columns = s.totals_columns ?? [];
    s.computed_columns = s.computed_columns ?? {};
    s.bold_columns = s.bold_columns ?? [];
    if (s.header_color === undefined) s.header_color = null;
    const n = s.columns.length;
    s.rows = (s.rows ?? []).map((r) => {
      const row = [...r];
      while (row.length < n) row.push(null);
      return row.slice(0, n);
    });
  }
  return p;
}

function colLetter(idx: number): string {
  let s = ""; let n = idx + 1;
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function letterIdx(letters: string): number {
  let idx = 0;
  for (const ch of letters) idx = idx * 26 + (ch.charCodeAt(0) - 64);
  return idx - 1;
}

/** Preview-only evaluation of computed-column templates (real Excel formula
 * is what gets downloaded). Supports arithmetic, {row} refs, SUM/AVERAGE/
 * MIN/MAX ranges and the IF(OR(...),"",expr) wrapper. Anything else -> "". */
function evalComputed(template: string, row: (string | number | boolean | null)[]): string {
  const marker = ',"",';
  const start = template.indexOf(marker);
  let expr = start >= 0 ? template.slice(start + marker.length, -1) : template.replace(/^=/, "");
  let missing = false;
  const numAt = (idx: number): number => {
    const v = row[idx];
    const num = typeof v === "number" ? v : Number(v);
    if (v === null || v === "" || v === undefined || Number.isNaN(num)) missing = true;
    return Number.isNaN(num) ? 0 : num;
  };
  expr = expr.replace(/(SUM|AVERAGE|MIN|MAX)\(([A-Z]+)\{row\}:([A-Z]+)\{row\}\)/gi,
    (_m, fn: string, a: string, b: string) => {
      const vals: number[] = [];
      for (let i = letterIdx(a.toUpperCase()); i <= letterIdx(b.toUpperCase()); i++) vals.push(numAt(i));
      const f = fn.toUpperCase();
      const r = f === "SUM" ? vals.reduce((s, v) => s + v, 0)
        : f === "AVERAGE" ? vals.reduce((s, v) => s + v, 0) / Math.max(vals.length, 1)
        : f === "MIN" ? Math.min(...vals) : Math.max(...vals);
      return String(r);
    });
  expr = expr.replace(/([A-Z]+)\{row\}/g, (_m, letters: string) => String(numAt(letterIdx(letters))));
  expr = expr.replace(/(\d+(?:\.\d+)?)%/g, "($1/100)");
  if (missing || !/^[\d+\-*/().\s]+$/.test(expr)) return "";
  try {
    const result = Function(`"use strict"; return (${expr})`)() as number;
    return Number.isFinite(result) ? String(Math.round(result * 100) / 100) : "";
  } catch { return ""; }
}

function cellNumber(sheet: SheetSpec, row: (string | number | boolean | null)[], c: number): number | null {
  const computed = sheet.computed_columns[String(c)];
  const raw = computed ? evalComputed(computed, row) : row[c];
  if (raw === null || raw === "" || raw === undefined) return null;
  const num = typeof raw === "number" ? raw : Number(raw);
  return Number.isNaN(num) ? null : num;
}

/** Normalize an engine formula into a computed-column template with {row}. */
function toTemplate(formula: string): string {
  let f = formula.trim();
  if (!f.startsWith("=")) f = "=" + f;
  if (!f.includes("{row}")) {
    f = f.replace(/(?<![A-Z0-9_])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])/g, "$2{row}");
  }
  return f;
}

function ChartSvg({ type, data }: { type: ChartSpec["type"]; data: { label: string; value: number }[] }) {
  const W = 640; const H = 320; const pad = 44;
  if (data.length === 0) return null;
  const max = Math.max(...data.map((d) => Math.abs(d.value)), 1);
  if (type === "pie") {
    const total = data.reduce((s, d) => s + Math.abs(d.value), 0) || 1;
    let angle = -Math.PI / 2;
    const cx = 180; const cy = H / 2; const r = 130;
    const slices = data.map((d, i) => {
      const frac = Math.abs(d.value) / total;
      const a2 = angle + frac * Math.PI * 2;
      const large = frac > 0.5 ? 1 : 0;
      const path = frac >= 0.999
        ? `M ${cx - r} ${cy} A ${r} ${r} 0 1 0 ${cx + r} ${cy} A ${r} ${r} 0 1 0 ${cx - r} ${cy}`
        : `M ${cx} ${cy} L ${cx + r * Math.cos(angle)} ${cy + r * Math.sin(angle)} A ${r} ${r} 0 ${large} 1 ${cx + r * Math.cos(a2)} ${cy + r * Math.sin(a2)} Z`;
      angle = a2;
      return { path, color: CHART_COLORS[i % CHART_COLORS.length], label: d.label, value: d.value, pct: Math.round(frac * 100) };
    });
    return (
      <svg viewBox={`0 0 ${W} ${H}`} className="w-full" role="img">
        {slices.map((s, i) => <path key={i} d={s.path} fill={s.color} stroke="#fff" strokeWidth="2" />)}
        {slices.map((s, i) => (
          <g key={`l${i}`} fontSize="13" fill="#334155">
            <rect x={350} y={30 + i * 24} width="14" height="14" rx="3" fill={s.color} />
            <text x={372} y={42 + i * 24}>{s.label} — {s.value} ({s.pct}%)</text>
          </g>
        ))}
      </svg>
    );
  }
  const innerW = W - pad * 2; const innerH = H - pad * 2;
  const step = innerW / Math.max(data.length, 1);
  const y = (v: number) => pad + innerH - (Math.abs(v) / max) * innerH;
  const points = data.map((d, i) => `${pad + step * i + step / 2},${y(d.value)}`).join(" ");
  return (
    <svg viewBox={`0 0 ${W} ${H}`} className="w-full" role="img">
      {[0, 0.25, 0.5, 0.75, 1].map((f) => (
        <g key={f}>
          <line x1={pad} x2={W - pad} y1={pad + innerH * (1 - f)} y2={pad + innerH * (1 - f)} stroke="#e2e8e5" />
          <text x={pad - 6} y={pad + innerH * (1 - f) + 4} fontSize="11" fill="#5b6b66" textAnchor="end">
            {Math.round(max * f * 100) / 100}
          </text>
        </g>
      ))}
      {type === "bar" && data.map((d, i) => (
        <rect key={i} x={pad + step * i + step * 0.18} y={y(d.value)}
              width={step * 0.64} height={pad + innerH - y(d.value)} rx="4"
              fill={CHART_COLORS[i % CHART_COLORS.length]} />
      ))}
      {type === "area" && (
        <polygon points={`${pad + step / 2},${pad + innerH} ${points} ${pad + step * (data.length - 1) + step / 2},${pad + innerH}`}
                 fill="rgba(15,118,110,0.22)" stroke="#0f766e" strokeWidth="2.5" />
      )}
      {type === "line" && <polyline points={points} fill="none" stroke="#1d4ed8" strokeWidth="2.5" />}
      {(type === "line" || type === "area") && data.map((d, i) => (
        <circle key={i} cx={pad + step * i + step / 2} cy={y(d.value)} r="4" fill="#0f766e" stroke="#fff" strokeWidth="1.5" />
      ))}
      {data.map((d, i) => (
        <text key={`x${i}`} x={pad + step * i + step / 2} y={H - pad + 18} fontSize="11.5"
              fill="#334155" textAnchor="middle">
          {d.label.length > 12 ? d.label.slice(0, 11) + "…" : d.label}
        </text>
      ))}
      {data.map((d, i) => (
        <text key={`v${i}`} x={pad + step * i + step / 2} y={y(d.value) - 6} fontSize="11.5"
              fontWeight="700" fill="#115e59" textAnchor="middle">{d.value}</text>
      ))}
    </svg>
  );
}

const TEMPLATE_ICONS: Record<string, React.ReactNode> = {
  employees: <Users size={22} />, attendance: <CalendarCheck size={22} />,
  correspondence: <Mail size={22} />, inventory: <Package size={22} />,
};

export default function Home() {
  const [lang, setLang] = useState<Lang>("ar");
  const [view, setView] = useState<View>("home");
  const [tool, setTool] = useState<Tool>("edit");
  const [health, setHealth] = useState<Health | null>(null);
  const [engine, setEngine] = useState<"on" | "off" | "unknown">("unknown");
  const [prompt, setPrompt] = useState("");
  const [plan, setPlan] = useState<WorkbookPlan | null>(null);
  const [sheetIdx, setSheetIdx] = useState(0);
  const [explanation, setExplanation] = useState("");
  const [planner, setPlanner] = useState("");
  const [matched, setMatched] = useState<string | null>(null);
  const [templates, setTemplates] = useState<TemplateItem[]>([]);
  const [templatesLoading, setTemplatesLoading] = useState(false);
  const [tplSearch, setTplSearch] = useState("");
  const [tplCategory, setTplCategory] = useState("all");
  const [tplShown, setTplShown] = useState(24);
  const [analysis, setAnalysis] = useState<AnalysisResult | null>(null);
  const [error, setError] = useState("");
  const [success, setSuccess] = useState("");
  const [busy, setBusy] = useState("");
  const [undoStack, setUndoStack] = useState<WorkbookPlan[]>([]);
  const [redoStack, setRedoStack] = useState<WorkbookPlan[]>([]);
  const focusSnapshot = useRef<WorkbookPlan | null>(null);
  // view-only row controls
  const [searchText, setSearchText] = useState("");
  const [sortCol, setSortCol] = useState(-1);
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");
  const [filterCol, setFilterCol] = useState(-1);
  const [filterVal, setFilterVal] = useState("");
  const [selectedCol, setSelectedCol] = useState(0);
  // ai modify / formula
  const [modifyPrompt, setModifyPrompt] = useState("");
  const [formulaPrompt, setFormulaPrompt] = useState("");
  const [formulaResult, setFormulaResult] = useState<FormulaResponse | null>(null);
  const [formulaColName, setFormulaColName] = useState("");
  const [explainInput, setExplainInput] = useState("");
  const [dropdownText, setDropdownText] = useState("");
  // extract
  const [imageFiles, setImageFiles] = useState<File[]>([]);
  const [imagePreviews, setImagePreviews] = useState<string[]>([]);
  const [consent, setConsent] = useState(false);
  const [pdfFile, setPdfFile] = useState<File | null>(null);
  const [pdfPages, setPdfPages] = useState("");
  // chart draft
  const [chartType, setChartType] = useState<ChartSpec["type"]>("bar");
  const [chartCat, setChartCat] = useState(0);
  const [chartVal, setChartVal] = useState(1);
  const [chartTitle, setChartTitle] = useState("");
  // projects
  const [projects, setProjects] = useState<Project[]>([]);
  const [currentProjectId, setCurrentProjectId] = useState<string | null>(null);
  const [openVersionsId, setOpenVersionsId] = useState<string | null>(null);
  const [pdfViaPrintMode, setPdfViaPrintMode] = useState(false);

  useEffect(() => {
    const saved = localStorage.getItem("jadwal-lang") as Lang | null;
    if (saved && LANGS.some((l) => l.id === saved)) setLang(saved);
    try {
      const raw = localStorage.getItem(PROJECTS_KEY);
      if (raw) setProjects(JSON.parse(raw) as Project[]);
    } catch { /* corrupted local data: start empty, honestly */ }
  }, []);
  useEffect(() => {
    document.documentElement.lang = lang;
    document.documentElement.dir = lang === "ar" ? "rtl" : "ltr";
    localStorage.setItem("jadwal-lang", lang);
  }, [lang]);

  const persistProjects = useCallback((next: Project[]) => {
    setProjects(next);
    try { localStorage.setItem(PROJECTS_KEY, JSON.stringify(next)); }
    catch { setError("تعذر الحفظ في المتصفح (ربما امتلأت مساحة التخزين المحلية). نزّل XLSX لحفظ عملك."); }
  }, []);

  const refreshHealth = useCallback(async () => {
    try {
      const h = await checkHealth();
      setHealth(h); setEngine("on");
      return true;
    } catch { setHealth(null); setEngine("off"); return false; }
  }, []);

  const loadTemplates = useCallback(async (l: Lang) => {
    setTemplatesLoading(true);
    try { setTemplates(await fetchTemplates(l)); }
    catch { setTemplates([]); }
    finally { setTemplatesLoading(false); }
  }, []);

  useEffect(() => { void refreshHealth(); }, [refreshHealth]);
  // Deep link: /?view=templates opens the template library directly.
  useEffect(() => {
    const v = new URLSearchParams(window.location.search).get("view");
    if (v === "templates" || v === "workspace" || v === "files" ||
        v === "settings") setView(v);
  }, []);
  useEffect(() => { void loadTemplates(lang); }, [lang, loadTemplates]);

  const sheet: SheetSpec | undefined = plan?.sheets[Math.min(sheetIdx, (plan?.sheets.length ?? 1) - 1)];
  const print: PrintSettings = plan?.print_settings ?? DEFAULT_PRINT;

  const totals = useMemo(() => {
    if (!sheet) return {} as Record<number, number>;
    const out: Record<number, number> = {};
    for (const col of sheet.totals_columns) {
      out[col] = sheet.rows.reduce((sum, row) => sum + (cellNumber(sheet, row, col) ?? 0), 0);
    }
    return out;
  }, [sheet]);

  const displayRows = useMemo(() => {
    if (!sheet) return [] as number[];
    let idx = sheet.rows.map((_, i) => i);
    const q = searchText.trim().toLowerCase();
    if (q) idx = idx.filter((r) => sheet.rows[r].some((c) => String(c ?? "").toLowerCase().includes(q)));
    if (filterCol >= 0 && filterVal.trim()) {
      const fv = filterVal.trim().toLowerCase();
      idx = idx.filter((r) => String(sheet.rows[r][filterCol] ?? "").toLowerCase().includes(fv));
    }
    if (sortCol >= 0) {
      idx = [...idx].sort((a, b) => {
        const va = sheet.rows[a][sortCol]; const vb = sheet.rows[b][sortCol];
        const na = cellNumber(sheet, sheet.rows[a], sortCol);
        const nb = cellNumber(sheet, sheet.rows[b], sortCol);
        const cmp = na !== null && nb !== null ? na - nb
          : String(va ?? "").localeCompare(String(vb ?? ""), lang);
        return sortDir === "asc" ? cmp : -cmp;
      });
    }
    return idx;
  }, [sheet, searchText, filterCol, filterVal, sortCol, sortDir, lang]);

  function fail(e: unknown) {
    setSuccess("");
    setError(e instanceof Error ? e.message : t(lang, "error"));
  }
  function ok(msg: string) { setError(""); setSuccess(msg); }

  /** Replace plan; record=true pushes previous plan to undo stack. */
  function commit(next: WorkbookPlan, record = true) {
    if (record && plan) {
      setUndoStack((s) => [...s.slice(-49), clone(plan)]);
      setRedoStack([]);
    }
    setPlan(normalizePlan(next));
  }
  function adoptPlan(next: WorkbookPlan, expl: string, plannerName: string, matchedTpl: string | null) {
    setUndoStack([]); setRedoStack([]);
    setPlan(normalizePlan(next));
    setSheetIdx(0); setSelectedCol(0);
    setExplanation(expl); setPlanner(plannerName); setMatched(matchedTpl);
    setSearchText(""); setSortCol(-1); setFilterCol(-1); setFilterVal("");
    setFormulaResult(null);
    const ch = next.chart;
    if (ch) { setChartType(ch.type); setChartCat(ch.category_column); setChartVal(ch.value_column); setChartTitle(ch.title); }
    setView("workspace");
  }
  function undo() {
    if (!plan || undoStack.length === 0) return;
    const prev = undoStack[undoStack.length - 1];
    setUndoStack(undoStack.slice(0, -1));
    setRedoStack((s) => [...s, clone(plan)]);
    setPlan(prev);
    setSheetIdx((i) => Math.min(i, prev.sheets.length - 1));
  }
  function redo() {
    if (!plan || redoStack.length === 0) return;
    const next = redoStack[redoStack.length - 1];
    setRedoStack(redoStack.slice(0, -1));
    setUndoStack((s) => [...s, clone(plan)]);
    setPlan(next);
    setSheetIdx((i) => Math.min(i, next.sheets.length - 1));
  }
  function snapshotOnFocus() { if (plan) focusSnapshot.current = clone(plan); }
  function commitOnBlur() {
    if (plan && focusSnapshot.current
        && JSON.stringify(focusSnapshot.current) !== JSON.stringify(plan)) {
      setUndoStack((s) => [...s.slice(-49), focusSnapshot.current as WorkbookPlan]);
      setRedoStack([]);
    }
    focusSnapshot.current = null;
  }

  function updateSheet(mutator: (s: SheetSpec) => SheetSpec, record = true) {
    if (!plan || !sheet) return;
    const sheets = plan.sheets.map((s, i) => (i === sheetIdx ? mutator(clone(s)) : s));
    commit({ ...plan, sheets }, record);
  }

  async function build(text: string) {
    if (!promptSchema.safeParse(text).success) { setError(t(lang, "promptTooShort")); return; }
    setBusy("plan"); setError(""); setSuccess("");
    try {
      const result = await requestPlan(text, lang);
      adoptPlan(result.plan, result.explanation, result.planner, result.matched_template);
      setCurrentProjectId(null);
      ok(t(lang, "builtOk"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }

  async function applyModify() {
    if (!plan) { setError(t(lang, "needPlanFirst")); return; }
    if (!promptSchema.safeParse(modifyPrompt).success) { setError(t(lang, "promptTooShort")); return; }
    setBusy("modify"); setError(""); setSuccess("");
    try {
      const result = await requestPlan(modifyPrompt, lang, plan);
      if (plan) { setUndoStack((s) => [...s.slice(-49), clone(plan)]); setRedoStack([]); }
      setPlan(normalizePlan(result.plan));
      setSheetIdx(0);
      setExplanation(result.explanation); setPlanner(result.planner); setMatched(result.matched_template);
      ok(t(lang, "modifiedOk"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }

  function editCell(r: number, c: number, value: string) {
    if (!sheet) return;
    const kind = sheet.columns[c].kind;
    const parsed = ["number", "currency", "percent"].includes(kind) && value.trim() !== ""
      && !Number.isNaN(Number(value)) ? Number(value) : value;
    updateSheet((s) => {
      s.rows = s.rows.map((row, i) => (i === r ? row.map((cell, j) => (j === c ? parsed : cell)) : row));
      return s;
    }, false);
  }

  // ---- sheet / column structure ----
  function addSheet() {
    if (!plan) return;
    const name = `${t(lang, "newSheetName")} ${plan.sheets.length + 1}`;
    commit({ ...plan, sheets: [...plan.sheets, {
      name, rtl: lang === "ar", totals_label: t(lang, "totals"),
      columns: [{ header: t(lang, "newColumn"), width: 18, kind: "text" }],
      rows: [[null]], totals_columns: [], computed_columns: {}, header_color: null, bold_columns: [],
    }] });
    setSheetIdx(plan.sheets.length);
  }
  function deleteSheet(i: number) {
    if (!plan) return;
    if (plan.sheets.length <= 1) { setError(t(lang, "lastSheet")); return; }
    if (!window.confirm(t(lang, "confirmDeleteSheet"))) return;
    const sheets = plan.sheets.filter((_, j) => j !== i);
    let chart = plan.chart ?? null;
    if (chart) {
      if (chart.sheet_index === i) chart = null;
      else if (chart.sheet_index > i) chart = { ...chart, sheet_index: chart.sheet_index - 1 };
    }
    commit({ ...plan, sheets, chart });
    setSheetIdx(Math.max(0, Math.min(sheetIdx, sheets.length - 1)));
  }
  function renameSheet(i: number) {
    if (!plan) return;
    const name = window.prompt(t(lang, "renameSheet"), plan.sheets[i].name);
    if (!name || !name.trim()) return;
    commit({ ...plan, sheets: plan.sheets.map((s, j) => (j === i ? { ...s, name: name.trim() } : s)) });
  }
  function addColumn() {
    updateSheet((s) => {
      s.columns = [...s.columns, { header: t(lang, "newColumn"), width: 18, kind: "text" }];
      s.rows = s.rows.map((r) => [...r, null]);
      return s;
    });
  }
  function deleteColumn(c: number) {
    if (!plan || !sheet || sheet.columns.length <= 1) return;
    const chart = plan.chart && plan.chart.sheet_index === sheetIdx
      && (plan.chart.category_column === c || plan.chart.value_column === c)
      ? null : plan.chart ?? null;
    const sheets = plan.sheets.map((orig, i) => {
      if (i !== sheetIdx) return orig;
      const s = clone(orig);
      s.columns = s.columns.filter((_, j) => j !== c);
      s.rows = s.rows.map((r) => r.filter((_, j) => j !== c));
      const remap = (arr: number[]) => arr.filter((x) => x !== c).map((x) => (x > c ? x - 1 : x));
      s.totals_columns = remap(s.totals_columns);
      s.bold_columns = remap(s.bold_columns ?? []);
      const computed: Record<string, string> = {};
      for (const [k, v] of Object.entries(s.computed_columns)) {
        const ki = Number(k);
        if (ki === c) continue;
        // shift letter refs after the deleted column
        const shifted = v.replace(/([A-Z]+)\{row\}/g, (m, letters: string) => {
          const li = letterIdx(letters);
          return li > c ? `${colLetter(li - 1)}{row}` : m;
        });
        computed[String(ki > c ? ki - 1 : ki)] = shifted;
      }
      s.computed_columns = computed;
      return s;
    });
    commit({ ...plan, sheets, chart });
    setSelectedCol(0);
  }
  function toggleInList(list: number[] | undefined, c: number): number[] {
    const arr = list ?? [];
    return arr.includes(c) ? arr.filter((x) => x !== c) : [...arr, c].sort((a, b) => a - b);
  }

  // ---- extract / import / analyze ----
  function pickImages(files: FileList | null) {
    if (!files) return;
    const list = Array.from(files);
    setImageFiles(list);
    setImagePreviews(list.map((f) => URL.createObjectURL(f)));
    setConsent(false);
  }
  async function runExtractImage() {
    if (imageFiles.length === 0) { setError(t(lang, "noImages")); return; }
    if (!consent) { setError(t(lang, "consentRequired")); return; }
    setBusy("extract-image"); setError(""); setSuccess("");
    try {
      const result = await extractImage(imageFiles, lang);
      adoptPlan(result.plan, result.explanation, result.planner, result.matched_template);
      setCurrentProjectId(null);
      ok(t(lang, "extractedOk"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }
  async function runExtractPdf() {
    if (!pdfFile) { setError(t(lang, "choosePdf")); return; }
    setBusy("extract-pdf"); setError(""); setSuccess("");
    try {
      const result = await extractPdf(pdfFile, lang, pdfPages);
      adoptPlan(result.plan, result.explanation, result.planner, result.matched_template);
      setCurrentProjectId(null);
      ok(t(lang, "extractedOk"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }
  async function runImport(file: File | undefined) {
    if (!file) return;
    setBusy("import"); setError(""); setSuccess("");
    try {
      const imported = await importWorkbook(file);
      adoptPlan(imported, t(lang, "originalSafe"), "", null);
      setCurrentProjectId(null);
      ok(t(lang, "importedOk"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }
  async function runAnalyze(file: File | undefined) {
    if (!file) return;
    setBusy("analyze"); setError(""); setSuccess("");
    try { setAnalysis(await analyzeWorkbook(file)); }
    catch (e) { fail(e); }
    finally { setBusy(""); }
  }

  // ---- formula assistant ----
  async function runFormula() {
    if (!plan || !sheet) { setError(t(lang, "needPlanFirst")); return; }
    if (!promptSchema.safeParse(formulaPrompt).success) { setError(t(lang, "promptTooShort")); return; }
    setBusy("formula"); setError(""); setSuccess("");
    try {
      const result = await requestFormula(formulaPrompt, lang, sheet.columns.map((c) => c.header), plan.sheets.map((sh) => sh.name));
      setFormulaResult(result);
      setFormulaColName(t(lang, "formulaColumnDefault"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }
  async function runExplain() {
    if (!plan || !sheet) { setError(t(lang, "needPlanFirst")); return; }
    if (explainInput.trim().length < 2) return;
    setBusy("explain"); setError(""); setSuccess("");
    try {
      const result = await explainFormula(
        explainInput, lang, sheet.columns.map((c) => c.header),
        plan.sheets.map((sh) => sh.name));
      setFormulaResult(result);
      setFormulaColName(t(lang, "formulaColumnDefault"));
    } catch (e) { fail(e); }
    finally { setBusy(""); }
  }

  function insertFormula() {
    if (!formulaResult || !formulaResult.safe || !sheet) return;
    const name = formulaColName.trim() || t(lang, "formulaColumnDefault");
    updateSheet((s) => {
      const idx = s.columns.length;
      s.columns = [...s.columns, { header: name, width: 18, kind: "number" }];
      s.rows = s.rows.map((r) => [...r, null]);
      s.computed_columns = { ...s.computed_columns, [String(idx)]: toTemplate(formulaResult.formula) };
      return s;
    });
    ok(t(lang, "formulaInserted"));
  }

  // ---- chart ----
  const chartData = useMemo(() => {
    if (!sheet) return [] as { label: string; value: number }[];
    const cat = Math.min(chartCat, sheet.columns.length - 1);
    const val = Math.min(chartVal, sheet.columns.length - 1);
    const out: { label: string; value: number }[] = [];
    for (const row of sheet.rows) {
      const v = cellNumber(sheet, row, val);
      if (v === null) continue;
      out.push({ label: String(row[cat] ?? "—") || "—", value: Math.round(v * 100) / 100 });
      if (out.length >= 30) break;
    }
    return out;
  }, [sheet, chartCat, chartVal]);

  function saveChart() {
    if (!plan || !sheet) return;
    const chart: ChartSpec = {
      sheet_index: sheetIdx, type: chartType,
      category_column: Math.min(chartCat, sheet.columns.length - 1),
      value_column: Math.min(chartVal, sheet.columns.length - 1),
      title: chartTitle.trim() || t(lang, "chartDefaultTitle"),
    };
    commit({ ...plan, chart });
    ok(t(lang, "chartSaved"));
  }
  function removeChart() {
    if (!plan) return;
    commit({ ...plan, chart: null });
    ok(t(lang, "chartRemoved"));
  }

  // ---- print / export ----
  function updatePrint(patch: Partial<PrintSettings>) {
    if (!plan) return;
    commit({ ...plan, print_settings: { ...print, ...patch } }, false);
  }
  async function runDownload(kind: "xlsx" | "csv" | "pdf") {
    if (!plan) return;
    setBusy(`dl-${kind}`); setError(""); setSuccess("");
    try {
      if (kind === "xlsx") await downloadWorkbook(plan);
      else if (kind === "csv") await downloadCsv(plan, sheetIdx);
      else await downloadPdf(plan);
      ok(t(lang, "downloadedOk"));
    } catch (e) {
      if (kind === "pdf" && e instanceof ApiError && e.status === 501) {
        setPdfViaPrintMode(true);
        ok(t(lang, "pdfFallbackNote"));
        setTimeout(() => window.print(), 150);
      } else fail(e);
    } finally { setBusy(""); }
  }

  // ---- projects (localStorage only) ----
  function saveCurrentProject() {
    if (!plan) { setError(t(lang, "needPlanFirst")); return; }
    const now = Date.now();
    if (currentProjectId && projects.some((p) => p.id === currentProjectId)) {
      persistProjects(projects.map((p) => (p.id === currentProjectId
        ? { ...p, name: plan.title || p.name, plan: clone(plan), updatedAt: now } : p)));
    } else {
      const project: Project = {
        id: uid(), name: plan.title || t(lang, "untitled"),
        updatedAt: now, plan: clone(plan), versions: [],
      };
      persistProjects([project, ...projects]);
      setCurrentProjectId(project.id);
    }
    ok(t(lang, "savedOk"));
  }
  function openProject(p: Project) {
    adoptPlan(clone(p.plan), "", "", null);
    setCurrentProjectId(p.id);
  }
  function deleteProject(p: Project) {
    if (!window.confirm(t(lang, "confirmDeleteProject"))) return;
    persistProjects(projects.filter((x) => x.id !== p.id));
    if (currentProjectId === p.id) setCurrentProjectId(null);
  }
  function duplicateProject(p: Project) {
    const copy: Project = {
      ...clone(p), id: uid(), name: `${p.name} (نسخة)`, updatedAt: Date.now(),
    };
    persistProjects([copy, ...projects]);
  }
  function renameProject(p: Project) {
    const name = window.prompt(t(lang, "projectNamePrompt"), p.name);
    if (!name || !name.trim()) return;
    persistProjects(projects.map((x) => (x.id === p.id ? { ...x, name: name.trim() } : x)));
  }
  function saveVersion(p: Project) {
    const version: ProjectVersion = { id: uid(), createdAt: Date.now(), plan: clone(p.plan) };
    persistProjects(projects.map((x) => (x.id === p.id
      ? { ...x, versions: [version, ...x.versions] } : x)));
    ok(t(lang, "versionSaved"));
  }
  function saveVersionOfCurrent() {
    if (!plan) { setError(t(lang, "needPlanFirst")); return; }
    if (!currentProjectId) { saveCurrentProject(); }
    // after ensuring a project exists, append version from current plan
    setProjects((prev) => {
      const target = prev.find((p) => p.id === currentProjectId) ?? prev[0];
      if (!target) return prev;
      const next = prev.map((x) => (x.id === target.id
        ? { ...x, plan: clone(plan), updatedAt: Date.now(),
            versions: [{ id: uid(), createdAt: Date.now(), plan: clone(plan) }, ...x.versions] }
        : x));
      try { localStorage.setItem(PROJECTS_KEY, JSON.stringify(next)); } catch { /* surfaced on save */ }
      return next;
    });
    ok(t(lang, "versionSaved"));
  }
  function restoreVersion(p: Project, v: ProjectVersion) {
    adoptPlan(clone(v.plan), "", "", null);
    setCurrentProjectId(p.id);
    ok(t(lang, "versionRestored"));
  }
  function deleteVersion(p: Project, v: ProjectVersion) {
    persistProjects(projects.map((x) => (x.id === p.id
      ? { ...x, versions: x.versions.filter((y) => y.id !== v.id) } : x)));
  }

  const filteredTemplates = useMemo(() => {
    const q = tplSearch.trim().toLowerCase();
    return templates.filter((tpl) => {
      if (tplCategory !== "all" && categoryId(tpl.category) !== tplCategory) return false;
      if (!q) return true;
      return `${tpl.name_ar} ${tpl.description_ar} ${tpl.keywords ?? ""} ${tpl.category ?? ""}`.toLowerCase().includes(q);
    });
  }, [templates, tplSearch, tplCategory]);

  const fmtDate = (ts: number) => new Date(ts).toLocaleString(lang === "ar" ? "ar-MA" : lang);
  const headerBg = sheet?.header_color || "#0f766e";
  const marginCss = print.margin === "narrow" ? "8mm" : print.margin === "wide" ? "22mm" : "14mm";

  const navItems: { id: View; label: string; icon: React.ReactNode }[] = [
    { id: "home", label: t(lang, "navHome"), icon: <HomeIcon size={16} /> },
    { id: "workspace", label: t(lang, "navWorkspace"), icon: <Table2 size={16} /> },
    { id: "templates", label: t(lang, "navTemplates"), icon: <LayoutGrid size={16} /> },
    { id: "files", label: t(lang, "navFiles"), icon: <FolderOpen size={16} /> },
    { id: "settings", label: t(lang, "navSettings"), icon: <Settings size={16} /> },
  ];

  function templateCard(tpl: TemplateItem) {
    return (
      <article key={tpl.id} className="card flex flex-col p-5">
        <div className="mb-3 flex items-center justify-between">
          <div className="grid h-11 w-11 place-items-center rounded-xl"
               style={{ background: "#ecfdf5", color: "var(--emerald-dark)" }}>
            {TEMPLATE_ICONS[tpl.id] ?? <FileSpreadsheet size={22} />}
          </div>
          <span className="chip px-2.5 py-1 text-[11px] font-bold">
            {categoryLabel(lang, tpl.category)}
          </span>
        </div>
        <h3 className="font-bold">{tpl.name_ar}</h3>
        <p className="mt-1 flex-1 text-sm leading-relaxed" style={{ color: "var(--muted)" }}>
          {tpl.description_ar}
        </p>
        <button className="chip mt-4 px-3 py-2 text-sm font-bold"
                onClick={() => {
                  adoptPlan(clone(tpl.plan), tpl.description_ar, "", null);
                  setCurrentProjectId(null);
                  ok(t(lang, "templateOpened"));
                }}>
          {t(lang, "useTemplate")}
        </button>
      </article>
    );
  }

  return (
    <>
    <main className="no-print mx-auto max-w-6xl px-4 py-5 sm:px-6">
      <header className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3">
          {/* eslint-disable-next-line @next/next/no-img-element */}
          <img src="/logo.svg" alt="AI Excel Studio" width={48} height={48}
               className="h-12 w-12 rounded-2xl shadow-lg" />
          <div>
            <div className="text-xl font-extrabold">{t(lang, "appName")}</div>
            <div className="text-xs" style={{ color: "var(--muted)" }}>{t(lang, "appSub")}</div>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <button className="chip flex items-center gap-2 px-3 py-1.5 text-xs font-semibold"
                  onClick={() => { void refreshHealth(); setView("settings"); }}>
            <span className="h-2 w-2 rounded-full"
                  style={{ background: engine === "on" ? "#10b981" : engine === "off" ? "#ef4444" : "#f59e0b" }} />
            {engine === "on" ? t(lang, "engineOn") : engine === "off" ? t(lang, "engineOff") : t(lang, "engineUnknown")}
          </button>
          <label className="chip flex items-center gap-1 px-2 py-1.5 text-xs font-semibold">
            <Languages size={15} />
            <select value={lang} onChange={(e) => setLang(e.target.value as Lang)}
                    className="bg-transparent outline-none" aria-label="Language">
              {LANGS.map((l) => <option key={l.id} value={l.id}>{l.label}</option>)}
            </select>
          </label>
        </div>
      </header>

      <nav className="mt-5 flex gap-1.5 overflow-x-auto rounded-full border bg-white p-1.5 shadow-sm"
           style={{ borderColor: "var(--line)" }} aria-label="main">
        {navItems.map((item) => (
          <button key={item.id} onClick={() => setView(item.id)}
                  className={`nav-btn ${view === item.id ? "active" : ""}`}>
            {item.icon} {item.label}
          </button>
        ))}
      </nav>

      {error && (
        <div className="card mt-5 flex items-start gap-2 border-red-200 bg-red-50 px-4 py-3 text-sm font-semibold text-red-700" role="alert">
          <AlertTriangle size={18} className="mt-0.5 shrink-0" />
          <span className="flex-1">{t(lang, "error")}: {error}</span>
          <button aria-label={t(lang, "close")} onClick={() => setError("")}><X size={16} /></button>
        </div>
      )}
      {success && (
        <div className="card mt-5 flex items-start gap-2 border-emerald-200 bg-emerald-50 px-4 py-3 text-sm font-semibold text-emerald-800" role="status">
          <CheckCircle2 size={18} className="mt-0.5 shrink-0" />
          <span className="flex-1">{success}</span>
          <button aria-label={t(lang, "close")} onClick={() => setSuccess("")}><X size={16} /></button>
        </div>
      )}

      {view === "home" && (
        <>
          <section className="py-9 text-center">
            <h1 className="mx-auto max-w-3xl text-3xl font-extrabold leading-snug sm:text-4xl">
              {t(lang, "heroTitle")}
            </h1>
            <p className="mx-auto mt-4 max-w-2xl leading-relaxed" style={{ color: "var(--muted)" }}>
              {t(lang, "heroText")}
            </p>
            <p className="mt-3 flex items-center justify-center gap-2 text-sm font-semibold"
               style={{ color: "var(--emerald-dark)" }}>
              <ShieldCheck size={17} /> {t(lang, "privacy")}
            </p>
          </section>


          <section className="mb-8">
            <h2 className="mb-4 text-center text-xl font-extrabold">ماذا تريد أن تنجز اليوم؟</h2>
            <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-3">
              <button className="card p-5 text-start transition hover:shadow-md"
                      onClick={() => document.getElementById("main-prompt")?.focus()}>
                <Sparkles size={26} style={{ color: "var(--emerald)" }} />
                <h3 className="mt-2 font-bold">إنشاء Excel</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>اصف الجدول بكلماتك ويُبنى لك فورًا.</p>
              </button>
              <label className="card cursor-pointer p-5 transition hover:shadow-md">
                <Pencil size={26} style={{ color: "var(--blue)" }} />
                <h3 className="mt-2 font-bold">تعديل Excel</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>افتح ملفًا موجودًا وعدّله بالوصف أو بيدك.</p>
                <input type="file" accept=".xlsx,.csv" className="hidden"
                       onChange={(e) => void runImport(e.target.files?.[0])} />
              </label>
              <label className="card cursor-pointer p-5 transition hover:shadow-md">
                <ImageUp size={26} style={{ color: "var(--emerald-dark)" }} />
                <h3 className="mt-2 font-bold">صورة إلى Excel</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>صوّر جدولًا ورقيًا واستخرجه قابلًا للتحرير.</p>
                <input type="file" accept="image/*" multiple className="hidden"
                       onChange={(e) => { pickImages(e.target.files); setTool("extract"); setView("workspace"); }} />
              </label>
              <button className="card p-5 text-start transition hover:shadow-md"
                      onClick={() => { setTool("data"); setView("workspace"); }}>
                <BarChart3 size={26} style={{ color: "var(--blue)" }} />
                <h3 className="mt-2 font-bold">تحليل البيانات</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>دمج وتنظيف وتقارير وإحصائيات وتنبيهات آجال.</p>
              </button>
              <button className="card p-5 text-start transition hover:shadow-md"
                      onClick={() => { setTool("print"); setView("workspace"); }}>
                <Printer size={26} style={{ color: "var(--emerald)" }} />
                <h3 className="mt-2 font-bold">مساعد الطباعة</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>منطقة طباعة وترويسة وتذييل رسمي وتصدير PDF.</p>
              </button>
              <button className="card p-5 text-start transition hover:shadow-md"
                      onClick={() => setView("templates")}>
                <LayoutGrid size={26} style={{ color: "var(--emerald-dark)" }} />
                <h3 className="mt-2 font-bold">القوالب</h3>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>177 قالبًا جاهزًا: ملحقة ومقاطعة وعمالة وباشوية وشواهد إدارية، وموارد بشرية ومحاسبة وتعليم وصحة وعقار وغيرها.</p>
              </button>
            </div>
          </section>

          <section className="card p-5 sm:p-6">
            <label className="mb-2 flex items-center gap-2 font-bold">
              <Sparkles size={18} style={{ color: "var(--emerald)" }} /> {t(lang, "promptLabel")}
            </label>
            <textarea id="main-prompt" className="prompt" rows={3} value={prompt}
                      placeholder={t(lang, "promptPlaceholder")}
                      onChange={(e) => setPrompt(e.target.value)} />
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <button className="btn-primary flex items-center gap-2 px-5 py-2.5"
                      disabled={busy === "plan"} onClick={() => void build(prompt)}>
                {busy === "plan" ? <span className="spinner" /> : <Table2 size={18} />}
                {busy === "plan" ? t(lang, "building") : t(lang, "build")}
              </button>
              <span className="text-xs font-semibold" style={{ color: "var(--muted)" }}>
                {t(lang, "examples")}:
              </span>
              {EXAMPLES[lang].map((ex) => (
                <button key={ex} className="chip px-3 py-1.5 text-xs"
                        onClick={() => { setPrompt(ex); void build(ex); }}>{ex}</button>
              ))}
            </div>
          </section>

          <section className="mt-8">
            <h2 className="mb-4 text-lg font-extrabold">{t(lang, "uploadTitle")}</h2>
            <div className="grid gap-4 sm:grid-cols-3">
              <label className="card cursor-pointer p-5 transition hover:shadow-md">
                <ImageUp size={26} style={{ color: "var(--emerald)" }} />
                <h3 className="mt-2 font-bold">{t(lang, "uploadImage")}</h3>
                <p className="mt-1 text-sm leading-relaxed" style={{ color: "var(--muted)" }}>{t(lang, "uploadImageText")}</p>
                <input type="file" accept="image/*" multiple className="hidden"
                       onChange={(e) => { pickImages(e.target.files); setTool("extract"); setView("workspace"); }} />
              </label>
              <label className="card cursor-pointer p-5 transition hover:shadow-md">
                <FileText size={26} style={{ color: "var(--blue)" }} />
                <h3 className="mt-2 font-bold">{t(lang, "uploadPdf")}</h3>
                <p className="mt-1 text-sm leading-relaxed" style={{ color: "var(--muted)" }}>{t(lang, "uploadPdfText")}</p>
                <input type="file" accept="application/pdf,.pdf" className="hidden"
                       onChange={(e) => { setPdfFile(e.target.files?.[0] ?? null); setTool("extract"); setView("workspace"); }} />
              </label>
              <label className="card cursor-pointer p-5 transition hover:shadow-md">
                <FileUp size={26} style={{ color: "var(--emerald-dark)" }} />
                <h3 className="mt-2 font-bold">{t(lang, "uploadXlsx")}</h3>
                <p className="mt-1 text-sm leading-relaxed" style={{ color: "var(--muted)" }}>{t(lang, "uploadXlsxText")}</p>
                <input type="file" accept=".xlsx" className="hidden"
                       onChange={(e) => void runImport(e.target.files?.[0])} />
              </label>
            </div>
            {busy === "import" && (
              <p className="mt-3 flex items-center gap-2 text-sm font-semibold">
                <Loader2 size={16} className="animate-spin" /> {t(lang, "importing")}
              </p>
            )}
          </section>

          <section className="mt-8">
            <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
              <h2 className="text-lg font-extrabold">{t(lang, "featuredTemplates")}</h2>
              <button className="chip px-3 py-1.5 text-sm font-bold" onClick={() => setView("templates")}>
                {t(lang, "seeAllTemplates")}
              </button>
            </div>
            {templatesLoading ? (
              <p className="flex items-center gap-2 text-sm" style={{ color: "var(--muted)" }}>
                <Loader2 size={16} className="animate-spin" /> {t(lang, "loadingTemplates")}
              </p>
            ) : templates.length === 0 ? (
              <p className="rounded-2xl border border-dashed px-4 py-8 text-center text-sm"
                 style={{ borderColor: "var(--line)", color: "var(--muted)" }}>{t(lang, "noTemplates")}</p>
            ) : (
              <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
                {templates.slice(0, 4).map(templateCard)}
              </div>
            )}
          </section>
        </>
      )}

      {view === "workspace" && (
        <section className="card mt-6 p-5 sm:p-6">
          <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
            <h2 className="flex items-center gap-2 text-lg font-extrabold">
              <Table2 size={20} style={{ color: "var(--emerald)" }} /> {t(lang, "preview")}
            </h2>
            {plan && sheet && (
              <div className="flex flex-wrap gap-2">
                <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold disabled:opacity-40"
                        disabled={undoStack.length === 0} onClick={undo} title={t(lang, "undo")}>
                  <Undo2 size={16} /> {t(lang, "undo")}
                </button>
                <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold disabled:opacity-40"
                        disabled={redoStack.length === 0} onClick={redo} title={t(lang, "redo")}>
                  <Redo2 size={16} /> {t(lang, "redo")}
                </button>
                <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold"
                        onClick={() => updateSheet((s) => {
                          s.rows = [...s.rows, Array(s.columns.length).fill(null)]; return s;
                        })}>
                  <Plus size={16} /> {t(lang, "addRow")}
                </button>
                <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold" onClick={saveCurrentProject}>
                  <Save size={16} /> {t(lang, "saveCurrent")}
                </button>
                <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                        disabled={busy === "dl-xlsx"} onClick={() => void runDownload("xlsx")}>
                  {busy === "dl-xlsx" ? <Loader2 size={16} className="animate-spin" /> : <Download size={16} />}
                  {busy === "dl-xlsx" ? t(lang, "downloading") : t(lang, "download")}
                </button>
              </div>
            )}
          </div>

          {!plan || !sheet ? (
            <div className="rounded-2xl border border-dashed px-4 py-10 text-center"
                 style={{ borderColor: "var(--line)" }}>
              <p className="text-sm" style={{ color: "var(--muted)" }}>{t(lang, "previewEmpty")}</p>
              <div className="mt-4 flex flex-wrap justify-center gap-2">
                <button className="btn-primary px-4 py-2 text-sm" onClick={() => setView("home")}>
                  {t(lang, "goHome")}
                </button>
                <button className="chip px-4 py-2 text-sm font-bold"
                        onClick={() => { setTool("extract"); }}>
                  {t(lang, "extractTitle")}
                </button>
              </div>
              {/* extract tools stay reachable even before a plan exists */}
              <div className="mt-6 text-start">{extractPanel()}</div>
              <div className="mt-6 text-start">
                <DataTools plan={null} sheetIdx={0}
                           commit={(next) => { commit(next); setView("workspace"); }}
                           ok={ok} fail={fail} />
              </div>
            </div>
          ) : (
            <>
              {(explanation || planner || matched) && (
                <div className="mb-3 rounded-xl px-4 py-3 text-sm leading-relaxed"
                     style={{ background: "#ecfdf5", color: "var(--emerald-dark)" }}>
                  {explanation && <p>{explanation}</p>}
                  <p className="mt-1 flex flex-wrap gap-x-4 gap-y-1 text-xs font-bold">
                    {planner && <span>{t(lang, "plannerLabel")}: {planner}</span>}
                    {matched && <span>{t(lang, "matchedTemplate")}: {matched}</span>}
                  </p>
                </div>
              )}

              <input value={plan.title} aria-label={t(lang, "titleLabel")}
                     onFocus={snapshotOnFocus} onBlur={commitOnBlur}
                     onChange={(e) => commit({ ...plan, title: e.target.value }, false)}
                     className="mb-3 w-full rounded-xl px-4 py-2.5 text-center text-lg font-extrabold text-white outline-none"
                     style={{ background: `linear-gradient(135deg, ${headerBg}, #1d4ed8)` }} />

              {/* sheet tabs */}
              <div className="flex flex-wrap items-end gap-1 overflow-x-auto">
                {plan.sheets.map((s, i) => (
                  <div key={i} className={`sheet-tab ${i === sheetIdx ? "active" : ""}`}>
                    <button onClick={() => { setSheetIdx(i); setSelectedCol(0); }}>{s.name}</button>
                    {i === sheetIdx && (
                      <>
                        <button aria-label={t(lang, "renameSheet")} className="p-0.5 opacity-70 hover:opacity-100"
                                onClick={() => renameSheet(i)}><Pencil size={13} /></button>
                        <button aria-label={t(lang, "deleteSheet")} className="p-0.5 text-red-400 hover:text-red-600"
                                onClick={() => deleteSheet(i)}><Trash2 size={13} /></button>
                      </>
                    )}
                  </div>
                ))}
                <button className="chip mb-1 flex items-center gap-1 px-3 py-1.5 text-xs font-bold" onClick={addSheet}>
                  <Plus size={14} /> {t(lang, "addSheet")}
                </button>
              </div>

              {/* view-only controls */}
              <div className="flex flex-wrap items-center gap-2 border border-t-0 px-3 py-3"
                   style={{ borderColor: "var(--line)", background: "#fbfdfc" }}>
                <label className="relative flex-1 min-w-[160px]">
                  <Search size={15} className="pointer-events-none absolute top-1/2 -translate-y-1/2 opacity-50"
                          style={{ insetInlineStart: 10 }} />
                  <input className="field" style={{ paddingInlineStart: 32 }} value={searchText}
                         placeholder={t(lang, "searchRows")}
                         onChange={(e) => setSearchText(e.target.value)} />
                </label>
                <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
                  <ArrowDownWideNarrow size={14} /> {t(lang, "sortBy")}
                  <select className="field" value={sortCol} onChange={(e) => setSortCol(Number(e.target.value))}>
                    <option value={-1}>{t(lang, "noSort")}</option>
                    {sheet.columns.map((c, i) => <option key={i} value={i}>{c.header}</option>)}
                  </select>
                  <select className="field" value={sortDir}
                          onChange={(e) => setSortDir(e.target.value as "asc" | "desc")}>
                    <option value="asc">{t(lang, "ascending")}</option>
                    <option value="desc">{t(lang, "descending")}</option>
                  </select>
                </label>
                <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
                  {t(lang, "filterColumn")}
                  <select className="field" value={filterCol} onChange={(e) => setFilterCol(Number(e.target.value))}>
                    <option value={-1}>{t(lang, "noFilter")}</option>
                    {sheet.columns.map((c, i) => <option key={i} value={i}>{c.header}</option>)}
                  </select>
                  <input className="field" style={{ width: 130 }} value={filterVal}
                         placeholder={t(lang, "filterValue")}
                         onChange={(e) => setFilterVal(e.target.value)} />
                </label>
                <span className="text-xs font-semibold" style={{ color: "var(--muted)" }}>
                  {displayRows.length} / {sheet.rows.length} {t(lang, "showingRows")} · {t(lang, "viewOnlyNote")}
                </span>
              </div>

              <div className="overflow-x-auto rounded-b-xl border border-t-0" style={{ borderColor: "var(--line)" }}>
                <table className="w-full border-collapse text-sm">
                  <thead>
                    <tr style={{ background: headerBg }}>
                      {sheet.columns.map((col, c) => (
                        <th key={c} className="border-b" style={{ borderColor: "rgba(255,255,255,.25)" }}>
                          <input className="header-cell" value={col.header}
                                 onFocus={snapshotOnFocus} onBlur={commitOnBlur}
                                 onClick={() => setSelectedCol(c)}
                                 onChange={(e) => updateSheet((s) => {
                                   s.columns = s.columns.map((cc, j) =>
                                     j === c ? { ...cc, header: e.target.value } : cc);
                                   return s;
                                 }, false)} />
                        </th>
                      ))}
                      <th className="w-10" />
                    </tr>
                  </thead>
                  <tbody>
                    {displayRows.map((r) => {
                      const row = sheet.rows[r];
                      return (
                        <tr key={r} style={{ background: sheet.row_fills?.[r]
                          ? `#${sheet.row_fills[r]}` : r % 2 ? "#f2fbf7" : "#fff" }}>
                          {sheet.columns.map((col, c) => {
                            const bold = (sheet.bold_columns ?? []).includes(c);
                            const computed = sheet.computed_columns[String(c)];
                            if (computed) {
                              const value = evalComputed(computed, row);
                              const display = value === "" ? "" : col.kind === "percent"
                                ? `${(Number(value) * 100).toFixed(1)}%` : value;
                              return (
                                <td key={c} title={`${t(lang, "computed")}: ${computed}`}
                                    className={`border-t px-3 py-2 text-center ${bold ? "font-extrabold" : "font-semibold"}`}
                                    style={{ borderColor: "var(--line)", color: "var(--emerald-dark)" }}>
                                  {display}
                                </td>
                              );
                            }
                            return (
                              <td key={c} className="border-t p-0" style={{ borderColor: "var(--line)" }}>
                                {col.options ? (
                                  <select className={`cell ${bold ? "font-extrabold" : ""}`}
                                          value={String(row[c] ?? "")}
                                          onFocus={snapshotOnFocus} onBlur={commitOnBlur}
                                          onChange={(e) => editCell(r, c, e.target.value)}>
                                    <option value="" />
                                    {col.options.map((o) => <option key={o} value={o}>{o}</option>)}
                                  </select>
                                ) : (
                                  <input className={`cell ${bold ? "font-extrabold" : ""}`}
                                         value={row[c] === null ? "" : String(row[c])}
                                         inputMode={col.kind === "text" || col.kind === "date" ? "text" : "decimal"}
                                         onFocus={snapshotOnFocus} onBlur={commitOnBlur}
                                         onChange={(e) => editCell(r, c, e.target.value)} />
                                )}
                              </td>
                            );
                          })}
                          <td className="border-t text-center" style={{ borderColor: "var(--line)" }}>
                            <button aria-label={t(lang, "deleteRow")} className="p-1.5 text-red-400 hover:text-red-600"
                                    onClick={() => updateSheet((s) => {
                                      s.rows = s.rows.filter((_, i) => i !== r); return s;
                                    })}>
                              <Trash2 size={15} />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                    {displayRows.length === 0 && (
                      <tr>
                        <td colSpan={sheet.columns.length + 1}
                            className="border-t px-4 py-8 text-center text-sm"
                            style={{ borderColor: "var(--line)", color: "var(--muted)" }}>
                          {t(lang, "previewEmpty")}
                        </td>
                      </tr>
                    )}
                    {sheet.totals_columns.length > 0 && (
                      <tr className="font-extrabold" style={{ background: "#ccfbf1", color: "var(--emerald-dark)" }}>
                        {sheet.columns.map((col, c) => (
                          <td key={c} className="border-t px-3 py-2.5 text-center"
                              style={{ borderColor: "var(--line)" }}>
                            {c === 0 ? (sheet.totals_label || t(lang, "totals"))
                              : sheet.totals_columns.includes(c)
                                ? totals[c].toLocaleString(lang === "ar" ? "ar-MA" : lang)
                                : ""}
                          </td>
                        ))}
                        <td className="border-t" style={{ borderColor: "var(--line)" }} />
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {/* tools */}
              <div className="mt-6">
                <h3 className="mb-2 text-sm font-extrabold" style={{ color: "var(--muted)" }}>{t(lang, "tools")}</h3>
                <div className="flex gap-1.5 overflow-x-auto pb-1">
                  {([
                    ["edit", t(lang, "tabEdit")], ["ai", t(lang, "tabAi")],
                    ["formula", t(lang, "tabFormula")], ["chart", t(lang, "tabChart")],
                    ["extract", t(lang, "tabExtract")], ["print", t(lang, "tabPrint")],
                    ["data", t(lang, "tabData")],
                  ] as [Tool, string][]).map(([id, label]) => (
                    <button key={id} onClick={() => setTool(id)}
                            className={`tool-tab ${tool === id ? "active" : ""}`}>{label}</button>
                  ))}
                </div>
                <div className="mt-3 rounded-2xl border p-4 sm:p-5" style={{ borderColor: "var(--line)", background: "#fbfdfc" }}>
                  {tool === "edit" && columnPanel()}
                  {tool === "ai" && aiPanel()}
                  {tool === "formula" && formulaPanel()}
                  {tool === "chart" && chartPanel()}
                  {tool === "extract" && extractPanel()}
                  {tool === "print" && printPanel()}
                  {tool === "data" && (
                    <DataTools plan={plan} sheetIdx={sheetIdx} commit={commit}
                               ok={ok} fail={fail} />
                  )}
                </div>
              </div>
            </>
          )}
        </section>
      )}

      {view === "templates" && (
        <section className="mt-6">
          <h2 className="text-lg font-extrabold">{t(lang, "templates")}</h2>
          <p className="mb-4 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "templatesText")}</p>
          <div className="mb-4 flex flex-wrap items-center gap-2">
            <label className="relative min-w-[200px] flex-1">
              <Search size={15} className="pointer-events-none absolute top-1/2 -translate-y-1/2 opacity-50"
                      style={{ insetInlineStart: 10 }} />
              <input className="field" style={{ paddingInlineStart: 32 }} value={tplSearch}
                     placeholder={t(lang, "searchTemplates")}
                     onChange={(e) => { setTplSearch(e.target.value); setTplShown(24); }} />
            </label>
            <button className={`tool-tab ${tplCategory === "all" ? "active" : ""}`}
                    onClick={() => { setTplCategory("all"); setTplShown(24); }}>{t(lang, "allCategories")} ({templates.length})</button>
            {CATEGORIES.map((cat) => (
              <button key={cat.id} className={`tool-tab ${tplCategory === cat.id ? "active" : ""}`}
                      onClick={() => { setTplCategory(cat.id); setTplShown(24); }}>
                {t(lang, cat.labelKey)} ({templates.filter((x) => categoryId(x.category) === cat.id).length})
              </button>
            ))}
          </div>
          {templatesLoading ? (
            <p className="flex items-center gap-2 text-sm" style={{ color: "var(--muted)" }}>
              <Loader2 size={16} className="animate-spin" /> {t(lang, "loadingTemplates")}
            </p>
          ) : filteredTemplates.length === 0 ? (
            <p className="rounded-2xl border border-dashed px-4 py-10 text-center text-sm"
               style={{ borderColor: "var(--line)", color: "var(--muted)" }}>{t(lang, "noTemplates")}</p>
          ) : (
            <>
              <p className="mb-3 text-sm font-semibold" style={{ color: "var(--muted)" }}>
                {Math.min(tplShown, filteredTemplates.length)} {t(lang, "templatesShowing")} {filteredTemplates.length}
              </p>
              <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
                {filteredTemplates.slice(0, tplShown).map(templateCard)}
              </div>
              {tplShown < filteredTemplates.length && (
                <div className="mt-5 text-center">
                  <button className="btn-primary px-5 py-2.5 text-sm"
                          onClick={() => setTplShown((n) => n + 24)}>
                    {t(lang, "showMoreTemplates")} ({filteredTemplates.length - tplShown})
                  </button>
                </div>
              )}
            </>
          )}
        </section>
      )}

      {view === "files" && (
        <section className="mt-6">
          <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
            <h2 className="flex items-center gap-2 text-lg font-extrabold">
              <FolderOpen size={20} style={{ color: "var(--emerald)" }} /> {t(lang, "filesTitle")}
            </h2>
            <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                    disabled={!plan} onClick={saveCurrentProject}>
              <Save size={16} /> {t(lang, "saveCurrent")}
            </button>
          </div>
          <p className="card mb-4 flex items-start gap-2 px-4 py-3 text-sm leading-relaxed"
             style={{ color: "var(--muted)" }}>
            <ShieldCheck size={17} className="mt-0.5 shrink-0" style={{ color: "var(--emerald)" }} />
            {t(lang, "filesText")}
          </p>
          {projects.length === 0 ? (
            <p className="rounded-2xl border border-dashed px-4 py-10 text-center text-sm"
               style={{ borderColor: "var(--line)", color: "var(--muted)" }}>{t(lang, "noProjects")}</p>
          ) : (
            <div className="grid gap-4 sm:grid-cols-2">
              {projects.map((p) => (
                <article key={p.id} className="card p-5">
                  <h3 className="font-extrabold">{p.name}</h3>
                  <p className="mt-1 text-xs" style={{ color: "var(--muted)" }}>
                    {t(lang, "lastEdited")}: {fmtDate(p.updatedAt)} · {p.plan.sheets.length} {t(lang, "sheet")}
                    {" · "}{p.versions.length} {t(lang, "versions")}
                  </p>
                  <div className="mt-3 flex flex-wrap gap-1.5">
                    <button className="chip px-3 py-1.5 text-xs font-bold" onClick={() => openProject(p)}>
                      {t(lang, "openProject")}
                    </button>
                    <button className="chip flex items-center gap-1 px-3 py-1.5 text-xs font-bold"
                            onClick={() => renameProject(p)}>
                      <Pencil size={13} /> {t(lang, "renameProject")}
                    </button>
                    <button className="chip flex items-center gap-1 px-3 py-1.5 text-xs font-bold"
                            onClick={() => duplicateProject(p)}>
                      <Copy size={13} /> {t(lang, "duplicateProject")}
                    </button>
                    <button className="chip flex items-center gap-1 px-3 py-1.5 text-xs font-bold"
                            onClick={() => setOpenVersionsId(openVersionsId === p.id ? null : p.id)}>
                      <History size={13} /> {t(lang, "versions")}
                    </button>
                    <button className="chip flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-red-600"
                            onClick={() => deleteProject(p)}>
                      <Trash2 size={13} /> {t(lang, "deleteProject")}
                    </button>
                  </div>
                  {openVersionsId === p.id && (
                    <div className="mt-4 rounded-xl border p-3" style={{ borderColor: "var(--line)", background: "#fbfdfc" }}>
                      <button className="chip px-3 py-1.5 text-xs font-bold" onClick={() => saveVersion(p)}>
                        {t(lang, "saveVersion")}
                      </button>
                      {p.versions.length === 0 ? (
                        <p className="mt-2 text-xs" style={{ color: "var(--muted)" }}>{t(lang, "noVersions")}</p>
                      ) : (
                        <ul className="mt-2 space-y-2">
                          {p.versions.map((v) => (
                            <li key={v.id} className="flex flex-wrap items-center justify-between gap-2 text-sm">
                              <span className="font-semibold">{fmtDate(v.createdAt)}</span>
                              <span className="flex gap-1.5">
                                <button className="chip px-2.5 py-1 text-xs font-bold"
                                        onClick={() => restoreVersion(p, v)}>{t(lang, "restoreVersion")}</button>
                                <button className="chip px-2.5 py-1 text-xs font-bold text-red-600"
                                        onClick={() => deleteVersion(p, v)}>{t(lang, "deleteVersion")}</button>
                              </span>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>
                  )}
                </article>
              ))}
            </div>
          )}
          {plan && (
            <button className="chip mt-4 flex items-center gap-1 px-3 py-2 text-sm font-bold" onClick={saveVersionOfCurrent}>
              <History size={15} /> {t(lang, "saveVersion")} — {plan.title}
            </button>
          )}
        </section>
      )}

      {view === "settings" && (
        <section className="mt-6 grid gap-4 lg:grid-cols-2">
          <div className="card p-5 sm:p-6">
            <h2 className="mb-4 flex items-center gap-2 text-lg font-extrabold">
              <Settings size={20} style={{ color: "var(--emerald)" }} /> {t(lang, "settingsTitle")}
            </h2>
            <label className="mb-2 block text-sm font-bold">{t(lang, "languageLabel")}</label>
            <div className="flex flex-wrap gap-1.5">
              {LANGS.map((l) => (
                <button key={l.id} onClick={() => setLang(l.id)}
                        className={`tool-tab ${lang === l.id ? "active" : ""}`}>{l.label}</button>
              ))}
            </div>
            <p className="mt-3 text-sm" style={{ color: "var(--muted)" }}>
              {lang === "ar" ? t(lang, "directionRtl") : t(lang, "directionLtr")}
            </p>

            <h3 className="mb-2 mt-6 text-sm font-extrabold">{t(lang, "engineStatus")}</h3>
            {engine === "on" && health ? (
              <dl className="grid grid-cols-2 gap-2 text-sm">
                {[
                  [t(lang, "statusLabel"), health.status],
                  [t(lang, "plannerProvider"), health.planner],
                  [t(lang, "visionLabel"), health.vision ? t(lang, "visionOn") : t(lang, "visionOffShort")],
                  [t(lang, "versionLabel"), health.version],
                ].map(([label, value]) => (
                  <div key={label} className="rounded-xl px-3 py-2" style={{ background: "#f2f8f6" }}>
                    <dt style={{ color: "var(--muted)" }}>{label}</dt>
                    <dd className="font-extrabold" dir="auto">{value}</dd>
                  </div>
                ))}
              </dl>
            ) : (
              <p className="rounded-xl bg-red-50 px-3 py-2 text-sm font-semibold text-red-700">
                {engine === "unknown" ? t(lang, "engineUnknown") : t(lang, "engineUnreachable")}
              </p>
            )}
            <button className="chip mt-3 flex items-center gap-1 px-3 py-2 text-sm font-bold"
                    onClick={() => { void refreshHealth(); void loadTemplates(lang); }}>
              <RefreshCw size={15} /> {t(lang, "refresh")}
            </button>
            <p className="mt-3 text-xs" style={{ color: "var(--muted)" }}>{t(lang, "noKeyShown")}</p>
          </div>

          <div className="card p-5 sm:p-6">
            <h2 className="mb-3 flex items-center gap-2 text-lg font-extrabold">
              <ShieldCheck size={20} style={{ color: "var(--emerald)" }} /> {t(lang, "privacyTitle")}
            </h2>
            <ul className="list-disc space-y-2.5 ps-5 text-sm leading-relaxed" style={{ color: "var(--muted)" }}>
              <li>{t(lang, "privacy1")}</li>
              <li>{t(lang, "privacy2")}</li>
              <li>{t(lang, "privacy3")}</li>
              <li>{t(lang, "privacy4")}</li>
            </ul>
          </div>
        </section>
      )}

      <footer className="py-8 text-center text-xs" style={{ color: "var(--muted)" }}>
        {t(lang, "appName")} · {t(lang, "privacy")}
      </footer>
    </main>

    {/* print-only official sheet */}
    {plan && sheet && (
      <div className="print-only print-sheet" dir={lang === "ar" ? "rtl" : "ltr"}>
        <style>{`@page { size: ${print.paper_size} ${print.orientation}; margin: ${marginCss};${print.page_numbers ? ` @bottom-center { content: "${t(lang, "page")} " counter(page); font-size: 11px; color: #555; }` : ""} }`}</style>
        {print.header_title && <h1>{plan.title}</h1>}
        <div className="print-meta">
          <span>{sheet.name}</span>
          {print.header_date && <span>{new Date().toLocaleDateString(lang === "ar" ? "ar-MA" : lang)}</span>}
        </div>
        <table>
          <thead className={print.repeat_headers ? "" : "no-repeat"}>
            <tr>
              {sheet.columns.map((col, c) => (
                <th key={c} style={{ background: headerBg, color: "#fff", WebkitPrintColorAdjust: "exact", printColorAdjust: "exact" }}>
                  {col.header}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {sheet.rows.map((row, r) => (
              <tr key={r}>
                {sheet.columns.map((col, c) => {
                  const computed = sheet.computed_columns[String(c)];
                  const value = computed ? evalComputed(computed, row) : row[c];
                  return (
                    <td key={c} style={{ fontWeight: (sheet.bold_columns ?? []).includes(c) ? 800 : 400 }}>
                      {value === null || value === undefined ? "" : String(value)}
                    </td>
                  );
                })}
              </tr>
            ))}
            {sheet.totals_columns.length > 0 && (
              <tr style={{ fontWeight: 800, background: "#e6f4f1", WebkitPrintColorAdjust: "exact", printColorAdjust: "exact" }}>
                {sheet.columns.map((col, c) => (
                  <td key={c}>
                    {c === 0 ? (sheet.totals_label || t(lang, "totals"))
                      : sheet.totals_columns.includes(c)
                        ? totals[c].toLocaleString(lang === "ar" ? "ar-MA" : lang) : ""}
                  </td>
                ))}
              </tr>
            )}
          </tbody>
        </table>
        <div className="print-footer">{plan.title}</div>
      </div>
    )}
    </>
  );

  function columnPanel() {
    if (!sheet) return null;
    const c = Math.min(selectedCol, sheet.columns.length - 1);
    return (
      <div>
        <h3 className="mb-3 font-extrabold">{t(lang, "columnTools")}</h3>
        <div className="flex flex-wrap items-center gap-2">
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "pickColumn")}
            <select className="field" value={c} onChange={(e) => setSelectedCol(Number(e.target.value))}>
              {sheet.columns.map((col, i) => (
                <option key={i} value={i}>{colLetter(i)} — {col.header}</option>
              ))}
            </select>
          </label>
          <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold" onClick={addColumn}>
            <Plus size={15} /> {t(lang, "addColumn")}
          </button>
          <button className="chip flex items-center gap-1 px-3 py-2 text-sm font-bold text-red-600 disabled:opacity-40"
                  disabled={sheet.columns.length <= 1} onClick={() => deleteColumn(c)}>
            <Trash2 size={15} /> {t(lang, "deleteColumn")}
          </button>
        </div>
        <div className="mt-4 flex flex-wrap items-center gap-x-6 gap-y-3">
          <label className="check-row">
            <input type="checkbox" checked={(sheet.bold_columns ?? []).includes(c)}
                   onChange={() => updateSheet((s) => {
                     s.bold_columns = toggleInList(s.bold_columns, c); return s;
                   })} />
            <Bold size={15} /> {t(lang, "boldColumn")} ({sheet.columns[c].header})
          </label>
          <label className="check-row">
            <input type="checkbox" checked={sheet.totals_columns.includes(c)}
                   onChange={() => updateSheet((s) => {
                     s.totals_columns = toggleInList(s.totals_columns, c); return s;
                   })} />
            <Sigma size={15} /> {t(lang, "totalsColumn")} ({sheet.columns[c].header})
          </label>
        </div>
        <div className="mt-4 flex flex-wrap items-center gap-2">
          <span className="text-sm font-bold">{t(lang, "headerColor")}:</span>
          {HEADER_COLORS.map((color) => (
            <button key={color} aria-label={color} title={color}
                    className="h-8 w-8 rounded-full border-2 transition"
                    style={{
                      background: color,
                      borderColor: headerBg === color ? "#14201d" : "transparent",
                    }}
                    onClick={() => updateSheet((s) => { s.header_color = color; return s; })} />
          ))}
          <input type="color" value={headerBg} aria-label={t(lang, "headerColor")}
                 className="h-8 w-12 cursor-pointer rounded border bg-transparent"
                 onChange={(e) => updateSheet((s) => { s.header_color = e.target.value; return s; }, false)} />
        </div>
        <div className="mt-5 border-t pt-4" style={{ borderColor: "var(--line)" }}>
          <h4 className="font-extrabold">قائمة منسدلة لعمود «{sheet.columns[c].header}»</h4>
          <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
            اكتب القيم مفصولة بفاصلة، وستظهر قائمة اختيار في المعاينة وفي ملف Excel
            (تحقق من البيانات). اتركها فارغة ثم طبّق لإزالة القائمة.
          </p>
          <div className="mt-2 flex flex-wrap gap-2">
            <input className="field min-w-[220px] flex-1" value={dropdownText}
                   placeholder={(sheet.columns[c].options ?? []).join("، ") || "مثال: قيد المعالجة، منجز، مرفوض"}
                   onChange={(e) => setDropdownText(e.target.value)} />
            <button className="btn-primary px-4 py-2 text-sm"
                    onClick={() => updateSheet((sh) => {
                      const options = dropdownText.split(/[,،]/)
                        .map((v) => v.trim()).filter(Boolean).slice(0, 30);
                      sh.columns = sh.columns.map((col, j) => j === c
                        ? { ...col, options: options.length ? options : null }
                        : col);
                      return sh;
                    })}>
              تطبيق القائمة
            </button>
          </div>
          <label className="check-row mt-4">
            <input type="checkbox" checked={Boolean(sheet.protected)}
                   onChange={(e) => updateSheet((sh) => {
                     sh.protected = e.target.checked; return sh;
                   })} />
            حماية هذه الورقة عند التصدير (حماية Excel عادية دون كلمة مرور؛
            تمنع التعديل العرضي وليست أمانًا قويًا)
          </label>
        </div>
      </div>
    );
  }

  function aiPanel() {
    return (
      <div>
        <h3 className="mb-1 flex items-center gap-2 font-extrabold">
          <Sparkles size={17} style={{ color: "var(--emerald)" }} /> {t(lang, "aiModify")}
        </h3>
        <p className="mb-3 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "aiModifyText")}</p>
        <textarea className="prompt" rows={2} value={modifyPrompt}
                  placeholder={t(lang, "aiModifyPlaceholder")}
                  onChange={(e) => setModifyPrompt(e.target.value)} />
        <button className="btn-primary mt-3 flex items-center gap-2 px-5 py-2.5"
                disabled={busy === "modify"} onClick={() => void applyModify()}>
          {busy === "modify" ? <span className="spinner" /> : <Sparkles size={17} />}
          {busy === "modify" ? t(lang, "modifying") : t(lang, "applyModify")}
        </button>
        {planner && (
          <p className="mt-2 text-xs font-bold" style={{ color: "var(--muted)" }}>
            {t(lang, "plannerLabel")}: {planner}
            {matched ? ` · ${t(lang, "matchedTemplate")}: ${matched}` : ""}
          </p>
        )}
      </div>
    );
  }

  function formulaPanel() {
    return (
      <div>
        <h3 className="mb-1 flex items-center gap-2 font-extrabold">
          <Sigma size={17} style={{ color: "var(--emerald)" }} /> {t(lang, "formulaTitle")}
        </h3>
        <p className="mb-3 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "formulaText")}</p>
        {sheet && (
          <p className="mb-2 flex flex-wrap gap-1.5">
            {sheet.columns.map((col, i) => (
              <span key={i} className="chip px-2.5 py-1 text-xs font-bold">{colLetter(i)}: {col.header}</span>
            ))}
          </p>
        )}
        <div className="flex flex-wrap gap-2">
          <input className="field min-w-[220px] flex-1" value={formulaPrompt}
                 placeholder={t(lang, "formulaPlaceholder")}
                 onChange={(e) => setFormulaPrompt(e.target.value)} />
          <button className="btn-primary flex items-center gap-2 px-4 py-2"
                  disabled={busy === "formula"} onClick={() => void runFormula()}>
            {busy === "formula" ? <span className="spinner" /> : <Sigma size={16} />}
            {busy === "formula" ? t(lang, "formulaAsking") : t(lang, "formulaAsk")}
          </button>
        </div>
        <div className="mt-5 border-t pt-4" style={{ borderColor: "var(--line)" }}>
          <h4 className="font-extrabold">شرح معادلة موجودة وتشخيص خطئها</h4>
          <p className="mb-2 text-sm" style={{ color: "var(--muted)" }}>
            الصق معادلة مثل =VLOOKUP(A2,الحالات!A:B,2) وسنشرحها بالعربية
            ونشخّص أخطاء #VALUE! و#REF! و#DIV/0! و#N/A مع صيغة مصححة آمنة.
            وجرّب أيضًا: «عدد الموظفين الذين راتبهم أكبر من 4000» أو «ابحث في ورقة أخرى».
          </p>
          <div className="flex flex-wrap gap-2">
            <input className="field min-w-[220px] flex-1" dir="ltr" value={explainInput}
                   placeholder={'=IFERROR(VLOOKUP(A2,Sheet2!A:B,2,FALSE),"" )'}
                   onChange={(e) => setExplainInput(e.target.value)} />
            <button className="chip flex items-center gap-2 px-4 py-2 text-sm font-bold"
                    disabled={busy === "explain"} onClick={() => void runExplain()}>
              {busy === "explain" ? <span className="spinner" /> : <Sigma size={16} />}
              اشرح وشخّص
            </button>
          </div>
        </div>
        {formulaResult && (
          <div className="mt-4 rounded-xl border p-4" style={{ borderColor: "var(--line)", background: "#fff" }}>
            <p className="text-xs font-bold" style={{ color: "var(--muted)" }}>{t(lang, "formulaResult")}</p>
            <code dir="ltr" className="mt-1 block overflow-x-auto rounded-lg bg-slate-900 px-3 py-2 text-left text-sm font-bold text-emerald-300">
              {formulaResult.formula}
            </code>
            {formulaResult.explanation && <p className="mt-2 text-sm leading-relaxed">{formulaResult.explanation}</p>}
            {formulaResult.example && (
              <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
                <b>{t(lang, "formulaExample")}:</b> <span dir="auto">{formulaResult.example}</span>
              </p>
            )}
            <p className={`mt-2 flex items-center gap-1.5 text-sm font-bold ${formulaResult.safe ? "text-emerald-700" : "text-red-600"}`}>
              {formulaResult.safe ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
              {formulaResult.safe ? t(lang, "formulaSafe") : t(lang, "formulaUnsafe")}
              {formulaResult.planner ? ` · ${t(lang, "plannerLabel")}: ${formulaResult.planner}` : ""}
            </p>
            <div className="mt-3 flex flex-wrap items-center gap-2">
              <input className="field" style={{ width: 200 }} value={formulaColName}
                     placeholder={t(lang, "formulaColumnName")} aria-label={t(lang, "formulaColumnName")}
                     onChange={(e) => setFormulaColName(e.target.value)} />
              <button className="btn-primary px-4 py-2 text-sm disabled:opacity-40"
                      disabled={!formulaResult.safe} onClick={insertFormula}>
                {t(lang, "insertFormula")}
              </button>
            </div>
          </div>
        )}
      </div>
    );
  }

  function chartPanel() {
    if (!sheet) return null;
    const typeOptions: { id: ChartSpec["type"]; label: string }[] = [
      { id: "bar", label: t(lang, "chartBar") }, { id: "line", label: t(lang, "chartLine") },
      { id: "pie", label: t(lang, "chartPie") }, { id: "area", label: t(lang, "chartArea") },
    ];
    return (
      <div>
        <h3 className="mb-1 flex items-center gap-2 font-extrabold">
          <BarChart3 size={17} style={{ color: "var(--emerald)" }} /> {t(lang, "chartTitle")}
        </h3>
        <p className="mb-3 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "chartText")}</p>
        <div className="flex flex-wrap items-center gap-2">
          <span className="text-sm font-bold">{t(lang, "chartType")}:</span>
          {typeOptions.map((o) => (
            <button key={o.id} onClick={() => setChartType(o.id)}
                    className={`tool-tab ${chartType === o.id ? "active" : ""}`}>{o.label}</button>
          ))}
        </div>
        <div className="mt-3 flex flex-wrap items-center gap-3">
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "categoryColumn")}
            <select className="field" value={Math.min(chartCat, sheet.columns.length - 1)}
                    onChange={(e) => setChartCat(Number(e.target.value))}>
              {sheet.columns.map((col, i) => <option key={i} value={i}>{col.header}</option>)}
            </select>
          </label>
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "valueColumn")}
            <select className="field" value={Math.min(chartVal, sheet.columns.length - 1)}
                    onChange={(e) => setChartVal(Number(e.target.value))}>
              {sheet.columns.map((col, i) => <option key={i} value={i}>{col.header}</option>)}
            </select>
          </label>
          <input className="field" style={{ width: 200 }} value={chartTitle}
                 placeholder={t(lang, "chartTitleLabel")} aria-label={t(lang, "chartTitleLabel")}
                 onChange={(e) => setChartTitle(e.target.value)} />
        </div>
        <div className="mt-4 rounded-xl border bg-white p-3" style={{ borderColor: "var(--line)" }}>
          {chartTitle.trim() && <p className="mb-1 text-center font-extrabold">{chartTitle}</p>}
          {chartData.length === 0 ? (
            <p className="py-8 text-center text-sm" style={{ color: "var(--muted)" }}>{t(lang, "chartNoData")}</p>
          ) : (
            <ChartSvg type={chartType} data={chartData} />
          )}
        </div>
        <div className="mt-3 flex flex-wrap gap-2">
          <button className="btn-primary px-4 py-2 text-sm" disabled={chartData.length === 0} onClick={saveChart}>
            {t(lang, "saveChart")}
          </button>
          {plan?.chart && (
            <button className="chip px-4 py-2 text-sm font-bold text-red-600" onClick={removeChart}>
              {t(lang, "removeChart")}
            </button>
          )}
          {plan?.chart && (
            <span className="flex items-center gap-1 text-xs font-bold text-emerald-700">
              <CheckCircle2 size={14} /> {t(lang, "chartSaved")}
            </span>
          )}
        </div>
      </div>
    );
  }

  function extractPanel() {
    return (
      <div className="space-y-6">
        <div>
          <h3 className="mb-1 flex items-center gap-2 font-extrabold">
            <ImageUp size={17} style={{ color: "var(--emerald)" }} /> {t(lang, "imageToExcel")}
          </h3>
          {health && !health.vision && (
            <p className="mb-2 rounded-xl bg-amber-50 px-3 py-2 text-sm font-semibold text-amber-800">
              {t(lang, "visionOff")}
            </p>
          )}
          <label className="chip inline-flex cursor-pointer items-center gap-2 px-4 py-2.5 text-sm font-bold">
            <ImageUp size={16} /> {t(lang, "chooseImages")}
            <input type="file" accept="image/*" multiple className="hidden"
                   onChange={(e) => pickImages(e.target.files)} />
          </label>
          {imageFiles.length === 0 ? (
            <p className="mt-2 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "noImages")}</p>
          ) : (
            <div className="mt-3 flex flex-wrap gap-3">
              {imageFiles.map((f, i) => (
                <figure key={i} className="relative w-28">
                  {/* eslint-disable-next-line @next/next/no-img-element */}
                  <img src={imagePreviews[i]} alt={f.name}
                       className="h-24 w-28 rounded-xl border object-cover" style={{ borderColor: "var(--line)" }} />
                  <figcaption className="mt-1 truncate text-[11px]" style={{ color: "var(--muted)" }}>{f.name}</figcaption>
                  <button aria-label={t(lang, "removeImage")}
                          className="absolute -top-2 rounded-full bg-red-500 p-1 text-white shadow"
                          style={{ insetInlineEnd: -8 }}
                          onClick={() => {
                            setImageFiles(imageFiles.filter((_, j) => j !== i));
                            setImagePreviews(imagePreviews.filter((_, j) => j !== i));
                          }}>
                    <X size={12} />
                  </button>
                </figure>
              ))}
            </div>
          )}
          <label className="mt-4 flex cursor-pointer items-start gap-2 rounded-xl border border-amber-200 bg-amber-50 px-4 py-3 text-sm font-semibold leading-relaxed text-amber-900">
            <input type="checkbox" checked={consent} onChange={(e) => setConsent(e.target.checked)}
                   className="mt-1 h-5 w-5 shrink-0" style={{ accentColor: "var(--emerald)" }} />
            {t(lang, "consentLabel")}
          </label>
          <button className="btn-primary mt-3 flex items-center gap-2 px-5 py-2.5 disabled:opacity-40"
                  disabled={busy === "extract-image" || imageFiles.length === 0 || !consent}
                  onClick={() => void runExtractImage()}>
            {busy === "extract-image" ? <span className="spinner" /> : <ImageUp size={17} />}
            {busy === "extract-image" ? t(lang, "extracting") : t(lang, "extractNow")}
          </button>
        </div>

        <div className="border-t pt-5" style={{ borderColor: "var(--line)" }}>
          <h3 className="mb-3 flex items-center gap-2 font-extrabold">
            <FileText size={17} style={{ color: "var(--blue)" }} /> {t(lang, "pdfToExcel")}
          </h3>
          <div className="flex flex-wrap items-center gap-2">
            <label className="chip inline-flex cursor-pointer items-center gap-2 px-4 py-2.5 text-sm font-bold">
              <FileText size={16} /> {pdfFile ? pdfFile.name : t(lang, "choosePdf")}
              <input type="file" accept="application/pdf,.pdf" className="hidden"
                     onChange={(e) => setPdfFile(e.target.files?.[0] ?? null)} />
            </label>
            <label className="flex items-center gap-1 text-sm font-bold">
              {t(lang, "pagesLabel")}
              <input className="field" style={{ width: 170 }} value={pdfPages} dir="ltr"
                     placeholder={t(lang, "pagesPlaceholder")}
                     onChange={(e) => setPdfPages(e.target.value)} />
            </label>
            <button className="btn-primary flex items-center gap-2 px-4 py-2.5 disabled:opacity-40"
                    disabled={busy === "extract-pdf" || !pdfFile}
                    onClick={() => void runExtractPdf()}>
              {busy === "extract-pdf" ? <span className="spinner" /> : <FileText size={16} />}
              {busy === "extract-pdf" ? t(lang, "extracting") : t(lang, "extractNow")}
            </button>
          </div>
        </div>

        <div className="border-t pt-5" style={{ borderColor: "var(--line)" }}>
          <h3 className="mb-1 flex items-center gap-2 font-extrabold">
            <FileUp size={17} style={{ color: "var(--emerald-dark)" }} /> {t(lang, "importAnalyze")}
          </h3>
          <p className="mb-3 text-sm" style={{ color: "var(--muted)" }}>
            {t(lang, "analyzeText")} {t(lang, "originalSafe")}
          </p>
          <div className="flex flex-wrap gap-2">
            <label className="chip inline-flex cursor-pointer items-center gap-2 px-4 py-2.5 text-sm font-bold">
              {busy === "import" ? <Loader2 size={16} className="animate-spin" /> : <FileUp size={16} />}
              {busy === "import" ? t(lang, "importing") : `${t(lang, "importNow")} — ${t(lang, "chooseFile")}`}
              <input type="file" accept=".xlsx" className="hidden"
                     onChange={(e) => void runImport(e.target.files?.[0])} />
            </label>
            <label className="chip inline-flex cursor-pointer items-center gap-2 px-4 py-2.5 text-sm font-bold">
              {busy === "analyze" ? <Loader2 size={16} className="animate-spin" /> : <Search size={16} />}
              {busy === "analyze" ? t(lang, "analyzing") : `${t(lang, "analyze")} — ${t(lang, "chooseFile")}`}
              <input type="file" accept=".xlsx" className="hidden"
                     onChange={(e) => void runAnalyze(e.target.files?.[0])} />
            </label>
          </div>
          {analysis && (
            <div className="mt-5 grid gap-4 sm:grid-cols-2">
              {analysis.sheets.map((s) => (
                <article key={s.name} className="rounded-2xl border bg-white p-4" style={{ borderColor: "var(--line)" }}>
                  <h4 className="mb-3 font-bold">{s.name}</h4>
                  <dl className="grid grid-cols-2 gap-2 text-sm">
                    {[[t(lang, "rows"), s.data_rows], [t(lang, "columns"), s.columns_count],
                      [t(lang, "missing"), s.missing_cells], [t(lang, "duplicates"), s.duplicate_rows],
                      [t(lang, "formulaErrors"), s.formula_errors]].map(([label, value]) => (
                      <div key={String(label)} className="rounded-xl px-3 py-2" style={{ background: "#f2f8f6" }}>
                        <dt style={{ color: "var(--muted)" }}>{label}</dt>
                        <dd className="text-lg font-extrabold">{value}</dd>
                      </div>
                    ))}
                  </dl>
                  <ul className="mt-3 space-y-1 text-xs" style={{ color: "var(--muted)" }}>
                    {s.columns.map((col) => (
                      <li key={col.header}>
                        <b>{col.header}</b>: {Object.entries(col.types)
                          .map(([k, v]) => `${k} ${v}`).join(" · ")}
                      </li>
                    ))}
                  </ul>
                </article>
              ))}
            </div>
          )}
        </div>
      </div>
    );
  }

  function printPanel() {
    const check = (label: string, value: boolean, patch: (v: boolean) => Partial<PrintSettings>) => (
      <label className="check-row">
        <input type="checkbox" checked={value} onChange={(e) => updatePrint(patch(e.target.checked))} />
        {label}
      </label>
    );
    return (
      <div>
        <h3 className="mb-1 flex items-center gap-2 font-extrabold">
          <Printer size={17} style={{ color: "var(--emerald)" }} /> {t(lang, "printExport")}
        </h3>
        <p className="mb-4 text-sm" style={{ color: "var(--muted)" }}>{t(lang, "printSettingsSaved")}</p>
        <div className="flex flex-wrap items-center gap-3">
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "paperSize")}
            <select className="field" value={print.paper_size}
                    onChange={(e) => updatePrint({ paper_size: e.target.value as PrintSettings["paper_size"] })}>
              <option value="A4">A4</option><option value="A3">A3</option><option value="Letter">Letter</option>
            </select>
          </label>
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "orientation")}
            <select className="field" value={print.orientation}
                    onChange={(e) => updatePrint({ orientation: e.target.value as PrintSettings["orientation"] })}>
              <option value="portrait">{t(lang, "portrait")}</option>
              <option value="landscape">{t(lang, "landscape")}</option>
            </select>
          </label>
          <label className="flex items-center gap-1 text-sm font-bold">
            {t(lang, "margin")}
            <select className="field" value={print.margin}
                    onChange={(e) => updatePrint({ margin: e.target.value as PrintSettings["margin"] })}>
              <option value="narrow">{t(lang, "marginNarrow")}</option>
              <option value="normal">{t(lang, "marginNormal")}</option>
              <option value="wide">{t(lang, "marginWide")}</option>
            </select>
          </label>
        </div>
        <div className="mt-4 grid gap-2.5 sm:grid-cols-2 lg:grid-cols-3">
          {check(t(lang, "fitWidth"), print.fit_to_width, (v) => ({ fit_to_width: v }))}
          {check(t(lang, "fitHeight"), print.fit_to_height, (v) => ({ fit_to_height: v }))}
          {check(t(lang, "repeatHeaders"), print.repeat_headers, (v) => ({ repeat_headers: v }))}
          {check(t(lang, "pageNumbers"), print.page_numbers, (v) => ({ page_numbers: v }))}
          {check(t(lang, "headerDate"), print.header_date, (v) => ({ header_date: v }))}
          {check(t(lang, "headerTitle"), print.header_title, (v) => ({ header_title: v }))}
        </div>
        <div className="mt-4 flex flex-wrap items-center gap-3">
          <label className="flex items-center gap-1 text-sm font-bold">
            منطقة الطباعة (مثال A1:F40، فارغة = الكل)
            <input className="field" dir="ltr" style={{ width: 130 }}
                   value={print.print_area ?? ""}
                   placeholder="A1:F40"
                   onChange={(e) => updatePrint({ print_area: e.target.value.toUpperCase() })} />
          </label>
          {sheet && (
            <button className="chip px-3 py-2 text-xs font-bold"
                    onClick={() => updatePrint({
                      print_area: `A1:${colLetter(sheet.columns.length - 1)}${sheet.rows.length + 2}`,
                    })}>
              كل الجدول الحالي
            </button>
          )}
          <label className="flex items-center gap-1 text-sm font-bold">
            اسم المؤسسة في التذييل
            <input className="field" style={{ width: 220 }}
                   value={print.institution_footer ?? ""}
                   placeholder="مثال: الملحقة الإدارية السلام"
                   onChange={(e) => updatePrint({ institution_footer: e.target.value })} />
          </label>
        </div>
        <div className="mt-5 flex flex-wrap gap-2">
          <button className="chip flex items-center gap-1 px-4 py-2.5 text-sm font-bold"
                  onClick={() => window.print()}>
            <Printer size={16} /> {t(lang, "printPreview")}
          </button>
          <button className="btn-primary flex items-center gap-2 px-4 py-2.5 text-sm"
                  disabled={busy === "dl-xlsx"} onClick={() => void runDownload("xlsx")}>
            {busy === "dl-xlsx" ? <Loader2 size={16} className="animate-spin" /> : <Download size={16} />}
            {t(lang, "download")}
          </button>
          <button className="chip flex items-center gap-1 px-4 py-2.5 text-sm font-bold"
                  disabled={busy === "dl-csv"} onClick={() => void runDownload("csv")}>
            {busy === "dl-csv" ? <Loader2 size={16} className="animate-spin" /> : <Download size={16} />}
            {t(lang, "downloadCsv")}
          </button>
          <button className="chip flex items-center gap-1 px-4 py-2.5 text-sm font-bold"
                  disabled={busy === "dl-pdf"} onClick={() => void runDownload("pdf")}>
            {busy === "dl-pdf" ? <Loader2 size={16} className="animate-spin" /> : <FileText size={16} />}
            {pdfViaPrintMode ? t(lang, "pdfViaPrint") : t(lang, "downloadPdf")}
          </button>
        </div>
        {pdfViaPrintMode && (
          <p className="mt-2 text-xs font-semibold" style={{ color: "var(--muted)" }}>
            {t(lang, "pdfFallbackNote")}
          </p>
        )}
      </div>
    );
  }
}
