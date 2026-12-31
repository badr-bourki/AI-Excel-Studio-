"use client";

/** v0.3 data tools panel: merge/match/clean, pivot & monthly reports,
 * deadline alerts and official-style documents. Arabic-first labels
 * (other UI languages keep the rest of the app translated; this panel
 * falls back to Arabic, as documented in ROADMAP). Every operation
 * shows its report first; applying replaces the plan through commit(),
 * so the previous plan stays one undo away. */
import { useState } from "react";
import {
  AlarmClock, BarChart3, CalendarRange, Eraser, FileText, Files,
  GitMerge, Loader2, Stamp,
} from "lucide-react";
import {
  cleanPlan, deadlineReport, downloadDocuments, downloadSplit, importWorkbook,
  matchPlans, mergeFiles, monthlyReport, pivotReport, previewDocuments,
} from "../lib/api";
import type {
  DataToolResult, DocumentPreviewItem, PivotResult, WorkbookPlan,
} from "../lib/types";

interface Props {
  plan: WorkbookPlan | null;
  sheetIdx: number;
  commit: (next: WorkbookPlan, record?: boolean) => void;
  ok: (msg: string) => void;
  fail: (e: unknown) => void;
}

type Section = "merge" | "reports" | "deadlines" | "documents";

const num = (v: unknown) => typeof v === "number" ? v : 0;

export default function DataTools({ plan, sheetIdx, commit, ok, fail }: Props) {
  const [section, setSection] = useState<Section>("merge");
  const [busy, setBusy] = useState("");
  const [report, setReport] = useState<string[]>([]);
  const [pending, setPending] = useState<WorkbookPlan | null>(null);
  const [includeSource, setIncludeSource] = useState(true);
  const [keyCol, setKeyCol] = useState(0);
  const [lookupKeyCol, setLookupKeyCol] = useState(0);
  const [lookupPlan, setLookupPlan] = useState<WorkbookPlan | null>(null);
  const [groupCol, setGroupCol] = useState(0);
  const [valueCol, setValueCol] = useState(-1);
  const [dateCol, setDateCol] = useState(0);
  const [pivot, setPivot] = useState<PivotResult | null>(null);
  const [deadlineDays, setDeadlineDays] = useState(15);
  const [warnDays, setWarnDays] = useState(3);
  const [statusCol, setStatusCol] = useState(-1);
  const [todo, setTodo] = useState<{ label: string; state: string; due: string | null; days_remaining: number | null }[]>([]);
  const [docTemplate, setDocTemplate] = useState<"certificate" | "letter" | "minutes">("certificate");
  const [letterhead, setLetterhead] = useState({
    kingdom: "المملكة المغربية", region: "", annex: "", service: "", city: "",
  });
  const [docSubject, setDocSubject] = useState("");
  const [docBody, setDocBody] = useState("");
  const [signatory, setSignatory] = useState("");
  const [startNumber, setStartNumber] = useState(1);
  const [allRows, setAllRows] = useState(true);
  const [selectedRow, setSelectedRow] = useState(0);
  const [docPreview, setDocPreview] = useState<DocumentPreviewItem[]>([]);
  const [splitCol, setSplitCol] = useState(0);
  const [splitMode, setSplitMode] = useState<"sheets" | "zip">("sheets");

  const sheet = plan?.sheets[Math.min(sheetIdx, (plan?.sheets.length ?? 1) - 1)];

  function showResult(result: DataToolResult, lines: string[]) {
    setPending(result.plan);
    setReport(lines);
  }

  async function run(kind: string, fn: () => Promise<void>) {
    setBusy(kind);
    try { await fn(); } catch (e) { fail(e); } finally { setBusy(""); }
  }

  const reportLines = (r: Record<string, unknown>): string[] => {
    const lines: string[] = [];
    if (typeof r.total_rows === "number") lines.push(`مجموع الصفوف: ${r.total_rows}`);
    if (Array.isArray(r.files)) {
      for (const f of r.files as { file: string; rows: number }[]) {
        lines.push(`${f.file}: ${f.rows} صف`);
      }
    }
    if (typeof r.matched_rows === "number") {
      lines.push(`صفوف مطابقة: ${r.matched_rows} · غير مطابقة: ${num(r.unmatched_rows)}`);
      if (Array.isArray(r.unmatched_keys) && r.unmatched_keys.length) {
        lines.push(`مفاتيح غير موجودة: ${(r.unmatched_keys as string[]).join("، ")}`);
      }
      if (num(r.duplicate_lookup_keys)) {
        lines.push(`مفاتيح مكررة في الملف المرجعي: ${num(r.duplicate_lookup_keys)} (أُخذ أول تطابق)`);
      }
    }
    if (typeof r.duplicates_removed === "number") {
      lines.push(`خلايا نُظفت فراغاتها: ${num(r.trimmed_cells)} · هواتف صُححت: ${num(r.phones_fixed)} · تواريخ وُحّدت: ${num(r.dates_fixed)}`);
      lines.push(`صفوف مكررة حُذفت: ${num(r.duplicates_removed)} · الصفوف بعد التنظيف: ${num(r.rows_after)}`);
      const warn = (key: string, label: string) => {
        const items = r[key] as { row: number; value: string }[] | undefined;
        if (items?.length) {
          lines.push(`${label}: ${items.map((i) => `صف ${i.row} (${i.value})`).join("، ")}`);
        }
      };
      warn("invalid_phones", "هواتف بصيغة مشبوهة");
      warn("invalid_dates", "تواريخ غير مفهومة");
      warn("suspicious_cin", "أرقام بطاقة وطنية بصيغة مشبوهة (تنبيه صيغة فقط، ليست تحققًا رسميًا)");
    }
    if (r.counts && typeof r.counts === "object") {
      lines.push(Object.entries(r.counts as Record<string, number>)
        .map(([k, v]) => `${k}: ${v}`).join(" · "));
    }
    return lines;
  };

  const colSelect = (value: number, set: (n: number) => void,
                     allowNone = false, label = "") => (
    <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
      {label}
      <select className="field" value={value} onChange={(e) => set(Number(e.target.value))}>
        {allowNone && <option value={-1}>بدون</option>}
        {(sheet?.columns ?? []).map((c, i) => <option key={i} value={i}>{c.header}</option>)}
      </select>
    </label>
  );

  const applyPending = () => {
    if (!pending) return;
    commit(pending);
    setPending(null);
    ok("طُبّقت النتيجة على مساحة العمل. التراجع متاح إن أردت الرجوع.");
  };

  const pendingBar = pending && (
    <div className="mt-3 rounded-xl px-4 py-3 text-sm" style={{ background: "#fffbeb", color: "#92400e" }}>
      <p className="font-bold">معاينة النتيجة جاهزة — لم تُطبق بعد:</p>
      {report.map((line, i) => <p key={i} className="mt-1">{line}</p>)}
      <div className="mt-2 flex gap-2">
        <button className="btn-primary px-4 py-1.5 text-sm" onClick={applyPending}>تطبيق النتيجة</button>
        <button className="chip px-4 py-1.5 text-sm font-bold"
                onClick={() => { setPending(null); setReport([]); }}>إلغاء</button>
      </div>
    </div>
  );

  const docBody_ = () => ({
    plan: plan as WorkbookPlan, sheet_index: sheetIdx, template: docTemplate,
    letterhead, row_indexes: allRows ? [] : [selectedRow], all_rows: allRows,
    start_number: startNumber, subject: docSubject, body: docBody,
    signatory,
  });

  return (
    <div>
      <div className="flex flex-wrap gap-1.5">
        {([
          ["merge", "دمج ومطابقة وتنظيف", GitMerge],
          ["reports", "تقارير وإحصائيات", BarChart3],
          ["deadlines", "تنبيهات الآجال", AlarmClock],
          ["documents", "وثائق رسمية", Stamp],
        ] as [Section, string, typeof GitMerge][]).map(([id, label, Icon]) => (
          <button key={id} onClick={() => setSection(id)}
                  className={`tool-tab flex items-center gap-1 ${section === id ? "active" : ""}`}>
            <Icon size={14} /> {label}
          </button>
        ))}
      </div>

      {section === "merge" && (
        <div className="mt-4 space-y-4">
          <div>
            <h4 className="flex items-center gap-2 font-extrabold"><Files size={17} /> دمج عدة ملفات في جدول واحد</h4>
            <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
              ارفع ملفات XLSX أو CSV؛ تُوحَّد الأعمدة المتشابهة (الاسم/الاسم الكامل، الهاتف/رقم الهاتف…).
            </p>
            <div className="mt-2 flex flex-wrap items-center gap-3">
              <label className="chip cursor-pointer px-4 py-2 text-sm font-bold">
                {busy === "merge" ? "جارٍ الدمج…" : "اختيار الملفات للدمج"}
                <input type="file" multiple accept=".xlsx,.csv" className="hidden"
                       onChange={(e) => {
                         const files = Array.from(e.target.files ?? []);
                         if (!files.length) return;
                         void run("merge", async () => {
                           const result = await mergeFiles(files, includeSource);
                           showResult(result, reportLines(result.report));
                         });
                       }} />
              </label>
              <label className="check-row">
                <input type="checkbox" checked={includeSource}
                       onChange={(e) => setIncludeSource(e.target.checked)} />
                عمود «المصدر» باسم كل ملف
              </label>
            </div>
          </div>

          {plan && sheet && (
            <>
              <div className="border-t pt-4" style={{ borderColor: "var(--line)" }}>
                <h4 className="font-extrabold">مطابقة مع ملف مرجعي (بحث بمفتاح)</h4>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
                  مثال: إضافة حالة كل طلب من ملف آخر بمطابقة رقم الهاتف أو البطاقة الوطنية.
                </p>
                <div className="mt-2 flex flex-wrap items-center gap-3">
                  {colSelect(keyCol, setKeyCol, false, "مفتاح الجدول الحالي")}
                  <label className="chip cursor-pointer px-4 py-2 text-sm font-bold">
                    {lookupPlan ? `المرجع: ${lookupPlan.title}` : "اختيار الملف المرجعي"}
                    <input type="file" accept=".xlsx,.csv" className="hidden"
                           onChange={(e) => {
                             const file = e.target.files?.[0];
                             if (!file) return;
                             void run("lookup", async () => {
                               setLookupPlan(await importWorkbook(file));
                               ok("حُمّل الملف المرجعي؛ اختر عمود مفتاحه ثم طابق.");
                             });
                           }} />
                  </label>
                  {lookupPlan && (
                    <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
                      مفتاح المرجع
                      <select className="field" value={lookupKeyCol}
                              onChange={(e) => setLookupKeyCol(Number(e.target.value))}>
                        {lookupPlan.sheets[0].columns.map((c, i) => (
                          <option key={i} value={i}>{c.header}</option>))}
                      </select>
                    </label>
                  )}
                  <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                          disabled={!lookupPlan || busy === "match"}
                          onClick={() => void run("match", async () => {
                            const result = await matchPlans({
                              plan, sheet_index: sheetIdx, lookup_plan: lookupPlan,
                              lookup_sheet_index: 0, key_column: keyCol,
                              lookup_key_column: lookupKeyCol,
                            });
                            showResult(result, reportLines(result.report));
                          })}>
                    {busy === "match" && <Loader2 size={15} className="animate-spin" />}
                    تنفيذ المطابقة
                  </button>
                </div>
              </div>

              <div className="border-t pt-4" style={{ borderColor: "var(--line)" }}>
                <h4 className="font-extrabold">تقسيم الملف حسب عمود</h4>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
                  مثال: ملف لكل حي أو مصلحة، أو ملف واحد بورقة لكل قيمة.
                </p>
                <div className="mt-2 flex flex-wrap items-center gap-3">
                  {colSelect(splitCol, setSplitCol, false, "التقسيم حسب")}
                  <select className="field" value={splitMode}
                          onChange={(e) => setSplitMode(e.target.value as "sheets" | "zip")}>
                    <option value="sheets">ملف واحد متعدد الأوراق</option>
                    <option value="zip">ملفات منفصلة ZIP</option>
                  </select>
                  <button className="btn-primary px-4 py-2 text-sm"
                          disabled={busy === "split"}
                          onClick={() => void run("split", async () => {
                            await downloadSplit(plan, sheetIdx, splitCol, splitMode);
                            ok("بدأ تنزيل الملف المقسّم.");
                          })}>
                    {busy === "split" ? "جارٍ التقسيم…" : "تقسيم وتنزيل"}
                  </button>
                </div>
              </div>

              <div className="border-t pt-4" style={{ borderColor: "var(--line)" }}>
                <h4 className="flex items-center gap-2 font-extrabold"><Eraser size={17} /> تنظيف البيانات وحذف المكررات</h4>
                <p className="mt-1 text-sm" style={{ color: "var(--muted)" }}>
                  إزالة الفراغات الزائدة، توحيد الهواتف المغربية والتواريخ، حذف الصفوف المكررة،
                  وتنبيه أرقام البطاقة الوطنية المشبوهة الصيغة. ترى التقرير قبل التطبيق.
                </p>
                <button className="btn-primary mt-2 flex items-center gap-2 px-4 py-2 text-sm"
                        disabled={busy === "clean"}
                        onClick={() => void run("clean", async () => {
                          const result = await cleanPlan({ plan, sheet_index: sheetIdx });
                          showResult(result, reportLines(result.report));
                        })}>
                  {busy === "clean" && <Loader2 size={15} className="animate-spin" />}
                  معاينة التنظيف
                </button>
              </div>
            </>
          )}
          {pendingBar}
        </div>
      )}

      {section === "reports" && plan && sheet && (
        <div className="mt-4">
          <div className="flex flex-wrap items-center gap-3">
            {colSelect(groupCol, setGroupCol, false, "التجميع حسب")}
            {colSelect(valueCol, setValueCol, true, "عمود القيم")}
            <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                    disabled={busy === "pivot"}
                    onClick={() => void run("pivot", async () => {
                      setPivot(await pivotReport({
                        plan, sheet_index: sheetIdx, group_column: groupCol,
                        value_column: valueCol < 0 ? null : valueCol,
                      }));
                    })}>
              {busy === "pivot" && <Loader2 size={15} className="animate-spin" />}
              تقرير تجميعي
            </button>
            {colSelect(dateCol, setDateCol, false, "عمود التاريخ")}
            <button className="chip flex items-center gap-2 px-4 py-2 text-sm font-bold"
                    disabled={busy === "monthly"}
                    onClick={() => void run("monthly", async () => {
                      setPivot(await monthlyReport({
                        plan, sheet_index: sheetIdx, date_column: dateCol,
                        value_column: valueCol < 0 ? null : valueCol,
                      }));
                    })}>
              <CalendarRange size={15} /> ملخص شهري
            </button>
          </div>
          {pivot && (
            <div className="mt-4">
              <div className="mb-3 grid grid-cols-2 gap-3 sm:grid-cols-4">
                <div className="card p-3 text-center">
                  <div className="text-2xl font-extrabold">{pivot.total_rows}</div>
                  <div className="text-xs" style={{ color: "var(--muted)" }}>مجموع الصفوف</div>
                </div>
                <div className="card p-3 text-center">
                  <div className="text-2xl font-extrabold">{pivot.groups.length}</div>
                  <div className="text-xs" style={{ color: "var(--muted)" }}>عدد المجموعات</div>
                </div>
                <div className="card p-3 text-center">
                  <div className="truncate text-lg font-extrabold">{pivot.groups[0]?.label ?? "—"}</div>
                  <div className="text-xs" style={{ color: "var(--muted)" }}>الأكبر ({pivot.groups[0]?.percent ?? 0}%)</div>
                </div>
                <div className="card p-3 text-center">
                  <div className="text-2xl font-extrabold">
                    {pivot.groups.reduce((s, g) => s + (g.sum ?? 0), 0).toLocaleString("ar-MA")}
                  </div>
                  <div className="text-xs" style={{ color: "var(--muted)" }}>مجموع القيم</div>
                </div>
              </div>
              <div className="overflow-x-auto rounded-xl border" style={{ borderColor: "var(--line)" }}>
                <table className="w-full border-collapse text-sm">
                  <thead>
                    <tr style={{ background: "#ecfdf5" }}>
                      {pivot.report_sheet.columns.map((c, i) => (
                        <th key={i} className="border-b px-3 py-2 text-center font-extrabold"
                            style={{ borderColor: "var(--line)" }}>{c.header}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {pivot.report_sheet.rows.map((row, r) => (
                      <tr key={r} style={{ background: r % 2 ? "#f2fbf7" : "#fff" }}>
                        {row.map((cell, c) => (
                          <td key={c} className="border-t px-3 py-2 text-center"
                              style={{ borderColor: "var(--line)" }}>
                            {cell === null ? "" : String(cell)}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {typeof pivot.invalid_dates === "number" && pivot.invalid_dates > 0 && (
                <p className="mt-2 text-sm font-semibold" style={{ color: "#b45309" }}>
                  صفوف بتاريخ غير مفهوم لم تدخل الملخص: {pivot.invalid_dates}
                </p>
              )}
              <button className="btn-primary mt-3 px-4 py-2 text-sm"
                      onClick={() => {
                        const sheets = [...plan.sheets.filter(
                          (s) => s.name !== pivot.report_sheet.name),
                          pivot.report_sheet].slice(0, 10);
                        commit({ ...plan, sheets });
                        ok("أُضيف التقرير ورقة جديدة؛ سيظهر في تنزيل XLSX وPDF.");
                      }}>
                إضافة التقرير ورقة في الملف
              </button>
            </div>
          )}
        </div>
      )}

      {section === "deadlines" && plan && sheet && (
        <div className="mt-4">
          <p className="text-sm" style={{ color: "var(--muted)" }}>
            حدّد عمود تاريخ الإيداع وعدد أيام الأجل؛ تُحسب الاستحقاقات وتُلوَّن الصفوف:
            متأخر أحمر، قريب أصفر، منجز أخضر — في المعاينة وفي ملف Excel.
          </p>
          <div className="mt-3 flex flex-wrap items-center gap-3">
            {colSelect(dateCol, setDateCol, false, "تاريخ الإيداع")}
            <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
              أيام الأجل
              <input className="field" type="number" min={0} style={{ width: 80 }}
                     value={deadlineDays}
                     onChange={(e) => setDeadlineDays(Number(e.target.value))} />
            </label>
            <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
              التنبيه قبل (أيام)
              <input className="field" type="number" min={0} style={{ width: 80 }}
                     value={warnDays}
                     onChange={(e) => setWarnDays(Number(e.target.value))} />
            </label>
            {colSelect(statusCol, setStatusCol, true, "عمود الحالة")}
            <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                    disabled={busy === "deadlines"}
                    onClick={() => void run("deadlines", async () => {
                      const result = await deadlineReport({
                        plan, sheet_index: sheetIdx, date_column: dateCol,
                        days: deadlineDays, warn_days: warnDays,
                        status_column: statusCol < 0 ? null : statusCol,
                      });
                      showResult(result, reportLines(result.report));
                      setTodo((result.report.todo as typeof todo) ?? []);
                    })}>
              {busy === "deadlines" && <Loader2 size={15} className="animate-spin" />}
              حساب الآجال
            </button>
          </div>
          {todo.length > 0 && (
            <div className="mt-4 rounded-xl border p-4" style={{ borderColor: "var(--line)" }}>
              <h4 className="font-extrabold">ما يجب إنجازه اليوم (بالأولوية)</h4>
              <ul className="mt-2 space-y-1 text-sm">
                {todo.slice(0, 20).map((item, i) => (
                  <li key={i} className="flex flex-wrap gap-x-3">
                    <span className="font-bold" style={{
                      color: item.state === "متأخر" ? "#dc2626"
                        : item.state === "قريب" ? "#b45309" : "var(--muted)",
                    }}>{item.state}</span>
                    <span>{item.label}</span>
                    <span style={{ color: "var(--muted)" }}>
                      الاستحقاق {item.due ?? "—"}
                      {item.days_remaining !== null &&
                        ` · المتبقي ${item.days_remaining} يوم`}
                    </span>
                  </li>
                ))}
              </ul>
            </div>
          )}
          {pendingBar}
        </div>
      )}

      {section === "documents" && plan && sheet && (
        <div className="mt-4">
          <p className="text-sm" style={{ color: "var(--muted)" }}>
            قوالب مساعدة بترويسة قابلة للتعديل تُملأ من صفوف الجدول مع ترقيم تلقائي.
            راجعها ووقّعها بنفسك قبل أي استعمال رسمي؛ الأداة لا تدّعي صفة قانونية لها.
            في النص المخصص استعمل {"{اسم العمود}"} ليُملأ من الصف.
          </p>
          <div className="mt-3 grid gap-3 sm:grid-cols-2">
            <label className="text-xs font-bold" style={{ color: "var(--muted)" }}>
              نوع الوثيقة
              <select className="field mt-1 w-full" value={docTemplate}
                      onChange={(e) => setDocTemplate(e.target.value as typeof docTemplate)}>
                <option value="certificate">شهادة</option>
                <option value="letter">مراسلة إدارية</option>
                <option value="minutes">محضر اجتماع بسيط</option>
              </select>
            </label>
            <label className="text-xs font-bold" style={{ color: "var(--muted)" }}>
              الموضوع
              <input className="field mt-1 w-full" value={docSubject}
                     onChange={(e) => setDocSubject(e.target.value)} />
            </label>
            {(["kingdom", "region", "annex", "service", "city"] as const).map((key) => (
              <label key={key} className="text-xs font-bold" style={{ color: "var(--muted)" }}>
                {{ kingdom: "السطر الأول", region: "العمالة / المقاطعة",
                   annex: "الملحقة الإدارية", service: "المصلحة",
                   city: "المدينة" }[key]}
                <input className="field mt-1 w-full" value={letterhead[key]}
                       onChange={(e) => setLetterhead({ ...letterhead, [key]: e.target.value })} />
              </label>
            ))}
            <label className="text-xs font-bold" style={{ color: "var(--muted)" }}>
              الموقّع
              <input className="field mt-1 w-full" value={signatory}
                     placeholder="مثال: رئيس الملحقة الإدارية"
                     onChange={(e) => setSignatory(e.target.value)} />
            </label>
          </div>
          <label className="mt-3 block text-xs font-bold" style={{ color: "var(--muted)" }}>
            نص مخصص (اختياري — اتركه فارغًا للنص الافتراضي)
            <textarea className="field mt-1 w-full" rows={3} value={docBody}
                      placeholder="مثال: يشهد الموقّع أسفله بأن {الاسم الكامل} …"
                      onChange={(e) => setDocBody(e.target.value)} />
          </label>
          <div className="mt-3 flex flex-wrap items-center gap-3">
            <label className="check-row">
              <input type="checkbox" checked={allRows}
                     onChange={(e) => setAllRows(e.target.checked)} />
              كل الصفوف (وثيقة لكل صف)
            </label>
            {!allRows && (
              <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
                رقم الصف
                <input className="field" type="number" min={1} style={{ width: 80 }}
                       value={selectedRow + 1}
                       onChange={(e) => setSelectedRow(Math.max(0, Number(e.target.value) - 1))} />
              </label>
            )}
            <label className="flex items-center gap-1 text-xs font-bold" style={{ color: "var(--muted)" }}>
              بداية الترقيم
              <input className="field" type="number" min={0} style={{ width: 90 }}
                     value={startNumber}
                     onChange={(e) => setStartNumber(Number(e.target.value))} />
            </label>
            <button className="chip flex items-center gap-2 px-4 py-2 text-sm font-bold"
                    disabled={busy === "doc-preview"}
                    onClick={() => void run("doc-preview", async () => {
                      setDocPreview(await previewDocuments(docBody_()));
                    })}>
              <FileText size={15} /> معاينة
            </button>
            <button className="btn-primary flex items-center gap-2 px-4 py-2 text-sm"
                    disabled={busy === "doc-pdf"}
                    onClick={() => void run("doc-pdf", async () => {
                      await downloadDocuments(docBody_());
                      ok("بدأ تنزيل ملف الوثائق PDF.");
                    })}>
              {busy === "doc-pdf" && <Loader2 size={15} className="animate-spin" />}
              تنزيل PDF
            </button>
          </div>
          {docPreview.length > 0 && (
            <div className="mt-4 space-y-3">
              {docPreview.slice(0, 3).map((doc) => (
                <article key={doc.number} className="rounded-xl border bg-white p-5 text-sm leading-loose"
                         style={{ borderColor: "var(--line)" }}>
                  <p className="text-center font-extrabold">
                    {[letterhead.kingdom, letterhead.region, letterhead.annex]
                      .filter(Boolean).join(" — ")}
                  </p>
                  <p className="mt-2">رقم: {doc.number} · التاريخ: {doc.date}</p>
                  <h4 className="mt-2 text-center text-lg font-extrabold">{doc.title}</h4>
                  {doc.subject && <p className="font-bold">الموضوع: {doc.subject}</p>}
                  <p className="mt-2 whitespace-pre-line">{doc.body}</p>
                </article>
              ))}
              {docPreview.length > 3 && (
                <p className="text-sm" style={{ color: "var(--muted)" }}>
                  … و{docPreview.length - 3} وثيقة أخرى في ملف PDF.
                </p>
              )}
            </div>
          )}
        </div>
      )}

      {section !== "merge" && (!plan || !sheet) && (
        <p className="mt-4 text-sm" style={{ color: "var(--muted)" }}>
          أنشئ جدولًا أو استورد ملفًا أولًا لاستعمال هذه الأداة.
        </p>
      )}
    </div>
  );
}
