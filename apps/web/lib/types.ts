export type Lang = "ar" | "fr" | "en" | "de";
export type CellValue = string | number | boolean | null;

export interface ColumnSpec {
  header: string;
  width: number;
  kind: "text" | "number" | "currency" | "percent" | "date";
  options?: string[] | null;
}

export interface SheetSpec {
  name: string;
  columns: ColumnSpec[];
  rows: CellValue[][];
  rtl: boolean;
  totals_columns: number[];
  computed_columns: Record<string, string>;
  totals_label: string;
  header_color?: string | null;
  bold_columns?: number[];
  row_fills?: (string | null)[];
  protected?: boolean;
}

export interface PrintSettings {
  paper_size: "A4" | "A3" | "Letter";
  orientation: "portrait" | "landscape";
  fit_to_width: boolean;
  fit_to_height: boolean;
  margin: "narrow" | "normal" | "wide";
  repeat_headers: boolean;
  page_numbers: boolean;
  header_date: boolean;
  header_title: boolean;
  print_area?: string;
  institution_footer?: string;
}

export interface ChartSpec {
  sheet_index: number;
  type: "bar" | "line" | "pie" | "area";
  category_column: number;
  value_column: number;
  title: string;
}

export interface WorkbookPlan {
  operation: "create_workbook";
  title: string;
  language: Lang;
  sheets: SheetSpec[];
  print_settings?: PrintSettings;
  chart?: ChartSpec | null;
}

export interface PlanResponse {
  plan: WorkbookPlan;
  explanation: string;
  planner: string;
  matched_template: string | null;
}

export interface TemplateItem {
  id: string;
  category: string;
  name_ar: string;
  description_ar: string;
  keywords?: string;
  plan: WorkbookPlan;
}

export interface Health {
  status: string;
  planner: string;
  vision: boolean;
  version: string;
}

export interface FormulaResponse {
  formula: string;
  explanation: string;
  example: string;
  safe: boolean;
  planner: string;
}

export interface AnalysisSheet {
  name: string;
  data_rows: number;
  columns_count: number;
  missing_cells: number;
  duplicate_rows: number;
  formula_errors: number;
  columns: { header: string; types: Record<string, number> }[];
}

export interface AnalysisResult {
  sheets: AnalysisSheet[];
  sheets_count: number;
}

export const DEFAULT_PRINT: PrintSettings = {
  paper_size: "A4",
  orientation: "portrait",
  fit_to_width: true,
  fit_to_height: false,
  margin: "normal",
  repeat_headers: true,
  page_numbers: true,
  header_date: true,
  header_title: true,
  print_area: "",
  institution_footer: "",
};

export interface DataToolResult {
  plan: WorkbookPlan;
  report: Record<string, unknown>;
}

export interface PivotGroup {
  label: string; count: number; percent: number;
  sum: number | null; average: number | null;
}

export interface PivotResult {
  groups: PivotGroup[];
  total_rows: number;
  invalid_dates?: number;
  report_sheet: SheetSpec;
}

export interface Letterhead {
  kingdom: string; region: string; annex: string; service: string;
  city: string;
}

export interface DocumentPreviewItem {
  number: string; title: string; subject: string; body: string;
  row_index: number; date: string;
}
