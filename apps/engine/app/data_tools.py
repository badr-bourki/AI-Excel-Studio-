"""Data tools v0.3: merge, match (lookup), clean, dedupe, pivot reports,
monthly summaries and deadline tracking.

Everything here is pure and local: functions take validated WorkbookPlans
and return a new plan plus an honest report of what changed. Nothing is
applied silently in the UI; the user previews the report/plan first and
the previous plan stays on the undo stack.
"""
import re
import unicodedata
from collections import Counter, OrderedDict
from datetime import date, timedelta

from .schemas import ColumnSpec, SheetSpec, WorkbookPlan

# ---------------------------------------------------------------- helpers

_SYNONYMS = {
    "الاسم": "name", "الاسم الكامل": "name", "الاسم والنسب": "name",
    "name": "name", "full name": "name", "nom": "name",
    "nom complet": "name", "name und vorname": "name",
    "الهاتف": "phone", "رقم الهاتف": "phone", "phone": "phone",
    "téléphone": "phone", "telephone": "phone", "telefon": "phone",
    "رقم البطاقة الوطنية": "cin", "البطاقة الوطنية": "cin", "cin": "cin",
    "رقم ب ت و": "cin", "carte nationale": "cin",
    "التاريخ": "date", "date": "date", "datum": "date",
    "المبلغ": "amount", "montant": "amount", "amount": "amount",
    "الحي": "district", "quartier": "district", "district": "district",
    "الحالة": "status", "statut": "status", "status": "status",
    "المصلحة": "service", "service": "service", "department": "service",
    "العنوان": "address", "adresse": "address", "address": "address",
    "البريد الإلكتروني": "email", "email": "email", "e-mail": "email",
    "ملاحظات": "notes", "notes": "notes", "remarques": "notes",
}


def canonical_header(header: str) -> str:
    text = unicodedata.normalize("NFKC", str(header or "")).strip().lower()
    text = re.sub(r"\s+", " ", text)
    return _SYNONYMS.get(text, text)


def _is_empty(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _key(value) -> str:
    """Lookup key: digits/letters only, upper-cased (CIN, phone, codes)."""
    if _is_empty(value):
        return ""
    return re.sub(r"[^0-9A-Za-z\u0600-\u06FF]", "", str(value)).upper()


def parse_date(value) -> date | None:
    if isinstance(value, date):
        return value
    if _is_empty(value) or isinstance(value, bool):
        return None
    text = str(value).strip()
    patterns = [
        (r"^(\d{4})-(\d{1,2})-(\d{1,2})", (0, 1, 2)),          # ISO
        (r"^(\d{4})/(\d{1,2})/(\d{1,2})", (0, 1, 2)),
        (r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})", (2, 1, 0)),  # d/m/Y
        (r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2})$", (2, 1, 0)),
    ]
    for pattern, (yi, mi, di) in patterns:
        match = re.match(pattern, text)
        if match:
            parts = [int(g) for g in match.groups()]
            year = parts[yi] + (2000 if parts[yi] < 100 else 0)
            try:
                return date(year, parts[mi], parts[di])
            except ValueError:
                return None
    return None


def normalize_phone_ma(value) -> tuple[str, bool]:
    """Moroccan phone -> 0XXXXXXXXX. Returns (value, looks_valid)."""
    if _is_empty(value):
        return "", True
    digits = re.sub(r"\D", "", str(value))
    if digits.startswith("00212"):
        digits = "0" + digits[5:]
    elif digits.startswith("212") and len(digits) == 12:
        digits = "0" + digits[3:]
    elif len(digits) == 9 and digits[0] in "567":
        digits = "0" + digits
    valid = bool(re.fullmatch(r"0[5-7]\d{8}", digits))
    return (digits if digits else str(value).strip()), valid


_CIN_RE = re.compile(r"^[A-Z]{1,2}\d{5,7}$")


def cin_looks_valid(value) -> bool:
    if _is_empty(value):
        return True
    return bool(_CIN_RE.match(_key(value)))


def _number(value) -> float | None:
    if isinstance(value, bool) or _is_empty(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("\u202f", "").replace(" ", "")
    text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _clone_plan(plan: WorkbookPlan) -> WorkbookPlan:
    return WorkbookPlan.model_validate(plan.model_dump())


# ------------------------------------------------------------------- merge

def merge_plans(items: list[tuple[str, WorkbookPlan]],
                include_source: bool = True,
                title: str = "جدول مدمج") -> tuple[WorkbookPlan, dict]:
    """Merge the first sheet of each plan, aligning similar columns."""
    columns: "OrderedDict[str, ColumnSpec]" = OrderedDict()
    per_item_maps: list[dict[int, str]] = []
    for _name, plan in items:
        sheet = plan.sheets[0]
        mapping: dict[int, str] = {}
        for idx, col in enumerate(sheet.columns):
            canon = canonical_header(col.header)
            mapping[idx] = canon
            if canon not in columns:
                columns[canon] = col.model_copy()
            elif columns[canon].kind == "text" and col.kind != "text":
                columns[canon].kind = col.kind
        per_item_maps.append(mapping)

    canon_list = list(columns.keys())
    out_columns = [columns[c] for c in canon_list]
    if include_source:
        out_columns.append(ColumnSpec(header="المصدر", width=22))
    rows: list[list] = []
    per_file = []
    for (name, plan), mapping in zip(items, per_item_maps):
        sheet = plan.sheets[0]
        count = 0
        for row in sheet.rows:
            if all(_is_empty(v) for v in row):
                continue
            out: list = [None] * len(canon_list)
            for idx, canon in mapping.items():
                if idx < len(row) and not _is_empty(row[idx]):
                    out[canon_list.index(canon)] = row[idx]
            if include_source:
                out.append(name)
            rows.append(out)
            count += 1
        per_file.append({"file": name, "rows": count})
    sheet = SheetSpec(name="البيانات المدمجة"[:31], columns=out_columns,
                      rows=rows[:5000], rtl=True)
    merged = WorkbookPlan(title=title, language="ar", sheets=[sheet])
    report = {"files": per_file, "total_rows": len(rows),
              "columns": [c.header for c in out_columns],
              "truncated": len(rows) > 5000}
    return merged, report


# ------------------------------------------------------------------- match

def match_plans(plan: WorkbookPlan, sheet_index: int,
                lookup: WorkbookPlan, lookup_sheet_index: int,
                key_column: int, lookup_key_column: int,
                add_columns: list[int] | None = None,
                ) -> tuple[WorkbookPlan, dict]:
    """VLOOKUP-style: add columns from lookup where keys match."""
    out = _clone_plan(plan)
    sheet = out.sheets[sheet_index]
    other = lookup.sheets[lookup_sheet_index]
    if add_columns is None:
        add_columns = [i for i in range(len(other.columns))
                       if i != lookup_key_column]
    index: dict[str, list] = {}
    duplicate_keys = 0
    for row in other.rows:
        key = _key(row[lookup_key_column]) \
            if lookup_key_column < len(row) else ""
        if not key:
            continue
        if key in index:
            duplicate_keys += 1
            continue  # first match wins, and we say so in the report
        index[key] = row
    existing = {canonical_header(c.header) for c in sheet.columns}
    added: list[tuple[int, int]] = []  # (lookup col, new col position)
    for col_idx in add_columns:
        col = other.columns[col_idx].model_copy()
        if canonical_header(col.header) in existing:
            col.header = (col.header + " (مطابق)")[:120]
        existing.add(canonical_header(col.header))
        sheet.columns.append(col)
        added.append((col_idx, len(sheet.columns) - 1))
    matched = 0
    unmatched_keys: list[str] = []
    for row in sheet.rows:
        while len(row) < len(sheet.columns):
            row.append(None)
        key = _key(row[key_column]) if key_column < len(row) else ""
        hit = index.get(key) if key else None
        if hit is not None:
            matched += 1
            for src, dst in added:
                row[dst] = hit[src] if src < len(hit) else None
        elif key:
            unmatched_keys.append(str(row[key_column]))
    report = {
        "matched_rows": matched,
        "unmatched_rows": len(sheet.rows) - matched,
        "unmatched_keys": unmatched_keys[:50],
        "duplicate_lookup_keys": duplicate_keys,
        "added_columns": [sheet.columns[dst].header for _s, dst in added],
    }
    return out, report


# ------------------------------------------------------------- clean/dedupe

def clean_plan(plan: WorkbookPlan, sheet_index: int, *,
               trim: bool = True, phones: bool = True, dates: bool = True,
               dedupe: bool = True) -> tuple[WorkbookPlan, dict]:
    out = _clone_plan(plan)
    sheet = out.sheets[sheet_index]
    report = {"trimmed_cells": 0, "phones_fixed": 0, "invalid_phones": [],
              "dates_fixed": 0, "invalid_dates": [],
              "suspicious_cin": [], "duplicates_removed": 0,
              "removed_rows": []}
    phone_cols = {i for i, c in enumerate(sheet.columns)
                  if canonical_header(c.header) == "phone"}
    cin_cols = {i for i, c in enumerate(sheet.columns)
                if canonical_header(c.header) == "cin"}
    date_cols = {i for i, c in enumerate(sheet.columns)
                 if c.kind == "date" or "تاريخ" in c.header
                 or canonical_header(c.header) == "date"}

    for r_idx, row in enumerate(sheet.rows):
        for c_idx in range(min(len(row), len(sheet.columns))):
            value = row[c_idx]
            if trim and isinstance(value, str):
                cleaned = re.sub(r"\s+", " ", value).strip()
                if cleaned != value:
                    report["trimmed_cells"] += 1
                    row[c_idx] = value = cleaned
            if _is_empty(value):
                continue
            if phones and c_idx in phone_cols:
                normalized, valid = normalize_phone_ma(value)
                if normalized != str(value):
                    report["phones_fixed"] += 1
                    row[c_idx] = normalized
                if not valid:
                    report["invalid_phones"].append(
                        {"row": r_idx + 1, "value": str(value)})
            if dates and c_idx in date_cols:
                parsed = parse_date(value)
                if parsed is None:
                    report["invalid_dates"].append(
                        {"row": r_idx + 1, "value": str(value)})
                elif parsed.isoformat() != str(value).strip():
                    report["dates_fixed"] += 1
                    row[c_idx] = parsed.isoformat()
            if c_idx in cin_cols and not cin_looks_valid(value):
                report["suspicious_cin"].append(
                    {"row": r_idx + 1, "value": str(value)})

    if dedupe:
        seen: set[tuple] = set()
        kept = []
        for row in sheet.rows:
            marker = tuple(
                _key(v) if isinstance(v, str) else v for v in row)
            if marker in seen and any(not _is_empty(v) for v in row):
                report["duplicates_removed"] += 1
                if len(report["removed_rows"]) < 50:
                    report["removed_rows"].append(
                        ["" if v is None else str(v) for v in row])
                continue
            seen.add(marker)
            kept.append(row)
        sheet.rows = kept
    report["rows_after"] = len(sheet.rows)
    report["cin_note"] = ("تنبيه صيغة فقط: لا يعني أن الرقم غير صحيح "
                          "رسميًا، تحقق منه يدويًا.")
    return out, report


# ------------------------------------------------------------------ pivot

def _group_rows(sheet: SheetSpec, group_column: int,
                value_column: int | None):
    groups: "OrderedDict[str, dict]" = OrderedDict()
    for row in sheet.rows:
        if all(_is_empty(v) for v in row):
            continue
        label = row[group_column] if group_column < len(row) else None
        label = "(فارغ)" if _is_empty(label) else str(label).strip()
        entry = groups.setdefault(
            label, {"label": label, "count": 0, "sum": 0.0, "n_values": 0})
        entry["count"] += 1
        if value_column is not None and value_column < len(row):
            num = _number(row[value_column])
            if num is not None:
                entry["sum"] += num
                entry["n_values"] += 1
    total = sum(g["count"] for g in groups.values()) or 1
    result = []
    for entry in sorted(groups.values(), key=lambda g: -g["count"]):
        result.append({
            "label": entry["label"], "count": entry["count"],
            "percent": round(entry["count"] * 100 / total, 1),
            "sum": round(entry["sum"], 2) if value_column is not None else None,
            "average": round(entry["sum"] / entry["n_values"], 2)
            if entry["n_values"] else None,
        })
    return result


def _report_sheet(name: str, group_header: str, value_header: str | None,
                  groups: list[dict]) -> SheetSpec:
    columns = [ColumnSpec(header=group_header, width=28),
               ColumnSpec(header="العدد", width=12, kind="number"),
               ColumnSpec(header="النسبة %", width=12, kind="number")]
    if value_header:
        columns += [ColumnSpec(header=f"مجموع {value_header}", width=18,
                               kind="number"),
                    ColumnSpec(header=f"متوسط {value_header}", width=18,
                               kind="number")]
    rows = []
    for g in groups:
        row = [g["label"], g["count"], g["percent"]]
        if value_header:
            row += [g["sum"], g["average"]]
        rows.append(row)
    totals = [1] + ([3] if value_header else [])
    return SheetSpec(name=name[:31], columns=columns, rows=rows, rtl=True,
                     totals_columns=totals)


def pivot_report(plan: WorkbookPlan, sheet_index: int, group_column: int,
                 value_column: int | None = None) -> dict:
    sheet = plan.sheets[sheet_index]
    groups = _group_rows(sheet, group_column, value_column)
    value_header = sheet.columns[value_column].header \
        if value_column is not None else None
    report_sheet = _report_sheet(
        f"تقرير {sheet.columns[group_column].header}",
        sheet.columns[group_column].header, value_header, groups)
    return {"groups": groups,
            "total_rows": sum(g["count"] for g in groups),
            "report_sheet": report_sheet.model_dump()}


def monthly_report(plan: WorkbookPlan, sheet_index: int, date_column: int,
                   value_column: int | None = None) -> dict:
    sheet = plan.sheets[sheet_index]
    months: Counter = Counter()
    sums: Counter = Counter()
    counts: Counter = Counter()
    invalid = 0
    for row in sheet.rows:
        if all(_is_empty(v) for v in row):
            continue
        parsed = parse_date(row[date_column]) \
            if date_column < len(row) else None
        if parsed is None:
            invalid += 1
            continue
        key = f"{parsed.year:04d}-{parsed.month:02d}"
        months[key] += 1
        if value_column is not None and value_column < len(row):
            num = _number(row[value_column])
            if num is not None:
                sums[key] += num
                counts[key] += 1
    groups = [{"label": key, "count": months[key],
               "percent": round(months[key] * 100
                                / max(sum(months.values()), 1), 1),
               "sum": round(sums[key], 2) if value_column is not None else None,
               "average": round(sums[key] / counts[key], 2)
               if counts[key] else None}
              for key in sorted(months)]
    value_header = sheet.columns[value_column].header \
        if value_column is not None else None
    report_sheet = _report_sheet("ملخص شهري", "الشهر", value_header, groups)
    return {"groups": groups, "invalid_dates": invalid,
            "total_rows": sum(months.values()),
            "report_sheet": report_sheet.model_dump()}


# --------------------------------------------------------------- deadlines

_DONE_WORDS = ("منجز", "تم", "مكتمل", "موافق", "مرفوض", "أنجز", "انجز",
               "done", "terminé", "termine", "erledigt", "clos", "مغلق")
FILL_OVERDUE = "FEE2E2"
FILL_SOON = "FEF3C7"
FILL_DONE = "D1FAE5"


def deadline_report(plan: WorkbookPlan, sheet_index: int, date_column: int,
                    days: int, status_column: int | None = None,
                    warn_days: int = 3,
                    today: date | None = None) -> tuple[WorkbookPlan, dict]:
    """Add due-date / days-left / deadline-status columns + row colours."""
    today = today or date.today()
    out = _clone_plan(plan)
    sheet = out.sheets[sheet_index]
    new_headers = ["تاريخ الاستحقاق", "الأيام المتبقية", "حالة الأجل"]
    existing = {canonical_header(c.header): i
                for i, c in enumerate(sheet.columns)}
    positions = []
    for header in new_headers:
        canon = canonical_header(header)
        if canon in existing:
            positions.append(existing[canon])
        else:
            sheet.columns.append(ColumnSpec(
                header=header, width=16,
                kind="date" if header == "تاريخ الاستحقاق" else
                "number" if header == "الأيام المتبقية" else "text"))
            positions.append(len(sheet.columns) - 1)
    due_pos, left_pos, state_pos = positions
    items = []
    fills: list[str | None] = []
    counts = Counter()
    for r_idx, row in enumerate(sheet.rows):
        while len(row) < len(sheet.columns):
            row.append(None)
        start = parse_date(row[date_column]) \
            if date_column < len(row) else None
        status_text = str(row[status_column]).strip().lower() \
            if status_column is not None and status_column < len(row) \
            and not _is_empty(row[status_column]) else ""
        done = any(word in status_text for word in _DONE_WORDS)
        if start is None:
            state, due, remaining, fill = "بدون تاريخ", None, None, None
        else:
            due = start + timedelta(days=days)
            remaining = (due - today).days
            if done:
                state, fill = "منجز", FILL_DONE
            elif remaining < 0:
                state, fill = "متأخر", FILL_OVERDUE
            elif remaining <= warn_days:
                state, fill = "قريب", FILL_SOON
            else:
                state, fill = "في الأجل", None
        counts[state] += 1
        row[due_pos] = due.isoformat() if due else None
        row[left_pos] = remaining
        row[state_pos] = state
        fills.append(fill)
        label = next((str(v) for v in row[:max(date_column, 1)]
                      if not _is_empty(v)), f"صف {r_idx + 1}")
        items.append({"row": r_idx, "label": label, "state": state,
                      "due": due.isoformat() if due else None,
                      "days_remaining": remaining})
    sheet.row_fills = fills
    todo = sorted(
        [i for i in items if i["state"] in ("متأخر", "قريب", "في الأجل")],
        key=lambda i: (i["days_remaining"] is None,
                       i["days_remaining"] if i["days_remaining"]
                       is not None else 0))
    report = {"counts": dict(counts), "items": items, "todo": todo,
              "today": today.isoformat(), "days": days}
    return out, report


# ------------------------------------------------------------------- split

def split_plan(plan: WorkbookPlan, sheet_index: int,
               column: int) -> dict[str, WorkbookPlan]:
    """Split one sheet into one workbook per distinct column value."""
    sheet = plan.sheets[sheet_index]
    groups: "OrderedDict[str, list]" = OrderedDict()
    for row in sheet.rows:
        if all(_is_empty(v) for v in row):
            continue
        value = row[column] if column < len(row) else None
        label = "(فارغ)" if _is_empty(value) else str(value).strip()
        groups.setdefault(label, []).append(list(row))
    result: dict[str, WorkbookPlan] = {}
    for label, rows in groups.items():
        new_sheet = sheet.model_copy(deep=True)
        new_sheet.name = re.sub(r"[\[\]:*?/\\]", "-", label).strip()[:31] \
            or "ورقة"
        new_sheet.rows = rows
        new_sheet.row_fills = []
        result[label] = WorkbookPlan(
            title=f"{plan.title} — {label}"[:160],
            language=plan.language, sheets=[new_sheet],
            print_settings=plan.print_settings)
    return result


def split_as_sheets(plan: WorkbookPlan, sheet_index: int,
                    column: int) -> WorkbookPlan:
    """One workbook, one sheet per distinct column value (max 10)."""
    parts = split_plan(plan, sheet_index, column)
    sheets = []
    seen: set[str] = set()
    for part in list(parts.values())[:10]:
        sheet = part.sheets[0]
        base, suffix = sheet.name, 2
        while sheet.name in seen:
            sheet.name = f"{base[:28]} {suffix}"
            suffix += 1
        seen.add(sheet.name)
        sheets.append(sheet)
    if not sheets:
        sheets = [plan.sheets[sheet_index]]
    return WorkbookPlan(title=plan.title, language=plan.language,
                        sheets=sheets, print_settings=plan.print_settings)
