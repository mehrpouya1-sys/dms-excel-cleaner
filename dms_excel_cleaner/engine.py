# -*- coding: utf-8 -*-
"""Pure Excel cleaning engine. Date-window agnostic."""
import re
from pathlib import Path
import openpyxl
from openpyxl import load_workbook

APP_NAME = "DMS Excel Cleaner"
# Output profiles derived from the supplied Before/After workbooks.
REPAIR_DROP = ["Id", "واحد درخواست كننده", "تاريخ گزارش", "شماره دستور", "كاركرد قالب", "مدت برگشت", "مدت توقف"]
STROKE_KEEP = ["نام اپراتور", "قالب", "مقدار توليدي"]
OEE_KEEP = ["شماره سند", "نام مركز هزينه", "تاريخ", "مقدار توليدي", "تعداد توليد سالم",
            "ساعت شروع", "ساعت پايان", "مدت توليد_دقيقه", "علت توقف", "ساعت شروع توقف",
            "ساعت پايان توقف", "مدت توقف", "مدت متفرقه توقفات", "مدت زمان خالص توقف",
            "مدت متفرقه توليد", "مدت زمان خالص توليد", "توضيحات توقفات"]
OEE_COST_CENTER = "پرسكاري سبك"
OEE_CAUSES = {"خرابي قالب يا فيكسچر", "در انتظار حضور پرسنل نت قالب"}


def norm(s):
    if s is None: return ""
    s = str(s).strip().replace("ي", "ی").replace("ك", "ک")
    s = re.sub(r"\s+", " ", s)
    return s


def find_header_row(ws):
    # Most source files have headers in row 1; scan first 10 rows to tolerate report title rows.
    candidates = []
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = [c.value if c.value is None else str(c.value).strip() for c in ws[r]]
        nonempty = sum(bool(norm(v)) for v in vals)
        if nonempty >= 3: candidates.append((nonempty, r, vals))
    if not candidates: raise ValueError("ردیف عنوان ستون‌ها پیدا نشد")
    _, row, vals = max(candidates, key=lambda x: x[0])
    # trim trailing empty headers
    while vals and not vals[-1]: vals.pop()
    return row, vals


def detect_type(headers):
    h = set(headers)
    if {"شماره درخواست", "كد قالب", "شرح خرابي"}.issubset(h) or {"شماره درخواست", "کد قالب", "شرح خرابی"}.issubset(h): return "repair"
    if {"كد ايستگاه", "كد اپراتور", "قالب", "مقدار توليدي"}.issubset(h) or {"کد ایستگاه", "کد اپراتور", "قالب", "مقدار تولیدی"}.issubset(h): return "stroke"
    if {"شماره سند", "نام مركز هزينه", "علت توقف", "مقدار توليدي"}.issubset(h) or {"شماره سند", "نام مرکز هزینه", "علت توقف", "مقدار تولیدی"}.issubset(h): return "oee"
    raise ValueError("نوع فایل از روی نام ستون‌ها تشخیص داده نشد. فایل باید گزارش خرابی، ضرب یا OEE باشد.")


def pick_columns(headers, wanted, mode="keep"):
    # Match normalized headers while preserving the original source spelling/order.
    wanted_n = {norm(x) for x in wanted}
    if mode == "keep": return [i for i,h in enumerate(headers) if norm(h) in wanted_n]
    return [i for i,h in enumerate(headers) if norm(h) not in wanted_n]


def clean_workbook(src: Path, dest: Path, selected_profile="نمونه After"):
    wb = load_workbook(src, data_only=False)
    ws = wb[wb.sheetnames[0]]
    header_row, headers = find_header_row(ws)
    kind = detect_type(headers)
    # Date columns are intentionally never read for filtering. Every source row is considered.
    all_rows = list(ws.iter_rows(min_row=header_row + 1, values_only=True))
    all_rows = [r for r in all_rows if any(v is not None and str(v).strip() != "" for v in r)]
    if kind == "repair":
        keep_idx = pick_columns(headers, REPAIR_DROP, "drop")
        rows = [[r[i] if i < len(r) else None for i in keep_idx] for r in all_rows]
        out_headers = [headers[i] for i in keep_idx]
    elif kind == "stroke":
        keep_idx = pick_columns(headers, STROKE_KEEP, "keep")
        if len(keep_idx) != 3: raise ValueError("ستون‌های لازم برای گزارش ضرب کامل نیستند.")
        rows = [[r[i] if i < len(r) else None for i in keep_idx] for r in all_rows]
        out_headers = [headers[i] for i in keep_idx]
    else:
        idx = {norm(h): i for i,h in enumerate(headers)}
        required = ["نام مركز هزينه", "علت توقف"]
        if any(norm(x) not in idx for x in required): raise ValueError("ستون مرکز هزینه یا علت توقف موجود نیست.")
        # Reproduce the supplied After rule: cost center AND one of the two mold-related stop causes.
        rows = []
        for r in all_rows:
            cost = norm(r[idx[norm("نام مركز هزينه")]]) if idx[norm("نام مركز هزينه")] < len(r) else ""
            cause = norm(r[idx[norm("علت توقف")]]) if idx[norm("علت توقف")] < len(r) else ""
            if cost == norm(OEE_COST_CENTER) and cause in {norm(x) for x in OEE_CAUSES}:
                rows.append(r)
        keep_idx = pick_columns(headers, OEE_KEEP, "keep")
        missing = [x for x in OEE_KEEP if norm(x) not in {norm(headers[i]) for i in keep_idx}]
        if missing: raise ValueError("ستون‌های خروجی OEE ناقص است: " + "، ".join(missing))
        rows = [[r[i] if i < len(r) else None for i in keep_idx] for r in rows]
        out_headers = [headers[i] for i in keep_idx]
    out = openpyxl.Workbook()
    out_ws = out.active
    out_ws.title = {"repair":"خرابی", "stroke":"ضرب", "oee":"OEE"}[kind]
    out_ws.append(out_headers)
    for r in rows: out_ws.append(r)
    out_ws.freeze_panes = "A2"
    out_ws.auto_filter.ref = out_ws.dimensions
    for col in out_ws.columns:
        letter = col[0].column_letter
        maxlen = max((len(str(c.value)) if c.value is not None else 0 for c in col[:1000]), default=10)
        out_ws.column_dimensions[letter].width = min(max(maxlen + 2, 12), 42)
    dest.parent.mkdir(parents=True, exist_ok=True)
    out.save(dest)
    return {"kind":kind,"input_rows":len(all_rows),"output_rows":len(rows),"input_columns":len(headers),"output_columns":len(out_headers),"removed_rows":len(all_rows)-len(rows),"removed_columns":len(headers)-len(out_headers),"headers":out_headers}

