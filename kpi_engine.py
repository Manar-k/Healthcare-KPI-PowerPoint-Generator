"""
kpi_engine.py
Core logic for updating the KPI PowerPoint from the Excel workbook.
Reads BOTH sheets:
  - "KPI Template"  (sheet 1): the original % data -> 00%-... / TARGET-... placeholders
  - "KPI Analysis"  (sheet 2): unit-aware values + QoQ/YoY -> AN-... / QOQ-... / YOY-...
                                plus 3 breakdown blocks -> RATIO-... / EMP_SAT-... / PSAT-...
"""

import io
import re
import datetime
import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData

# --- Fixed structural assumptions: Sheet 1 "KPI Template" ---
KPI_COLUMN = "C"
HEADER_ROW = 1
DATA_START_ROW = 2
TARGET_COLUMN = 4

# --- Fixed structural assumptions: Sheet 2 "KPI Analysis" ---
ANALYSIS_KPI_COLUMN_IDX = 3     # column C
ANALYSIS_UNIT_COLUMN_IDX = 4    # column D
ANALYSIS_QOQ_COLUMN_IDX = 8     # column H
ANALYSIS_YOY_COLUMN_IDX = 9     # column I
ANALYSIS_DATA_START_ROW = 2

HOSPITAL_NAME_PLACEHOLDER = "{{HOSPITAL_NAME}}"


# ---------------------------------------------------------------------------
# Period / date handling (shared by both sheets — both now use real datetime headers)
# ---------------------------------------------------------------------------

def compute_period_map_from_date(report_date):
    """Given a single date (the 'current' reporting date), computes the
    3 periods this project always compares:
      - "Q1-26" role = the current month/year (the month report_date falls in)
      - "Q2-26" role = the previous month
      - "Q2-25" role = the same month, one year earlier
    These 3 label strings are kept as-is purely because they're already the
    literal placeholder codes baked into fieldMap.py / the PPTX template —
    they no longer mean "always June 2026" etc.; they're just role IDs now.

    Unlike build_period_map() below, this does NOT depend on column order
    in any sheet — callers use find_col_for_month_year() to locate the
    right column by actual date, wherever it happens to sit.
    """
    current_month, current_year = report_date.month, report_date.year

    if current_month == 1:
        prev_month, prev_year = 12, current_year - 1
    else:
        prev_month, prev_year = current_month - 1, current_year

    last_year_month, last_year_year = current_month, current_year - 1

    return {
        "Q1-26": (prev_month, prev_year),      # previous month (QoQ)
        "Q2-26": (current_month, current_year),    # current period          
        "Q2-25": (last_year_month, last_year_year),    # same month, last year (YoY)
    }


def build_period_map(sheet, period_labels_in_order, header_row=HEADER_ROW):
    """Reads the header row, finds all date columns in order,
    and maps them to period_labels_in_order positionally."""
    date_columns = []
    for cell in sheet[header_row]:
        if isinstance(cell.value, datetime.datetime):
            date_columns.append((cell.column, cell.value))

    if len(date_columns) != len(period_labels_in_order):
        raise ValueError(
            f"Found {len(date_columns)} date columns in '{sheet.title}' but "
            f"{len(period_labels_in_order)} period labels configured — these must match."
        )

    period_map = {}
    for label, (col, date_val) in zip(period_labels_in_order, date_columns):
        period_map[label] = (date_val.month, date_val.year)
    return period_map


def find_col_for_month_year(sheet, month, year, header_row=HEADER_ROW):
    for cell in sheet[header_row]:
        if isinstance(cell.value, datetime.datetime):
            if cell.value.month == month and cell.value.year == year:
                return cell.column
    return None


def normalize_period_label(label):
    # Try 4-digit year FIRST (order matters for alternation), and use a
    # negative lookahead so "2026" in "Q2-2026 Revenue (SAR '000)" isn't
    # truncated into a bogus 2-digit match like "20".
    m = re.match(r"Q(\d)-?(\d{4}|\d{2})(?!\d)", str(label).strip())
    if not m:
        return None
    q, yy = m.groups()
    if len(yy) == 4:
        yy = yy[-2:]
    return f"Q{q}-{yy}"


def resolve_period_label(text, period_map):
    text = str(text).strip()
    short = normalize_period_label(text)
    if short is not None and short in period_map:
        return short
    for fmt in ("%B-%Y", "%B %Y", "%b-%Y", "%b %Y"):
        try:
            dt = datetime.datetime.strptime(text, fmt)
            for label, (month, year) in period_map.items():
                if dt.month == month and dt.year == year:
                    return label
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------------------
# Sheet 1 ("KPI Template") lookups
# ---------------------------------------------------------------------------

def find_column_and_value(sheet, period_map, kpi_name, period_name):
    if period_name not in period_map:
        raise ValueError(f"Unknown period label '{period_name}'")
    target_month, target_year = period_map[period_name]

    target_col = None
    header_cell_val = None
    for cell in sheet[HEADER_ROW]:
        cell_val = cell.value
        if isinstance(cell_val, datetime.datetime):
            if cell_val.month == target_month and cell_val.year == target_year:
                target_col = cell.column
                header_cell_val = cell_val
                break
    if target_col is None:
        raise ValueError(f"Period '{period_name}' not found in header row {HEADER_ROW}")

    target_row = None
    for row in sheet.iter_rows(min_row=DATA_START_ROW):
        cell = sheet.cell(row=row[0].row, column=sheet[KPI_COLUMN + "1"].column)
        if cell.value is not None and str(cell.value).strip() == kpi_name:
            target_row = row[0].row
            break
    if target_row is None:
        raise ValueError(f"KPI '{kpi_name}' not found in column {KPI_COLUMN}")

    raw_value = sheet.cell(row=target_row, column=target_col).value
    return header_cell_val, raw_value


def find_kpi_row(sheet, name):
    """Fuzzy KPI match: exact match, then '<name> / Growth', then substring."""
    name = name.strip()
    candidates = []
    for row in sheet.iter_rows(min_row=DATA_START_ROW):
        cell = sheet.cell(row=row[0].row, column=sheet[KPI_COLUMN + "1"].column)
        if cell.value:
            candidates.append((str(cell.value).strip(), row[0].row))

    for kpi_val, row_num in candidates:
        if kpi_val == name:
            return row_num
    for kpi_val, row_num in candidates:
        if kpi_val == f"{name} / Growth":
            return row_num
    for kpi_val, row_num in candidates:
        if name in kpi_val or kpi_val in name:
            return row_num
    return None


def find_row_generic(sheet, name, kpi_col_idx, data_start_row):
    """Same fuzzy match as find_kpi_row, but with configurable column/row —
    for sheets whose layout doesn't match Sheet 1 (KPI Template)."""
    name = name.strip()
    candidates = []
    for row in sheet.iter_rows(min_row=data_start_row):
        cell = row[kpi_col_idx - 1]
        if cell.value:
            candidates.append((str(cell.value).strip(), cell.row))

    for kpi_val, row_num in candidates:
        if kpi_val == name:
            return row_num
    for kpi_val, row_num in candidates:
        if kpi_val == f"{name} / Growth":
            return row_num
    for kpi_val, row_num in candidates:
        if name in kpi_val or kpi_val in name:
            return row_num
    return None


def lookup_chart_value(name, month, year, sources):
    """Tries each data source in order until one has a matching row for
    `name`. Each source describes its own sheet layout:
      sheet, header_row, kpi_col_idx, data_start_row,
      period_based (bool) -- False for single-period sheets like Sheet 3,
      value_col_idx (only used when period_based=False),
      scale_pct (bool) -- whether to *100 the raw value for chart display.
    Returns None if no source has this name.
    """
    for src in sources:
        row_num = find_row_generic(src["sheet"], name, src["kpi_col_idx"], src["data_start_row"])
        if row_num is None:
            continue

        if src.get("period_based", True):
            col = find_col_for_month_year(src["sheet"], month, year, header_row=src["header_row"])
            if col is None:
                continue
            raw = get_value_by_col(src["sheet"], row_num, col)
        else:
            raw = get_value_by_col(src["sheet"], row_num, src["value_col_idx"])

        if raw is None:
            continue
        return (raw * 100) if src.get("scale_pct", True) and isinstance(raw, (int, float)) else raw
    return None


def find_target(sheet, kpi_name):
    for row in sheet.iter_rows(min_row=DATA_START_ROW):
        cell = sheet.cell(row=row[0].row, column=sheet[KPI_COLUMN + "1"].column)
        if cell.value is not None and str(cell.value).strip() == kpi_name:
            target_val = sheet.cell(row=row[0].row, column=TARGET_COLUMN).value
            return target_val if target_val is not None else "N/A"
    return "N/A"


def get_value_by_col(sheet, row_num, col_num):
    return sheet.cell(row=row_num, column=col_num).value


# ---------------------------------------------------------------------------
# Formatting (Sheet 1)
# ---------------------------------------------------------------------------

def format_date_label(header_cell_val):
    if isinstance(header_cell_val, datetime.datetime):
        return header_cell_val.strftime("%B-%Y")
    return str(header_cell_val)


def format_percent(raw_value):
    if isinstance(raw_value, (int, float)):
        return f"{raw_value * 100:.1f}%"
    return str(raw_value)


def scale_for_chart(raw_value):
    if isinstance(raw_value, (int, float)):
        return raw_value * 100
    return raw_value


# ---------------------------------------------------------------------------
# Slug helper (shared)
# ---------------------------------------------------------------------------

def slugify(name):
    keep = "".join(ch if ch.isalnum() else " " for ch in name)
    return "_".join(keep.upper().split())[:30]


# ---------------------------------------------------------------------------
# Sheet 1 FIELD_MAP + replacements
# ---------------------------------------------------------------------------

def generate_field_map(sheet, period_labels_in_order):
    kpi_rows = []
    for row in sheet.iter_rows(min_row=DATA_START_ROW):
        kpi_cell = row[2]  # column C
        if kpi_cell.value:
            kpi_rows.append((str(kpi_cell.value).strip(), kpi_cell.row))

    field_map = []
    for period_label in period_labels_in_order:
        period_code = period_label.replace("-", "")
        for kpi_name, _ in kpi_rows:
            slug = slugify(kpi_name)
            field_map.append({
                "kpi": kpi_name,
                "period": period_label,
                "date_placeholder": period_label,
                "value_placeholder": f"00%-{slug}-{period_code}",
                "target_placeholder": f"TARGET-{slug}",
            })
    return field_map


def build_replacements(sheet, period_map, field_map, hospital_name):
    replacements = {}
    for field in field_map:
        header_cell_val, raw_value = find_column_and_value(
            sheet, period_map, field["kpi"], field["period"]
        )
        new_date = format_date_label(header_cell_val)
        new_value = format_percent(raw_value)

        replacements[field["date_placeholder"]] = new_date
        replacements[field["value_placeholder"]] = new_value

        print(f"{field['date_placeholder']} -> {new_date}")
        print(f"{field['value_placeholder']} -> {new_value}")

        if "target_placeholder" in field:
            target_raw = find_target(sheet, field["kpi"])
            replacements[field["target_placeholder"]] = str(target_raw)
            print(f"{field['target_placeholder']} -> {target_raw}")

    replacements[HOSPITAL_NAME_PLACEHOLDER] = hospital_name
    print(f"{HOSPITAL_NAME_PLACEHOLDER} -> {hospital_name}")

    return replacements


# ---------------------------------------------------------------------------
# Sheet 2 ("KPI Analysis") — main table: unit-aware values + QoQ/YoY
# ---------------------------------------------------------------------------

def format_analysis_value(val, unit):
    if val is None:
        return "N/A"
    if unit in ("%", "SAR (Growth %)", "score"):
        return f"{val * 100:.1f}%" if isinstance(val, (int, float)) else str(val)
    if unit == "SAR":
        return f"{int(val):,} SAR" if isinstance(val, (int, float)) else str(val)
    if unit in ("visits", "cases", "min", "days"):
        if isinstance(val, float) and not float(val).is_integer():
            return f"{val:.2f} {unit}"
        return f"{int(val)} {unit}" if isinstance(val, (int, float)) else str(val)
    return str(val)


def generate_field_map_analysis(sheet, period_labels_in_order):
    """Only picks up standard KPI rows (ones with both a KPI name and a Unit) —
    section-title rows and breakdown-block rows are skipped automatically."""
    kpi_rows = []
    for row in sheet.iter_rows(min_row=ANALYSIS_DATA_START_ROW):
        kpi_cell = row[ANALYSIS_KPI_COLUMN_IDX - 1]
        unit_cell = row[ANALYSIS_UNIT_COLUMN_IDX - 1]
        if kpi_cell.value and unit_cell.value:
            kpi_rows.append((str(kpi_cell.value).strip(), kpi_cell.row, str(unit_cell.value).strip()))

    field_map = []
    for period_label in period_labels_in_order:
        period_code = period_label.replace("-", "")
        for kpi_name, row_num, unit in kpi_rows:
            slug = slugify(kpi_name)
            field_map.append({
                "kpi": kpi_name,
                "period": period_label,
                "row_num": row_num,
                "unit": unit,
                "value_placeholder": f"AN-{slug}-{period_code}",
                "qoq_placeholder": f"QOQ-{slug}",
                "yoy_placeholder": f"YOY-{slug}",
            })
    return field_map


def build_replacements_analysis(sheet, period_map, field_map):
    replacements = {}
    seen_qoq_yoy = set()
    for field in field_map:
        col = find_col_for_month_year(sheet, *period_map[field["period"]])
        raw_value = get_value_by_col(sheet, field["row_num"], col)
        formatted = format_analysis_value(raw_value, field["unit"])
        replacements[field["value_placeholder"]] = formatted
        print(f"{field['value_placeholder']} -> {formatted}")

        if field["kpi"] not in seen_qoq_yoy:
            qoq = sheet.cell(row=field["row_num"], column=ANALYSIS_QOQ_COLUMN_IDX).value
            yoy = sheet.cell(row=field["row_num"], column=ANALYSIS_YOY_COLUMN_IDX).value
            qoq_str = f"{qoq * 100:.1f}%" if isinstance(qoq, (int, float)) else str(qoq)
            yoy_str = f"{yoy * 100:.1f}%" if isinstance(yoy, (int, float)) else str(yoy)
            replacements[field["qoq_placeholder"]] = qoq_str
            replacements[field["yoy_placeholder"]] = yoy_str
            print(f"{field['qoq_placeholder']} -> {qoq_str}")
            print(f"{field['yoy_placeholder']} -> {yoy_str}")
            seen_qoq_yoy.add(field["kpi"])

    return replacements


# ---------------------------------------------------------------------------
# Sheet 2 — the 3 breakdown blocks (read dynamically, not hardcoded)
# ---------------------------------------------------------------------------

def build_replacements_breakdown(sheet):
    """Scans the KPI Analysis sheet for the 3 known breakdown blocks by row
    label and reads whatever values are currently there — so if the sheet
    is edited later, these placeholders stay correct without code changes."""
    replacements = {}

    ratio_labels = {
        "Critical Care Areas": "RATIO-CRITICAL_CARE_AREAS",
        "Inpatient Ward": "RATIO-INPATIENT_WARD",
    }
    emp_sat_labels = {
        "Admin": "EMP_SAT-ADMIN-JUN25",
        "Nursing": "EMP_SAT-NURSING-JUN25",
        "Medical": "EMP_SAT-MEDICAL-JUN25",
    }

    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=2):
        label_cell, value_cell = row[0], row[1]
        label = str(label_cell.value).strip() if label_cell.value else None
        if label in ratio_labels:
            replacements[ratio_labels[label]] = str(value_cell.value)
            print(f"{ratio_labels[label]} -> {value_cell.value}")
        elif label in emp_sat_labels:
            v = value_cell.value
            v_str = f"{v * 100:.0f}%" if isinstance(v, (int, float)) else str(v)
            replacements[emp_sat_labels[label]] = v_str
            print(f"{emp_sat_labels[label]} -> {v_str}")

    # Patient Satisfaction Score: Local vs MoH — find the "Source" sub-header
    # row first, so its period columns are read dynamically (not assumed fixed).
    header_row_num = None
    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=4):
        if row[0].value == "Source":
            header_row_num = row[0].row
            break

    if header_row_num:
        period_cols = []
        for c_idx in (2, 3, 4):
            header_text = sheet.cell(row=header_row_num, column=c_idx).value
            for fmt in ("%b-%Y", "%B-%Y", "%b-%y", "%B-%y"):
                try:
                    dt = datetime.datetime.strptime(str(header_text).strip(), fmt)
                    period_cols.append((c_idx, dt.month, dt.year))
                    break
                except (ValueError, TypeError):
                    continue

        def period_code_for(month, year):
            if (month, year) == (6, 2026):
                return "Q126"
            if (month, year) == (5, 2026):
                return "Q226"
            if (month, year) == (6, 2025):
                return "Q225"
            return f"{month:02d}{year}"

        for source_label, prefix in (("Local", "PSAT-LOCAL"), ("MoH", "PSAT-MOH")):
            for row in sheet.iter_rows(min_row=header_row_num + 1, max_row=sheet.max_row, max_col=4):
                if row[0].value == source_label:
                    for c_idx, month, year in period_cols:
                        val = sheet.cell(row=row[0].row, column=c_idx).value
                        v_str = f"{val * 100:.1f}%" if isinstance(val, (int, float)) else str(val)
                        placeholder = f"{prefix}-{period_code_for(month, year)}"
                        replacements[placeholder] = v_str
                        print(f"{placeholder} -> {v_str}")
                    break

    return replacements


# ---------------------------------------------------------------------------
# Sheet 3 ("Revenue by Department") — single-period department revenue
# ---------------------------------------------------------------------------

REVENUE_DEPT_HEADER_ROW = 4  # row with "Department", "Revenue (SAR thousands)", "Revenue (SAR)", "Period"


def build_replacements_revenue_dept(sheet):
    """Reads every department row + the Total row dynamically. Column
    positions are fixed (A=Department, B=thousands, C=SAR), values are not."""
    replacements = {}
    for row in sheet.iter_rows(min_row=REVENUE_DEPT_HEADER_ROW + 1, max_row=sheet.max_row, max_col=3):
        dept, thousands, sar = [c.value for c in row]
        if not dept:
            continue
        if not isinstance(thousands, (int, float)):
            continue

        if dept == "Total":
            ph_thousands, ph_sar = "REV-TOTAL-THOUSANDS", "REV-TOTAL-SAR"
        else:
            slug = slugify(dept)
            ph_thousands, ph_sar = f"REV-{slug}-THOUSANDS", f"REV-{slug}-SAR"

        thousands_str = f"{int(thousands):,}"
        sar_str = f"{int(sar):,} SAR" if isinstance(sar, (int, float)) else str(sar)

        replacements[ph_thousands] = thousands_str
        replacements[ph_sar] = sar_str
        print(f"{ph_thousands} -> {thousands_str}")
        print(f"{ph_sar} -> {sar_str}")

    return replacements


# ---------------------------------------------------------------------------
# Sheet 4 ("Conversion OP-Diagnostics") — Laboratory/Radiology x 3 periods
# ---------------------------------------------------------------------------

CONVERSION_HEADER_ROW = 4  # row with "Area", <date>, <date>, <date>


def build_replacements_conversion(sheet, period_map):
    """period_map is the universal {"Q1-26": (m,y), ...} dict — this sheet's
    column ORDER doesn't matter anymore, since find_col_for_month_year()
    searches by actual date value, not position."""
    period_cols = []  # (col_idx, period_code)
    for label, (month, year) in period_map.items():
        col = find_col_for_month_year(sheet, month, year, header_row=CONVERSION_HEADER_ROW)
        if col is not None:
            period_cols.append((col, label.replace("-", "")))
        else:
            print(f"  [info] Sheet 4 has no column for {label} ({month}/{year}) — skipping")

    replacements = {}
    for row in sheet.iter_rows(min_row=CONVERSION_HEADER_ROW + 1, max_row=sheet.max_row, max_col=4):
        area = row[0].value
        has_numeric = any(isinstance(row[i].value, (int, float)) for i in (1, 2, 3))
        if not area or not has_numeric:
            continue

        prefix = "CONV-BLENDED" if area == "Blended average" else f"CONV-{slugify(area)}"
        for col, code in period_cols:
            val = sheet.cell(row=row[0].row, column=col).value
            val_str = f"{val * 100:.1f}%" if isinstance(val, (int, float)) else str(val)
            placeholder = f"{prefix}-{code}"
            replacements[placeholder] = val_str
            print(f"{placeholder} -> {val_str}")

    return replacements


# ---------------------------------------------------------------------------
# Sheet 5 ("KPI Targets") — one static target value per KPI, unit-aware
# ---------------------------------------------------------------------------

TARGETS_HEADER_ROW = 4  # row with "Category", "Subcategory", "KPI", "Target", "Unit"


def build_replacements_targets(sheet):
    """Reads every KPI's target + unit dynamically. No periods involved —
    each KPI has exactly one target placeholder."""
    replacements = {}
    for row in sheet.iter_rows(min_row=TARGETS_HEADER_ROW + 1, max_row=sheet.max_row, max_col=5):
        kpi = row[2].value
        target = row[3].value
        if not kpi or target is None:
            continue
        slug = slugify(kpi)
        placeholder = f"TGT-{slug}"
        replacements[placeholder] = str(target)
        print(f"{placeholder} -> {target}")

    return replacements


# ---------------------------------------------------------------------------
# Text replacement (runs, tables, chart titles / data labels)
# ---------------------------------------------------------------------------

def replace_in_text_frame(text_frame, replacements):
    """Returns True if any text was actually changed."""
    any_changed = False
    for para in text_frame.paragraphs:
        if not para.runs:
            continue

        single_run_matched = False
        for run in para.runs:
            for old, new in replacements.items():
                if old in run.text:
                    run.text = run.text.replace(old, new)
                    single_run_matched = True
        if single_run_matched:
            any_changed = True
            continue

        full_text = "".join(run.text for run in para.runs)
        if not full_text:
            continue

        new_text = full_text
        changed = False
        for old, new in replacements.items():
            if old in new_text:
                new_text = new_text.replace(old, new)
                changed = True
        if not changed:
            continue

        color_rgb = None
        for run in para.runs:
            try:
                if run.font.color and run.font.color.type is not None:
                    color_rgb = run.font.color.rgb
                    break
            except Exception:
                pass

        para.runs[0].text = new_text
        if color_rgb is not None:
            para.runs[0].font.color.rgb = color_rgb
        for run in para.runs[1:]:
            run.text = ""
        any_changed = True
    return any_changed


def apply_replacements(text, replacements):
    text = str(text)
    for old, new in replacements.items():
        if old in text:
            text = text.replace(old, new)
    return text


# ---------------------------------------------------------------------------
# Chart updates (still driven off Sheet 1, unless your charts reference
# Sheet-2-only KPIs — chart logic untouched from before)
# ---------------------------------------------------------------------------

def update_chart_values(chart, sources, period_map, replacements, handled_points=None):
    if handled_points is None:
        handled_points = set()
    try:
        plot = chart.plots[0]
    except IndexError:
        return

    categories = [str(c) for c in plot.categories]
    series_list = list(plot.series)
    if not series_list or not categories:
        return

    series_periods = [resolve_period_label(s.name, period_map) for s in series_list]
    cat_periods = [resolve_period_label(c, period_map) for c in categories]

    type_a = all(p is not None for p in series_periods)
    type_b = all(p is not None for p in cat_periods)

    if not type_a and not type_b:
        print(f"  [skip] Could not detect chart orientation for categories={categories}, "
              f"series={[s.name for s in series_list]}")
        return

    chart_data = CategoryChartData()
    chart_data.categories = [apply_replacements(c, replacements) for c in categories]

    if type_a:
        for series, period_label in zip(series_list, series_periods):
            if period_label not in period_map:
                print(f"  [skip] Unknown period '{series.name}' -> '{period_label}'")
                chart_data.add_series(apply_replacements(series.name, replacements), series.values)
                continue
            month, year = period_map[period_label]
            new_vals = []
            for cat in categories:
                raw = lookup_chart_value(cat, month, year, sources)
                if raw is None:
                    print(f"  [warn] No match for category '{cat}' in any sheet — keeping old value")
                new_vals.append(raw)
                print(f"  {cat} / {series.name} -> {raw}")
            final_vals = [nv if nv is not None else ov for nv, ov in zip(new_vals, series.values)]
            chart_data.add_series(apply_replacements(series.name, replacements), final_vals)
    else:
        for series in series_list:
            new_vals = []
            for cat, period_label in zip(categories, cat_periods):
                if period_label not in period_map:
                    new_vals.append(None)
                    continue
                month, year = period_map[period_label]
                raw = lookup_chart_value(series.name, month, year, sources)
                if raw is None:
                    print(f"  [warn] No match for series '{series.name}' in any sheet — keeping old value")
                new_vals.append(raw)
                print(f"  {series.name} / {cat} -> {raw}")
            final_vals = [nv if nv is not None else ov for nv, ov in zip(new_vals, series.values)]
            chart_data.add_series(apply_replacements(series.name, replacements), final_vals)

    chart.replace_data(chart_data)

    for plot in chart.plots:
        for series in plot.series:
            for p_idx, point in enumerate(series.points):
                if (id(series), p_idx) in handled_points:
                    continue
                try:
                    dl = point.data_label
                    if dl.has_text_frame:
                        dl.has_text_frame = False
                except Exception:
                    pass


def update_chart(chart, replacements, sources, period_map):
    if chart.has_title:
        try:
            replace_in_text_frame(chart.chart_title.text_frame, replacements)
        except Exception as e:
            print(f"  [ERROR] chart title replace failed: {e}")
    else:
        print("  [info] chart.has_title is False for this chart")

    try:
        plot = chart.plots[0]
        categories = list(plot.categories)
        new_categories = []
        changed = False
        for cat in categories:
            new_cat = str(cat)
            for old, new in replacements.items():
                if old in new_cat:
                    new_cat = new_cat.replace(old, new)
                    changed = True
            new_categories.append(new_cat)
        if changed:
            chart_data = CategoryChartData()
            chart_data.categories = new_categories
            for series in plot.series:
                chart_data.add_series(series.name, series.values)
            chart.replace_data(chart_data)
    except IndexError:
        pass

    handled_points = set()
    for plot in chart.plots:
        for series in plot.series:
            for p_idx, point in enumerate(series.points):
                try:
                    dl = point.data_label
                    if dl.has_text_frame:
                        was_changed = replace_in_text_frame(dl.text_frame, replacements)
                        if was_changed:
                            handled_points.add((id(series), p_idx))
                except Exception as e:
                    print(f"  [ERROR] data label access failed for series '{series.name}' point {p_idx}: {e}")

    try:
        update_chart_values(chart, sources, period_map, replacements, handled_points)
    except Exception as e:
        print(f"  [ERROR] update_chart_values failed: {e}")


def process_shapes(shapes, replacements, sources, period_map, slide_num=None):
    for shape in shapes:
        if shape.shape_type == 6:  # group
            process_shapes(shape.shapes, replacements, sources, period_map, slide_num)
        elif shape.has_chart:
            print(f"[chart found] slide {slide_num}, shape '{shape.name}'")
            try:
                update_chart(shape.chart, replacements, sources, period_map)
            except Exception as e:
                print(f"  [ERROR] update_chart crashed entirely: {e}")
        elif shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    replace_in_text_frame(cell.text_frame, replacements)
        elif shape.has_text_frame:
            replace_in_text_frame(shape.text_frame, replacements)


# ---------------------------------------------------------------------------
# Main entry point used by the Streamlit app — now reads BOTH sheets
# ---------------------------------------------------------------------------

def run_pipeline(
    excel_bytes,
    template_pptx_path,
    hospital_name,
    report_date,
    sheet_name="KPI Template",
    sheet_name_analysis="KPI Analysis",
    sheet_name_revenue_dept="Revenue by Department",
    sheet_name_conversion="Conversion OP-Diagnostics",
    sheet_name_targets="KPI Targets",
):
    """
    excel_bytes: raw bytes of the uploaded .xlsx file
    template_pptx_path: path to the bundled PowerPoint template (already in the project)
    hospital_name: string selected by the user, replaces {{HOSPITAL_NAME}} on slide 1
    report_date: a datetime.date (or datetime.datetime) — the "current" reporting
        month. The previous month and the same month last year are derived
        from this automatically. Column order in Excel no longer matters —
        each sheet is searched directly for a column matching the actual date.
    Returns: (output_pptx_bytes, log_text)
    """
    log_stream = io.StringIO()
    import contextlib

    with contextlib.redirect_stdout(log_stream):
        wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
        sheet = wb[sheet_name]

        # --- One universal period_map, derived purely from the selected date ---
        period_map = compute_period_map_from_date(report_date)
        for label, (month, year) in period_map.items():
            print(f"Period '{label}' -> {month}/{year}")

        # --- Sheet 1: KPI Template ---
        field_map = generate_field_map(sheet, ["Q1-26", "Q2-26", "Q2-25"])
        replacements = build_replacements(sheet, period_map, field_map, hospital_name)

        # --- Sheet 2: KPI Analysis (if present) ---
        sheet2 = None
        if sheet_name_analysis in wb.sheetnames:
            sheet2 = wb[sheet_name_analysis]
            field_map2 = generate_field_map_analysis(sheet2, ["Q1-26", "Q2-26", "Q2-25"])
            replacements.update(build_replacements_analysis(sheet2, period_map, field_map2))
            replacements.update(build_replacements_breakdown(sheet2))
        else:
            print(f"[info] Sheet '{sheet_name_analysis}' not found — skipping Sheet 2 placeholders.")

        # --- Sheet 3: Revenue by Department (if present) ---
        sheet3 = None
        if sheet_name_revenue_dept in wb.sheetnames:
            sheet3 = wb[sheet_name_revenue_dept]
            replacements.update(build_replacements_revenue_dept(sheet3))
        else:
            print(f"[info] Sheet '{sheet_name_revenue_dept}' not found — skipping Sheet 3 placeholders.")

        # --- Sheet 4: Conversion OP-Diagnostics (if present) ---
        sheet4 = None
        if sheet_name_conversion in wb.sheetnames:
            sheet4 = wb[sheet_name_conversion]
            replacements.update(build_replacements_conversion(sheet4, period_map))
        else:
            print(f"[info] Sheet '{sheet_name_conversion}' not found — skipping Sheet 4 placeholders.")

        # --- Sheet 5: KPI Targets (if present) ---
        if sheet_name_targets in wb.sheetnames:
            sheet5 = wb[sheet_name_targets]
            replacements.update(build_replacements_targets(sheet5))
        else:
            print(f"[info] Sheet '{sheet_name_targets}' not found — skipping Sheet 5 placeholders.")

        # --- Build the chart data-source list: charts search these IN ORDER ---
        # until one sheet has a matching category/series name.
        sources = [
            {"sheet": sheet, "header_row": HEADER_ROW, "kpi_col_idx": 3,
             "data_start_row": DATA_START_ROW, "period_based": True, "scale_pct": True},
        ]
        if sheet4 is not None:
            sources.append({"sheet": sheet4, "header_row": CONVERSION_HEADER_ROW, "kpi_col_idx": 1,
                             "data_start_row": CONVERSION_HEADER_ROW + 1, "period_based": True, "scale_pct": True})
        if sheet3 is not None:
            sources.append({"sheet": sheet3, "header_row": REVENUE_DEPT_HEADER_ROW, "kpi_col_idx": 1,
                             "data_start_row": REVENUE_DEPT_HEADER_ROW + 1, "period_based": False,
                             "value_col_idx": 2, "scale_pct": False})  # column B = thousands, single period only

        # --- Apply everything to the PowerPoint ---
        prs = Presentation(template_pptx_path)
        for s_idx, slide in enumerate(prs.slides):
            process_shapes(slide.shapes, replacements, sources, period_map, slide_num=s_idx + 1)

        out_buffer = io.BytesIO()
        prs.save(out_buffer)
        out_buffer.seek(0)
        print("Done.")

    return out_buffer.getvalue(), log_stream.getvalue()