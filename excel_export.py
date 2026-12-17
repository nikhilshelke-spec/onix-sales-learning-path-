"""Excel report generator for Onix Sales Learning Path feedback and suggestions."""

from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NAVY_HEX = "30496D"
CORAL_HEX = "F46262"
LIGHT_NAVY_HEX = "EDF2F7"
LIGHT_CORAL_HEX = "FFF1F1"
BORDER_HEX = "D1D9E6"
WHITE_HEX = "FFFFFF"


def _style_header_row(ws, row_idx: int, col_count: int, fill_hex: str = NAVY_HEX) -> None:
    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    font = Font(name="Calibri", size=11, bold=True, color=WHITE_HEX)
    thin = Side(border_style="thin", color=BORDER_HEX)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col_idx in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[row_idx].height = 26


def _style_data_rows(ws, start_row: int, end_row: int, col_count: int) -> None:
    thin = Side(border_style="thin", color=BORDER_HEX)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    font = Font(name="Calibri", size=10, color="1E293B")
    for row_idx in range(start_row, end_row + 1):
        ws.row_dimensions[row_idx].height = 22
        for col_idx in range(1, col_count + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if (row_idx - start_row) % 2 == 1:
                cell.fill = alt_fill


def _auto_fit_columns(ws, min_width: int = 12, max_width: int = 52) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col:
            val = str(cell.value or "")
            for line in val.splitlines() or [""]:
                longest = max(longest, len(line))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, longest + 4))


def build_feedback_workbook(feedback_rows: list[dict], suggestion_rows: list[dict], curriculum: dict) -> BytesIO:
    """Create a formatted 3-sheet Excel workbook with feedback metrics, course responses, and suggestions."""
    wb = Workbook()

    # Sheet 1: Summary & Course Metrics
    ws_summary = wb.active
    ws_summary.title = "Summary & Course Metrics"
    ws_summary.views.sheetView[0].showGridLines = True

    ws_summary["A1"] = curriculum.get("program_title", "Onix Sales New Joiner Training Program (101 / 201 / 301)")
    ws_summary["A1"].font = Font(name="Calibri", size=15, bold=True, color=NAVY_HEX)
    ws_summary["A2"] = "L&D Feedback & Relevance Summary Report · Created by Onix L&D Team"
    ws_summary["A2"].font = Font(name="Calibri", size=10, italic=True, color=CORAL_HEX)

    total_fb = len(feedback_rows)
    yes_count = sum(1 for r in feedback_rows if r.get("is_relevant") == "Yes")
    no_count = sum(1 for r in feedback_rows if r.get("is_relevant") == "No")
    ratings = [int(r["rating"]) for r in feedback_rows if r.get("rating")]
    avg_rating = round(sum(ratings) / len(ratings), 2) if ratings else 0.0
    relevance_pct = round((yes_count / total_fb) * 100, 1) if total_fb else 0.0

    kpis = [
        ("Total Course Feedbacks", total_fb),
        ("Relevant (Yes)", yes_count),
        ("Not Relevant (No)", no_count),
        ("Relevance Rate (%)", f"{relevance_pct}%"),
        ("Average Star Rating (1-5)", avg_rating if ratings else "N/A"),
        ("Improvement Suggestions", len(suggestion_rows)),
    ]
    for idx, (label, value) in enumerate(kpis, start=4):
        c_label = ws_summary.cell(row=idx, column=1, value=label)
        c_val = ws_summary.cell(row=idx, column=2, value=value)
        c_label.font = Font(name="Calibri", size=10, bold=True, color=NAVY_HEX)
        c_label.fill = PatternFill(start_color=LIGHT_NAVY_HEX, end_color=LIGHT_NAVY_HEX, fill_type="solid")
        c_val.font = Font(name="Calibri", size=11, bold=True, color=CORAL_HEX if idx == 7 else "0F172A")
        c_val.alignment = Alignment(horizontal="right")

    course_catalog = []
    for level in curriculum.get("levels", []):
        for course in level.get("courses", []):
            course_catalog.append((level.get("code", ""), course.get("id", ""), course.get("title", ""), course.get("skill_area", "")))
    for course in curriculum.get("extra_courses", {}).get("courses", []):
        course_catalog.append(("Extra", course.get("id", ""), course.get("title", ""), course.get("skill_area", "")))

    table_start = 11
    headers_summary = ["Level", "Course Title", "Skill Area", "Total Responses", "Relevant (Yes)", "Not Relevant (No)", "Relevance %", "Avg Rating (1-5)"]
    for col_idx, text in enumerate(headers_summary, start=1):
        ws_summary.cell(row=table_start, column=col_idx, value=text)
    _style_header_row(ws_summary, table_start, len(headers_summary))

    by_course: dict[str, list[dict]] = {}
    for row in feedback_rows:
        by_course.setdefault(row.get("course_id", ""), []).append(row)

    cur_row = table_start + 1
    for level_code, cid, title, skill_area in course_catalog:
        items = by_course.get(cid, [])
        c_total = len(items)
        c_yes = sum(1 for x in items if x.get("is_relevant") == "Yes")
        c_no = sum(1 for x in items if x.get("is_relevant") == "No")
        c_pct = f"{round((c_yes / c_total) * 100, 1)}%" if c_total else "0%"
        c_ratings = [int(x["rating"]) for x in items if x.get("rating")]
        c_avg = round(sum(c_ratings) / len(c_ratings), 2) if c_ratings else "-"

        values = [level_code, title, skill_area, c_total, c_yes, c_no, c_pct, c_avg]
        for col_idx, val in enumerate(values, start=1):
            ws_summary.cell(row=cur_row, column=col_idx, value=val)
        cur_row += 1

    if cur_row > table_start + 1:
        _style_data_rows(ws_summary, table_start + 1, cur_row - 1, len(headers_summary))
    ws_summary.freeze_panes = f"A{table_start + 1}"
    _auto_fit_columns(ws_summary)

    # Sheet 2: Course Feedback Details
    ws_fb = wb.create_sheet("Course Feedback Details")
    fb_headers = [
        "ID",
        "Submitted At (IST)",
        "Associate Name",
        "Associate Email",
        "Level",
        "Course Title",
        "Relevant? (Yes/No)",
        "Star Rating (1-5)",
        "How Is This Relevant / Comments",
    ]
    for col_idx, text in enumerate(fb_headers, start=1):
        ws_fb.cell(row=1, column=col_idx, value=text)
    _style_header_row(ws_fb, 1, len(fb_headers))

    for idx, row in enumerate(feedback_rows, start=2):
        values = [
            row.get("id"),
            row.get("created_at"),
            row.get("associate_name") or "Anonymous",
            row.get("associate_email") or "-",
            row.get("level_code"),
            row.get("course_title"),
            row.get("is_relevant"),
            row.get("rating") if row.get("rating") else "-",
            row.get("relevance_reason") or "-",
        ]
        for col_idx, val in enumerate(values, start=1):
            ws_fb.cell(row=idx, column=col_idx, value=val)

    if feedback_rows:
        _style_data_rows(ws_fb, 2, len(feedback_rows) + 1, len(fb_headers))
    ws_fb.freeze_panes = "A2"
    _auto_fit_columns(ws_fb)

    # Sheet 3: Improvement Suggestions
    ws_sug = wb.create_sheet("Improvement Suggestions")
    sug_headers = [
        "ID",
        "Submitted At (IST)",
        "Associate Name",
        "Associate Email",
        "Area / Level",
        "Suggestion / Input for Improvement",
    ]
    for col_idx, text in enumerate(sug_headers, start=1):
        ws_sug.cell(row=1, column=col_idx, value=text)
    _style_header_row(ws_sug, 1, len(sug_headers), fill_hex=CORAL_HEX)

    for idx, row in enumerate(suggestion_rows, start=2):
        values = [
            row.get("id"),
            row.get("created_at"),
            row.get("associate_name") or "Anonymous",
            row.get("associate_email") or "-",
            row.get("area") or "General",
            row.get("suggestion") or "",
        ]
        for col_idx, val in enumerate(values, start=1):
            ws_sug.cell(row=idx, column=col_idx, value=val)

    if suggestion_rows:
        _style_data_rows(ws_sug, 2, len(suggestion_rows) + 1, len(sug_headers))
    ws_sug.freeze_panes = "A2"
    _auto_fit_columns(ws_sug)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
