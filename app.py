
import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

SCHOOL = "WEST SIDE HIGH"
MOTTO = "STRENGTH IN KNOWLEDGE, POWER IN UNITY"
SUBJECTS = ['Agricultural Science', 'Biology', 'Building Technology', 'Chemistry', 'Economics', 'EDPM', 'English A', 'English B', 'Geography', 'HFLE', 'Human & Social Biology', 'Information Technology', 'Integrated Science', 'Mathematics', 'Office Administration', 'Physical Education', 'Physics', 'Principles of Accounts', 'Principles of Business', 'Religious Education', 'Social Studies', 'Spanish', 'Technical Drawing']
BEHAVIOURS = [
    "Relates well with teachers and peers",
    "Completes assigned tasks",
    "Respects the properties of others",
    "Participates in class and school activities",
    "Punctuality",
    "Acts in leadership capacity",
    "Is neat and clean",
    "Creative approach to problem solving",
    "Exercise self control",
    "Shows concerns for others."
]
RATING_LABELS = {5: "Always", 4: "Often", 3: "Sometimes", 2: "Seldom", 1: "Never"}

st.set_page_config(page_title="West Side High | Report Cards", page_icon="🎓", layout="wide")

# Larger, clearer typography throughout the web application.
st.markdown("""
<style>
html, body, [class*="st-"], [data-testid="stMarkdownContainer"] {
    font-size: 18px;
}
[data-testid="stWidgetLabel"] p, label { font-size: 17px !important; }
[data-testid="stDataFrame"] { font-size: 16px !important; }
button, input, textarea, select { font-size: 17px !important; }
h1 { font-size: 2.25rem !important; }
h2 { font-size: 1.85rem !important; }
h3 { font-size: 1.5rem !important; }
</style>
""", unsafe_allow_html=True)

def get_comment(mark):
    if pd.isna(mark):
        return ""
    mark = float(mark)
    if mark >= 80:
        return "Excellent"
    elif mark >= 70:
        return "Very Good"
    elif mark >= 60:
        return "Good"
    elif mark >= 50:
        return "Satisfactory"
    elif mark >= 30:
        return "Below Average"
    return "Poor"

def safe_number(value):
    if pd.isna(value) or str(value).strip() == "":
        return None
    try:
        return float(value)
    except (ValueError, TypeError):
        return None

def read_excel(uploaded):
    xls = pd.ExcelFile(uploaded)
    sheet = st.selectbox("Select the Grade 8 worksheet", xls.sheet_names)
    raw = pd.read_excel(uploaded, sheet_name=sheet, header=None)
    return raw, sheet

def detect_header_rows(raw):
    # Find a likely student header row containing admission/name fields.
    for i in range(min(10, len(raw))):
        vals = [str(x).strip().lower() for x in raw.iloc[i].tolist()]
        joined = " ".join(vals)
        if ("adm" in joined or "admission" in joined) and ("first name" in joined or "surname" in joined):
            return i
    return 0

def build_column_names(raw, header_row):
    top = raw.iloc[header_row].tolist()
    second = raw.iloc[header_row + 1].tolist() if header_row + 1 < len(raw) else [""] * len(top)
    names = []
    current_group = ""
    for idx, val in enumerate(top):
        v = "" if pd.isna(val) else str(val).strip()
        if v and v.lower() != "nan":
            current_group = v
        sub = "" if idx >= len(second) or pd.isna(second[idx]) else str(second[idx]).strip()
        if current_group and sub and sub.lower() not in ("nan",):
            names.append(f"{current_group} - {sub}")
        elif v:
            names.append(v)
        else:
            names.append(f"Column {idx+1}")
    # Keep unique labels
    seen = {}
    out = []
    for n in names:
        seen[n] = seen.get(n, 0) + 1
        out.append(n if seen[n] == 1 else f"{n} ({seen[n]})")
    return out

def normalize_sheet(raw, header_row):
    names = build_column_names(raw, header_row)
    data = raw.iloc[header_row + 2:].copy()
    data.columns = names[:len(data.columns)]
    data = data.dropna(how="all").reset_index(drop=True)
    return data

def find_col(columns, patterns):
    for c in columns:
        low = str(c).lower()
        if all(p in low for p in patterns):
            return c
    return columns[0] if columns else None


def import_west_side_log(uploaded, cw_weight, exam_weight, sheet_name):
    """
    Import any grade worksheet in the West Side High workbook.
    Grades 7, 8, 9 and 11 use row 1 headings / row 2 maxima / row 3 data.
    Grade 10 uses two heading rows / row 3 maxima / row 4 data.
    """
    raw = pd.read_excel(uploaded, sheet_name=sheet_name, header=None, dtype=object)
    grade = str(sheet_name).strip().casefold()

    # Current workbook layout for Grades 7–11:
    # Row 1 = student, subject and summary headings
    # Row 2 = maximum marks (40 / 60 / 100 for each subject)
    # Row 3 onward = student records
    # Detect the heading row rather than relying on a grade-specific column count.
    header_row = None
    for candidate in range(min(5, len(raw))):
        labels = [
            "" if pd.isna(value) else " ".join(str(value).strip().lower().split())
            for value in raw.iloc[candidate].tolist()
        ]
        joined = " ".join(labels)
        if ("adm no" in joined or "admission" in joined) and "first name" in joined and "surname" in joined:
            header_row = candidate
            break

    if header_row is None:
        raise ValueError(f"Could not identify the student heading row in {sheet_name}.")

    max_row = header_row + 1
    data_start = header_row + 2

    if raw.shape[0] <= data_start or raw.shape[1] < 7:
        raise ValueError(f"{sheet_name} does not contain the expected student marks layout.")

    def cell_text(row, col):
        if col >= raw.shape[1] or pd.isna(raw.iloc[row, col]):
            return ""
        return " ".join(str(raw.iloc[row, col]).strip().split())

    # Student identity columns are consistent across all five grade sheets.
    data = pd.DataFrame(index=range(max(0, len(raw) - data_start)))
    data["ADM NO"] = raw.iloc[data_start:, 0].map(
        lambda x: "" if pd.isna(x) else str(x).strip().removesuffix(".0")
    ).reset_index(drop=True)
    if grade == "grade 10":
        data["FIRST NAME"] = raw.iloc[data_start:, 1].fillna("").astype(str).str.strip().reset_index(drop=True)
        data["SURNAME"] = raw.iloc[data_start:, 2].fillna("").astype(str).str.strip().reset_index(drop=True)
    else:
        data["FIRST NAME"] = raw.iloc[data_start:, 1].fillna("").astype(str).str.strip().reset_index(drop=True)
        data["SURNAME"] = raw.iloc[data_start:, 2].fillna("").astype(str).str.strip().reset_index(drop=True)
    data["AGE"] = raw.iloc[data_start:, 3].reset_index(drop=True)

    # Find the summary section (TOTAL / % / RANK or equivalent).
    summary_start = raw.shape[1]
    summary_labels = {"total", "percentage", "avg. %", "avg %", "average", "average %", "%", "rank", "position"}
    for col in range(4, raw.shape[1]):
        if cell_text(header_row, col).casefold() in summary_labels:
            summary_start = col
            break

    subject_map = {}
    detected_subjects = []
    aliases = {
        "health & family life education": "HFLE",
        "health and family life education": "HFLE",
        "human social biology": "Human & Social Biology",
        "human & social biology": "Human & Social Biology",
        "edpm": "EDPM",
    }
    for start_col in range(4, summary_start, 3):
        subject_heading = cell_text(header_row, start_col)
        if not subject_heading:
            continue
        subject = aliases.get(subject_heading.casefold(), subject_heading)
        # Preserve the sheet's actual subject names, with consistent title casing where possible.
        known = next((s for s in SUBJECTS if s.casefold() == subject.casefold()), subject)
        cw_name = f"{known}__RAW_CW"
        exam_name = f"{known}__RAW_EXAM"
        total_name = f"{known}__RAW_TOTAL"
        data[cw_name] = pd.to_numeric(raw.iloc[data_start:, start_col].reset_index(drop=True), errors="coerce")
        data[exam_name] = pd.to_numeric(raw.iloc[data_start:, start_col + 1].reset_index(drop=True), errors="coerce")
        data[total_name] = pd.to_numeric(raw.iloc[data_start:, start_col + 2].reset_index(drop=True), errors="coerce")
        subject_map[known] = (cw_name, exam_name, total_name)
        detected_subjects.append(known)

    if not subject_map:
        raise ValueError(f"No subject columns were detected in {sheet_name}.")

    # Import summary values from the worksheet where present.
    summary_cols = {}
    for col in range(summary_start, raw.shape[1]):
        label = cell_text(header_row, col).casefold()
        if label in {"total"}:
            summary_cols["total"] = col
        elif label in {"%", "percentage", "avg. %", "avg %", "average", "average %", "average percentage"}:
            summary_cols["average"] = col
        elif label in {"rank", "position"}:
            summary_cols["position"] = col

    for key, output_col in [
        ("total", "EXCEL_TOTAL_MARKS"),
        ("average", "EXCEL_AVERAGE_PERCENT"),
        ("position", "EXCEL_POSITION"),
    ]:
        if key in summary_cols:
            data[output_col] = pd.to_numeric(
                raw.iloc[data_start:, summary_cols[key]].reset_index(drop=True), errors="coerce"
            )

    # Behaviour columns are identified by their actual headings, wherever they occur.
    for col in range(summary_start + 1, raw.shape[1]):
        heading = cell_text(header_row, col)
        if not heading:
            continue
        for behaviour in BEHAVIOURS:
            if heading.casefold() == behaviour.casefold():
                data[behaviour] = raw.iloc[data_start:, col].reset_index(drop=True)
                break

    keep = (
        data["ADM NO"].astype(str).str.strip().ne("")
        | data["FIRST NAME"].astype(str).str.strip().ne("")
        | data["SURNAME"].astype(str).str.strip().ne("")
    )
    data = data.loc[keep].reset_index(drop=True)
    if data.empty:
        raise ValueError(f"No student records were found in {sheet_name}.")

    # Read raw coursework/exam maxima from the first subject's maxima row.
    raw_cw_max = safe_number(raw.iloc[max_row, 4]) if raw.shape[1] > 5 else None
    raw_exam_max = safe_number(raw.iloc[max_row, 5]) if raw.shape[1] > 5 else None
    raw_cw_max = raw_cw_max or 40.0
    raw_exam_max = raw_exam_max or 60.0

    return data, subject_map, raw_cw_max, raw_exam_max, len(detected_subjects)

def make_template():
    cols = ["ADM NO", "FIRST NAME", "SURNAME", "AGE"]
    for s in SUBJECTS:
        cols += [f"{s} - CW", f"{s} - Exam"]
    for b in BEHAVIOURS:
        cols.append(b)
    return pd.DataFrame(columns=cols)
 
def process_marks(df, subject_map, cw_weight, exam_weight, cw_max, exam_max):
    out = df.copy()

    for subject, columns in subject_map.items():

        if len(columns) == 3:
            cw_col, exam_col, total_col = columns
        else:
            cw_col, exam_col = columns
            total_col = None

        cw = pd.to_numeric(
            out[cw_col], errors="coerce"
        ) if cw_col else pd.Series([None] * len(out), index=out.index)

        exam = pd.to_numeric(
            out[exam_col], errors="coerce"
        ) if exam_col else pd.Series([None] * len(out), index=out.index)

        out[f"{subject}__CW"] = cw
        out[f"{subject}__Exam"] = exam

        # Use the existing Excel Total if available.
        if total_col and total_col in out.columns:
            total = pd.to_numeric(out[total_col], errors="coerce")
        else:
            total = (cw / cw_max * cw_weight) + (exam / exam_max * exam_weight)

        both_blank = cw.isna() & exam.isna()

        out[f"{subject}__Total"] = total.mask(both_blank)
        out[f"{subject}__Comment"] = out[f"{subject}__Total"].apply(get_comment)

    total_cols = [f"{s}__Total" for s in subject_map]

    calculated_total = out[total_cols].sum(axis=1, min_count=1)
    calculated_average = out[total_cols].mean(axis=1)

    # For Excel imports, retain the school's recorded total, percentage and rank.
    # Manual entries do not contain these fields and are calculated from subject marks.
    if "EXCEL_TOTAL_MARKS" in out.columns:
        excel_total = pd.to_numeric(out["EXCEL_TOTAL_MARKS"], errors="coerce")
        out["TOTAL_MARKS"] = excel_total.combine_first(calculated_total)
        excel_average = pd.to_numeric(out["EXCEL_AVERAGE_PERCENT"], errors="coerce")
        out["AVERAGE_PERCENT"] = excel_average.combine_first(calculated_average)
        excel_position = pd.to_numeric(out["EXCEL_POSITION"], errors="coerce")
        calculated_position = out["AVERAGE_PERCENT"].rank(
            method="min", ascending=False
        )
        out["POSITION"] = excel_position.combine_first(calculated_position).astype("Int64")
    else:
        out["TOTAL_MARKS"] = calculated_total
        out["AVERAGE_PERCENT"] = calculated_average
        out["POSITION"] = out["AVERAGE_PERCENT"].rank(
            method="min", ascending=False
        ).astype("Int64")

    return out

def make_report_pdf(student, subject_map, school_class, class_size, class_average,
                    academic_year, term, cw_weight, exam_weight, teacher_name,
                    principal_name, teacher_remark, principal_remark,
                    school_closure_date='', school_resumes_date='', logo_bytes=None,
                    report_subjects=None):
    """Create a report card showing only the selected subjects with marks for this student."""
    if report_subjects is None:
        report_subjects = list(subject_map.keys())

    # Never print a subject row for a student who has no marks in that subject.
    visible_subjects = []
    for subject in report_subjects:
        cw_value = student.get(f"{subject}__CW")
        exam_value = student.get(f"{subject}__Exam")
        total_value = student.get(f"{subject}__Total")
        has_mark = any(pd.notna(v) and str(v).strip() != "" for v in
                       (cw_value, exam_value, total_value))
        if has_mark:
            visible_subjects.append(subject)
    report_subjects = visible_subjects
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import legal
    from reportlab.lib import colors
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from pathlib import Path

    font_regular = Path(__file__).with_name("TimesNewRoman.ttf")
    font_bold = Path(__file__).with_name("TimesNewRoman-Bold.ttf")
    if font_regular.exists() and font_bold.exists():
        if "TimesNewRoman" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("TimesNewRoman", str(font_regular)))
            pdfmetrics.registerFont(TTFont("TimesNewRoman-Bold", str(font_bold)))
        regular_font, bold_font = "TimesNewRoman", "TimesNewRoman-Bold"
    else:
        regular_font, bold_font = "Times-Roman", "Times-Bold"

    buff = io.BytesIO()
    page_w, page_h = legal  # US Legal portrait: 8.5 × 14 inches
    c = canvas.Canvas(buff, pagesize=legal)
    left, right = 8*mm, page_w-8*mm
    width = right-left

    def y_from_top(mm_value):
        return page_h - mm_value

    def line(x1, top1, x2, top2, lw=0.45):
        c.setLineWidth(lw)
        c.setStrokeColor(colors.black)
        c.line(x1, y_from_top(top1), x2, y_from_top(top2))

    def rect(x, top, w, h, lw=0.45, fill=None):
        c.setLineWidth(lw)
        c.setStrokeColor(colors.black)
        if fill:
            c.setFillColor(fill)
            c.rect(x, y_from_top(top+h), w, h, stroke=1, fill=1)
        else:
            c.rect(x, y_from_top(top+h), w, h, stroke=1, fill=0)

    def txt(x, top, value, size=8.5, bold=False, align="left", color=colors.black):
        c.setFillColor(color)
        c.setFont(bold_font if bold else regular_font, size)
        yy = y_from_top(top) - size*0.82
        if align == "center":
            c.drawCentredString(x, yy, str(value))
        elif align == "right":
            c.drawRightString(x, yy, str(value))
        else:
            c.drawString(x, yy, str(value))

    def fit_text(value, max_width, start=8.5, minimum=6):
        value = str(value)
        size = start
        while size > minimum and c.stringWidth(value, regular_font, size) > max_width:
            size -= 0.25
        return size

    # Header with matching school crests, central school details and gold accents.
    logo_left = Path(__file__).with_name("west_side_logo_left.png")
    logo_right = Path(__file__).with_name("west_side_logo_right.png")
    if logo_bytes:
        try:
            c.drawImage(ImageReader(io.BytesIO(logo_bytes)), left+2*mm, y_from_top(34*mm),
                       width=30*mm, height=30*mm, preserveAspectRatio=True, mask="auto")
        except Exception:
            pass
    else:
        for logo_path, x in [(logo_left, left+2*mm), (logo_right, right-31*mm)]:
            if logo_path.exists():
                c.drawImage(str(logo_path), x, y_from_top(31*mm), width=29*mm, height=29*mm,
                            preserveAspectRatio=True, mask="auto")

    center_x = page_w/2
    txt(center_x, 5.5*mm, "WEST SIDE HIGH", 19, True, "center")
    txt(center_x, 11.5*mm, "STRENGTH IN KNOWLEDGE, POWER IN UNITY", 11.5, True, "center")
    txt(center_x, 16.5*mm, "LOT 12, A DEDWARD VILLAGE", 10, True, "center")
    txt(center_x, 20.5*mm, "WEST BANK BERBICE, GUYANA", 10, True, "center")
    txt(center_x, 24.5*mm, "WHATSAPP: [629-0797, 628-6767]", 9.5, True, "center")
    txt(center_x, 28.5*mm, "EMAIL: [WESTSIDEHIGH2025@GMAIL.COM]", 9.5, True, "center")
    txt(center_x, 34.0*mm, "Student Academic Report", 13, True, "center")

    # Academic year and term line.
    txt(left+8*mm, 41.0*mm, f"Academic Year: {academic_year}", 11, True, "left", colors.HexColor("#D5A51C"))
    txt(right-8*mm, 41.0*mm, term, 11, True, "right", colors.HexColor("#D5A51C"))

    # Student identity panels.
    top = 47*mm
    info_h = 23*mm
    left_w = 108*mm
    gap = 36*mm
    right_w = width-left_w-gap
    rect(left, top, left_w, info_h)
    rect(left+left_w+gap, top, right_w, info_h)
    for i in range(1,4):
        line(left, top+i*(23/4)*mm, left+left_w, top+i*(23/4)*mm)
    for i in range(1,3):
        line(left+left_w+gap, top+i*(23/3)*mm, right, top+i*(23/3)*mm)
    first = str(student.get("FIRST NAME","") or "").strip()
    surname = str(student.get("SURNAME","") or "").strip()
    adm = str(student.get("ADM NO","") or "").strip()
    avg = student.get("AVERAGE_PERCENT")
    pos = student.get("POSITION","")
    avg_text = f"{float(avg):.2f}%" if pd.notna(avg) else ""
    left_labels = [
        f"Name of Student:  {first} {surname}",
        f"ADMIN #:  {adm}",
        f"Student's Average %:  {avg_text}",
        f"Position in class:  {'' if pd.isna(pos) else pos}"
    ]
    for i, value in enumerate(left_labels):
        txt(left+1.2*mm, top+(i+0.5)*(23/4)*mm-1.2*mm, value, 11)
    right_labels = [
        f"Grade:  {school_class}",
        f"No. in class:  {class_size}",
        f"Class Average %:  {class_average:.2f}%" if pd.notna(class_average) else "Class Average %:"
    ]
    for i, value in enumerate(right_labels):
        txt(left+left_w+gap+1.2*mm, top+(i+0.5)*(23/3)*mm-1.0*mm, value, 11)

    # Marks table: same column order and proportions as supplied PDF.
    table_top = 74*mm
    header1, header2, body_h = 7.0*mm, 9.0*mm, 6.0*mm
    col_widths = [44*mm, 16*mm, 16*mm, 18*mm, 33*mm, width-127*mm]
    xs=[left]
    for w in col_widths:
        xs.append(xs[-1]+w)
    header_h=header1+header2
    rows = len(report_subjects) + 2
    table_h=header_h+rows*body_h
    rect(left, table_top, width, table_h)
    # Vertical rules: CW, Exam and Total share one merged "Marks" heading.
    line(xs[1], table_top, xs[1], table_top+table_h)
    line(xs[2], table_top+header1, xs[2], table_top+table_h)
    line(xs[3], table_top+header1, xs[3], table_top+table_h)
    line(xs[4], table_top, xs[4], table_top+table_h)
    line(xs[5], table_top, xs[5], table_top+table_h)
    line(xs[1], table_top+header1, xs[4], table_top+header1)
    line(left, table_top+header_h, right, table_top+header_h)
    # header labels
    txt((xs[0]+xs[1])/2, table_top+2.0*mm, "Subjects", 10.5, True, "center")
    txt((xs[1]+xs[4])/2, table_top+1.1*mm, "Marks", 11, True, "center")
    txt((xs[4]+xs[5])/2, table_top+3.1*mm, "Comment", 10.5, True, "center")
    txt((xs[5]+xs[6])/2, table_top+3.1*mm, "Subject Teacher", 10.5, True, "center")
    for j, label in enumerate(["CW","Exam","Total"], start=1):
        txt((xs[j]+xs[j+1])/2, table_top+header1+1.5*mm, label, 9.5, True, "center")
    txt((xs[1]+xs[2])/2, table_top+header1+5.0*mm, f"{cw_weight:g}", 9, True, "center", colors.green)
    txt((xs[2]+xs[3])/2, table_top+header1+5.0*mm, f"{exam_weight:g}", 9, True, "center", colors.blue)
    txt((xs[3]+xs[4])/2, table_top+header1+5.0*mm, "100", 9, True, "center", colors.darkred)


    for r, subject in enumerate(report_subjects):
        row_top = table_top + header_h + r * body_h
        line(left, row_top + body_h, right, row_top + body_h)

        cw = student.get(f"{subject}__CW")
        exam = student.get(f"{subject}__Exam")
        total = student.get(f"{subject}__Total")
        comment = student.get(f"{subject}__Comment", "")

        # Excel import: show CW and Exam exactly as entered in Excel.
        # Manual entry: preserve the existing weighted display.
        subject_columns = subject_map.get(subject, ())
        if len(subject_columns) == 3:
            cw_display = float(cw) if pd.notna(cw) else None
            exam_display = float(exam) if pd.notna(exam) else None
        else:
            raw_cw_max = float(st.session_state.get("raw_cw_max", 30))
            raw_exam_max = float(st.session_state.get("raw_exam_max", 70))

            cw_display = (
                float(cw) / raw_cw_max * cw_weight
                if pd.notna(cw) else None
            )
            exam_display = (
                float(exam) / raw_exam_max * exam_weight
                if pd.notna(exam) else None
            )

        vals = [
            subject,
            "" if cw_display is None else f"{cw_display:g}",
            "" if exam_display is None else f"{exam_display:g}",
            "" if pd.isna(total) else f"{float(total):g}",
            "" if pd.isna(comment) or not comment else str(comment),
            ""
        ]

        txt(xs[0] + 1.0*mm, row_top + 1.25*mm, vals[0], 11)

        mark_colors = {1: colors.green, 2: colors.blue, 3: colors.darkred}
        for j in range(1, 6):
            is_mark_value = j in (1, 2, 3)
            txt(
                (xs[j] + xs[j+1])/2,
                row_top + 1.0*mm,
                vals[j],
                11 if is_mark_value else 10,
                is_mark_value,
                "center",
                mark_colors.get(j, colors.black)
            )

    # Total and percentage summary rows.
    summary_top = table_top + header_h + len(report_subjects) * body_h
    line(left, summary_top+body_h, xs[4], summary_top+body_h)
    txt(left+1*mm, summary_top+1.25*mm, "Total", 11, True)
    total_marks=student.get("TOTAL_MARKS")
    txt((xs[3]+xs[4])/2, summary_top+1.25*mm, "" if pd.isna(total_marks) else f"{float(total_marks):.1f}", 10, True, "center")
    txt(left+1*mm, summary_top+body_h+1.0*mm, "Percentage", 10, True)
    txt((xs[3]+xs[4])/2, summary_top+body_h+1.0*mm, avg_text, 10, True, "center")

    # Remarks and signature table.
    remarks_top=table_top+table_h+3.5*mm
    remarks_h=22*mm
    rect(left, remarks_top, width, remarks_h)
    line(left, remarks_top+5*mm, right, remarks_top+5*mm)
    line(left, remarks_top+10*mm, right, remarks_top+10*mm)
    line(left+width/2, remarks_top+5*mm, left+width/2, remarks_top+remarks_h)
    line(left+width/4, remarks_top+10*mm, left+width/4, remarks_top+remarks_h)
    line(left+3*width/4, remarks_top+10*mm, left+3*width/4, remarks_top+remarks_h)
    txt(page_w/2, remarks_top+1.4*mm, "Remarks and Signature", 11, True, "center")
    txt(left+width/4, remarks_top+6.2*mm, "Class Teacher", 10, True, "center")
    txt(left+3*width/4, remarks_top+6.2*mm, "Principal", 10, True, "center")
    txt(left+width/8, remarks_top+11.2*mm, "Remark", 9.5, True, "center")
    txt(left+3*width/8, remarks_top+11.2*mm, "Signature", 9.5, True, "center")
    txt(left+5*width/8, remarks_top+11.2*mm, "Remark", 9.5, True, "center")
    txt(left+7*width/8, remarks_top+11.2*mm, "Signature", 9.5, True, "center")
    default_remark=get_comment(avg) if pd.notna(avg) else ""
    txt(left+width/8, remarks_top+16.2*mm, teacher_remark or default_remark, 9, False, "center")
    txt(left+3*width/8, remarks_top+16.2*mm, teacher_name or "", 8, False, "center")
    txt(left+5*width/8, remarks_top+16.2*mm, principal_remark or default_remark, 9, False, "center")
    txt(left+7*width/8, remarks_top+16.2*mm, principal_name or "", 8, False, "center")

    # Bottom: behavioural assessment on left; profiles and important dates on right.
    bottom_top=remarks_top+remarks_h+2.0*mm
    beh_w=104*mm
    right_x=left+beh_w+9*mm
    right_w=right-right_x
    beh_row_h=5.0*mm
    beh_h=(len(BEHAVIOURS)+1)*beh_row_h
    rect(left, bottom_top, beh_w, beh_h)
    line(left, bottom_top+beh_row_h, left+beh_w, bottom_top+beh_row_h)
    line(left+beh_w-32*mm, bottom_top+beh_row_h, left+beh_w-32*mm, bottom_top+beh_h)
    txt(left+beh_w/2, bottom_top+1.2*mm, "Behavioural Assessment", 11, True, "center")
    for i, behaviour in enumerate(BEHAVIOURS):
        row_top=bottom_top+(i+1)*beh_row_h
        if i < len(BEHAVIOURS)-1:
            line(left, row_top+beh_row_h, left+beh_w, row_top+beh_row_h)
        txt(left+1*mm, row_top+1.2*mm, behaviour, 10.5)
        val=student.get(behaviour)
        if pd.notna(val):
            txt(left+beh_w-16*mm, row_top+1.2*mm, str(val), 9, True, "center")

    # Behaviour profile key.
    prof_top=bottom_top
    prof_h=5.0*mm
    rect(right_x, prof_top, right_w, prof_h*6)
    line(right_x, prof_top+prof_h, right_x+right_w, prof_top+prof_h)
    line(right_x+right_w*0.48, prof_top+prof_h, right_x+right_w*0.48, prof_top+prof_h*6)
    txt(right_x+right_w/2, prof_top+1.2*mm, "Behavioural Assessment Profiles", 11, True, "center")
    for i, rating in enumerate([5,4,3,2,1]):
        row_top=prof_top+(i+1)*prof_h
        if i < 4:
            line(right_x, row_top+prof_h, right_x+right_w, row_top+prof_h)
        txt(right_x+right_w*0.24, row_top+1.3*mm, rating, 10.5, True, "center")
        txt(right_x+right_w*0.50+1*mm, row_top+1.3*mm, RATING_LABELS[rating], 10.5)

    # Important dates box: separate School Closure and School Resumes into distinct rows.
    dates_top = prof_top + 35*mm
    dates_h = 19*mm  # Increased box height while keeping the existing font size.
    rect(right_x, dates_top, right_w, dates_h)
    line(right_x, dates_top+5*mm, right_x+right_w, dates_top+5*mm)
    line(right_x, dates_top+12*mm, right_x+right_w, dates_top+12*mm)
    line(right_x+right_w*0.62, dates_top+5*mm,
         right_x+right_w*0.62, dates_top+dates_h)
    txt(right_x+right_w/2, dates_top+1.2*mm, "Important Dates", 11, True, "center")

    # First row: School Closure
    txt(right_x+1*mm, dates_top+6.3*mm, "School Closure", 10.5)
    txt(right_x+right_w*0.62+1*mm, dates_top+6.3*mm,
        school_closure_date or "", 10.5)

    # Second row: School Resumes
    txt(right_x+1*mm, dates_top+13.3*mm, "School Resumes", 10.5)
    txt(right_x+right_w*0.62+1*mm, dates_top+13.3*mm,
        school_resumes_date or "", 10.5)

    c.showPage()
    c.save()
    return buff.getvalue()

st.title("🎓 West Side High — Student Report Card System")
st.caption("Upload any Grade 7–11 marks worksheet, review results, and generate individual or class PDF report cards.")

with st.sidebar:
    st.header("Report settings")
    school_class = st.text_input("Class / Grade", value=st.session_state.get("school_class", "Grade 8"))
    class_size = st.number_input("No. in Class", min_value=1, max_value=500, value=int(st.session_state.get("class_size", 20)), step=1)
    academic_year = st.text_input("Academic Year", value="2026–2027")
    term = st.selectbox("Term", ["Term One (1)", "Term Two (2)", "Term Three (3)"])
    st.divider()
    st.subheader("Mark weighting")
    cw_weight = st.number_input("Coursework weighting (%)", min_value=0, max_value=100, value=40)
    exam_weight = st.number_input("Examination weighting (%)", min_value=0, max_value=100, value=60)
    cw_max = st.number_input("Maximum raw coursework mark (manual entry)", min_value=1, max_value=1000, value=30)
    exam_max = st.number_input("Maximum raw examination mark (manual entry)", min_value=1, max_value=1000, value=70)
    if cw_weight + exam_weight != 100:
        st.error("Coursework and examination weightings must add up to 100%.")
    st.divider()
    teacher_name = st.text_input("Class teacher name")
    principal_name = st.text_input("Principal name")
    teacher_remark = st.text_input("Class teacher remark (optional)")
    principal_remark = st.text_input("Principal remark (optional)")
    school_closure_date = st.text_input("School closure date (e.g. 18-Dec-26)")
    school_resumes_date = st.text_input("School resumes date (e.g. 01-Apr-27)")
    logo_file = st.file_uploader("Optional school logo", type=["png", "jpg", "jpeg"])

tab_upload, tab_manual, tab_reports = st.tabs(["1. Upload Excel", "2. Manual entry", "3. Reports"])

if "students" not in st.session_state:
    st.session_state.students = None
if "subject_map" not in st.session_state:
    st.session_state.subject_map = {}

with tab_upload:
    st.subheader("Upload a West Side High marks workbook")
    st.write("Select any grade worksheet from the workbook: Grade 7, Grade 8, Grade 9, Grade 10 or Grade 11.")
    uploaded = st.file_uploader("Choose Excel workbook", type=["xlsx", "xls"], key="excel_upload")
    if uploaded:
        try:
            xls = pd.ExcelFile(uploaded)
            available_grades = [name for name in xls.sheet_names if str(name).strip().casefold() in
                                {"grade 7", "grade 8", "grade 9", "grade 10", "grade 11"}]
            if available_grades:
                selected_sheet = st.selectbox("Select the grade worksheet to import", available_grades,
                                              index=available_grades.index("Grade 8") if "Grade 8" in available_grades else 0)
                raw_preview = pd.read_excel(uploaded, sheet_name=selected_sheet, header=None, dtype=object)
                st.success(f"Found the '{selected_sheet}' worksheet.")
                st.caption("Preview of the selected worksheet:")
                st.dataframe(raw_preview.iloc[:6, :min(16, raw_preview.shape[1])],
                             use_container_width=True, hide_index=True)
                st.info("Coursework, examination marks and subject totals are imported as recorded. Where the worksheet contains class total, percentage and rank columns, those recorded values are retained.")

                st.markdown("### Export report cards for the whole school")
                st.write(
                    "This creates one ZIP file with a separate folder for each grade. "
                    "Each student receives an individual PDF report card inside the correct grade folder."
                )
                if st.button(
                    "Generate individual report cards for ALL grades (ZIP)",
                    type="primary",
                    disabled=(cw_weight + exam_weight != 100),
                    key="generate_all_grade_zip"
                ):
                    try:
                        zip_buffer = io.BytesIO()
                        logo_bytes = logo_file.getvalue() if logo_file else None
                        exported_count = 0
                        with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                            for grade_sheet in available_grades:
                                uploaded.seek(0)
                                grade_data, grade_subject_map, grade_cw_max, grade_exam_max, _ = import_west_side_log(
                                    uploaded, cw_weight, exam_weight, grade_sheet
                                )
                                grade_students = process_marks(
                                    grade_data, grade_subject_map, cw_weight, exam_weight,
                                    grade_cw_max, grade_exam_max
                                )
                                grade_students = grade_students.copy()
                                grade_students["AVERAGE_PERCENT"] = pd.to_numeric(
                                    grade_students["AVERAGE_PERCENT"], errors="coerce"
                                )
                                grade_valid_avg = grade_students["AVERAGE_PERCENT"].dropna()
                                grade_average = (
                                    grade_valid_avg.mean() if len(grade_valid_avg) else float("nan")
                                )
                                grade_size = len(grade_students)
                                grade_subjects = list(grade_subject_map.keys())
                                used_names = set()

                                for _, grade_student in grade_students.iterrows():
                                    pdf_bytes = make_report_pdf(
                                        grade_student, grade_subject_map, grade_sheet,
                                        grade_size, grade_average, academic_year, term,
                                        int(cw_weight), int(exam_weight), teacher_name,
                                        principal_name, teacher_remark, principal_remark,
                                        school_closure_date, school_resumes_date,
                                        logo_bytes, report_subjects=grade_subjects
                                    )
                                    adm = str(grade_student.get("ADM NO", "") or "").strip()
                                    first = str(grade_student.get("FIRST NAME", "") or "").strip()
                                    surname = str(grade_student.get("SURNAME", "") or "").strip()
                                    base_name = re.sub(
                                        r"[^A-Za-z0-9_-]+", "_",
                                        "_".join(part for part in [adm, surname, first] if part)
                                    ).strip("_") or f"student_{exported_count + 1}"
                                    filename = f"{base_name}.pdf"
                                    suffix = 2
                                    while filename.casefold() in used_names:
                                        filename = f"{base_name}_{suffix}.pdf"
                                        suffix += 1
                                    used_names.add(filename.casefold())
                                    zf.writestr(f"{grade_sheet}/{filename}", pdf_bytes)
                                    exported_count += 1

                        zip_buffer.seek(0)
                        st.success(
                            f"Prepared {exported_count} individual report cards across "
                            f"{len(available_grades)} grade folders."
                        )
                        st.download_button(
                            "Download all individual report cards (ZIP)",
                            data=zip_buffer.getvalue(),
                            file_name=f"West_Side_High_Report_Cards_{term.replace(' ', '_')}.zip",
                            mime="application/zip",
                            type="primary",
                            key="download_all_grade_zip"
                        )
                    except Exception as e:
                        st.error(f"Could not generate the school report-card folders: {e}")

                if st.button(f"Import {selected_sheet} and calculate report cards", type="primary",
                             disabled=(cw_weight + exam_weight != 100)):
                    data, subject_map, cw_max_detected, exam_max_detected, subject_count = import_west_side_log(
                        uploaded, cw_weight, exam_weight, selected_sheet
                    )
                    st.session_state.students = process_marks(
                        data, subject_map, cw_weight, exam_weight,
                        cw_max_detected, exam_max_detected
                    )
                    st.session_state.subject_map = subject_map
                    st.session_state.raw_cw_max = cw_max_detected
                    st.session_state.raw_exam_max = exam_max_detected
                    st.session_state.imported_grade = selected_sheet
                    st.session_state.school_class = selected_sheet
                    st.session_state.class_size = len(data)
                    st.success(
                        f"Imported {len(data)} students from {selected_sheet} and detected {subject_count} subjects. "
                        f"Raw marks: CW /{cw_max_detected:g}, Exam /{exam_max_detected:g}."
                    )
            else:
                st.warning("No Grade 7–11 worksheets were found in this workbook.")
                st.write("Available worksheets:", ", ".join(xls.sheet_names))
        except Exception as e:
            st.error(f"Could not import this workbook: {e}")

with tab_manual:
    st.subheader("Manual student entry")
    st.info("Use this option if you want to enter student records directly instead of uploading Excel.")
    manual_file = st.file_uploader("Upload a CSV prepared from your marks log (optional)", type=["csv"], key="manual_csv")
    if manual_file:
        st.session_state.manual_df = pd.read_csv(manual_file)
    if "manual_df" not in st.session_state:
        st.session_state.manual_df = pd.DataFrame([
            {"ADM NO": "", "FIRST NAME": "", "SURNAME": "", **{f"{s} - CW": None for s in SUBJECTS},
             **{f"{s} - Exam": None for s in SUBJECTS}, **{b: None for b in BEHAVIOURS}}
        ])
    edited = st.data_editor(st.session_state.manual_df, num_rows="dynamic", use_container_width=True, key="manual_editor")
    if st.button("Calculate manual entries", type="primary", disabled=(cw_weight+exam_weight != 100)):
        mp = {}
        for s in SUBJECTS:
            c, e = f"{s} - CW", f"{s} - Exam"
            if c in edited.columns or e in edited.columns:
                mp[s] = (c if c in edited.columns else None, e if e in edited.columns else None)
        clean = edited.rename(columns={"ADM NO":"ADM NO", "FIRST NAME":"FIRST NAME", "SURNAME":"SURNAME"}).copy()
        for b in BEHAVIOURS:
            if b not in clean.columns:
                clean[b] = None
        st.session_state.students = process_marks(clean, mp, cw_weight, exam_weight, cw_max, exam_max)
        st.session_state.subject_map = mp
        st.success("Manual entries calculated.")

with tab_reports:
    st.subheader("Class results and report cards")
    students = st.session_state.students
    if students is None or students.empty:
        st.warning("Upload your Excel log or enter students manually to view results.")
    else:
        # Preserve imported Excel rankings; calculate rankings only for manual-entry records.
        students = students.copy()
        students["AVERAGE_PERCENT"] = pd.to_numeric(students["AVERAGE_PERCENT"], errors="coerce")
        if "EXCEL_POSITION" not in students.columns:
            students["POSITION"] = students["AVERAGE_PERCENT"].rank(
                method="min", ascending=False
            ).astype("Int64")
        st.session_state.students = students
        valid_avg = students["AVERAGE_PERCENT"].dropna()
        class_average = valid_avg.mean() if len(valid_avg) else float("nan")
        available_subjects = list(st.session_state.subject_map.keys())
        st.markdown("**Subject filter for report cards**")
        selected_subjects = st.multiselect(
            "Choose the subjects that may appear on report cards",
            options=available_subjects,
            default=available_subjects,
            help="A subject will only print for an individual student if that student has a CW, Exam or Total mark recorded. Untaken subjects with blank marks are automatically hidden."
        )
        if not selected_subjects:
            st.warning("Select at least one subject before generating report cards.")

        st.caption(f"Class: {school_class}  |  No. in Class: {class_size}  |  Subjects available: {len(available_subjects)}")
        a, b, c = st.columns(3)
        a.metric("Students with results", len(valid_avg))
        b.metric("Class average", f"{class_average:.2f}%" if pd.notna(class_average) else "—")
        c.metric("Highest average", f"{valid_avg.max():.2f}%" if len(valid_avg) else "—")
        st.markdown("**Class ranking**")
        ranking_cols = [c for c in ["POSITION", "ADM NO", "FIRST NAME", "SURNAME", "AVERAGE_PERCENT"] if c in students.columns]
        ranking = students[ranking_cols].sort_values(["POSITION", "SURNAME", "FIRST NAME"], na_position="last")
        st.dataframe(ranking, use_container_width=True, hide_index=True)
        st.download_button("Download class ranking (CSV)", ranking.to_csv(index=False).encode("utf-8"),
                           file_name="west_side_class_ranking.csv", mime="text/csv")
        st.divider()
        choices = students.index.tolist()
        labels = {i: f"{students.loc[i].get('ADM NO','')} — {students.loc[i].get('FIRST NAME','')} {students.loc[i].get('SURNAME','')}" for i in choices}
        selected_idx = st.selectbox("Select student for report card", choices, format_func=lambda x: labels[x])
        student = students.loc[selected_idx]
        st.write(f"**Position:** {student.get('POSITION','—')}  |  **Average:** {student.get('AVERAGE_PERCENT', float('nan')):.2f}%")
        pdf = make_report_pdf(
            student, st.session_state.subject_map, school_class, int(class_size), class_average,
            academic_year, term, int(cw_weight), int(exam_weight), teacher_name,
            principal_name, teacher_remark, principal_remark, school_closure_date, school_resumes_date,
            logo_file.getvalue() if logo_file else None,
            report_subjects=selected_subjects
        ) if selected_subjects else None
        st.download_button(
            "Download this student's report card (PDF)", pdf,
            file_name=f"report_card_{student.get('ADM NO','student')}.pdf",
            mime="application/pdf", type="primary", disabled=pdf is None
        )
        if st.button("Prepare PDF report cards for the entire class", disabled=not selected_subjects):
            try:
                from pypdf import PdfWriter, PdfReader
                writer = PdfWriter()
                for _, row in students.iterrows():
                    one_pdf = make_report_pdf(
                        row, st.session_state.subject_map, school_class, int(class_size),
                        class_average, academic_year, term, int(cw_weight), int(exam_weight),
                        teacher_name, principal_name, teacher_remark, principal_remark,
                        school_closure_date, school_resumes_date,
                        logo_file.getvalue() if logo_file else None,
                        report_subjects=selected_subjects
                    )
                    reader = PdfReader(io.BytesIO(one_pdf))
                    for page in reader.pages:
                        writer.add_page(page)
                combined = io.BytesIO()
                writer.write(combined)
                st.download_button("Download all class report cards (PDF)", combined.getvalue(),
                                   file_name="west_side_class_report_cards.pdf", mime="application/pdf")
            except Exception as e:
                st.error(f"Could not prepare the combined PDF: {e}")
