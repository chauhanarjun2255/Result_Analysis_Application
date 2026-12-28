import math
import re
import pandas as pd
from xlrd import sheet
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

# Excel sheet names cannot contain these characters and must be 31 chars or less.
INVALID_SHEET_NAME_CHARS = set(r'[]:*?/\\')

# Clean values before writing to Excel
def sanitize_excel_value(val):
    """
        Cleans values before writing to Excel.
        - Replaces NaN, None, or empty values with an empty string.
        - Handles invalid float values like NaN or infinity.
    """
    if pd.isna(val):
        return "" # Replace NaN with empty string
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return "" # Replace inf with empty string
    return val

def get_excel_width(values, header=None, padding=2):
    """
        Calculates dynamic column width based on content length.
            Args:
                - values (list): Column values
                - header (str): Column header
                - padding (int): Extra spacing for readability
    """
    text_values = [str(v) for v in values if v not in (None, "")]
    if header is not None:
        text_values.append(str(header))
    if not text_values:
        return padding
    return max(len(v) for v in text_values) + padding


def build_college_title(students):
    """Build a college heading from the input file's instname and instcode."""
    if not students:
        return "Government Engineering College, Dahod"

    institution_name = str(
        sanitize_excel_value(getattr(students[0], "institution_name", ""))
    ).strip().title()
    institution_code = str(
        sanitize_excel_value(getattr(students[0], "institution_code", ""))
    ).strip()

    if institution_name and institution_code:
        return f"{institution_name} (College Code: {institution_code})"
    if institution_name:
        return institution_name
    if institution_code:
        return f"College Code: {institution_code}"
    return "Government Engineering College, Dahod"

# Convert number to ordinal (1 → 1st, 2 → 2nd)
def ordinal_label(number):
    """
    Converts a number into ordinal form.
        - Example: 1 → 1st, 2 → 2nd, 3 → 3rd etc.
    """
    mapping = {
        1: "1st",
        2: "2nd",
        3: "3rd",
        4: "4th",
    }
    return mapping.get(number, f"{number}th")

def get_year_label(semester):
    """
    Converts semester number into academic year label.
        - Example: Sem 1 → 1st Year, Sem 3 → 2nd Year etc.
    """
    try:
        semester = int(semester)
    except (TypeError, ValueError):
        return ""

    year_number = math.ceil(semester / 2)
    return ordinal_label(year_number)

def get_semester_display(semester):
    """
    Formats semester for display (removes decimals or invalid formats).
    """
# Format semester label (e.g., 1 → 1st)
def get_semester_label(semester):
    """
    Converts semester number into ordinal label.
        - Example: 1 → 1st, 2 → 2nd etc
    """
    try:
        semester_number = int(float(semester))
    except (TypeError, ValueError):
        semester_text = str(semester).strip()
        return semester_text

    return f"{semester_number}{ordinal_label(semester_number)[-2:]}"


def build_report_title(students, selected_department=None):
    """
    Builds main report title using student data and selected department.
        - Format: B.E. 2nd Year (3rd SEM) COMPUTER ENGINEERING
        Args:
            - students (list): Student objects
            - selected_department (str): Optional department override
    """
    if not students:
        if selected_department:
            return f"B.E. {selected_department}"
        return "B.E. COMPUTER ENGINEERING"

    semester = sanitize_excel_value(getattr(students[0], "sem", ""))
    semester_display = get_semester_label(semester)
    branch = sanitize_excel_value(getattr(students[0], "branch", "")).strip()
    department = (selected_department or "").strip()
    year_label = get_year_label(semester)

     # Title formatting conditions
    if year_label and semester_display and department:
        return f"B.E. {year_label} Year( {semester_display} SEM) {department}"

    if year_label and semester_display:
        return f"B.E. {year_label} Year( {semester_display} SEM) {branch}"

    if branch:
        return f"B.E. {branch}"

    return "B.E."

def build_subject_sheet_title(students, selected_department=None):
    """
        Builds subject sheet title.
            Args:
                - students (list): Student objects
                - selected_department (str): Selected department
    """
    department = (selected_department or "").strip()
    year_label = ""
    branch = ""

    if students:
        semester = sanitize_excel_value(getattr(students[0], "sem", ""))
        year_label = get_year_label(semester)
        branch = sanitize_excel_value(getattr(students[0], "branch", "")).strip()

    department_name = department or branch or "COMPUTER ENGINEERING"

    if year_label:
        return f"B.E. {department_name} {year_label} Year"

    return f"B.E. {department_name}"

def build_session_title(students):
    """
    Builds session title based on semester and academic year (Odd/Even semester).
        - Example: RESULT ANALYSIS (Odd Semester 2024-25)
        Args:
            - students (list): Student objects
    """
    academic_year = ""
    semester = ""

    if students:
        academic_year = sanitize_excel_value(getattr(students[0], "ay", "")).strip()
        semester = sanitize_excel_value(getattr(students[0], "sem", ""))

    term = "Semester"
    try:
        if int(semester) % 2 == 1:
            term = "Odd Semester"
        else:
            term = "Even Semester"
    except (TypeError, ValueError):
        pass

    if academic_year:
        return f"RESULT ANALYSIS({term} {academic_year})"

    return f"RESULT ANALYSIS({term})"

# Write blank row with formatting and optional height
def write_blank_row(worksheet, row, start_col, end_col, cell_format, height=None):
    """
        Writes a blank formatted row in Excel.
        Args:
            - worksheet: Excel worksheet object
            - row (int): Row index
            - start_col (int): Start column
            - end_col (int): End column
            - cell_format: Excel format
            - height (int): Optional row height
    """
    for col in range(start_col, end_col + 1):
        worksheet.write_blank(row, col, None, cell_format)
    if height is not None:
        worksheet.set_row(row, height)

# Merge header cells vertically with specified text and format
def merge_header_cell(worksheet, first_row, last_row, col, text, fmt):
    """
        Merges cells vertically for header display.
        Args:
            - worksheet: Excel worksheet
            - first_row (int)
            - last_row (int)
            - col (int)
            - text (str)
            - fmt: Cell format
    """
    worksheet.merge_range(first_row, col, last_row, col, text, fmt)

def build_unique_sheet_name(raw_name, used_names):
    """
        Generates a valid and unique Excel sheet name.
        - Removes invalid characters
        - Limits length to 31 characters
        - Adds suffix if duplicate
    """
    sheet_name = "".join("_" if ch in INVALID_SHEET_NAME_CHARS else ch for ch in str(raw_name).strip())
    # Remove extra spaces and ensure non-empty name
    sheet_name = " ".join(sheet_name.split()) or "Subject"
    
    # Excel sheet name max length = 31 characters
    base_name = sheet_name[:31]
    candidate = base_name
    suffix = 1

    # Ensure uniqueness by appending suffix (_1, _2, ...)
    while candidate in used_names:
        suffix_text = f"_{suffix}"
        candidate = f"{base_name[:31 - len(suffix_text)]}{suffix_text}"
        suffix += 1

    used_names.add(candidate)
    return candidate

def normalize_subject_name(subject_name):
    """
    Normalizes subject name by removing extra spaces.
    """
    # Clean subject name by removing extra spaces and handling NaN values
    return " ".join(str(sanitize_excel_value(subject_name)).split()).strip()

def build_subject_sheet_name(subject_name):
    """
        Converts subject name into short sheet name.
            - Example: Mathematics → MATH, Data Structures → DS etc.
    """
    # Normalize subject name for consistent processing
    normalized_name = normalize_subject_name(subject_name)
    # Default fallback name
    if not normalized_name:
        return "Subject"

    # Replace spaces around hyphen (e.g., "Math - 1" → "Math-1")
    compact_name = re.sub(r"\s*-\s*", "-", normalized_name)
    upper_name = compact_name.upper()

    # Special handling for Mathematics
    if upper_name == "MATHEMATICS":
        return "MATH"

    # Handle Mathematics variations (e.g., Mathematics-2 → MATH-2)
    if upper_name.startswith("MATHEMATICS-"):
        suffix = compact_name[len("Mathematics"):].upper()
        return f"MATH{suffix}"

    # Handle Mathematics variations (e.g., Mathematics-2 → MATH-2)
    words = re.findall(r"[A-Za-z0-9]+", normalized_name)
    
     # If single word, return as is
    if len(words) <= 1:
        return compact_name

    # Ignore common connector words
    ignored_words = {"AND", "OF"}
    abbreviation_parts = []

    for word in words:
        upper_word = word.upper()
        
        # Skip ignored words
        if upper_word in ignored_words:
            continue

        # Keep full word if short or numeric/roman numeral
        if len(upper_word) == 1 or upper_word.isdigit() or re.fullmatch(r"[IVXLCDM]+", upper_word):
            abbreviation_parts.append(upper_word)
        else:
            # Otherwise take first letter
            abbreviation_parts.append(upper_word[0])

    short_name = "".join(abbreviation_parts).strip()
    
    # Return abbreviation
    return short_name or compact_name

def subject_sheet_display_value(value):
    """
        Formats subject sheet values.
            - Converts empty values to 'NA'
    """
    # Replace empty values (Cell) with "NA" for better readability in subject sheet
    cleaned_value = sanitize_excel_value(value)
    return "NA" if cleaned_value == "" else cleaned_value

def build_subject_detail_rows(students, subject_name):
    """
        Builds DataFrame for subject-wise student details.
        Includes:
            - Enrollment number
            - Name
            - Theory & Practical grades
            - Total grade
            - Result
            
        Args:
            - students (list)
            - subject_name (str)
    """
    # Normalize subject name for matching
    normalized_subject_name = normalize_subject_name(subject_name)
    rows = []

    for index, student in enumerate(students, start=1):
        matched_course = None
        
        # Find matching subject in student's course list
        for course in getattr(student, "courses", []):
            if normalize_subject_name(course) == normalized_subject_name:
                matched_course = course
                break

        # Skip if subject not found for student
        if not matched_course:
            continue

        # Get grades and ensure fixed length (7 fields)
        grades = list(getattr(student, "grades", {}).get(matched_course, []))
        grades += [""] * (7 - len(grades))
        
        # Extract grade components
        theory_pe, theory_ese, theory_total, practical_pa, practical_ese, practical_total, overall_grade = (
            sanitize_excel_value(value) for value in grades[:7]
        )

        # Append row data
        rows.append({
            "Sr. No.": index,
            "EN. NO.": sanitize_excel_value(getattr(student, "enroll", "")),
            "NAME": sanitize_excel_value(getattr(student, "name", "")),
            "PE (M)": subject_sheet_display_value(theory_pe),
            "ESE (E)": subject_sheet_display_value(theory_ese),
            "Theory Total": subject_sheet_display_value(theory_total),
            "PA (I)": subject_sheet_display_value(practical_pa),
            "ESE (V)": subject_sheet_display_value(practical_ese),
            "Practical Total": subject_sheet_display_value(practical_total),
            "Total Grade": subject_sheet_display_value(overall_grade),
            "RESULT": sanitize_excel_value(getattr(student, "result", "")),
        })

    # Return DataFrame for subject sheet
    return pd.DataFrame(rows)

def write_subject_sheet(
    workbook,
    subject_name,
    subject_detail_df,
    used_sheet_names,
    subject_sheet_title,
    college_title,
    academic_year="",
    selected_faculty=None,
):
    """
        Creates a detailed Excel sheet for a single subject.
        Includes:
            - Header (college, subject, faculty)
            - Student marks table
            - Grade distribution summary
        
        Args:
            - workbook: Excel workbook object
            - subject_name (str)
            - subject_detail_df (DataFrame)
            - used_sheet_names (set)
            - subject_sheet_title (str)
            - academic_year (str)
            - selected_faculty (str)
    """
    worksheet = workbook.add_worksheet(build_unique_sheet_name(build_subject_sheet_name(subject_name), used_sheet_names))

    title_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 14,
        "align": "center",
        "valign": "vcenter",
    })
    subtitle_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 14,
        "align": "center",
        "valign": "vcenter",
    })
    faculty_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 14,
        "align": "center",
        "valign": "vcenter",
    })
    table_header_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 12,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    data_cell_format = workbook.add_format({
        "font_name": "Arial",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    fail_format = workbook.add_format({
        "bg_color": "#FFC7CE",
        "font_color": "#9C0006",
        "font_name": "Calibri",
        "font_size": 9,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    name_cell_format = workbook.add_format({
        "font_name": "Arial",
        "font_size": 10,
        "align": "left",
        "valign": "vcenter",
        "border": 1,
    })
    title_cell_format = workbook.add_format({
        "bold": True,
        "font_name": "Arial",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    component_header_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    summary_group_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    summary_title_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 12,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    summary_label_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })

    data_columns = [
        "Sr. No.",
        "EN. NO.",
        "NAME",
        "PE (M)",
        "ESE (E)",
        "Theory Total",
        "PA (I)",
        "ESE (V)",
        "Practical Total",
        "Total Grade",
    ]
    has_faculty = bool(selected_faculty and selected_faculty.strip())
    title_merge_last_col = len(data_columns) - 1
    header_group_row = 7 if has_faculty else 6
    header_top_row = 8 if has_faculty else 7
    header_bottom_row = 9 if has_faculty else 8
    data_start_row = 10 if has_faculty else 9
    last_data_row = data_start_row + len(subject_detail_df) - 1

    worksheet.set_zoom(90)
    worksheet.repeat_rows(1, header_bottom_row)
    worksheet.fit_to_pages(1, 0)
    worksheet.set_landscape()
    worksheet.set_margins(0.71, 0.71, 0.75, 0.75)

    worksheet.merge_range(1, 0, 1, title_merge_last_col, college_title, title_format)
    worksheet.merge_range(2, 0, 2, title_merge_last_col, subject_sheet_title, subtitle_format)
    worksheet.merge_range(3, 0, 3, title_merge_last_col, normalize_subject_name(subject_name), subtitle_format)
    academic_year_text = f"Academic Year : {academic_year}".strip() if academic_year else "Academic Year"
    worksheet.merge_range(4, 0, 4, title_merge_last_col, academic_year_text, faculty_format)
    if has_faculty:
        worksheet.merge_range(5, 0, 5, title_merge_last_col, f"Faculty: {selected_faculty.strip()}", faculty_format)

    merge_header_cell(worksheet, header_group_row, header_bottom_row, 0, "Sr.No", table_header_format)
    merge_header_cell(worksheet, header_group_row, header_bottom_row, 1, "Enrollment\nNo.", table_header_format)
    merge_header_cell(worksheet, header_group_row, header_bottom_row, 2, "Name", table_header_format)
    worksheet.merge_range(header_group_row, 3, header_group_row, 5, "Theory Grade", title_cell_format)
    worksheet.merge_range(header_group_row, 6, header_group_row, 8, "Practical Grade", title_cell_format)
    merge_header_cell(worksheet, header_group_row, header_bottom_row, 9, "Total\nGrade", table_header_format)

    component_headers = [
        "PE (M)",
        "ESE (E)",
        "Total",
        "PA (I)",
        "ESE (V)",
        "Total",
    ]
    for offset, header in enumerate(component_headers, start=3):
        merge_header_cell(worksheet, header_top_row, header_bottom_row, offset, header, component_header_format)

    for row_idx in range(len(subject_detail_df)):
        excel_row = data_start_row + row_idx
        for col_idx, column in enumerate(data_columns):
            value = sanitize_excel_value(subject_detail_df.iloc[row_idx][column])
            if column == "EN. NO." and value != "":
                worksheet.write_string(excel_row, col_idx, str(value), data_cell_format)
            elif column == "NAME":
                worksheet.write(excel_row, col_idx, value, name_cell_format)
            else:
                worksheet.write(excel_row, col_idx, value, data_cell_format)

    # Match the main sheet: show failed grades clearly in red.
    if len(subject_detail_df):
        grade_range = (
            f"{xl_col_to_name(3)}{data_start_row + 1}:"
            f"{xl_col_to_name(9)}{last_data_row + 1}"
        )
        worksheet.conditional_format(grade_range, {
            "type": "cell",
            "criteria": "==",
            "value": '"FF"',
            "format": fail_format,
        })

    worksheet.set_row(1, 22.5)
    worksheet.set_row(2, 20)
    worksheet.set_row(3, 20)
    worksheet.set_row(4, 18)
    if has_faculty:
        worksheet.set_row(5, 18)
    worksheet.set_row(header_group_row, 21)
    worksheet.set_row(header_top_row, 18)
    worksheet.set_row(header_bottom_row, 18)

    worksheet.set_column(0, 0, 7)
    worksheet.set_column(1, 1, 15)
    worksheet.set_column(2, 2, max(28, get_excel_width(subject_detail_df["NAME"].tolist(), header="NAME", padding=3)))
    worksheet.set_column(3, 8, 10)
    worksheet.set_column(9, 9, 12)

    summary_start_row = last_data_row + 2
    summary_grade_col = 2
    summary_data_start_col = 3
    summary_total_grade_col = summary_data_start_col + 6
    grade_rows = ["AA", "AB", "BB", "BC", "CC", "CD", "DD", "FF"]
    summary_columns = [
        "PE (M)",
        "ESE (E)",
        "Theory Total",
        "PA (I)",
        "ESE (V)",
        "Practical Total",
        "Total Grade",
    ]
    summary_headers = [
        "PA ( M )",
        "ESE ( E )",
        "Total",
        "PA ( I )",
        "ESE ( V )",
        "Total",
        "Total\nGrade",
    ]

    worksheet.merge_range(
        summary_start_row,
        summary_grade_col,
        summary_start_row + 2,
        summary_grade_col,
        "GRADE",
        summary_label_format,
    )
    worksheet.merge_range(
        summary_start_row,
        summary_data_start_col,
        summary_start_row,
        summary_total_grade_col,
        "NO.STUDENTS",
        summary_group_format,
    )
    worksheet.merge_range(summary_start_row + 1, summary_data_start_col, summary_start_row + 1, 5, "Theory Grade", summary_title_format)
    worksheet.merge_range(summary_start_row + 1, 6, summary_start_row + 1, 8, "Practical Grade", summary_title_format)
    worksheet.merge_range(
        summary_start_row + 1,
        summary_total_grade_col,
        summary_start_row + 2,
        summary_total_grade_col,
        "Total\nGrade",
        summary_title_format,
    )
    for offset, header in enumerate(summary_headers, start=summary_data_start_col):
        if offset == summary_total_grade_col:
            continue
        worksheet.write(summary_start_row + 2, offset, header, summary_group_format)

    for row_offset, grade in enumerate(grade_rows, start=3):
        current_row = summary_start_row + row_offset
        worksheet.write(current_row, summary_grade_col, grade, summary_label_format)
        for col_offset, column_name in enumerate(summary_columns, start=summary_data_start_col):
            count = int((subject_detail_df[column_name].astype(str).str.strip().str.upper() == grade).sum())
            worksheet.write_number(current_row, col_offset, count, data_cell_format)

    worksheet.set_row(summary_start_row, 20)
    worksheet.set_row(summary_start_row + 1, 26)
    worksheet.set_row(summary_start_row + 2, 24)

# Main function to generate Excel report based on DataFrame and student data
def generate_output(df, students, path, selected_department=None, selected_faculty=None):
    """
        Main function to generate complete Excel result analysis report.

        Features:
            - Main result sheet with all students
            - Subject-wise sheets
            - Conditional formatting (FAIL highlighting)
            - Summary (SPI, CPI, CGPA, Result %)
            - Grade distribution

        Args:
            - df (DataFrame): Student result data
            - students (list): Student objects
            - path (str): Output file path
            - selected_department (str): Selected department
            - selected_faculty (str): Selected faculty

        Returns:
            (Creates Excel file)
    """
    # Create workbook and worksheet
    workbook = xlsxwriter.Workbook(path, {"nan_inf_to_errors": True})
    used_sheet_names = set()
    worksheet = workbook.add_worksheet(build_unique_sheet_name("RESULT_ANALYSIS", used_sheet_names))

    # Rename columns and add serial number
    df = df.copy()
    df.rename(columns={"Enrollment": "EN. NO.", "Name": "NAME", "Result": "RESULT"}, inplace=True)
    df.insert(0, "Sr. No.", range(1, len(df) + 1), allow_duplicates=False)

    # Organize columns
    trailing_cols = ["SPI", "CPI", "CGPA", "RESULT"]
    base_cols = ["Sr. No.", "EN. NO.", "NAME"] + trailing_cols
    subject_cols = [c for c in df.columns if c not in base_cols]
    columns = ["Sr. No.", "EN. NO.", "NAME"] + subject_cols + trailing_cols
    df = df[columns]

    # Define layout positions and formats
    title_start_col = 2
    title_merge_last_col = title_start_col + max(columns.index("CPI"), 0)
    result_col_index = columns.index("RESULT")
    data_end_col = result_col_index
    spacer_col = data_end_col + 1
    right_col = spacer_col + 1
    right_value_col = right_col + 1

    # ---------------- FORMATS ---------------- #
    title_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 18,
        "align": "center",
        "valign": "vcenter",
    })
    subtitle_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 16,
        "align": "center",
        "valign": "vcenter",
    })
    
    year_subtitle_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 18,
        "align": "center",
        "valign": "vcenter",
    })
    faculty_format = workbook.add_format({
        "bold": True,
        "font_name": "Times New Roman",
        "font_size": 14,
        "align": "left",
        "valign": "vcenter",
    })
    
    border_blank_format = workbook.add_format({
        "border": 1,
    })
    no_border_blank_format = workbook.add_format({})
    
    
    no_border_blank_format = workbook.add_format({
        
    })
    
    data_cell_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 9,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    serial_no_cell_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 9,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    name_cell_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 9,
        "align": "left",
        "valign": "vcenter",
        "border": 1,
    })
    result_cell_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 9,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    table_header_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    primary_header_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 11,
        "align": "center",
        "valign": "vcenter",
        "text_wrap": True,
        "border": 1,
    })
    side_label_format = workbook.add_format({
        "bold": True,
        "font_name": "Arial",
        "font_size": 10,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    side_value_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 11,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    percent_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 11,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
        "num_format": "0.00",
    })
    summary_percent_format = workbook.add_format({
        "font_name": "Calibri",
        "font_size": 11,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
        "num_format": "0.00",
    })
    grade_title_format = workbook.add_format({
        "bold": True,
        "font_name": "Calibri",
        "font_size": 11,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })
    fail_format = workbook.add_format({
        "bg_color": "#FFC7CE",
        "font_color": "#9C0006",
        "font_name": "Calibri",
        "font_size": 9,
        "align": "center",
        "valign": "vcenter",
        "border": 1,
    })

    has_faculty = bool(selected_faculty and selected_faculty.strip())

    worksheet.set_zoom(90)
    worksheet.freeze_panes(11 if has_faculty else 10, 3)
    worksheet.repeat_rows(1, 10 if has_faculty else 9)
    worksheet.fit_to_pages(1, 0)
    worksheet.set_landscape()
    worksheet.set_margins(0.71, 0.71, 0.75, 0.75)

    # ---------------- HEADER ---------------- #
    worksheet.merge_range(1, 0, 1, title_merge_last_col, "GUJARAT TECHNOLOGICAL UNIVERSITY", title_format)
    college_title = build_college_title(students)
    worksheet.merge_range(2, 0, 2, title_merge_last_col, college_title, subtitle_format)
    session_title = build_session_title(students)
    report_title = build_report_title(students, selected_department=selected_department)
    subject_sheet_title = build_subject_sheet_title(students, selected_department=selected_department)
    academic_year = sanitize_excel_value(getattr(students[0], "ay", "")).strip() if students else ""

    worksheet.merge_range(3, 0, 3, title_merge_last_col, session_title, subtitle_format)
    worksheet.merge_range(
        5,
        0,
        5,
        title_merge_last_col,
        report_title,
        year_subtitle_format,
    )
    if has_faculty:
        worksheet.merge_range(6, 0, 6, title_merge_last_col, f"Faculty: {selected_faculty.strip()}", faculty_format)

    worksheet.set_row(1, 22.5)
    worksheet.set_row(2, 20)
    worksheet.set_row(3, 20)
    worksheet.set_row(5, 22.5)
    if has_faculty:
        worksheet.set_row(6, 20)

    # ---------------- TABLE HEADER ---------------- #
    header_top_row = 8 if has_faculty else 7
    header_bottom_row = 10 if has_faculty else 9
    primary_headers = {"Sr. No.", "EN. NO.", "NAME"}
    
    # ---------------- DATA WRITING ---------------- #
    data_start_row = 11 if has_faculty else 10
    for col, header in enumerate(columns):
        header_format = primary_header_format if header in primary_headers else table_header_format
        merge_header_cell(worksheet, header_top_row, header_bottom_row, col, header, header_format)
    worksheet.set_row(header_top_row, 15)
    worksheet.set_row(header_bottom_row, 21)

    for row_idx in range(len(df)):
        excel_row = data_start_row + row_idx
        for col_idx, column in enumerate(columns):
            value = sanitize_excel_value(df.iloc[row_idx, col_idx])

            if column == "Sr. No.":
                worksheet.write(excel_row, col_idx, value, serial_no_cell_format)
            elif column == "EN. NO." and value != "":
                worksheet.write_string(excel_row, col_idx, str(value), data_cell_format)
            elif column == "NAME":
                worksheet.write(excel_row, col_idx, value, name_cell_format)
            elif column == "RESULT":
                worksheet.write(excel_row, col_idx, value, result_cell_format)
            else:
                worksheet.write(excel_row, col_idx, value, data_cell_format)

    # ---------------- RANGE CALCULATIONS ---------------- #
    # Calculate last row positions for Excel formulas
    last_data_row = data_start_row + len(df) - 1
    first_excel_data_row = data_start_row + 1
    last_excel_data_row = last_data_row + 1

    # Subjects start after fixed columns (Sr No, EN NO, NAME)
    subject_start_col = 3

   # ---------------- CONDITIONAL FORMATTING ---------------- #
   # Highlight "FF" grades in subject columns and "FAIL" in result column
    if len(df) > 0 and subject_cols:
        subject_range = (
            f"{xl_col_to_name(subject_start_col)}{first_excel_data_row}:"
            f"{xl_col_to_name(subject_start_col + len(subject_cols) - 1)}{last_excel_data_row}"
        )
        
        # Highlight failed subjects (FF)
        worksheet.conditional_format(subject_range, {
            "type": "cell",
            "criteria": "==",
            "value": '"FF"',
            "format": fail_format,
        })

        # Highlight overall FAIL result
        result_range = (
            f"{xl_col_to_name(result_col_index)}{first_excel_data_row}:"
            f"{xl_col_to_name(result_col_index)}{last_excel_data_row}"
        )
        worksheet.conditional_format(result_range, {
            "type": "cell",
            "criteria": "==",
            "value": '"FAIL"',
            "format": fail_format,
        })

    # ---------------- COLUMN RANGES FOR CALCULATIONS ---------------- #
    # Define Excel ranges for SPI, CPI, CGPA, RESULT columns 
    spi_range = f"{xl_col_to_name(columns.index('SPI'))}{first_excel_data_row}:{xl_col_to_name(columns.index('SPI'))}{last_excel_data_row}"
    cpi_range = f"{xl_col_to_name(columns.index('CPI'))}{first_excel_data_row}:{xl_col_to_name(columns.index('CPI'))}{last_excel_data_row}"
    cgpa_range = f"{xl_col_to_name(columns.index('CGPA'))}{first_excel_data_row}:{xl_col_to_name(columns.index('CGPA'))}{last_excel_data_row}"
    result_range = f"{xl_col_to_name(result_col_index)}{first_excel_data_row}:{xl_col_to_name(result_col_index)}{last_excel_data_row}"

    # ---------------- SUMMARY (RIGHT SIDE PANEL) ---------------- #
    # Starting row for summary section
    side_row = data_start_row + 3
    
    # Define summary labels and formulas
    summary_blocks = [
        
        # SPI Table
        ("SPI >= 9", f'=COUNTIFS({spi_range},">=9")', side_value_format),
        ("SPI >= 8", f'=COUNTIFS({spi_range},">=8",{spi_range},"<9")', side_value_format),
        ("SPI >= 7", f'=COUNTIFS({spi_range},">=7",{spi_range},"<8")', side_value_format),
        ("SPI >= 6", f'=COUNTIFS({spi_range},">=6",{spi_range},"<7")', side_value_format),
        
        # Result summary
        ("Pass", f'=COUNTIF({result_range},"PASS")', side_value_format),
        ("Fail", f'=COUNTIF({result_range},"FAIL")', side_value_format),
        
        # Total students = Pass + Fail
        ("Total", 
         f'={xl_col_to_name(right_value_col)}{side_row + 5}+{xl_col_to_name(right_value_col)}{side_row + 6}', 
         side_value_format),
        
        # Result percentage calculation
        ("Results(in %)", 
         f'=IF({xl_col_to_name(right_value_col)}{side_row + 7}=0,0,({xl_col_to_name(right_value_col)}{side_row + 5}*100)/{xl_col_to_name(right_value_col)}{side_row + 7})', 
         percent_format),
        
        # Blank spacing rows
        ("", "", no_border_blank_format),
        ("", "", no_border_blank_format),
        
        # CPI Table
        ("CPI>=8", f'=COUNTIF({cpi_range},">=8")', side_value_format),
        ("CPI>=7", f'=COUNTIFS({cpi_range},">=7",{cpi_range},"<8")', side_value_format),
        ("CPI>=6", f'=COUNTIFS({cpi_range},">=6",{cpi_range},"<7")', side_value_format),
        ("CPI>=5", f'=COUNTIFS({cpi_range},">=5",{cpi_range},"<6")', side_value_format),
        ("CPI>=4", f'=COUNTIFS({cpi_range},">=4",{cpi_range},"<5")', side_value_format),
        
        # Blank spacing rows
        ("", "", no_border_blank_format),
        ("", "", no_border_blank_format),
        
        # CGPA Table
        ("CGPA>=8", f'=COUNTIF({cgpa_range},">=8")', side_value_format),
        ("CGPA>=7", f'=COUNTIFS({cgpa_range},">=7",{cgpa_range},"<8")', side_value_format),
        ("CGPA>=6", f'=COUNTIFS({cgpa_range},">=6",{cgpa_range},"<7")', side_value_format),
        ("CGPA>=5", f'=COUNTIFS({cgpa_range},">=5",{cgpa_range},"<6")', side_value_format),
        ("CGPA>=4", f'=COUNTIFS({cgpa_range},">=4",{cgpa_range},"<5")', side_value_format),
    ]

    # Write summary data to sheet
    for offset, (label, formula, value_fmt) in enumerate(summary_blocks):
        row = side_row + offset
        if label:
            worksheet.write(row, right_col, label, side_label_format)
            worksheet.write_formula(row, right_value_col, formula, value_fmt)
        else:
            # Blank formatted rows for spacing
            worksheet.write_blank(row, right_col, None, value_fmt)
            worksheet.write_blank(row, right_value_col, None, value_fmt)
    
    # ---------------- SUBJECT-WISE SUMMARY ---------------- #
    # Add separator row below data
    separator_row = last_data_row + 1
    write_blank_row(worksheet, separator_row, 0, data_end_col, border_blank_format)

    # Labels for subject summary
    summary_label_col = 2
    summary_value_start_col = summary_label_col + 1
    summary_row = separator_row + 2
    worksheet.write(summary_row, summary_label_col, "PASS", side_label_format)
    worksheet.write(summary_row + 1, summary_label_col, "FAIL", side_label_format)
    worksheet.write(summary_row + 2, summary_label_col, "RESULT", side_label_format)

    # Calculate subject-wise pass, fail, and percentage
    for index, subject in enumerate(subject_cols):
        col_index = columns.index(subject)
        col_letter = xl_col_to_name(col_index)
        rng = f"{col_letter}{first_excel_data_row}:{col_letter}{last_excel_data_row}"
        summary_col = summary_value_start_col + index

        # Pass count (excluding FF and blanks)
        worksheet.write_formula(
            summary_row,
            summary_col,
            f'=COUNTIF({rng},"<>FF")-COUNTIF({rng},"")',
            side_value_format,
        )
        
        # Fail count
        worksheet.write_formula(
            summary_row + 1,
            summary_col,
            f'=COUNTIF({rng},"FF")',
            side_value_format,
        )
        
        # Pass percentage calculation
        worksheet.write_formula(
            summary_row + 2,
            summary_col,
            (
                f'=IF(({xl_col_to_name(summary_col)}{summary_row + 1}+'
                f'{xl_col_to_name(summary_col)}{summary_row + 2})=0,0,'
                f'IF(ROUND({xl_col_to_name(summary_col)}{summary_row + 1}*100/'
                f'({xl_col_to_name(summary_col)}{summary_row + 1}+'
                f'{xl_col_to_name(summary_col)}{summary_row + 2}),2)=100,100,'
                f'ROUND({xl_col_to_name(summary_col)}{summary_row + 1}*100/'
                f'({xl_col_to_name(summary_col)}{summary_row + 1}+'
                f'{xl_col_to_name(summary_col)}{summary_row + 2}),2)))'
            ),
            summary_percent_format,
        )

    
    # ---------------- GRADE Table ---------------- #
    grade_row = summary_row + 5
    
    # Create merged header for grade section
    if subject_cols:
        worksheet.merge_range(
            grade_row,
            summary_value_start_col,
            grade_row,
            summary_value_start_col + len(subject_cols) - 1,
            "",
            grade_title_format,
        )
        worksheet.write(grade_row, summary_label_col, "GRADE", side_label_format)

    # Define grade order
    preferred_grades = ["AA", "AB", "BB", "BC", "CC", "CD", "DD", "FF"]
    observed_grades = []
    
    # Collect grades from dataset
    for subject in subject_cols:
        observed_grades.extend(
            str(value).strip().upper()
            for value in df[subject].tolist()
            if str(sanitize_excel_value(value)).strip()
        )

    # Filter only relevant grades 
    grades = [grade for grade in preferred_grades if grade in observed_grades or grade in {"AA", "AB", "BB", "BC", "CC", "FF"}]

    # Count occurrences of each grade per subject 
    for offset, grade in enumerate(grades, start=1):
        row = grade_row + offset
        worksheet.write(row, summary_label_col, grade, side_label_format)
        for index, subject in enumerate(subject_cols):
            col_index = columns.index(subject)
            col_letter = xl_col_to_name(col_index)
            rng = f"{col_letter}{first_excel_data_row}:{col_letter}{last_excel_data_row}"
            worksheet.write_formula(
                row,
                summary_value_start_col + index,
                f'=COUNTIF({rng},"{grade}")',
                side_value_format,
            )

    # ---------------- COLUMN WIDTH ---------------- #
    worksheet.set_column(0, 0, 4)
    worksheet.set_column(1, 1, 13)
    worksheet.set_column(2, 2, max(28, get_excel_width(df["NAME"].tolist(), header="NAME", padding=3)))

    for subject in subject_cols:
        col_idx = columns.index(subject)
        width = max(11.5, min(18, get_excel_width(df[subject].tolist(), header=subject, padding=2)))
        worksheet.set_column(col_idx, col_idx, width)

    worksheet.set_column(columns.index("SPI"), columns.index("SPI"), 9.73)
    worksheet.set_column(columns.index("CPI"), columns.index("CPI"), 9.73)
    worksheet.set_column(columns.index("CGPA"), columns.index("CGPA"), 9.73)
    worksheet.set_column(result_col_index, result_col_index, 12.27)
    worksheet.set_column(spacer_col, spacer_col, 4.82)
    worksheet.set_column(right_col, right_col, 12.27)
    worksheet.set_column(right_value_col, right_value_col, 11)

    for subject in subject_cols:
        subject_detail_df = build_subject_detail_rows(students, subject)
        write_subject_sheet(
            workbook,
            subject,
            subject_detail_df,
            used_sheet_names,
            subject_sheet_title,
            college_title,
            academic_year=academic_year,
            selected_faculty=selected_faculty,
        )

    # Close workbook
    workbook.close()
