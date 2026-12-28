import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
import pandas as pd

# Import custom modules for analysis and report generation
from modules.analysis_engine import analyze_result
from modules.report_generator import generate_output

# List of department options for dropdown
DEPARTMENT_OPTIONS = [
    "AERONAUTICAL ENGINEERING",
    "AUTOMOBILE ENGINEERING",
    "BIOMEDICAL ENGINEERING",
    "BIO-TECHNOLOGY",
    "CHEMICAL ENGINEERING",
    "CIVIL ENGINEERING",
    "COMPUTER ENGINEERING",
    "ELECTRICAL & ELECTRONICS ENGINEERING",
    "ELECTRICAL ENGINEERING",
    "ELECTRONICS ENGINEERING",
    "ELECTRONICS & COMMUNICATION ENGINEERING",
    "ELECTRONICS & TELECOMMUNICATION ENGINEERING",
    "ENVIRONMENTAL ENGINEERING",
    "FOOD PROCESSING TECHNOLOGY",
    "INDUSTRIAL ENGINEERING",
    "INFORMATION TECHNOLOGY",
    "INSTRUMENTATION & CONTROL ENGINEERING",
    "MARINE ENGINEERING",
    "MECHANICAL ENGINEERING",
    "MECHATRONICS ENGINEERING",
    "METALLURGY ENGINEERING",
    "MINING ENGINEERING",
    "PLASTIC TECHNOLOGY",
    "POWER ELECTRONICS",
    "PRODUCTION ENGINEERING",
    "RUBBER TECHNOLOGY",
    "TEXTILE PROCESSING",
    "TEXTILE TECHNOLOGY",
    "COMPUTER SCIENCE & ENGINEERING",
    "INFORMATION & COMMUNICATION TECHNOLOGY",
    "MANUFACTURING ENGINEERING",
	"ENVIRONMENTAL SCIENCE & TECHNOLOGY",
	"CHEMICAL TECHNOLOGY",
	"ENVIRONMENTAL SCIENCE AND ENGINEERING",
	"NANO TECHNOLOGY",
	"CIVIL & INFRASTRUCTURE ENGINEERING",
	"ROBOTICS AND AUTOMATION",
	"COMPUTER SCIENCE & ENGINEERING (ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING)",
	"ARTIFICIAL INTELLIGENCE AND DATA SCIENCE",
	"CHEMICAL ENGINEERING (GREEN TECHNOLOGY & SUSTAINABILITY ENGINEERING)",
	"COMPUTER SCIENCE & ENGINEERING (INTERNET OF THINGS AND CYBER SECURITY INCLUDING BLOCK CHAIN TECHNOLOGY)",
    "COMPUTER SCIENCE & ENGINEERING (DATA SCIENCE)",
	"ELECTRONICS & INSTRUMENTATION ENGINEERING",
	"COMPUTER SCIENCE & ENGINEERING (CYBER SECURITY)",
	"COMPUTER SCIENCE & DESIGN",
	"SMART & SUSTAINABLE ENERGY",
	"FOOD ENGINEERING & TECHNOLOGY",
	"ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING",
	"PLASTICS ENGINEERING",
	"ELECTRONICS AND COMMUNICATION (COMMUNICATION SYSTEM ENGINEERING)",
	"MECHANICAL ENGINEERING", 
]

# Default UI texts
SELECT_DEPARTMENT_TEXT = "Select Department "
SELECT_FACULTY_TEXT = "Select Faculty"
NOT_APPLICABLE_TEXT = "Not Applicable"

# Global variables to store app state across functions
selected_file = None
dataframe = None
students = None
analysis_done = False
analyzed_department = None

def load_faculty_options():
    """
        Load faculty names from text file and clean formatting.
        Returns list of faculty names. If file cannot be read, 
        returns list with only 'Not Applicable'.
    """
    # Read the faculty list from the app folder so it still works if the file is moved here.
    faculty_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), "list_faculty.txt")

    try:
        with open(faculty_file, "r", encoding="utf-8") as faculty_source:
            faculty_names = []

            for raw_line in faculty_source:
                cleaned_line = raw_line.strip()
                if not cleaned_line:
                    continue

                # Remove numbering like "1. Name"
                cleaned_line = re.sub(r"^\d+\.\s*", "", cleaned_line)
                
                # Remove extra spaces between words
                cleaned_line = " ".join(cleaned_line.split())

                if cleaned_line:
                    faculty_names.append(cleaned_line)

            return [NOT_APPLICABLE_TEXT] + faculty_names
    except OSError:
        return [NOT_APPLICABLE_TEXT]


def get_selected_faculty():
    """
        Returns selected faculty name.
        Returns None if no valid selection.
    """
    faculty_name = faculty_combo.get().strip()
    if faculty_name in ("", SELECT_FACULTY_TEXT, NOT_APPLICABLE_TEXT):
        return None
    return faculty_name



def set_status(message, tone="info"):
    """
        Update status message with color theme:
        info, success, warning, error
    """
    # Define color styles for different message types
    status_styles = {
        "info": {"text": "#1d4ed8", "bg": "#eff6ff", "label": "#dbeafe"},
        "success": {"text": "#166534", "bg": "#ecfdf5", "label": "#bbf7d0"},
        "warning": {"text": "#a16207", "bg": "#fefce8", "label": "#fde68a"},
        "error": {"text": "#b91c1c", "bg": "#fef2f2", "label": "#fecaca"},
    }
    style = status_styles.get(tone, status_styles["info"])
    status_var.set(message)
    status_panel.config(bg=style["bg"], highlightbackground=style["label"], highlightcolor=style["label"])
    status_title_label.config(bg=style["bg"], fg=style["text"])
    status_label.config(bg=style["bg"], fg=style["text"])


# Adjust status label wrap length based on panel width for better readability
def update_status_wrap(_event=None):
    panel_width = status_panel.winfo_width()
    if panel_width > 40:
        status_label.config(wraplength=panel_width - 28)


def normalize_department_name(raw_value):
    """
        Convert different department formats (CE, COMPUTER, etc.)
        into standard department names.
    """
    if pd.isna(raw_value):
        return None

    normalized = str(raw_value).strip().upper()
    if not normalized:
        return None

    # Replace symbols and normalize spacing for matching
    cleaned = normalized.replace("&", " AND ").replace(".", " ").replace("-", " ")
    cleaned = " ".join(cleaned.split())

    alias_map = {
        "CE": "COMPUTER ENGINEERING",
        "COMPUTER": "COMPUTER ENGINEERING",
        "COMPUTER ENGG": "COMPUTER ENGINEERING",
        "CIVIL": "CIVIL ENGINEERING",
        "CIVIL ENGG": "CIVIL ENGINEERING",
        "MECHANICAL": "MECHANICAL ENGINEERING",
        "MECHANICAL ENGG": "MECHANICAL ENGINEERING",
        "ELECTRICAL": "ELECTRICAL ENGINEERING",
        "ELECTRICAL ENGG": "ELECTRICAL ENGINEERING",
        "EC": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "E C": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "ELECTRONICS AND COMMUNICATION ENGINEERING": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "ELECTRONICS COMMUNICATION ENGINEERING": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "ELECTRONICS AND COMMUNICATION": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "ELECTRONICS COMMUNICATION": "ELECTRONICS & COMMUNICATION ENGINEERING",
        "ELECTRONICS": "ELECTRONICS ENGINEERING",
        "ELECTRONICS ENGG": "ELECTRONICS ENGINEERING",
        "INFORMATION TECHNOLOGY": "INFORMATION TECHNOLOGY",
        "IT": "INFORMATION TECHNOLOGY",
        "BIO-TECH": "BIO-TECHNOLOGY",
        "BIO-TECHNOLOGY": "BIO-TECHNOLOGY",
        "BIO TECHNOLOGY": "BIO-TECHNOLOGY",
        "BIOLOGY": "BIO-TECHNOLOGY",
        "CHEMICAL": "CHEMICAL ENGINEERING",
        "CHEMICAL ENGG": "CHEMICAL ENGINEERING",
        "CHEMICAL ENGINEERING": "CHEMICAL ENGINEERING",
        "CHEMICAL TECHNOLOGY": "CHEMICAL TECHNOLOGY",
        "FOOD PROCESSING": "FOOD PROCESSING TECHNOLOGY",
        "FOOD PROCESSING TECHNOLOGY": "FOOD PROCESSING TECHNOLOGY",
        "FOOD ENGINEERING": "FOOD ENGINEERING & TECHNOLOGY",
        "FOOD ENGINEERING & TECHNOLOGY": "FOOD ENGINEERING & TECHNOLOGY",
        "FOOD TECHNOLOGY": "FOOD ENGINEERING & TECHNOLOGY",
        "ENVIRONMENTAL": "ENVIRONMENTAL ENGINEERING",
        "ENVIRONMENTAL ENGG": "ENVIRONMENTAL ENGINEERING",
        "ENVIRONMENTAL ENGINEERING": "ENVIRONMENTAL ENGINEERING",
        "ENVIRONMENTAL SCIENCE & TECHNOLOGY": "ENVIRONMENTAL SCIENCE & TECHNOLOGY",
        "ENVIRONMENTAL SCIENCE AND ENGINEERING": "ENVIRONMENTAL SCIENCE AND ENGINEERING",
        "NANO TECHNOLOGY": "NANO TECHNOLOGY",
        "ROBOTICS AND AUTOMATION": "ROBOTICS AND AUTOMATION",
        "ARTIFICIAL INTELLIGENCE AND DATA SCIENCE": "ARTIFICIAL INTELLIGENCE AND DATA SCIENCE",
        "ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING": "ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING",
        "COMPUTER SCIENCE & ENGINEERING (ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING)": "COMPUTER SCIENCE & ENGINEERING (ARTIFICIAL INTELLIGENCE AND MACHINE LEARNING)",
        "COMPUTER SCIENCE & ENGINEERING (INTERNET OF THINGS AND CYBER SECURITY INCLUDING BLOCK CHAIN TECHNOLOGY)": "COMPUTER SCIENCE & ENGINEERING (INTERNET OF THINGS AND CYBER SECURITY INCLUDING BLOCK CHAIN TECHNOLOGY)",
        "COMPUTER SCIENCE & ENGINEERING (DATA SCIENCE)": "COMPUTER SCIENCE & ENGINEERING (DATA SCIENCE)",
        "COMPUTER SCIENCE & ENGINEERING (CYBER SECURITY)": "COMPUTER SCIENCE & ENGINEERING (CYBER SECURITY)",
        "COMPUTER SCIENCE & DESIGN": "COMPUTER SCIENCE & DESIGN",
        "ELECTRONICS & INSTRUMENTATION ENGINEERING": "ELECTRONICS & INSTRUMENTATION ENGINEERING",
        "ELECTRONICS AND INSTRUMENTATION ENGINEERING": "ELECTRONICS & INSTRUMENTATION ENGINEERING",
        "ELECTRONICS AND COMMUNICATION (COMMUNICATION SYSTEM ENGINEERING)": "ELECTRONICS AND COMMUNICATION (COMMUNICATION SYSTEM ENGINEERING)",
        "SMART & SUSTAINABLE ENERGY": "SMART & SUSTAINABLE ENERGY",
        "PLASTICS ENGINEERING": "PLASTICS ENGINEERING",
    }

    # Check direct alias mapping (e.g., CE → COMPUTER ENGINEERING)
    if cleaned in alias_map:
        return alias_map[cleaned]

    # Match against predefined department list
    for department in DEPARTMENT_OPTIONS:
        department_cleaned = " ".join(department.replace("&", " AND ").split())
        if cleaned == department_cleaned or cleaned in department_cleaned or department_cleaned in cleaned:
            return department

    return None

def detect_department_from_dataframe(df):
    """
        Detect department automatically from dataframe columns.
        Checks multiple possible column names.
    """
    departments = get_departments_from_dataframe(df)
    return departments[0] if departments else None


def get_departments_from_dataframe(df):
    """Return unique departments found in the first matching department column."""
    possible_columns = [
        "Department",
        "DEPARTMENT",
        "Branch",
        "BRANCH",
        "BR_NAME",
        "branch",
        "department",
    ]

    for column in possible_columns:
        if column not in df.columns:
            continue

        departments = []
        for value in df[column].dropna():
            detected_department = normalize_department_name(value)
            if detected_department and detected_department not in departments:
                departments.append(detected_department)
        return departments

    return []

def build_summary(df, department):
    
    """
        Generate summary:
        - Total students
        - Pass count
        - Fail count
        - Result percentage
    """
    total_students = len(df.index)
    pass_count = 0
    fail_count = 0

    # Count PASS and FAIL values from 'Result' column
    if "Result" in df.columns:
        result_series = df["Result"].astype(str).str.strip().str.upper()
        pass_count = int((result_series == "PASS").sum())
        fail_count = int((result_series == "FAIL").sum())

    # Calculate result percentage safely (avoid division by zero)
    result_percentage = (pass_count / total_students * 100) if total_students else 0

    return {
        "Department": department,
        "Faculty": get_selected_faculty() or "--", 
        "Total Students": total_students,
        "Pass": pass_count,
        "Fail": fail_count,
        "Result %": f"{result_percentage:.2f}%",
    }


# Reset summary UI fields to default values.
def reset_summary():
    summary_vars["department"].set("--")
    summary_vars["faculty"].set(get_selected_faculty() if "faculty_combo" in globals() and get_selected_faculty() else "--")
    summary_vars["students"].set("--")
    summary_vars["pass"].set("--")
    summary_vars["fail"].set("--")
    summary_vars["result"].set("--")


def update_summary(summary=None):
    """
        Update summary panel with calculated values.
        If no summary → reset values. 
    """
    if not summary:
        reset_summary()
        return

    summary_vars["department"].set(summary.get("Department", "--"))
    summary_vars["faculty"].set(summary.get("Faculty", "--"))
    summary_vars["students"].set(str(summary.get("Total Students", 0)))
    summary_vars["pass"].set(str(summary.get("Pass", 0)))
    summary_vars["fail"].set(str(summary.get("Fail", 0)))
    summary_vars["result"].set(summary.get("Result %", "0.00%"))


def update_action_states():
    """
        Enable/Disable buttons based on:
        - File selected
        - Department selected
        - Analysis completed
    """
    has_file = bool(selected_file)
    has_department = dept_combo.get() != SELECT_DEPARTMENT_TEXT
    analyze_button.config(state="normal" if has_file and has_department else "disabled")
    export_button.config(state="normal" if analysis_done else "disabled")


def browse():
    """
    Open file dialog to select GTU result file.
    - Reads Excel/HTML file
    - Detects department automatically
    """
    global selected_file, dataframe, students, analysis_done, analyzed_department

    selected_file = filedialog.askopenfilename(
        filetypes=[("GTU Result File", "*.xls *.xlsx")]
    )

    if not selected_file:
        set_status("Choose a GTU result file to begin.", "info")
        return

    dataframe = None
    students = None
    analysis_done = False
    analyzed_department = None
    reset_summary()

    selected_name_var.set(os.path.basename(selected_file))
    selected_path_var.set(selected_file)
    dept_combo.config(values=[], state="disabled")
    dept_combo.set(SELECT_DEPARTMENT_TEXT)
    set_status("File selected. Detecting department...", "info")

    try:
        # Try reading Excel file using appropriate engine
        try:
            if selected_file.endswith(".xlsx"):
                df = pd.read_excel(selected_file, engine="openpyxl")
            else:
                df = pd.read_excel(selected_file, engine="xlrd")
        # Fallback: try reading as HTML table (for GTU result format)
        except Exception:
            df = pd.read_html(selected_file)[0]
        
        # Limit the dropdown to departments present in the uploaded file.
        detected_departments = get_departments_from_dataframe(df)
        dept_combo.config(values=detected_departments, state="readonly" if detected_departments else "disabled")
        if len(detected_departments) == 1:
            dept_combo.set(detected_departments[0])
            set_status(f"Department detected: {detected_departments[0]}", "success")
        elif detected_departments:
            dept_combo.set(SELECT_DEPARTMENT_TEXT)
            set_status(f"Please select a department to continue. ({len(detected_departments)} departments found in the file).", "info")
        else:
            set_status("Department not detected. Please select it manually.", "warning")

        messagebox.showinfo("File Loaded", "Result File loaded successfully")

    except Exception as error:
        set_status("Could not detect department from file.", "warning")
        print("Department detection failed:", error)

    update_action_states()


def analyze():
    """
    Perform result analysis:
    - Calls analyze_result()
    - Updates summary
    - Shows success/error message
    """
    # Call external analysis function and store results
    global dataframe, students, analysis_done, analyzed_department

    if not selected_file:
        messagebox.showerror("Error", "Select result file first")
        set_status("Please select a file first.", "error")
        return

    department = dept_combo.get()
    if department == SELECT_DEPARTMENT_TEXT:
        messagebox.showerror("Error", "Select department")
        set_status("Please select a department.", "error")
        return

    analyze_button.config(text="Analyzing...", state="disabled")
    export_button.config(state="disabled")
    set_status("Analyzing result. Please wait...", "info")
    root.update_idletasks()

    try:
        dataframe, students, _ = analyze_result(selected_file, department)
        analysis_done = True
        analyzed_department = department

        summary = build_summary(dataframe, department)
        update_summary(summary)
        update_action_states()
        set_status(f"Analysis completed for {summary['Total Students']} students.", "success")
        messagebox.showinfo("Success", "Analysis completed successfully")

    except Exception as error:
        analysis_done = False
        update_summary()
        update_action_states()
        set_status("Analysis failed. Check file and department.", "error")
        messagebox.showerror("Error", str(error))
    finally:
        analyze_button.config(text="Analyze Result")
        update_action_states()


def export_excel():
    """
        Export analyzed data into Excel file:
        - Calls generate_output()
    """
    if not analysis_done:
        messagebox.showwarning("Warning", "Run analysis first")
        set_status("Run analysis before export.", "warning")
        return

    # Open save dialog to choose output Excel file location
    path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel File", "*.xlsx")]
    )

    if not path:
        set_status("Export cancelled.", "info")
        return

    try:
        generate_output(
            dataframe,
            students,
            path,
            selected_department=analyzed_department,
            selected_faculty=get_selected_faculty(),
        )
        set_status("Excel report generated successfully.", "success")
        messagebox.showinfo("Saved", "Excel report generated successfully")

    except Exception as error:
        set_status("Export failed. Please try again.", "error")
        messagebox.showerror("Error", str(error))


def on_department_selected(_event=None):
    """
        Triggered when department is selected.
        Updates UI and status.
    """
    update_action_states()
    if dept_combo.get() != SELECT_DEPARTMENT_TEXT:
        set_status(f"Department selected: {dept_combo.get()}", "info")


def on_faculty_selected(_event=None):
    """
        Triggered when faculty is selected.
        Updates summary panel.
    """
    selected_faculty = get_selected_faculty()
    if selected_faculty:
        summary_vars["faculty"].set(selected_faculty)
        set_status(f"Faculty selected: {selected_faculty}", "info")
    else:
        summary_vars["faculty"].set("--")
        if faculty_combo.get() == NOT_APPLICABLE_TEXT:
            set_status("Faculty marked as not applicable.", "info")

# Create main window
root = tk.Tk()
root.title("Result Analysis Tool")

# Set window size
root.geometry("980x650")
root.minsize(760, 500)
root.configure(bg="#e9eef5")

# Configure UI theme and styles
style = ttk.Style()
style.theme_use("clam")
style.configure("TButton", font=("Segoe UI", 10), padding=8)
style.configure("TCombobox", padding=6)

FACULTY_OPTIONS = load_faculty_options()

selected_name_var = tk.StringVar(value="No file selected")
selected_path_var = tk.StringVar(value="Choose a GTU result file to begin.")
status_var = tk.StringVar(value="Ready")

summary_vars = {
    "department": tk.StringVar(value="--"),
    "faculty": tk.StringVar(value="--"),
    "students": tk.StringVar(value="--"),
    "pass": tk.StringVar(value="--"),
    "fail": tk.StringVar(value="--"),
    "result": tk.StringVar(value="--"),
}

main_frame = tk.Frame(root, bg="#e9eef5", padx=16, pady=16)
main_frame.pack(fill="both", expand=True)

# Configure grid layout for responsive UI
main_frame.columnconfigure(0, weight=3)
main_frame.columnconfigure(1, weight=2)
main_frame.rowconfigure(1, weight=1)
main_frame.rowconfigure(2, weight=0)

status_panel = tk.Frame(
    main_frame,
    bg="#eff6ff",
    padx=12,
    pady=10,
    bd=0,
    highlightthickness=1,
    highlightbackground="#dbeafe",
    highlightcolor="#dbeafe",
)
status_panel.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0))
status_panel.columnconfigure(0, weight=1)
status_panel.bind("<Configure>", update_status_wrap)

status_title_label = tk.Label(
    status_panel,
    text="Status",
    font=("Segoe UI Semibold", 10),
    bg="#eff6ff",
    fg="#1d4ed8",
)
status_title_label.grid(row=0, column=0, sticky="w")

status_label = tk.Label(
    status_panel,
    textvariable=status_var,
    font=("Segoe UI", 10),
    bg="#eff6ff",
    fg="#1d4ed8",
    anchor="w",
    justify="left",
    wraplength=860,
)
status_label.grid(row=1, column=0, sticky="ew", pady=(6, 0))

form_card = tk.Frame(main_frame, bg="#ffffff", padx=16, pady=16, bd=1, relief="solid")
form_card.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
form_card.columnconfigure(0, weight=1)

summary_card = tk.Frame(main_frame, bg="#ffffff", padx=16, pady=16, bd=1, relief="solid")
summary_card.grid(row=1, column=1, sticky="nsew")
summary_card.columnconfigure(0, weight=1)

header_box = tk.Frame(form_card, bg="#0f172a", padx=14, pady=14)
header_box.grid(row=0, column=0, sticky="ew")
header_box.columnconfigure(0, weight=1)

tk.Label(
    header_box,
    text="GTU Result Analysis",
    font=("Segoe UI Semibold", 18),
    bg="#0f172a",
    fg="#ffffff",
).grid(row=0, column=0, sticky="w")

tk.Label(
    header_box,
    text="◈  Developed By Computer Engineering Department, GEC Dahod (018)",
    font=("Segoe UI", 9),
    bg="#0f172a",
    fg="#cbd5e1",
).grid(row=1, column=0, sticky="w", pady=(4, 0))

file_section = tk.Frame(form_card, bg="#f8fafc", padx=12, pady=12, bd=1, relief="solid")
file_section.grid(row=1, column=0, sticky="ew", pady=(12, 10))
file_section.columnconfigure(0, weight=1)

tk.Label(
    file_section,
    text="Selected File",
    font=("Segoe UI Semibold", 11),
    bg="#f8fafc",
    fg="#111827",
).grid(row=0, column=0, sticky="w")

tk.Label(
    file_section,
    textvariable=selected_name_var,
    font=("Segoe UI Semibold", 10),
    bg="#f8fafc",
    fg="#1d4ed8",
    anchor="w",
    justify="left",
    wraplength=520,
).grid(row=1, column=0, sticky="ew", pady=(8, 4))

tk.Label(
    file_section,
    textvariable=selected_path_var,
    font=("Segoe UI", 9),
    bg="#f8fafc",
    fg="#64748b",
    anchor="w",
    justify="left",
    wraplength=520,
).grid(row=2, column=0, sticky="ew")

ttk.Button(
    form_card,
    text="Choose Result File",
    command=browse,
).grid(row=2, column=0, sticky="ew")

selection_box = tk.Frame(form_card, bg="#ffffff")
selection_box.grid(row=3, column=0, sticky="ew", pady=(12, 0))
selection_box.columnconfigure(0, weight=1)
selection_box.columnconfigure(1, weight=1)

tk.Label(
    selection_box,
    text="Department",
    font=("Segoe UI Semibold", 11),
    bg="#ffffff",
    fg="#111827",
).grid(row=0, column=0, sticky="w", padx=(0, 8))

tk.Label(
    selection_box,
    text="Faculty (Optional)",
    font=("Segoe UI Semibold", 11),
    bg="#ffffff",
    fg="#111827",
).grid(row=0, column=1, sticky="w", padx=(8, 0))

dept_combo = ttk.Combobox(
    selection_box,
    values=DEPARTMENT_OPTIONS,
    state="disabled",
)
dept_combo.set(SELECT_DEPARTMENT_TEXT)
dept_combo.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(8, 0))
dept_combo.bind("<<ComboboxSelected>>", on_department_selected)

faculty_combo = ttk.Combobox(
    selection_box,
    values=FACULTY_OPTIONS,
    state="readonly",
)
faculty_combo.set(SELECT_FACULTY_TEXT)
faculty_combo.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(8, 0))
faculty_combo.bind("<<ComboboxSelected>>", on_faculty_selected)

action_box = tk.Frame(form_card, bg="#f8fafc", padx=12, pady=12, bd=1, relief="solid")
action_box.grid(row=4, column=0, sticky="ew", pady=(12, 0))
action_box.columnconfigure(0, weight=1)
action_box.columnconfigure(1, weight=1)

tk.Label(
    action_box,
    text="Actions",
    font=("Segoe UI Semibold", 11),
    bg="#f8fafc",
    fg="#111827",
).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

analyze_button = ttk.Button(
    action_box,
    text="Analyze Result",
    command=analyze,
    state="disabled",
)
analyze_button.grid(row=1, column=0, sticky="ew", padx=(0, 6))

export_button = ttk.Button(
    action_box,
    text="Export Excel Report",
    command=export_excel,
    state="disabled",
)
export_button.grid(row=1, column=1, sticky="ew", padx=(6, 0))

summary_header = tk.Frame(summary_card, bg="#ffffff")
summary_header.grid(row=0, column=0, sticky="ew")
summary_header.columnconfigure(0, weight=1)

tk.Label(
    summary_header,
    text="Quick Summary",
    font=("Segoe UI Semibold", 16),
    bg="#ffffff",
    fg="#0f172a",
).grid(row=0, column=0, sticky="w")

summary_grid = tk.Frame(summary_card, bg="#f8fafc", padx=12, pady=12, bd=1, relief="solid")
summary_grid.grid(row=1, column=0, sticky="ew", pady=(12, 0))
summary_grid.columnconfigure(0, weight=1)
summary_grid.columnconfigure(1, weight=1)

summary_rows = [
    ("Department", "department"),
    ("Faculty", "faculty"),
    ("Total Students", "students"),
    ("Pass", "pass"),
    ("Fail", "fail"),
    ("Result %", "result"),
]

# Dynamically create summary labels and values
for row_index, (label_text, key) in enumerate(summary_rows):
    tk.Label(
        summary_grid,
        text=label_text,
        font=("Segoe UI", 10),
        bg="#f8fafc",
        fg="#64748b",
    ).grid(row=row_index, column=0, sticky="w", pady=8)

    tk.Label(
        summary_grid,
        textvariable=summary_vars[key],
        font=("Segoe UI Semibold", 11),
        bg="#f8fafc",
        fg="#111827",
    ).grid(row=row_index, column=1, sticky="e", pady=8)

# Initialize UI state and display ready message
update_action_states()
set_status("Ready")

# Run Tkinter application
root.mainloop()
