import pandas as pd

# Class to store student information
class Student:

    def __init__(
        self, enroll, name, sem, branch, spi, cgpa, cpi, result, ay,
        institution_name="", institution_code=""
    ):
        self.enroll = enroll   # Enrollment number
        self.name = name       # Student name
        self.sem = sem         # Semester
        self.branch = branch   # Branch
        self.spi = spi         # spi
        self.cgpa = cgpa       # cgpa
        self.cpi = cpi         # Cpi
        self.result = result   # Result
        self.ay = ay           # Academic Year
        self.institution_name = institution_name
        self.institution_code = institution_code

        self.courses = []      # List of courses
        self.grades = {}       # Dictionary to store grades for each course

    # Add course to student
    def add_course(self, course):
        self.courses.append(course)
        self.grades[course] = [] # Initialize empty grades list
    
    # Set grades for a specific course
    def set_grades(self, course, grades):
        self.grades[course] = grades


# ---------------------------------------------
# Parse GTU HTML result file
# ---------------------------------------------
def parse_result_file(filepath):

    try:
        dfs = pd.read_html(filepath, header=0) # Read HTML tables using pandas
        df = dfs[0] # Take first table (main result table)
        df = df.loc[:, ~df.columns.str.contains("^Unnamed")] # Remove unwanted unnamed columns
        return df
    except:
        # Error if file cannot be parsed
        raise Exception("Could not parse GTU result file.")

# ---------------------------------------------
# Read students
# ---------------------------------------------
def read_students(filepath):

    df = parse_result_file(filepath)

    students = []
    
    # GTU files have used both ``instName`` and ``instname`` over time.
    # Resolve the headings once so either spelling is accepted.
    column_names = {str(column).casefold(): column for column in df.columns}
    institution_name_column = column_names.get("instname")
    institution_code_column = column_names.get("instcode")

    # Create Student objects row by row
    for i in range(len(df)):

        s = Student(
            df["UNIT_NO"][i],   # Enrollment number
            df["name"][i],      # Name
            df["sem"][i],       # Semester
            df["BR_NAME"][i],   # Branch
            df["SPI"][i],       # SPI
            df["CGPA"][i],      # CGPA
            df["CPI"][i],       # CPI
            df["RESULT"][i],    # Result
            df["AcademicYear"][i], # Academic Year
            df[institution_name_column][i] if institution_name_column else "",
            df[institution_code_column][i] if institution_code_column else "",
        )

        students.append(s)

    # ---------------------------------------------
    # Detect courses for each student
    # ---------------------------------------------
    for i in range(len(df)):

        # Check up to 9 subjects (SUB1 to SUB9)
        for j in range(1, 10): 

            col = f"SUB{j}NA" # Subject name column

            # If column exists and value is not null then add course to student
            if col in df.columns and pd.notna(df[col][i]):
                students[i].add_course(df[col][i])

    # ---------------------------------------------
    # Detect grades for each course
    # ---------------------------------------------
    for i in range(len(df)):

        # Loop through each course of student
        for idx, course in enumerate(students[i].courses, start=1):

            grade_cols = [
                f"SUB{idx}GRM",     # Mid marks
                f"SUB{idx}GRE",     # External marks
                f"SUB{idx}GRTH",    # Theory grade
                f"SUB{idx}GRI",     # Internal marks
                f"SUB{idx}GRV",     # Viva marks
                f"SUB{idx}GRPR",    # Practical marks
                f"SUB{idx}GR",      # Final grade
            ]

            grades = []

            # Extract grades if column exists
            for g in grade_cols:

                if g in df.columns:
                    grades.append(df[g][i])
                else:
                    grades.append("") # Empty if not available
                    
            # Save grades in student object
            students[i].set_grades(course, grades)

    return students

# ---------------------------------------------
# Filter students by department
# ---------------------------------------------
def filter_department(students, department):

    # Return only students whose branch matches input department
    return [s for s in students if department.upper() in s.branch.upper()]


# ---------------------------------------------
# Convert Student List to dataframe
# ---------------------------------------------
def students_to_dataframe(students):

    rows = []

    for s in students:

        # Basic info
        row = {
            "Enrollment": s.enroll,
            "Name": s.name,
        }

        # Add each course grade (last value = final grade)
        for course in s.courses:
            row[course] = s.grades[course][-1]

        # Add performance metrics
        row["SPI"] = s.spi
        row["CGPA"] = s.cgpa
        row["CPI"] = s.cpi
        row["Result"] = s.result

        rows.append(row)

    return pd.DataFrame(rows)


# ---------------------------------------------
# Main analysis function
# ---------------------------------------------
def analyze_result(filepath, department):

    # Read all students from file
    students = read_students(filepath)

    # Filter by department
    branch_students = filter_department(students, department)

    # Error if no student found
    if not branch_students:
        raise Exception("No students found for selected department.")

    # Convert to DataFrame for display
    df = students_to_dataframe(branch_students)

    # Summary information
    summary = {
        "Department": department,
        "Total Students": len(branch_students),
    }

    return df, branch_students, summary
