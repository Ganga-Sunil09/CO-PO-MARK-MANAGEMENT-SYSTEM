import re
import io
import unicodedata
import json
import urllib.request
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st


# =========================================================
# PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="CO-PO Data Entry Dashboard",
    page_icon="📊",
    layout="wide"
)

COURSE_FILE = "All_Courses_Consolidated.xlsx"
COURSE_SHEET = "All Courses"
COURSE_LIST_FILE = "Course list.xlsx"
STUDENT_FILE = "csv-4.csv"

ASSESSMENT_TYPES = ["PA1", "PA2", "LE", "LM", "ND"]
COMPONENT_TYPES = ["Theory", "Practical", "Project", "Viva", "Internship"]


# =========================================================
# CUSTOM DESIGN - TEAL THEME
# =========================================================

st.markdown(
    """
    <style>
    .stApp {
        background-color: #F0FAF9;
    }

    [data-testid="stHeader"] {
        background-color: #F0FAF9;
    }

    h1, h2, h3 {
        color: #115E59;
    }

    div[data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #99D5CD;
        padding: 12px;
        border-radius: 10px;
    }

    div.stButton > button {
        background-color: #0F766E;
        color: white;
        border-radius: 8px;
        border: 1px solid #0F766E;
    }

    div.stButton > button:hover {
        background-color: #115E59;
        color: white;
        border-color: #115E59;
    }

    div[data-baseweb="tab-list"] {
        gap: 8px;
    }

    div[data-baseweb="tab"] {
        background-color: #D9F0EC;
        border-radius: 8px 8px 0 0;
        color: #115E59;
    }

    div[data-baseweb="tab"][aria-selected="true"] {
        background-color: #0F766E;
        color: white;
    }

    .app-footer {
        text-align: center;
        color: #115E59;
        padding: 18px 0 8px 0;
        font-size: 13px;
    }
    </style>
    """,
    unsafe_allow_html=True
)


# =========================================================
# HELPER FUNCTIONS
# =========================================================

def clean_text(value):

    if pd.isna(value):
        return ""

    value = unicodedata.normalize("NFKC", str(value))
    value = value.replace("\u00a0", " ")
    value = re.sub(r"\s+", " ", value)

    return value.strip()


def normalise(value):

    value = clean_text(value).casefold()
    value = re.sub(r"[\W_]+", "", value, flags=re.UNICODE)

    return value


def department_key(value):

    value = normalise(value)
    value = value.replace("departmentof", "")

    return value


def find_column(df, possible_names):

    lookup = {normalise(col): col for col in df.columns}

    for name in possible_names:

        key = normalise(name)

        if key in lookup:
            return lookup[key]

    return None


# =========================================================
# AUTOMATIC MAXIMUM MARK DETECTION
# =========================================================

def extract_maximum_from_heading(column_name):

    """
    Extract the maximum mark from headings such as:

    Grade/15
    Grade/20
    Grade/25
    Marks/10
    Score/50
    """

    heading = clean_text(column_name)

    match = re.search(
        r"/\s*(\d+(?:\.\d+)?)\s*$",
        heading
    )

    if match:

        maximum = float(match.group(1))

        if maximum > 0:
            return maximum

    return None


def find_maximum_mark_column(df, obtained_column=None):

    """
    Find a separate column that explicitly contains maximum marks.
    """

    possible_names = [

        "Maximum CO Mark",
        "Max CO Mark",
        "Maximum CO",
        "Max CO",
        "Maximum Marks",
        "Maximum Mark",
        "Max Marks",
        "Max Mark",
        "Maximum Score",
        "Max Score",
        "Points Possible",
        "Possible Points",
        "Maximum Points",
        "Maximum Grade",
        "Grade Maximum",
        "Grade Out Of",
        "Marks Out Of",
        "Out Of"
    ]

    found = find_column(df, possible_names)

    if found and found != obtained_column:
        return found

    return None


def find_total_mark_table_value(dataframes):

    """
    Search other worksheets or separate tables for a maximum-mark value.

    Recognised labels include:
    Maximum Marks
    Maximum Mark
    Max Marks
    Max CO Mark
    Total Maximum Marks
    """

    preferred_labels = {
        "maximummarks",
        "maximummark",
        "maxmarks",
        "maxmark",
        "maximumcomark",
        "maxcomark",
        "totalmaximummarks",
        "totalmaximummark",
        "maximumscore",
        "maxscore",
        "pointspossible",
        "possiblepoints",
        "maximumpoints"
    }

    secondary_labels = {
        "totalmarks",
        "totalmark"
    }

    preferred_values = []
    secondary_values = []

    for df in dataframes:

        if df is None or df.empty:
            continue

        values = df.fillna("").astype(str)

        for row_index in range(len(values)):

            for col_index in range(len(values.columns)):

                cell_value = normalise(
                    values.iat[row_index, col_index]
                )

                if (
                    cell_value not in preferred_labels
                    and cell_value not in secondary_labels
                ):
                    continue

                found_values = []

                # Check cells immediately to the right.
                for offset in range(1, 4):

                    next_col = col_index + offset

                    if next_col < len(values.columns):

                        number = pd.to_numeric(
                            values.iat[row_index, next_col],
                            errors="coerce"
                        )

                        if pd.notna(number) and number > 0:
                            found_values.append(float(number))

                # Check cells immediately below.
                for offset in range(1, 4):

                    next_row = row_index + offset

                    if next_row < len(values):

                        number = pd.to_numeric(
                            values.iat[next_row, col_index],
                            errors="coerce"
                        )

                        if pd.notna(number) and number > 0:
                            found_values.append(float(number))

                if found_values:

                    if cell_value in preferred_labels:
                        preferred_values.extend(found_values)
                    else:
                        secondary_values.extend(found_values)

    if preferred_values:
        return preferred_values[0]

    if secondary_values:
        return secondary_values[0]

    return None


def get_upload_maximum_marks(
    uploaded_df,
    obtained_column,
    other_sheets=None
):

    """
    Determine maximum marks using this priority:

    1. Explicit maximum-mark column.
    2. Maximum mark in the obtained-mark heading, e.g. Grade/15.
    3. Separate maximum-mark table or worksheet.

    Returns a Series containing the maximum mark for each student.
    """

    other_sheets = other_sheets or []

    # -----------------------------------------------------
    # METHOD 1: EXPLICIT MAXIMUM MARK COLUMN
    # -----------------------------------------------------

    maximum_column = find_maximum_mark_column(
        uploaded_df,
        obtained_column
    )

    if maximum_column:

        maximum_values = pd.to_numeric(
            uploaded_df[maximum_column].astype(str).str.replace(
                ",",
                "",
                regex=False
            ),
            errors="coerce"
        )

        if maximum_values.notna().any():

            return maximum_values, (
                f"Maximum marks detected from column: {maximum_column}"
            )

    # -----------------------------------------------------
    # METHOD 2: MAXIMUM MARK IN COLUMN HEADING
    # -----------------------------------------------------

    heading_maximum = extract_maximum_from_heading(
        obtained_column
    )

    if heading_maximum is not None:

        maximum_values = pd.Series(
            [heading_maximum] * len(uploaded_df),
            index=uploaded_df.index,
            dtype=float
        )

        return maximum_values, (
            f"Maximum marks detected automatically from heading "
            f"'{obtained_column}': {heading_maximum}"
        )

    # -----------------------------------------------------
    # METHOD 3: SEPARATE TOTAL-MARK TABLE
    # -----------------------------------------------------

    table_maximum = find_total_mark_table_value(
        other_sheets
    )

    if table_maximum is not None:

        maximum_values = pd.Series(
            [table_maximum] * len(uploaded_df),
            index=uploaded_df.index,
            dtype=float
        )

        return maximum_values, (
            f"Maximum marks detected from the total-mark table: "
            f"{table_maximum}"
        )

    return None, (
        "Maximum marks could not be identified. The uploaded file "
        "must contain a heading such as Grade/15, a maximum-mark "
        "column, or a separate maximum-mark table."
    )


# =========================================================
# GOOGLE SHEETS FUNCTIONS
# =========================================================

def check_google_sheets_duplicates(department, values):

    try:

        apps_script_url = st.secrets.get("apps_script_url", "")

        if not apps_script_url:
            return "error", "Google Sheets URL is missing from Streamlit Secrets."

        payload = {
            "action": "check_duplicates",
            "department": department,
            "values": values
        }

        data = json.dumps(payload).encode("utf-8")

        request = urllib.request.Request(
            apps_script_url,
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST"
        )

        with urllib.request.urlopen(request, timeout=30) as response:
            result = json.loads(response.read().decode("utf-8"))

        return (
            result.get("status", "error"),
            result.get("message", "Duplicate check failed.")
        )

    except Exception as e:

        return "error", str(e)


def upload_to_google_sheets(department, values, is_edit=False):

    try:

        apps_script_url = st.secrets.get("apps_script_url", "")

        if not apps_script_url:
            return False, "Google Sheets URL is missing from Streamlit Secrets."

        payload = {
            "action": "save",
            "department": department,
            "values": values,
            "is_edit": is_edit
        }

        data = json.dumps(payload).encode("utf-8")

        request = urllib.request.Request(
            apps_script_url,
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST"
        )

        with urllib.request.urlopen(request, timeout=30) as response:
            result = json.loads(response.read().decode("utf-8"))

        if result.get("status") == "success":

            return True, result.get(
                "message",
                "Google Sheets updated successfully!"
            )

        return False, result.get(
            "message",
            "Google Sheets upload failed."
        )

    except Exception as e:

        return False, str(e)


# ---------------------------------------------------------
# FETCH ASSESSMENT RECORDS FROM GOOGLE SHEETS
# ---------------------------------------------------------

def fetch_course_assessments(program, course_code, course_name):

    try:

        apps_script_url = st.secrets.get("apps_script_url", "")

        if not apps_script_url:
            return False, "Google Sheets URL is missing from Streamlit Secrets.", []

        payload = {
            "action": "fetch_assessments",
            "program": program,
            "course_code": course_code,
            "course_name": course_name
        }

        data = json.dumps(payload).encode("utf-8")

        request = urllib.request.Request(
            apps_script_url,
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST"
        )

        with urllib.request.urlopen(request, timeout=30) as response:
            result = json.loads(response.read().decode("utf-8"))

        if result.get("status") == "success":

            return (
                True,
                result.get("message", "Records loaded successfully."),
                result.get("records", [])
            )

        return (
            False,
            result.get("message", "Unable to fetch records."),
            []
        )

    except Exception as e:

        return False, str(e), []


# ---------------------------------------------------------
# UPDATE ASSESSMENT RECORDS IN GOOGLE SHEETS
# ---------------------------------------------------------

def update_course_assessments(updates):

    try:

        apps_script_url = st.secrets.get("apps_script_url", "")

        if not apps_script_url:
            return False, "Google Sheets URL is missing from Streamlit Secrets."

        payload = {
            "action": "update_assessments",
            "updates": updates
        }

        data = json.dumps(payload).encode("utf-8")

        request = urllib.request.Request(
            apps_script_url,
            data=data,
            headers={"Content-Type": "application/json"},
            method="POST"
        )

        with urllib.request.urlopen(request, timeout=30) as response:
            result = json.loads(response.read().decode("utf-8"))

        if result.get("status") == "success":

            return True, result.get(
                "message",
                "Assessment records updated successfully."
            )

        return False, result.get(
            "message",
            "Assessment update failed."
        )

    except Exception as e:

        return False, str(e)


# =========================================================
# GENERATE ASSESSMENT ID
# =========================================================

def generate_assessment_id(
    assessment_type,
    assessment_date,
    co,
    component_type
):

    assessment_codes = {
        "PA1": "P1",
        "PA2": "P2",
        "LE": "LE",
        "LM": "LM",
        "ND": "ND"
    }

    component_codes = {
        "Theory": "T",
        "Practical": "P",
        "Project": "R",
        "Viva": "V",
        "Internship": "I"
    }

    assessment_code = assessment_codes.get(assessment_type)
    component_code = component_codes.get(component_type)

    if not assessment_code or not component_code:

        raise ValueError(
            "Assessment ID cannot be generated for this assessment "
            "or component type."
        )

    date_code = assessment_date.strftime("%d%m%y")

    return f"{assessment_code}{date_code}{co}{component_code}"


# =========================================================
# LOAD COURSE DATA
# =========================================================

@st.cache_data(show_spinner=False)
def load_course_data(file_path, course_list_path=None):

    records = []

    master = pd.read_excel(
        file_path,
        sheet_name=COURSE_SHEET,
        header=0
    )

    required = [
        "Program Code",
        "Program",
        "Program Type",
        "Handling Department"
    ]

    missing = [
        col for col in required
        if col not in master.columns
    ]

    if missing:

        raise ValueError(
            "The All Courses sheet is missing these columns: "
            + ", ".join(missing)
        )

    for _, row in master.iterrows():

        title = clean_text(row.get("Program", ""))
        code_value = clean_text(row.get("Program Code", ""))

        if title and code_value:

            records.append({
                "Course Title": title,
                "Course Code": code_value,
                "Course Type": clean_text(row.get("Program Type", "")),
                "Department": clean_text(
                    row.get("Handling Department", "")
                ),
                "Source": "All_Courses_Consolidated.xlsx"
            })

    if course_list_path and Path(course_list_path).exists():

        course_list = pd.read_excel(
            course_list_path,
            sheet_name=0,
            header=0
        )

        title_col = find_column(
            course_list,
            ["Course Title", "Program", "Program Title"]
        )

        code_col = find_column(
            course_list,
            ["Course Code", "Program Code"]
        )

        type_col = find_column(
            course_list,
            ["Course Type", "Program Type", "Category"]
        )

        if title_col and code_col:

            for _, row in course_list.iterrows():

                title = clean_text(row.get(title_col, ""))
                code_value = clean_text(row.get(code_col, ""))

                if title and code_value:

                    records.append({
                        "Course Title": title,
                        "Course Code": code_value,
                        "Course Type": (
                            clean_text(row.get(type_col, ""))
                            if type_col else ""
                        ),
                        "Department": "",
                        "Source": "Course list.xlsx"
                    })

    result = pd.DataFrame(records)

    if result.empty:

        raise ValueError(
            "No course titles and course codes were found in the Excel files."
        )

    result["_title_key"] = result["Course Title"].apply(normalise)
    result["_type_key"] = result["Course Type"].apply(normalise)
    result["_department_key"] = result["Department"].apply(
        department_key
    )

    return result.drop_duplicates(
        subset=[
            "_title_key",
            "Course Code",
            "_type_key",
            "_department_key"
        ]
    ).reset_index(drop=True)


# =========================================================
# LOAD STUDENT DATA
# =========================================================

@st.cache_data(show_spinner=False)
def load_student_data(file_path):

    df = pd.read_csv(
        file_path,
        dtype=str,
        encoding="utf-8-sig"
    )

    df.columns = [clean_text(c) for c in df.columns]

    aliases = {
        "Student ID": [
            "Student ID",
            "StudentID",
            "Student Id"
        ],
        "Admission No": [
            "Admission No",
            "Admission Number",
            "AdmissionNo"
        ],
        "Student Name": [
            "Student Name",
            "Name"
        ],
        "Batch": ["Batch"],
        "Category": [
            "Category",
            "Programme Type",
            "Program Type"
        ],
        "Subject": [
            "Subject",
            "Department"
        ],
        "Program Title": [
            "Program Title",
            "Programme Title",
            "Course",
            "Course Title"
        ]
    }

    rename_map = {}

    for standard_name, names in aliases.items():

        found = find_column(df, names)

        if found:
            rename_map[found] = standard_name

    df = df.rename(columns=rename_map)

    required = [
        "Student ID",
        "Admission No",
        "Student Name",
        "Batch",
        "Category",
        "Subject",
        "Program Title"
    ]

    missing = [
        col for col in required
        if col not in df.columns
    ]

    if missing:

        raise ValueError(
            "CSV-4 is missing these columns: "
            + ", ".join(missing)
        )

    for col in required:
        df[col] = df[col].apply(clean_text)

    return df


# =========================================================
# COURSE CODE LOOKUP
# =========================================================

def get_course_code(
    course_lookup,
    department,
    programme_type,
    course_title
):

    title_key = normalise(course_title)
    type_key = normalise(programme_type)

    candidates = course_lookup[
        course_lookup["_title_key"] == title_key
    ].copy()

    if candidates.empty:

        return "", (
            "No matching course title was found in either Excel file."
        )

    type_matches = candidates[
        candidates["_type_key"] == type_key
    ]

    if not type_matches.empty:
        candidates = type_matches

    def base_department(value):

        key = department_key(value)
        key = key.replace("sf", "")

        return key

    candidates["_base_department_key"] = (
        candidates["Department"].apply(base_department)
    )

    wanted_department = base_department(department)

    dept_matches = candidates[
        candidates["_base_department_key"] == wanted_department
    ]

    if not dept_matches.empty:
        candidates = dept_matches

    codes = sorted({
        clean_text(value)
        for value in candidates["Course Code"].tolist()
        if clean_text(value)
    })

    if len(codes) == 1:
        return codes[0], ""

    if len(codes) > 1:

        exact_type = candidates[
            candidates["_type_key"] == type_key
        ]

        exact_codes = sorted({
            clean_text(value)
            for value in exact_type["Course Code"].tolist()
            if clean_text(value)
        })

        if len(exact_codes) == 1:
            return exact_codes[0], ""

        return "", (
            "More than one different course code matches this title. "
            "The code is left blank to avoid displaying an incorrect code."
        )

    return "", "No course code is available for this course."


# =========================================================
# DIRECT ENTRY FUNCTIONS
# =========================================================

def make_entry_columns(selected_cos):

    columns = {
        "Admission No": st.column_config.TextColumn(
            "Admission No",
            disabled=True,
            width="medium"
        ),
        "Student Name": st.column_config.TextColumn(
            "Student Name",
            disabled=True,
            width="large"
        )
    }

    for co in selected_cos:

        columns[f"{co} Mark Obtained"] = (
            st.column_config.NumberColumn(
                f"{co} Mark Obtained",
                min_value=0.0,
                step=0.5,
                format="%.2f"
            )
        )

        columns[f"{co} Maximum Mark"] = (
            st.column_config.NumberColumn(
                f"{co} Maximum Mark",
                min_value=0.0,
                step=0.5,
                format="%.2f"
            )
        )

    return columns


def make_blank_entry(
    student_df,
    selected_cos,
    co_max_marks=None
):

    co_max_marks = co_max_marks or {}

    result = student_df[
        ["Admission No", "Student Name"]
    ].copy()

    for co in selected_cos:

        result[f"{co} Mark Obtained"] = 0.0

        result[f"{co} Maximum Mark"] = float(
            co_max_marks.get(co, 0.0)
        )

    return result


# =========================================================
# FINAL SUBMITTED TABLE - DISPLAY ONLY
# =========================================================

def show_final_report(report_key):

    if report_key not in st.session_state:
        return

    report_df = st.session_state[report_key].copy()

    st.markdown("### Final Submitted Table")

    st.caption(
        "The submitted student marks are displayed below. "
        "The records are saved in Google Sheets."
    )

    st.dataframe(
        report_df,
        use_container_width=True,
        hide_index=True
    )


# =========================================================
# PROCESS CLASSROOM / MOODLE UPLOAD
# =========================================================

def process_marks_upload(
    uploaded_file,
    roster,
    assessment_date
):

    other_sheets = []

    # -----------------------------------------------------
    # READ CSV OR EXCEL FILE
    # -----------------------------------------------------

    if uploaded_file.name.lower().endswith(".csv"):

        uploaded_df = pd.read_csv(
            uploaded_file,
            dtype=str,
            encoding="utf-8-sig"
        )

        other_sheets = [uploaded_df.copy()]

    else:

        excel_sheets = pd.read_excel(
            uploaded_file,
            sheet_name=None,
            dtype=str
        )

        if not excel_sheets:
            raise ValueError("The uploaded Excel file is empty.")

        # Find the sheet containing student marks.
        uploaded_df = None

        for sheet_name, sheet_df in excel_sheets.items():

            if sheet_df.empty:
                continue

            sheet_df.columns = [
                clean_text(col) or "Unnamed Column"
                for col in sheet_df.columns
            ]

            possible_email = find_column(sheet_df, [
                "Email",
                "Email Address",
                "Student Email",
                "User Email",
                "Email ID",
                "E-mail",
                "E-mail Address"
            ])

            possible_obtained = find_column(sheet_df, [
                "Obtained CO",
                "Obtained Marks",
                "Marks Obtained",
                "Grade",
                "Score",
                "Points Earned",
                "Earned Points",
                "Marks"
            ])

            if possible_obtained is None:

                possible_obtained = next(
                    (
                        col for col in sheet_df.columns
                        if extract_maximum_from_heading(col) is not None
                    ),
                    None
                )

            if possible_email and possible_obtained:

                uploaded_df = sheet_df.copy()
                break

        if uploaded_df is None:

            uploaded_df = list(excel_sheets.values())[0].copy()

            uploaded_df.columns = [
                clean_text(col) or "Unnamed Column"
                for col in uploaded_df.columns
            ]

        other_sheets = [
            sheet.copy()
            for sheet in excel_sheets.values()
            if sheet is not None and not sheet.empty
        ]

    if uploaded_df.empty:

        raise ValueError(
            "The uploaded file contains no student records."
        )

    # -----------------------------------------------------
    # MAKE COLUMN NAMES UNIQUE
    # -----------------------------------------------------

    unique_names = []
    used_names = {}

    for original_name in uploaded_df.columns:

        base_name = clean_text(original_name) or "Unnamed Column"

        count = used_names.get(base_name, 0)
        used_names[base_name] = count + 1

        unique_names.append(
            base_name if count == 0 else f"{base_name}.{count}"
        )

    uploaded_df.columns = unique_names

    # -----------------------------------------------------
    # FIND EMAIL COLUMN
    # -----------------------------------------------------

    email_col = find_column(uploaded_df, [
        "Email",
        "Email Address",
        "Student Email",
        "User Email",
        "Email ID",
        "E-mail",
        "E-mail Address"
    ])

    if email_col is None:

        raise ValueError(
            "Email Address column was not found in the uploaded file."
        )

    # -----------------------------------------------------
    # FIND OBTAINED MARK COLUMN
    # -----------------------------------------------------

    obtained_col = find_column(uploaded_df, [
        "Obtained CO",
        "Obtained Marks",
        "Marks Obtained",
        "Grade",
        "Score",
        "Points Earned",
        "Earned Points",
        "Marks",
        "Grade/10",
        "Grade/15",
        "Grade/15.00",
        "Grade/20"
    ])

    # Also support headings such as Grade/25, Grade/30, etc.
    if obtained_col is None:

        for column in uploaded_df.columns:

            if extract_maximum_from_heading(column) is not None:

                obtained_col = column
                break

    if obtained_col is None:

        raise ValueError(
            "Obtained CO / Grade / Score column was not found."
        )

    # -----------------------------------------------------
    # DETECT MAXIMUM MARK AUTOMATICALLY
    # -----------------------------------------------------

    maximum_values, maximum_message = get_upload_maximum_marks(
        uploaded_df,
        obtained_col,
        other_sheets
    )

    if maximum_values is None:

        raise ValueError(maximum_message)

    # -----------------------------------------------------
    # PREPARE ROSTER
    # -----------------------------------------------------

    roster = roster[
        ["Admission No", "Student Name"]
    ].copy()

    roster["Admission No"] = roster[
        "Admission No"
    ].apply(clean_text)

    roster["_admission_key"] = roster[
        "Admission No"
    ].apply(normalise)

    roster_keys = set(
        roster["_admission_key"].dropna().astype(str)
    )

    # -----------------------------------------------------
    # EXTRACT ADMISSION NUMBER FROM EMAIL
    # -----------------------------------------------------

    def extract_admission_number(email_value):

        email_text = clean_text(email_value)

        local_part = email_text.split("@", 1)[0]

        digit_groups = re.findall(r"(\d+)", local_part)

        if not digit_groups:
            return ""

        for candidate in reversed(digit_groups):

            if normalise(candidate) in roster_keys:
                return candidate

        return digit_groups[-1]

    processed = uploaded_df.copy()

    processed["_admission_number"] = processed[
        email_col
    ].apply(extract_admission_number)

    processed["_admission_key"] = processed[
        "_admission_number"
    ].apply(normalise)

    name_map = dict(zip(
        roster["_admission_key"],
        roster["Student Name"]
    ))

    admission_map = dict(zip(
        roster["_admission_key"],
        roster["Admission No"]
    ))

    # -----------------------------------------------------
    # CONVERT OBTAINED AND MAXIMUM MARKS
    # -----------------------------------------------------

    obtained_values = pd.to_numeric(
        processed[obtained_col].astype(str).str.replace(
            ",",
            "",
            regex=False
        ),
        errors="coerce"
    )

    maximum_values = pd.to_numeric(
        maximum_values,
        errors="coerce"
    )

    result = pd.DataFrame({

        "Admission No": processed["_admission_key"].map(
            admission_map
        ).fillna(processed["_admission_number"]),

        "Student Name": processed["_admission_key"].map(
            name_map
        ).fillna(""),

        "Obtained CO": obtained_values,

        "Max CO": maximum_values,

        "Date": assessment_date.strftime("%d/%m/%Y")
    })

    result = result.reset_index(drop=True)

    # Store the detection explanation for display.
    result.attrs["maximum_message"] = maximum_message

    return result


# =========================================================
# INSTITUTIONAL LOGIN, ROLE VERIFICATION AND COURSE ACCESS
# =========================================================

AUTH_TEACHER_FILE = "teachers.xlsx"
AUTH_STUDENT_FILE = "students.csv"


def auth_text(value):
    if pd.isna(value):
        return ""
    return " ".join(str(value).replace("\u00a0", " ").strip().split())


def auth_email(value):
    return auth_text(value).casefold()


def auth_logout():
    for key in list(st.session_state.keys()):
        if key.startswith("teacher_") or key in {
            "logged_in", "user_role", "user_name", "user_email",
            "teacher_courses", "selected_course_details", "data_entry_unlocked"
        }:
            st.session_state.pop(key, None)
    st.logout()


@st.cache_data(show_spinner=False)
def load_auth_rosters():
    teacher_df = pd.read_excel(AUTH_TEACHER_FILE, dtype=str).fillna("")
    student_roster = pd.read_csv(
        AUTH_STUDENT_FILE, dtype=str, encoding="utf-8-sig", keep_default_na=False
    )
    teacher_df.columns = [auth_text(c).casefold() for c in teacher_df.columns]
    student_roster.columns = [auth_text(c).casefold() for c in student_roster.columns]
    return teacher_df, student_roster


required_auth_files = [
    f for f in (AUTH_TEACHER_FILE, AUTH_STUDENT_FILE) if not Path(f).exists()
]
if required_auth_files:
    st.error("Missing login roster file(s): " + ", ".join(required_auth_files))
    st.info("Keep teachers.xlsx and students.csv beside app.py.")
    st.stop()

try:
    auth_teachers, auth_students = load_auth_rosters()
except Exception as exc:
    st.error(f"Unable to load institutional login records: {exc}")
    st.stop()

teacher_required_columns = [
    "course code", "semester", "course name", "course type",
    "offering department", "teacher name", "email id"
]
student_required_columns = [
    "first name [required]", "last name [required]", "email address [required]"
]
missing_teacher_columns = [c for c in teacher_required_columns if c not in auth_teachers.columns]
missing_student_columns = [c for c in student_required_columns if c not in auth_students.columns]
if missing_teacher_columns or missing_student_columns:
    if missing_teacher_columns:
        st.error("Missing teachers.xlsx columns: " + ", ".join(missing_teacher_columns))
    if missing_student_columns:
        st.error("Missing students.csv columns: " + ", ".join(missing_student_columns))
    st.stop()

# Streamlit's authentication API is available only in supported recent releases.
# Use getattr for the login-state property so an older/mismatched runtime does not
# crash with AttributeError before we can show a useful message.
if not hasattr(st, "user") or not callable(getattr(st, "login", None)):
    st.error(
        "Institutional Google sign-in is unavailable in this Streamlit runtime. "
        "Update the app dependencies and redeploy."
    )
    st.stop()

try:
    current_user = st.user
    is_logged_in = bool(getattr(current_user, "is_logged_in", False))
except Exception:
    is_logged_in = False

if not is_logged_in:
    st.title("CO-PO Data Entry Dashboard")
    st.caption("Institutional Academic Assessment Portal")
    st.info("Sign in using your verified BCM College institutional Google account.")
    if st.button("Login using Institutional Mail ID", use_container_width=True):
        st.login()
    st.stop()

signed_in_email = auth_email(current_user.get("email", ""))
verified_email = current_user.get("email_verified", False)
if not signed_in_email or verified_email is not True or not signed_in_email.endswith("@bcmcollege.ac.in"):
    st.error("Access denied. Please sign in using your verified @bcmcollege.ac.in Google account.")
    if st.button("Sign out"):
        auth_logout()
    st.stop()

teacher_match = auth_teachers[
    auth_teachers["email id"].apply(auth_email).eq(signed_in_email)
].copy()
student_match = auth_students[
    auth_students["email address [required]"].apply(auth_email).eq(signed_in_email)
].copy()

if not teacher_match.empty and not student_match.empty:
    st.error("This email appears in both teacher and student records. Please contact the administrator.")
    if st.button("Sign out"):
        auth_logout()
    st.stop()
elif not teacher_match.empty:
    teacher_name = auth_text(teacher_match["teacher name"].iloc[0])
    if not teacher_name:
        st.error("Teacher name is missing in teachers.xlsx.")
        st.stop()
    st.session_state["user_role"] = "Teacher"
    st.session_state["user_name"] = teacher_name
    st.session_state["user_email"] = signed_in_email
    st.session_state["teacher_courses"] = teacher_match
elif not student_match.empty:
    student_row = student_match.iloc[0]
    student_name = (
        auth_text(student_row["first name [required]"]) + " " +
        auth_text(student_row["last name [required]"])
    ).strip()
    st.session_state["user_role"] = "Student"
    st.session_state["user_name"] = student_name
    st.session_state["user_email"] = signed_in_email
    st.session_state["teacher_courses"] = None
    st.session_state["selected_course_details"] = None
else:
    st.error("Your institutional email is not registered in teachers.xlsx or students.csv.")
    if st.button("Sign out"):
        auth_logout()
    st.stop()

header_left, header_right = st.columns([5, 1])
with header_left:
    st.success(f"Welcome, {st.session_state['user_name']}")
    st.caption(f"Signed in as {st.session_state['user_email']} · Role: {st.session_state['user_role']}")
with header_right:
    if st.button("Logout", key="auth_logout_button", use_container_width=True):
        auth_logout()

if st.session_state["user_role"] == "Student":
    st.title("Student Dashboard")
    st.info("Student login successful. Student access is separate from teacher mark-entry functions.")
    st.stop()

# Teacher: course options are restricted to the authenticated teacher's allocations.
assigned_courses = st.session_state["teacher_courses"].copy()
for col in teacher_required_columns:
    assigned_courses[col] = assigned_courses[col].apply(auth_text)
assigned_courses = assigned_courses[
    assigned_courses["course type"].ne("")
    & assigned_courses["semester"].ne("")
    & assigned_courses["course name"].ne("")
    & assigned_courses["course code"].ne("")
    & assigned_courses["offering department"].ne("")
].copy()
if assigned_courses.empty:
    st.error("No complete course allocation was found for this teacher in teachers.xlsx.")
    st.stop()


def reset_teacher_course_type():
    for key in ("teacher_semester", "teacher_course_name"):
        st.session_state.pop(key, None)
    st.session_state["selected_course_details"] = None
    st.session_state["data_entry_unlocked"] = False


def reset_teacher_semester():
    st.session_state.pop("teacher_course_name", None)
    st.session_state["selected_course_details"] = None
    st.session_state["data_entry_unlocked"] = False


def reset_teacher_course_name():
    st.session_state["selected_course_details"] = None
    st.session_state["data_entry_unlocked"] = False


st.subheader("Teacher Course Selection")
st.caption("Choose only a course assigned to your institutional account.")
course_types = sorted(assigned_courses["course type"].unique().tolist(), key=str.casefold)
selected_course_type = st.selectbox(
    "Course Type", course_types, index=None, placeholder="Select Course Type",
    key="teacher_course_type", on_change=reset_teacher_course_type
)
if selected_course_type is not None:
    type_courses = assigned_courses[assigned_courses["course type"].eq(selected_course_type)].copy()
else:
    type_courses = assigned_courses.iloc[0:0].copy()


def semester_sort(value):
    match = re.search(r"\d+", str(value))
    return (0, int(match.group())) if match else (1, str(value).casefold())

semesters = sorted(type_courses["semester"].unique().tolist(), key=semester_sort)
selected_semester = st.selectbox(
    "Semester", semesters, index=None, placeholder="Select Semester",
    key="teacher_semester", disabled=selected_course_type is None,
    on_change=reset_teacher_semester
)
if selected_semester is not None:
    semester_courses = type_courses[type_courses["semester"].eq(selected_semester)].copy()
else:
    semester_courses = type_courses.iloc[0:0].copy()
course_names = sorted(semester_courses["course name"].unique().tolist(), key=str.casefold)
selected_course_name = st.selectbox(
    "Course Name", course_names, index=None, placeholder="Select Course Name",
    key="teacher_course_name", disabled=selected_semester is None,
    on_change=reset_teacher_course_name
)

course_details = None
if selected_course_name is not None:
    chosen_rows = semester_courses[semester_courses["course name"].eq(selected_course_name)].copy()
    unique_codes = sorted(set(chosen_rows["course code"].tolist()))
    unique_departments = sorted(set(chosen_rows["offering department"].tolist()))
    if len(unique_codes) == 1 and len(unique_departments) == 1:
        course_details = {
            "Teacher Name": st.session_state["user_name"],
            "Email ID": st.session_state["user_email"],
            "Offering Department": unique_departments[0],
            "Course Type": selected_course_type,
            "Semester": selected_semester,
            "Course Name": selected_course_name,
            "Course Code": unique_codes[0],
        }
        st.text_input("Course Code", value=unique_codes[0], disabled=True)
    else:
        st.error("This course selection maps to multiple course codes or departments. Please contact the administrator.")

if course_details is not None:
    st.session_state["selected_course_details"] = course_details
else:
    st.session_state["selected_course_details"] = None
    if selected_course_name is None:
        st.text_input("Course Code", value="", disabled=True)

if st.button("Continue to Data Entry", type="primary", use_container_width=True):
    if course_details is None:
        st.warning("Please select a valid assigned course before continuing.")
    else:
        st.session_state["data_entry_unlocked"] = True
        st.rerun()

if not st.session_state.get("data_entry_unlocked", False) or not st.session_state.get("selected_course_details"):
    st.info("Select your assigned course and choose Continue to Data Entry to open the mark-entry dashboard.")
    st.stop()

course_details = st.session_state["selected_course_details"]
st.divider()

# =========================================================
# LOAD STUDENT ROSTER AND APPLY AUTHENTICATED COURSE
# =========================================================

if not Path(STUDENT_FILE).exists():
    st.error(
        f"Required student roster file '{STUDENT_FILE}' was not found "
        "in the same folder as app.py."
    )
    st.stop()

try:
    student_df = load_student_data(STUDENT_FILE)
except Exception as exc:
    st.error(f"Unable to load csv-4.csv: {exc}")
    st.stop()

selected_department = clean_text(course_details["Offering Department"])
selected_programme_type = clean_text(course_details["Course Type"])
selected_course = clean_text(course_details["Course Name"])
course_code = clean_text(course_details["Course Code"])
course_code_message = ""

# Filter by all three roster dimensions. Never fall back to another course.
matching_students = student_df[
    student_df["Subject"].apply(normalise).eq(normalise(selected_department))
    & student_df["Category"].apply(normalise).eq(normalise(selected_programme_type))
    & student_df["Program Title"].apply(normalise).eq(normalise(selected_course))
].copy()

st.subheader("Selected Course")
course_col, type_col, code_col, count_col = st.columns([2, 1.3, 1.2, 1])
with course_col:
    st.text_input("Course Name", value=selected_course, disabled=True)
with type_col:
    st.text_input("Course Type", value=selected_programme_type, disabled=True)
with code_col:
    st.text_input("Course Code", value=course_code, disabled=True)
with count_col:
    st.metric("Students", len(matching_students))
st.caption(f"Offering Department: {selected_department} · Semester: {course_details['Semester']}")

if matching_students.empty:
    st.error(
        "No students were found in csv-4.csv for this exact combination of "
        "Offering Department, Course Type and Course Name. Data entry is blocked "
        "to prevent marks being recorded against the wrong course."
    )
    st.stop()


# =========================================================
# CREATE TWO TABS
# =========================================================

tab_data_entry, tab_edit_assessment = st.tabs([
    "Mark Entry",
    "Edit score"
])


# =========================================================
# TAB 1 - MARK ENTRY
# =========================================================

with tab_data_entry:

    st.divider()

    st.subheader("Assessment and Data Entry")

    a1, a2, a3, a4 = st.columns([1.0, 1.25, 1.35, 1.45])

    with a1:

        assessment_type = st.selectbox(
            "Assessment Type",
            options=[""] + ASSESSMENT_TYPES,
            index=0,
            format_func=lambda x: (
                "Select Assessment" if x == "" else x
            ),
            key="assessment_type_v3"
        )

    with a2:

        selected_assessment_date = st.date_input(
            "Assessment Date",
            value=date.today(),
            format="DD/MM/YYYY",
            key="assessment_date_v3"
        )

    with a3:

        course_component = st.selectbox(
            "Component Type",
            options=[""] + COMPONENT_TYPES,
            index=0,
            format_func=lambda x: (
                "Select Component" if x == "" else x
            ),
            key="component_type_v3"
        )

    with a4:

        entry_method = st.selectbox(
            "Data Entry Method",
            options=[
                "",
                "Direct Entry",
                "Google Classroom",
                "Moodle"
            ],
            index=0,
            format_func=lambda x: (
                "Select Entry Method" if x == "" else x
            ),
            key="entry_method_v4"
        )


    # -----------------------------------------------------
    # INITIALISE SETTINGS
    # -----------------------------------------------------

    selected_cos = []
    co_max_marks = {}
    number_of_cos = None
    upload_selected_co = None


    # -----------------------------------------------------
    # DIRECT ENTRY SETTINGS
    # -----------------------------------------------------

    if entry_method == "Direct Entry":

        st.markdown("#### Direct Entry Settings")

        d1, d2 = st.columns([1, 2])

        with d1:

            number_of_cos = st.number_input(
                "Number of COs in course",
                min_value=1,
                max_value=20,
                value=4,
                step=1,
                key="number_of_cos_v3"
            )

        available_cos = [
            f"CO{i}"
            for i in range(1, int(number_of_cos) + 1)
        ]

        with d2:

            selected_cos = st.multiselect(
                "Select COs in assessment",
                options=available_cos,
                default=[],
                placeholder="Select one or more COs",
                key=(
                    f"selected_cos_v3_{normalise(selected_course)}_"
                    f"{normalise(assessment_type)}"
                )
            )

        if selected_cos:

            st.write("Maximum mark for each selected CO")

            max_mark_columns = st.columns(
                min(len(selected_cos), 5)
            )

            for index, co in enumerate(selected_cos):

                with max_mark_columns[index % len(max_mark_columns)]:

                    co_max_marks[co] = st.number_input(
                        f"{co} Maximum Mark",
                        min_value=0.0,
                        value=0.0,
                        step=0.5,
                        format="%.2f",
                        key=(
                            f"direct_max_mark_{normalise(selected_course)}_"
                            f"{normalise(assessment_type)}_{co}"
                        )
                    )


    # -----------------------------------------------------
    # CLASSROOM / MOODLE SETTINGS
    # -----------------------------------------------------

    elif entry_method in ["Google Classroom", "Moodle"]:

        upload_selected_co = st.selectbox(
            "Select CO in assessment",
            options=[
                f"CO{i}" for i in range(1, 21)
            ],
            index=0,
            key=(
                f"upload_selected_co_{normalise(selected_course)}_"
                f"{normalise(assessment_type)}_"
                f"{entry_method.lower().replace(' ', '_')}"
            )
        )


    # -----------------------------------------------------
    # SESSION CONTEXT
    # -----------------------------------------------------

    base_context = "_".join([
        normalise(selected_department),
        normalise(selected_programme_type),
        normalise(selected_course),
        normalise(assessment_type),
        selected_assessment_date.strftime("%Y%m%d"),
        normalise(course_component),
        normalise(entry_method),
        normalise(upload_selected_co or "")
    ])


    # =====================================================
    # DIRECT ENTRY
    # =====================================================

    if not entry_method:

        st.info("Please select a Data Entry Method.")

    elif entry_method == "Direct Entry":

        st.markdown("#### Direct Entry")

        direct_context = "_".join([
            base_context,
            "direct"
        ])

        direct_submission_key = (
            f"direct_submitted_{direct_context}"
        )

        direct_report_key = (
            f"direct_report_{direct_context}"
        )

        direct_table_key = (
            f"direct_marks_{direct_context}"
        )

        direct_edit_mode_key = (
            f"direct_edit_mode_{direct_context}"
        )

        is_direct_submitted = st.session_state.get(
            direct_submission_key,
            False
        )

        if not selected_course:

            st.info(
                "Please select a Department, Programme Type and Course."
            )

        elif not assessment_type:

            st.info("Please select an Assessment Type.")

        elif not course_component:

            st.info("Please select a Component Type.")

        elif not selected_cos:

            st.info("Please select at least one CO.")

        elif any(
            float(co_max_marks.get(co, 0.0)) <= 0
            for co in selected_cos
        ):

            st.warning(
                "Enter a maximum mark greater than zero for every selected CO."
            )

        else:

            selected_student_rows = matching_students[
                ["Admission No", "Student Name"]
            ].drop_duplicates().reset_index(drop=True)

            if selected_student_rows.empty:

                st.warning(
                    "No students were found for this course in CSV-4."
                )

            else:

                st.write(
                    "Enter the marks obtained for each student. "
                    "The maximum marks are initially taken from the settings "
                    "above, but you can change the maximum mark for an "
                    "individual student in the table."
                )

                if direct_table_key not in st.session_state:

                    st.session_state[direct_table_key] = make_blank_entry(
                        selected_student_rows,
                        selected_cos,
                        co_max_marks
                    )

                current_entry = st.session_state[
                    direct_table_key
                ].copy()

                expected_columns = (
                    ["Admission No", "Student Name"]
                    + [
                        col
                        for co in selected_cos
                        for col in (
                            f"{co} Mark Obtained",
                            f"{co} Maximum Mark"
                        )
                    ]
                )

                if (
                    list(current_entry.columns) != expected_columns
                    or len(current_entry) != len(selected_student_rows)
                ):

                    rebuilt = make_blank_entry(
                        selected_student_rows,
                        selected_cos,
                        co_max_marks
                    )

                    for col in expected_columns:

                        if col in current_entry.columns:

                            old_values = current_entry[col].tolist()

                            for row_index in range(
                                min(len(old_values), len(rebuilt))
                            ):

                                rebuilt.at[row_index, col] = (
                                    old_values[row_index]
                                )

                    st.session_state[direct_table_key] = rebuilt

                edited_marks = st.data_editor(
                    st.session_state[direct_table_key],
                    use_container_width=True,
                    hide_index=True,
                    num_rows="fixed",
                    column_config=make_entry_columns(selected_cos),
                    disabled=is_direct_submitted,
                    key=f"direct_marks_editor_{direct_context}"
                )

                st.session_state[direct_table_key] = (
                    edited_marks.copy()
                )

                # -----------------------------------------
                # VALIDATE DIRECT ENTRY MARKS
                # -----------------------------------------

                invalid_rows = []
                invalid_max_rows = []

                for co in selected_cos:

                    obtained_col = f"{co} Mark Obtained"
                    maximum_col = f"{co} Maximum Mark"

                    obtained_values = pd.to_numeric(
                        edited_marks[obtained_col],
                        errors="coerce"
                    )

                    maximum_values = pd.to_numeric(
                        edited_marks[maximum_col],
                        errors="coerce"
                    )

                    invalid_max = (
                        maximum_values.isna()
                        | (maximum_values <= 0)
                    )

                    invalid = (
                        obtained_values.isna()
                        | (obtained_values < 0)
                        | (obtained_values > maximum_values)
                    )

                    if invalid_max.any():

                        invalid_max_rows.extend(
                            edited_marks.loc[
                                invalid_max,
                                "Admission No"
                            ].astype(str).tolist()
                        )

                    if invalid.any():

                        invalid_rows.extend(
                            edited_marks.loc[
                                invalid,
                                "Admission No"
                            ].astype(str).tolist()
                        )

                if invalid_max_rows:

                    st.error(
                        "Maximum marks must be greater than zero. "
                        "Please correct: "
                        + ", ".join(sorted(set(invalid_max_rows)))
                    )

                if invalid_rows:

                    st.error(
                        "Obtained marks cannot be negative or greater than "
                        "the individual maximum mark. Please correct: "
                        + ", ".join(sorted(set(invalid_rows)))
                    )

                # -----------------------------------------
                # SUBMIT DIRECT ENTRY
                # -----------------------------------------

                if not is_direct_submitted:

                    if st.button(
                        "Submit",
                        key=f"direct_submit_button_{direct_context}"
                    ):

                        if invalid_rows or invalid_max_rows:

                            st.error(
                                "Please correct invalid marks before submitting."
                            )

                        else:

                            date_text = selected_assessment_date.strftime(
                                "%d/%m/%Y"
                            )

                            report_rows = []

                            for _, student_row in edited_marks.iterrows():

                                for co in selected_cos:

                                    report_rows.append({

                                        "Admission No": student_row[
                                            "Admission No"
                                        ],

                                        "Student Name": student_row[
                                            "Student Name"
                                        ],

                                        "Program": selected_programme_type,

                                        "Course Code": course_code,

                                        "Course Name": selected_course,

                                        "Component Type": course_component,

                                        "Assessment Type": assessment_type,

                                        "Assessment Date": date_text,

                                        "CO Mark Obtained": float(
                                            student_row[
                                                f"{co} Mark Obtained"
                                            ]
                                        ),

                                        "CO Maximum Mark": float(
                                            student_row[
                                                f"{co} Maximum Mark"
                                            ]
                                        )
                                    })

                            report_df = pd.DataFrame(report_rows)

                            try:

                                google_sheet_values = []

                                for _, student_row in edited_marks.iterrows():

                                    for co in selected_cos:

                                        assessment_id = generate_assessment_id(
                                            assessment_type,
                                            selected_assessment_date,
                                            co,
                                            course_component
                                        )

                                        google_sheet_values.append([

                                            str(
                                                student_row["Admission No"]
                                            ),

                                            str(
                                                student_row["Student Name"]
                                            ),

                                            str(selected_programme_type),

                                            str(course_code),

                                            str(selected_course),

                                            assessment_id,

                                            float(
                                                student_row[
                                                    f"{co} Mark Obtained"
                                                ]
                                            ),

                                            float(
                                                student_row[
                                                    f"{co} Maximum Mark"
                                                ]
                                            ),

                                            "",

                                            "Pending"
                                        ])

                                is_edit = st.session_state.get(
                                    direct_edit_mode_key,
                                    False
                                )

                                if not is_edit:

                                    duplicate_status, duplicate_message = (
                                        check_google_sheets_duplicates(
                                            selected_department,
                                            google_sheet_values
                                        )
                                    )

                                    if duplicate_status == "duplicate":

                                        st.warning(
                                            "This data has already been "
                                            "recorded for this assessment "
                                            "and date. Please check the "
                                            "existing record."
                                        )

                                    elif duplicate_status != "clear":

                                        st.error(
                                            "Duplicate check failed: "
                                            f"{duplicate_message}"
                                        )

                                    else:

                                        success, message = upload_to_google_sheets(
                                            selected_department,
                                            google_sheet_values,
                                            is_edit=is_edit
                                        )

                                        if success:

                                            st.session_state[
                                                direct_report_key
                                            ] = report_df

                                            st.session_state[
                                                "_google_sheet_upload_status"
                                            ] = (
                                                True,
                                                message
                                            )

                                            st.session_state[
                                                direct_submission_key
                                            ] = True

                                            st.session_state[
                                                direct_edit_mode_key
                                            ] = False

                                            st.rerun()

                                        else:

                                            st.error(
                                                f"Google Sheets upload failed: {message}"
                                            )

                                else:

                                    success, message = upload_to_google_sheets(
                                        selected_department,
                                        google_sheet_values,
                                        is_edit=True
                                    )

                                    if success:

                                        st.session_state[
                                            direct_report_key
                                        ] = report_df

                                        st.session_state[
                                            "_google_sheet_upload_status"
                                        ] = (
                                            True,
                                            message
                                        )

                                        st.session_state[
                                            direct_submission_key
                                        ] = True

                                        st.session_state[
                                            direct_edit_mode_key
                                        ] = False

                                        st.rerun()

                                    else:

                                        st.error(
                                            f"Google Sheets upload failed: {message}"
                                        )

                            except Exception as e:

                                st.error(
                                    f"Submission failed: {str(e)}"
                                )

                # -----------------------------------------
                # AFTER SUBMISSION
                # -----------------------------------------

                if is_direct_submitted:

                    show_final_report(direct_report_key)

                    if st.button(
                        "Edit CO Table",
                        key=f"direct_edit_co_{direct_context}"
                    ):

                        st.session_state[
                            direct_edit_mode_key
                        ] = True

                        st.session_state[
                            direct_submission_key
                        ] = False

                        st.rerun()


    # =====================================================
    # GOOGLE CLASSROOM / MOODLE UPLOAD
    # =====================================================

    elif entry_method in ["Google Classroom", "Moodle"]:

        st.markdown(f"#### {entry_method} Data Upload")

        upload_context = "_".join([
            base_context,
            normalise(entry_method),
            normalise(upload_selected_co or "")
        ])

        upload_submission_key = (
            f"upload_submitted_{upload_context}"
        )

        upload_report_key = (
            f"upload_report_{upload_context}"
        )

        upload_data_key = (
            f"upload_processed_data_{upload_context}"
        )

        is_upload_submitted = st.session_state.get(
            upload_submission_key,
            False
        )

        if not selected_course:

            st.info(
                "Please select a Department, Programme Type and Course "
                "before uploading."
            )

        elif not assessment_type:

            st.info(
                "Please select an Assessment Type before uploading."
            )

        elif not course_component:

            st.info(
                "Please select a Component Type before uploading."
            )

        elif not upload_selected_co:

            st.info("Please select a CO before uploading.")

        else:

            uploaded_file = st.file_uploader(
                f"Upload {entry_method} marks file",
                type=["csv", "xlsx"],
                key=f"upload_file_{upload_context}",
                disabled=is_upload_submitted
            )

            if uploaded_file is not None and not is_upload_submitted:

                try:

                    upload_fingerprint = (
                        uploaded_file.name,
                        uploaded_file.size
                    )

                    fingerprint_key = (
                        f"{upload_data_key}_fingerprint"
                    )

                    if (
                        st.session_state.get(fingerprint_key)
                        != upload_fingerprint
                    ):

                        uploaded_file.seek(0)

                        processed_upload = process_marks_upload(
                            uploaded_file,
                            matching_students,
                            selected_assessment_date
                        )

                        maximum_message = processed_upload.attrs.get(
                            "maximum_message",
                            "Maximum marks detected."
                        )

                        st.session_state[upload_data_key] = (
                            processed_upload.copy()
                        )

                        st.session_state[
                            f"{upload_data_key}_filename"
                        ] = uploaded_file.name

                        st.session_state[
                            f"{upload_data_key}_maximum_message"
                        ] = maximum_message

                        st.session_state[fingerprint_key] = (
                            upload_fingerprint
                        )

                        st.success(
                            f"{entry_method} file uploaded and processed successfully."
                        )

                        st.info(maximum_message)

                except Exception as exc:

                    st.error(
                        f"Unable to process the uploaded file: {exc}"
                    )

            if upload_data_key in st.session_state:

                processed_result = st.session_state[
                    upload_data_key
                ].copy()

                uploaded_filename = st.session_state.get(
                    f"{upload_data_key}_filename",
                    "uploaded_file"
                )

                maximum_message = st.session_state.get(
                    f"{upload_data_key}_maximum_message",
                    "Maximum marks detected automatically."
                )

                st.info(maximum_message)

                st.metric(
                    "Number of uploaded records",
                    len(processed_result)
                )

                unmatched_count = int(
                    (
                        processed_result["Student Name"]
                        .astype(str)
                        .str.strip() == ""
                    ).sum()
                )

                if unmatched_count:

                    st.warning(
                        f"{unmatched_count} record(s) could not be matched "
                        "with CSV-4. Please check the admission numbers."
                    )

                if not is_upload_submitted:

                    st.subheader("Processed Student Details")

                    upload_editor_key = (
                        f"upload_processed_editor_{upload_context}"
                    )

                    processed_result = st.data_editor(
                        processed_result,
                        use_container_width=True,
                        hide_index=True,
                        num_rows="fixed",
                        key=upload_editor_key,
                        column_config={

                            "Admission No": st.column_config.TextColumn(
                                "Admission No"
                            ),

                            "Student Name": st.column_config.TextColumn(
                                "Student Name"
                            ),

                            "Obtained CO": st.column_config.NumberColumn(
                                "Obtained CO",
                                format="%.2f",
                                min_value=0
                            ),

                            "Max CO": st.column_config.NumberColumn(
                                "Max CO",
                                format="%.2f",
                                min_value=0,
                                disabled=True
                            ),

                            "Date": st.column_config.TextColumn(
                                "Date",
                                disabled=True
                            )
                        }
                    )

                    st.session_state[upload_data_key] = (
                        processed_result.copy()
                    )

                    if st.button(
                        "Submit",
                        key=f"upload_submit_button_{upload_context}"
                    ):

                        obtained_values = pd.to_numeric(
                            processed_result["Obtained CO"],
                            errors="coerce"
                        )

                        maximum_values = pd.to_numeric(
                            processed_result["Max CO"],
                            errors="coerce"
                        )

                        if obtained_values.isna().any():

                            st.error(
                                "Please correct missing or invalid obtained marks "
                                "before submitting."
                            )

                        elif maximum_values.isna().any() or (
                            maximum_values <= 0
                        ).any():

                            st.error(
                                "Maximum marks are missing or invalid. "
                                "Please check the uploaded file."
                            )

                        elif (
                            (obtained_values < 0).any()
                            or (obtained_values > maximum_values).any()
                        ):

                            st.error(
                                "Obtained marks cannot be negative or greater "
                                "than the automatically detected maximum mark."
                            )

                        else:

                            date_text = selected_assessment_date.strftime(
                                "%d/%m/%Y"
                            )

                            report_df = pd.DataFrame({

                                "Admission No": processed_result[
                                    "Admission No"
                                ],

                                "Student Name": processed_result[
                                    "Student Name"
                                ],

                                "Program": selected_programme_type,

                                "Course Code": course_code,

                                "Course Name": selected_course,

                                "Component Type": course_component,

                                "Assessment Type": assessment_type,

                                "Assessment Date": date_text,

                                "CO Mark Obtained": obtained_values,

                                "CO Maximum Mark": maximum_values
                            })

                            try:

                                assessment_id = generate_assessment_id(
                                    assessment_type,
                                    selected_assessment_date,
                                    upload_selected_co,
                                    course_component
                                )

                                google_sheet_values = []

                                for _, row in report_df.iterrows():

                                    google_sheet_values.append([

                                        str(row["Admission No"]),

                                        str(row["Student Name"]),

                                        str(row["Program"]),

                                        str(row["Course Code"]),

                                        str(row["Course Name"]),

                                        assessment_id,

                                        float(row["CO Mark Obtained"]),

                                        float(row["CO Maximum Mark"]),

                                        "",

                                        "Pending"
                                    ])

                                duplicate_status, duplicate_message = (
                                    check_google_sheets_duplicates(
                                        selected_department,
                                        google_sheet_values
                                    )
                                )

                                if duplicate_status == "duplicate":

                                    st.warning(
                                        "This data has already been "
                                        "recorded for this assessment "
                                        "and date. Please check the "
                                        "existing record."
                                    )

                                elif duplicate_status != "clear":

                                    st.error(
                                        "Duplicate check failed: "
                                        f"{duplicate_message}"
                                    )

                                else:

                                    success, message = upload_to_google_sheets(
                                        selected_department,
                                        google_sheet_values,
                                        is_edit=False
                                    )

                                    if success:

                                        st.session_state[
                                            upload_report_key
                                        ] = report_df

                                        st.session_state[
                                            "_google_sheet_upload_status"
                                        ] = (
                                            True,
                                            message
                                        )

                                        st.session_state[
                                            upload_submission_key
                                        ] = True

                                        st.rerun()

                                    else:

                                        st.error(
                                            f"Google Sheets upload failed: {message}"
                                        )

                            except Exception as e:

                                st.error(
                                    f"Submission failed: {str(e)}"
                                )

                else:

                    show_final_report(upload_report_key)

            else:

                st.info(
                    f"Upload the {entry_method} marks file after selecting "
                    "the course and CO. The maximum mark will be detected "
                    "automatically from the uploaded file."
                )


    # =====================================================
    # GOOGLE SHEETS UPLOAD STATUS
    # =====================================================

    if "_google_sheet_upload_status" in st.session_state:

        success, message = st.session_state[
            "_google_sheet_upload_status"
        ]

        if success:
            st.success("Confirmed – Google Sheets updated successfully!")
        else:
            st.error(f"Google Sheets upload failed: {message}")


# =========================================================
# TAB 2 - EDIT SCORE
# =========================================================

with tab_edit_assessment:

    st.subheader("Edit score")

    st.caption(
        "Find submitted student assessment records and update "
        "Obtained Mark or Maximum Mark."
    )

    if not selected_course:

        st.info(
            "Please select a Department, Programme Type and Course above."
        )

    elif not selected_programme_type:

        st.warning("Please select a valid Programme Type.")

    else:

        course_context = "_".join([
            normalise(selected_programme_type),
            normalise(selected_course)
        ])

        records_key = f"edit_assessment_records_{course_context}"
        edit_mode_key = f"edit_assessment_mode_{course_context}"

        # -------------------------------------------------
        # LOAD RECORDS
        # -------------------------------------------------

        if st.button(
            "Load Assessment Details",
            key=f"load_assessment_{course_context}"
        ):

            with st.spinner("Loading records from Google Sheets..."):

                success, message, records = fetch_course_assessments(
                    selected_programme_type,
                    course_code,
                    selected_course
                )

            if success:

                parsed_records = []

                assessment_map = {
                    "P1": "PA1",
                    "P2": "PA2",
                    "LE": "LE",
                    "LM": "LM",
                    "ND": "ND"
                }

                component_map = {
                    "T": "Theory",
                    "P": "Practical",
                    "R": "Project",
                    "V": "Viva",
                    "I": "Internship"
                }

                pattern = (
                    r"^(P1|P2|LE|LM|ND)(\d{6})(CO\d+)(T|P|R|V|I)$"
                )

                for record in records:

                    values = record.get("values", [])

                    if len(values) < 8:
                        continue

                    assessment_id = str(values[5]).strip()

                    match = re.fullmatch(pattern, assessment_id)

                    if not match:
                        continue

                    (
                        assessment_code,
                        date_code,
                        co,
                        component_code
                    ) = match.groups()

                    try:

                        assessment_date = datetime.strptime(
                            date_code,
                            "%d%m%y"
                        ).strftime("%d/%m/%Y")

                    except ValueError:

                        continue

                    obtained = pd.to_numeric(
                        values[6], errors="coerce"
                    )

                    maximum = pd.to_numeric(
                        values[7], errors="coerce"
                    )

                    parsed_records.append({

                        "rowNumber": int(record["rowNumber"]),

                        "expected": values[:6],

                        "Admission No": str(values[0]),
                        "Student Name": str(values[1]),
                        "CO": co,
                        "Assessment ID": assessment_id,

                        "Assessment Type": assessment_map[assessment_code],
                        "Assessment Date": assessment_date,
                        "Component Type": component_map[component_code],

                        "Obtained Mark": (
                            float(obtained) if pd.notna(obtained) else 0.0
                        ),

                        "Maximum Mark": (
                            float(maximum) if pd.notna(maximum) else 0.0
                        )
                    })

                st.session_state[records_key] = parsed_records
                st.session_state[edit_mode_key] = False

                st.success(message)

            else:

                st.error(message)

        # -------------------------------------------------
        # DISPLAY LOADED RECORDS
        # -------------------------------------------------

        if records_key in st.session_state:

            all_records = st.session_state[records_key]

            if not all_records:

                st.warning(
                    "No valid assessment records were found for this course."
                )

            else:

                records_df = pd.DataFrame(all_records)

                f1, f2, f3 = st.columns(3)

                with f1:

                    assessment_options = sorted(
                        records_df["Assessment Type"].unique().tolist()
                    )

                    selected_edit_assessment = st.selectbox(
                        "Assessment Type",
                        assessment_options,
                        key=f"edit_assessment_type_{course_context}"
                    )

                with f2:

                    date_options = sorted(
                        records_df.loc[
                            records_df["Assessment Type"]
                            == selected_edit_assessment,
                            "Assessment Date"
                        ].unique().tolist(),
                        key=lambda x: datetime.strptime(x, "%d/%m/%Y")
                    )

                    selected_edit_date = st.selectbox(
                        "Assessment Date",
                        date_options,
                        key=(
                            f"edit_assessment_date_{course_context}_"
                            f"{selected_edit_assessment}"
                        )
                    )

                with f3:

                    component_options = sorted(
                        records_df.loc[
                            (
                                records_df["Assessment Type"]
                                == selected_edit_assessment
                            )
                            &
                            (
                                records_df["Assessment Date"]
                                == selected_edit_date
                            ),
                            "Component Type"
                        ].unique().tolist()
                    )

                    selected_edit_component = st.selectbox(
                        "Component Type",
                        component_options,
                        key=(
                            f"edit_component_{course_context}_"
                            f"{selected_edit_assessment}_"
                            f"{selected_edit_date}"
                        )
                    )

                # -----------------------------------------
                # FILTER MATCHING RECORDS
                # -----------------------------------------

                filtered_records = records_df[
                    (
                        records_df["Assessment Type"]
                        == selected_edit_assessment
                    )
                    &
                    (
                        records_df["Assessment Date"]
                        == selected_edit_date
                    )
                    &
                    (
                        records_df["Component Type"]
                        == selected_edit_component
                    )
                ].copy()

                st.markdown("### Student Assessment Records")

                st.metric(
                    "Number of records",
                    len(filtered_records)
                )

                display_columns = [
                    "Admission No",
                    "Student Name",
                    "CO",
                    "Obtained Mark",
                    "Maximum Mark"
                ]

                original_records = {
                    int(row["rowNumber"]): row
                    for row in all_records
                }

                # -----------------------------------------
                # READ-ONLY TABLE
                # -----------------------------------------

                if not st.session_state.get(edit_mode_key, False):

                    st.dataframe(
                        filtered_records[display_columns],
                        use_container_width=True,
                        hide_index=True
                    )

                    if st.button(
                        "Edit",
                        key=f"enable_edit_{course_context}"
                    ):

                        st.session_state[edit_mode_key] = True
                        st.rerun()

                # -----------------------------------------
                # EDITABLE TABLE
                # -----------------------------------------

                else:

                    st.info(
                        "You can now change the Obtained Mark "
                        "and Maximum Mark columns."
                    )

                    editable_df = filtered_records[
                        display_columns
                    ].copy()

                    editable_df.index = filtered_records[
                        "rowNumber"
                    ].astype(int)

                    edited_df = st.data_editor(
                        editable_df,
                        use_container_width=True,
                        hide_index=True,
                        num_rows="fixed",
                        key=f"assessment_editor_{course_context}",
                        column_config={

                            "Admission No": st.column_config.TextColumn(
                                "Admission No",
                                disabled=True
                            ),

                            "Student Name": st.column_config.TextColumn(
                                "Student Name",
                                disabled=True
                            ),

                            "CO": st.column_config.TextColumn(
                                "CO",
                                disabled=True
                            ),

                            "Obtained Mark": st.column_config.NumberColumn(
                                "Obtained Mark",
                                min_value=0.0,
                                step=0.5,
                                format="%.2f"
                            ),

                            "Maximum Mark": st.column_config.NumberColumn(
                                "Maximum Mark",
                                min_value=0.0,
                                step=0.5,
                                format="%.2f"
                            )
                        }
                    )

                    save_col, cancel_col = st.columns(2)

                    with save_col:

                        if st.button(
                            "Save Changes",
                            key=f"save_assessment_changes_{course_context}"
                        ):

                            updates = []
                            validation_errors = []

                            for row_number, row in edited_df.iterrows():

                                try:

                                    obtained = float(row["Obtained Mark"])
                                    maximum = float(row["Maximum Mark"])

                                except (ValueError, TypeError):

                                    validation_errors.append(
                                        f"Invalid marks in row {row_number}."
                                    )

                                    continue

                                if (
                                    pd.isna(obtained)
                                    or pd.isna(maximum)
                                    or obtained < 0
                                    or maximum <= 0
                                    or obtained > maximum
                                ):

                                    validation_errors.append(
                                        f"Check marks for Admission No "
                                        f"{row['Admission No']}."
                                    )

                                    continue

                                original = original_records.get(
                                    int(row_number)
                                )

                                if original is None:

                                    validation_errors.append(
                                        f"Original record not found for row "
                                        f"{row_number}."
                                    )

                                    continue

                                if (
                                    obtained != float(original["Obtained Mark"])
                                    or maximum != float(original["Maximum Mark"])
                                ):

                                    updates.append({

                                        "rowNumber": int(row_number),

                                        "expected": original["expected"],

                                        "obtained": obtained,

                                        "maximum": maximum
                                    })

                            if validation_errors:

                                for error in validation_errors:
                                    st.error(error)

                            elif not updates:

                                st.info("No changes were made.")

                            else:

                                with st.spinner(
                                    "Saving changes to Google Sheets..."
                                ):

                                    success, message = (
                                        update_course_assessments(updates)
                                    )

                                if success:

                                    st.success(message)

                                    st.session_state.pop(records_key, None)
                                    st.session_state.pop(edit_mode_key, None)

                                    st.rerun()

                                else:

                                    st.error(message)

                    with cancel_col:

                        if st.button(
                            "Cancel",
                            key=f"cancel_assessment_edit_{course_context}"
                        ):

                            st.session_state[edit_mode_key] = False
                            st.rerun()


# =========================================================
# FOOTER
# =========================================================

st.markdown(
    """
    <div class="app-footer">
        Developed by MIMAMSA | Department of Statistics
    </div>
    """,
    unsafe_allow_html=True
)
