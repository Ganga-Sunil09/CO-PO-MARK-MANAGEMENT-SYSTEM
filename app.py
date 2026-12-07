import streamlit as st
import pandas as pd
import re
import base64
import json
import urllib.request
import unicodedata
from datetime import date, datetime
from pathlib import Path

# =========================================================
# 1. PAGE CONFIGURATION AND PATHS
# =========================================================
st.set_page_config(
    page_title="CO-PO Management Internal",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

BASE_DIR = Path(__file__).resolve().parent
TEACHER_FILE = BASE_DIR / "teachers.xlsx"
LOGIN_STUDENT_FILE = BASE_DIR / "students.csv"
ROSTER_FILE = BASE_DIR / "csv-4.csv"
LOGO_FILE = BASE_DIR / "Logo1.webp.png"

ASSESSMENT_TYPES = ["PA1", "PA2", "LE", "LM", "ND"]
COMPONENT_TYPES = ["Theory", "Practical", "Project", "Viva", "Internship"]

# =========================================================
# 2. SESSION STATE
# =========================================================
DEFAULTS = {
    "logged_in": False,
    "user_role": None,
    "user_name": None,
    "user_email": None,
    "teacher_courses": None,
    "selected_course_details": None,
    "data_entry_unlocked": False,
}
for key, value in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = value


def normalize_email(value):
    return str(value).strip().lower()


def logout_user():
    for key in list(st.session_state.keys()):
        if key.startswith("teacher_") or key.startswith("direct_") or key.startswith("upload_") or key.startswith("edit_assessment_"):
            st.session_state.pop(key, None)
    for key, value in DEFAULTS.items():
        st.session_state[key] = value
    st.logout()


# =========================================================
# 3. GOOGLE LOGIN PAGE
# =========================================================
if not st.user.is_logged_in:
    for key in (
        "logged_in", "user_role", "user_name", "user_email",
        "teacher_courses", "selected_course_details", "data_entry_unlocked"
    ):
        st.session_state[key] = DEFAULTS[key]
    for key in list(st.session_state.keys()):
        if key.startswith("teacher_"):
            st.session_state.pop(key, None)

    st.markdown("""
    
<style>
.stApp {
    background: linear-gradient(135deg, #20243A, #343B50, #20243A);
}

.block-container {
    padding-top: 0rem;
    padding-bottom: 0rem;
}

/* Main animation container */
.intro-container {
    height: 82vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    text-align: center;
}

/* Application name */
.app-name {
    color: #E8D7B5;
    font-size: 45px;
    font-weight: 900;
    letter-spacing: 2px;
    text-transform: uppercase;
    text-shadow: 0px 4px 15px rgba(0,0,0,0.25);
    animation: titleAnimation 2s ease-in-out forwards;
}

/* Developer information */
.developer-info {
    margin-top: 28px;
    text-align: center;
    opacity: 0;
    animation: developerAnimation 1.5s ease forwards;
    animation-delay: 1.8s;
}

.developer-name {
    color: #B99A62;
    font-size: 23px;
    font-weight: 800;
    letter-spacing: 1.5px;
    margin-bottom: 10px;
}

.department {
    color: #E8D7B5;
    font-size: 17px;
    font-weight: 500;
    letter-spacing: 1px;
    line-height: 1.9;
}

.college {
    color: #E8D7B5;
    font-size: 16px;
    font-weight: 400;
    letter-spacing: 0.5px;
}

/* College logo */
.college-logo {
    width: 250px;
    height: auto;
    margin-top: 18px;
    object-fit: contain;
}

/* Animations */
@keyframes titleMoveUp {
    0% {
        transform: translateY(100px);
        opacity: 0;
    }
    100% {
        transform: translateY(-180px);
        opacity: 1;
    }
}

@keyframes titleAnimation {
    0% {
        transform: translateY(100px) scale(0.8);
        opacity: 0;
    }
    50% {
        opacity: 1;
    }
    100% {
        transform: translateY(-20px) scale(1);
        opacity: 1;
    }
}

@keyframes developerAnimation {
    from {
        opacity: 0;
        transform: translateY(35px);
    }
    to {
        opacity: 1;
        transform: translateY(0);
    }
}

/* General button styling */
div.stButton > button {
    background-color: #E8D7B5;
    color: #20243A;
    border-radius: 30px;
    border: none;
    min-height: 48px;
    font-size: 16px;
    font-weight: 700;
}

div.stButton > button:hover {
    background-color: white;
    color: #20243A;
    border: none;
}

/* Login animation */
.login-container {
    margin-top: 8px;
    text-align: center;
    color: #FFFFFF;
    width: 100%;
    opacity: 0;
    animation: loginAnimation 1s ease forwards;
    animation-delay: 3.3s;
}

.login-container p {
    color: #F7F5EF;
    font-size: 16px;
    line-height: 1.6;
    text-align: center;
    margin-top: 0;
}

/* Login button only */
div.st-key-login_button {
    display: flex;
    flex-direction: column;
    align-items: center;
    width: 100% !important;
    visibility: hidden;
    opacity: 0;
    animation: loginAnimation 1s ease forwards;
    animation-delay: 3.3s;
}

div.st-key-login_button div.stButton {
    display: flex;
    justify-content: center;
    width: 100% !important;
}

div.st-key-login_button button {
    width: auto !important;
    min-height: 64px !important;
    margin: 0 auto !important;
    padding: 0.1rem 1rem !important;
    background: transparent !important;
    color: #E8D7B5 !important;
    border: none !important;
    box-shadow: none !important;
}

div.st-key-login_button button p {
    font-size: 44px !important;
    font-weight: 800 !important;
    line-height: 1.2 !important;
}

@keyframes loginAnimation {
    from {
        visibility: visible;
        opacity: 0;
        transform: translateY(35px);
    }
    to {
        visibility: visible;
        opacity: 1;
        transform: translateY(0);
    }
}

div.st-key-login_button button:hover {
    background: transparent !important;
    color: #FFFFFF !important;
    border: none !important;
    box-shadow: none !important;
}

div.st-key-login_button button:focus {
    outline: none !important;
    box-shadow: none !important;
}
</style>

    """, unsafe_allow_html=True)

    logo_html = ""
    if LOGO_FILE.exists():
        logo_b64 = base64.b64encode(LOGO_FILE.read_bytes()).decode("utf-8")
        logo_html = f'<img src="data:image/png;base64,{logo_b64}" class="college-logo"/>'
    else:
        st.warning("Logo1.webp.png was not found beside app.py. The login page will continue without the logo.")

    st.html(f"""
    <div class="intro-container">
      <div class="app-name">MIMAMSA PACE</div>
      <div class="developer-info">
        <div class="developer-name">Processing and Assessment for Continuous Evaluation</div>
        <div class="department">Department of Statistics</div>
        <div class="college">B.C.M. College, Kottayam (Autonomous)</div>
        {logo_html}
      </div>
    </div>
    """)
    left, middle, right = st.columns([1, 2, 1])
    with middle:
        if st.button("Login", key="login_button", use_container_width=True):
            st.login()
    st.markdown("""
    <div class="login-container"><p>
    Sign in using your institutional Google account to access the academic management portal.
    </p></div>
    """, unsafe_allow_html=True)
    st.stop()


# =========================================================
# 4. VERIFY GOOGLE ACCOUNT
# =========================================================
email = normalize_email(st.user.get("email", ""))
email_verified = st.user.get("email_verified", False)

if not email or email_verified is not True or not email.endswith("@bcmcollege.ac.in"):
    st.session_state["logged_in"] = False
    st.error("Access denied. Please sign in using your verified BCM College institutional Google account.")
    if st.button("Sign out"):
        logout_user()
    st.stop()


# =========================================================
# 5. LOAD LOGIN REGISTRY FILES AND IDENTIFY USER
# =========================================================
@st.cache_data
def load_login_data(teacher_path, student_path):
    teachers = pd.read_excel(teacher_path, dtype=str).fillna("")
    students = pd.read_csv(student_path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    teachers.columns = teachers.columns.str.strip().str.lower()
    students.columns = students.columns.str.strip().str.lower()
    return teachers, students


try:
    teachers, login_students = load_login_data(str(TEACHER_FILE), str(LOGIN_STUDENT_FILE))
except Exception as exc:
    st.error("Unable to load the required login data files.")
    st.error(str(exc))
    st.stop()

teacher_required = [
    "course code", "semester", "course name", "course type",
    "offering department", "teacher name", "email id"
]
student_required = [
    "first name [required]", "last name [required]", "email address [required]"
]
missing_teacher = [c for c in teacher_required if c not in teachers.columns]
missing_student = [c for c in student_required if c not in login_students.columns]
if missing_teacher or missing_student:
    st.error("Some required columns are missing from the data files.")
    if missing_teacher:
        st.write("Missing teachers.xlsx columns:", missing_teacher)
    if missing_student:
        st.write("Missing students.csv columns:", missing_student)
    st.stop()

teacher_record = teachers[teachers["email id"].apply(normalize_email) == email].copy()
student_record = login_students[
    login_students["email address [required]"].apply(normalize_email) == email
].copy()

if not teacher_record.empty and not student_record.empty:
    st.session_state["logged_in"] = False
    st.error("This email appears in both teacher and student records. Please contact the administrator.")
    if st.button("Sign out"):
        logout_user()
    st.stop()
elif not teacher_record.empty:
    teacher_name = str(teacher_record["teacher name"].iloc[0]).strip()
    if not teacher_name:
        st.error("Teacher name is missing in teachers.xlsx.")
        if st.button("Sign out"):
            logout_user()
        st.stop()
    st.session_state.update({
        "logged_in": True,
        "user_role": "Teacher",
        "user_name": teacher_name,
        "user_email": email,
        "teacher_courses": teacher_record.copy(),
    })
elif not student_record.empty:
    student = student_record.iloc[0]
    student_name = (
        str(student["first name [required]"]).strip() + " " +
        str(student["last name [required]"]).strip()
    ).strip()
    st.session_state.update({
        "logged_in": True,
        "user_role": "Student",
        "user_name": student_name,
        "user_email": email,
        "teacher_courses": None,
        "selected_course_details": None,
        "data_entry_unlocked": False,
    })
else:
    st.session_state["logged_in"] = False
    st.error("Your institutional email is authenticated, but it is not registered in the college teacher or student records.")
    if st.button("Sign out"):
        logout_user()
    st.stop()


# =========================================================
# 6. COMMON HELPERS FOR DATA ENTRY
# =========================================================
def clean_text(value):
    if pd.isna(value):
        return ""
    value = unicodedata.normalize("NFKC", str(value)).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", value).strip()


def normalise(value):
    value = clean_text(value).casefold()
    return re.sub(r"[\W_]+", "", value, flags=re.UNICODE)


def find_column(df, possible_names):
    lookup = {normalise(col): col for col in df.columns}
    for name in possible_names:
        key = normalise(name)
        if key in lookup:
            return lookup[key]
    return None


# =========================================================
# 7. MAXIMUM MARK DETECTION
# =========================================================
def extract_maximum_from_heading(column_name):
    match = re.search(r"/\s*(\d+(?:\.\d+)?)\s*$", clean_text(column_name))
    if match:
        maximum = float(match.group(1))
        if maximum > 0:
            return maximum
    return None


def find_maximum_mark_column(df, obtained_column=None):
    names = [
        "Maximum CO Mark", "Max CO Mark", "Maximum CO", "Max CO",
        "Maximum Marks", "Maximum Mark", "Max Marks", "Max Mark",
        "Maximum Score", "Max Score", "Points Possible", "Possible Points",
        "Maximum Points", "Maximum Grade", "Grade Maximum", "Grade Out Of",
        "Marks Out Of", "Out Of"
    ]
    found = find_column(df, names)
    return found if found and found != obtained_column else None


def find_total_mark_table_value(dataframes):
    preferred = {
        "maximummarks", "maximummark", "maxmarks", "maxmark",
        "maximumcomark", "maxcomark", "totalmaximummarks",
        "totalmaximummark", "maximumscore", "maxscore",
        "pointspossible", "possiblepoints", "maximumpoints"
    }
    secondary = {"totalmarks", "totalmark"}
    preferred_values, secondary_values = [], []
    for df in dataframes:
        if df is None or df.empty:
            continue
        values = df.fillna("").astype(str)
        for r in range(len(values)):
            for c in range(len(values.columns)):
                label = normalise(values.iat[r, c])
                if label not in preferred and label not in secondary:
                    continue
                found = []
                for offset in range(1, 4):
                    if c + offset < len(values.columns):
                        number = pd.to_numeric(values.iat[r, c + offset], errors="coerce")
                        if pd.notna(number) and number > 0:
                            found.append(float(number))
                    if r + offset < len(values):
                        number = pd.to_numeric(values.iat[r + offset, c], errors="coerce")
                        if pd.notna(number) and number > 0:
                            found.append(float(number))
                if label in preferred:
                    preferred_values.extend(found)
                else:
                    secondary_values.extend(found)
    if preferred_values:
        return preferred_values[0]
    if secondary_values:
        return secondary_values[0]
    return None


def get_upload_maximum_marks(uploaded_df, obtained_column, other_sheets=None):
    other_sheets = other_sheets or []
    max_col = find_maximum_mark_column(uploaded_df, obtained_column)
    if max_col:
        vals = pd.to_numeric(
            uploaded_df[max_col].astype(str).str.replace(",", "", regex=False),
            errors="coerce"
        )
        if vals.notna().any():
            return vals, f"Maximum marks detected from column: {max_col}"
    heading_max = extract_maximum_from_heading(obtained_column)
    if heading_max is not None:
        return (
            pd.Series([heading_max] * len(uploaded_df), index=uploaded_df.index, dtype=float),
            f"Maximum marks detected automatically from heading '{obtained_column}': {heading_max}"
        )
    table_max = find_total_mark_table_value(other_sheets)
    if table_max is not None:
        return (
            pd.Series([table_max] * len(uploaded_df), index=uploaded_df.index, dtype=float),
            f"Maximum marks detected from the total-mark table: {table_max}"
        )
    return None, (
        "Maximum marks could not be identified. The uploaded file must contain "
        "a heading such as Grade/15, a maximum-mark column, or a separate maximum-mark table."
    )


# =========================================================
# 8. GOOGLE SHEETS INTEGRATION
# =========================================================
def post_apps_script(payload):
    try:
        url = st.secrets.get("apps_script_url", "")
        if not url:
            return False, "Google Sheets URL is missing from Streamlit Secrets.", {}
        request = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(request, timeout=30) as response:
            result = json.loads(response.read().decode("utf-8"))
        return result.get("status") == "success", result.get("message", ""), result
    except Exception as exc:
        return False, str(exc), {}


def check_google_sheets_duplicates(department, values):
    ok, message, result = post_apps_script({
        "action": "check_duplicates", "department": department, "values": values
    })
    return result.get("status", "error"), message or "Duplicate check failed."


def upload_to_google_sheets(department, values, is_edit=False):
    ok, message, _ = post_apps_script({
        "action": "save", "department": department,
        "values": values, "is_edit": is_edit
    })
    return ok, message or ("Google Sheets updated successfully." if ok else "Google Sheets upload failed.")


def fetch_course_assessments(program, course_code, course_name):
    ok, message, result = post_apps_script({
        "action": "fetch_assessments", "program": program,
        "course_code": course_code, "course_name": course_name
    })
    return ok, message, result.get("records", []) if ok else []


def update_course_assessments(updates):
    ok, message, _ = post_apps_script({"action": "update_assessments", "updates": updates})
    return ok, message or ("Assessment records updated." if ok else "Assessment update failed.")


# =========================================================
# 9. ASSESSMENT ID AND ROSTER
# =========================================================
def generate_assessment_id(assessment_type, assessment_date, co, component_type):
    assessment_codes = {"PA1": "P1", "PA2": "P2", "LE": "LE", "LM": "LM", "ND": "ND"}
    component_codes = {"Theory": "T", "Practical": "P", "Project": "R", "Viva": "V", "Internship": "I"}
    assessment_code = assessment_codes.get(assessment_type)
    component_code = component_codes.get(component_type)
    if not assessment_code or not component_code:
        raise ValueError("Assessment ID cannot be generated for this assessment or component type.")
    return f"{assessment_code}{assessment_date.strftime('%d%m%y')}{co}{component_code}"


@st.cache_data(show_spinner=False)
def load_student_data(file_path):
    df = pd.read_csv(file_path, dtype=str, encoding="utf-8-sig")
    df.columns = [clean_text(c) for c in df.columns]
    aliases = {
        "Student ID": ["Student ID", "StudentID", "Student Id"],
        "Admission No": ["Admission No", "Admission Number", "AdmissionNo"],
        "Student Name": ["Student Name", "Name"],
        "Batch": ["Batch"],
        "Category": ["Category", "Programme Type", "Program Type"],
        "Subject": ["Subject", "Department"],
        "Program Title": ["Program Title", "Programme Title", "Course", "Course Title"],
    }
    rename_map = {}
    for standard, names in aliases.items():
        found = find_column(df, names)
        if found:
            rename_map[found] = standard
    df = df.rename(columns=rename_map)
    required = ["Student ID", "Admission No", "Student Name", "Batch", "Category", "Subject", "Program Title"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError("csv-4.csv is missing these columns: " + ", ".join(missing))
    for col in required:
        df[col] = df[col].apply(clean_text)
    return df


# =========================================================
# 10. MARK ENTRY AND REPORT HELPERS
# =========================================================
def make_entry_columns(selected_cos):
    columns = {
        "Admission No": st.column_config.TextColumn("Admission No", disabled=True, width="medium"),
        "Student Name": st.column_config.TextColumn("Student Name", disabled=True, width="large"),
    }
    for co in selected_cos:
        columns[f"{co} Mark Obtained"] = st.column_config.NumberColumn(
            f"{co} Mark Obtained", min_value=0.0, step=0.5, format="%.2f"
        )
        columns[f"{co} Maximum Mark"] = st.column_config.NumberColumn(
            f"{co} Maximum Mark", min_value=0.0, step=0.5, format="%.2f"
        )
    return columns


def make_blank_entry(student_df, selected_cos, co_max_marks=None):
    co_max_marks = co_max_marks or {}
    result = student_df[["Admission No", "Student Name"]].copy()
    for co in selected_cos:
        result[f"{co} Mark Obtained"] = 0.0
        result[f"{co} Maximum Mark"] = float(co_max_marks.get(co, 0.0))
    return result


def show_final_report(report_key):
    if report_key not in st.session_state:
        return
    st.markdown("### Final Submitted Table")
    st.caption("The submitted student marks are displayed below. The records are saved in Google Sheets.")
    st.dataframe(st.session_state[report_key], use_container_width=True, hide_index=True)


def process_marks_upload(uploaded_file, roster, assessment_date):
    other_sheets = []
    if uploaded_file.name.lower().endswith(".csv"):
        uploaded_df = pd.read_csv(uploaded_file, dtype=str, encoding="utf-8-sig")
        other_sheets = [uploaded_df.copy()]
    else:
        excel_sheets = pd.read_excel(uploaded_file, sheet_name=None, dtype=str)
        if not excel_sheets:
            raise ValueError("The uploaded Excel file is empty.")
        uploaded_df = None
        for sheet_df in excel_sheets.values():
            if sheet_df.empty:
                continue
            sheet_df.columns = [clean_text(c) or "Unnamed Column" for c in sheet_df.columns]
            email_candidate = find_column(sheet_df, [
                "Email", "Email Address", "Student Email", "User Email", "Email ID", "E-mail", "E-mail Address"
            ])
            obtained_candidate = find_column(sheet_df, [
                "Obtained CO", "Obtained Marks", "Marks Obtained", "Grade",
                "Score", "Points Earned", "Earned Points", "Marks"
            ])
            if obtained_candidate is None:
                obtained_candidate = next(
                    (c for c in sheet_df.columns if extract_maximum_from_heading(c) is not None),
                    None
                )
            if email_candidate and obtained_candidate:
                uploaded_df = sheet_df.copy()
                break
        if uploaded_df is None:
            uploaded_df = list(excel_sheets.values())[0].copy()
            uploaded_df.columns = [clean_text(c) or "Unnamed Column" for c in uploaded_df.columns]
        other_sheets = [sheet.copy() for sheet in excel_sheets.values() if sheet is not None and not sheet.empty]

    if uploaded_df.empty:
        raise ValueError("The uploaded file contains no student records.")

    names, seen = [], {}
    for col in uploaded_df.columns:
        base = clean_text(col) or "Unnamed Column"
        count = seen.get(base, 0)
        seen[base] = count + 1
        names.append(base if count == 0 else f"{base}.{count}")
    uploaded_df.columns = names

    email_col = find_column(uploaded_df, [
        "Email", "Email Address", "Student Email", "User Email", "Email ID", "E-mail", "E-mail Address"
    ])
    if email_col is None:
        raise ValueError("Email Address column was not found in the uploaded file.")

    obtained_col = find_column(uploaded_df, [
        "Obtained CO", "Obtained Marks", "Marks Obtained", "Grade", "Score",
        "Points Earned", "Earned Points", "Marks", "Grade/10", "Grade/15",
        "Grade/15.00", "Grade/20"
    ])
    if obtained_col is None:
        obtained_col = next(
            (c for c in uploaded_df.columns if extract_maximum_from_heading(c) is not None),
            None
        )
    if obtained_col is None:
        raise ValueError("Obtained CO / Grade / Score column was not found.")

    maximum_values, maximum_message = get_upload_maximum_marks(uploaded_df, obtained_col, other_sheets)
    if maximum_values is None:
        raise ValueError(maximum_message)

    roster = roster[["Admission No", "Student Name"]].copy()
    roster["Admission No"] = roster["Admission No"].apply(clean_text)
    roster["_admission_key"] = roster["Admission No"].apply(normalise)
    roster_keys = set(roster["_admission_key"].dropna().astype(str))

    def extract_admission_number(email_value):
        local_part = clean_text(email_value).split("@", 1)[0]
        groups = re.findall(r"(\d+)", local_part)
        if not groups:
            return ""
        for candidate in reversed(groups):
            if normalise(candidate) in roster_keys:
                return candidate
        return groups[-1]

    processed = uploaded_df.copy()
    processed["_admission_number"] = processed[email_col].apply(extract_admission_number)
    processed["_admission_key"] = processed["_admission_number"].apply(normalise)
    name_map = dict(zip(roster["_admission_key"], roster["Student Name"]))
    admission_map = dict(zip(roster["_admission_key"], roster["Admission No"]))
    obtained_values = pd.to_numeric(
        processed[obtained_col].astype(str).str.replace(",", "", regex=False), errors="coerce"
    )
    maximum_values = pd.to_numeric(maximum_values, errors="coerce")
    result = pd.DataFrame({
        "Admission No": processed["_admission_key"].map(admission_map).fillna(processed["_admission_number"]),
        "Student Name": processed["_admission_key"].map(name_map).fillna(""),
        "Obtained CO": obtained_values,
        "Max CO": maximum_values,
        "Date": assessment_date.strftime("%d/%m/%Y"),
    }).reset_index(drop=True)
    result.attrs["maximum_message"] = maximum_message
    return result


# =========================================================
# 11. HEADER, LOGOUT AND USER ROUTING
# =========================================================
header_col, logout_col = st.columns([8, 1])
with logout_col:
    if st.button("Logout", key="top_logout", use_container_width=True):
        logout_user()

st.success(f"Welcome, {st.session_state['user_name']}")
st.caption(f"Role: {st.session_state['user_role']}")

if st.session_state["user_role"] == "Student":
    st.divider()
    st.subheader("Student Dashboard")
    st.info("Student login successful. The final marksheet module can be connected here.")
    st.stop()


# =========================================================
# 12. TEACHER COURSE SELECTION
# =========================================================
if st.session_state["user_role"] == "Teacher" and not st.session_state["data_entry_unlocked"]:
    st.divider()
    st.subheader("Teacher Dashboard")
    matching_courses = st.session_state["teacher_courses"].copy()
    for col in ["course type", "semester", "course name", "course code", "offering department"]:
        matching_courses[col] = matching_courses[col].astype(str).str.strip()
    matching_courses = matching_courses[
        (matching_courses["course type"] != "") &
        (matching_courses["semester"] != "") &
        (matching_courses["course name"] != "") &
        (matching_courses["course code"] != "") &
        (matching_courses["offering department"] != "")
    ].copy()

    def reset_after_course_type():
        st.session_state.pop("teacher_semester", None)
        st.session_state.pop("teacher_course_name", None)
        st.session_state["selected_course_details"] = None

    def reset_after_semester():
        st.session_state.pop("teacher_course_name", None)
        st.session_state["selected_course_details"] = None

    def semester_sort(value):
        value = str(value).strip()
        match = re.search(r"\d+", value)
        return (0, int(match.group())) if match else (1, value.lower())

    if matching_courses.empty:
        st.error("No complete course information is available for this teacher. Please check teachers.xlsx.")
        st.stop()

    with st.container(border=True):
        st.markdown("### 📚 COURSE DETAILS")
        st.write("Select your assigned course details.")
        course_types = sorted(matching_courses["course type"].unique().tolist(), key=str.lower)
        selected_course_type = st.selectbox(
            "Course Type", course_types, index=None,
            placeholder="Select Course Type", key="teacher_course_type",
            on_change=reset_after_course_type
        )
        if selected_course_type is not None:
            type_courses = matching_courses[matching_courses["course type"] == selected_course_type].copy()
            semesters = sorted(type_courses["semester"].unique().tolist(), key=semester_sort)
        else:
            type_courses = matching_courses.iloc[0:0].copy()
            semesters = []
        selected_semester = st.selectbox(
            "Semester", semesters, index=None, placeholder="Select Semester",
            key="teacher_semester", disabled=(selected_course_type is None),
            on_change=reset_after_semester
        )
        if selected_semester is not None:
            semester_courses = type_courses[type_courses["semester"] == selected_semester].copy()
            course_names = sorted(semester_courses["course name"].unique().tolist(), key=str.lower)
        else:
            semester_courses = matching_courses.iloc[0:0].copy()
            course_names = []
        selected_course_name = st.selectbox(
            "Course Name", course_names, index=None, placeholder="Select Course Name",
            key="teacher_course_name", disabled=(selected_semester is None)
        )

        selected_course = (
            semester_courses[semester_courses["course name"] == selected_course_name].copy()
            if selected_course_name is not None else semester_courses.iloc[0:0].copy()
        )
        if not selected_course.empty:
            course_codes = selected_course["course code"].unique().tolist()
            if len(course_codes) == 1:
                selected_course_code = course_codes[0]
                st.text_input("Course Code", value=selected_course_code, disabled=True, key="teacher_course_code_display")
                st.session_state["selected_course_details"] = {
                    "Teacher Name": st.session_state["user_name"],
                    "Email ID": st.session_state["user_email"],
                    "Offering Department": str(selected_course["offering department"].iloc[0]).strip(),
                    "Course Type": selected_course_type,
                    "Semester": selected_semester,
                    "Course Name": selected_course_name,
                    "Course Code": selected_course_code,
                }
            else:
                st.session_state["selected_course_details"] = None
                st.warning("Multiple course codes are associated with this course name and semester. Please check teachers.xlsx.")
        else:
            st.text_input("Course Code", value="", disabled=True, key="teacher_course_code_empty")
            st.session_state["selected_course_details"] = None

        st.divider()
        if st.button("Continue to Data Entry", use_container_width=True, key="continue_to_data_entry"):
            if st.session_state.get("selected_course_details"):
                st.session_state["data_entry_unlocked"] = True
                st.rerun()
            else:
                st.warning("Please select valid course details.")
    st.stop()


# =========================================================
# 13. DATA ENTRY MODULE (COURSE IS INHERITED FROM TEACHER)
# =========================================================
if st.session_state["user_role"] == "Teacher" and st.session_state["data_entry_unlocked"]:
    selected_details = st.session_state.get("selected_course_details")
    if not selected_details:
        st.session_state["data_entry_unlocked"] = False
        st.rerun()

    selected_department = clean_text(selected_details["Offering Department"])
    selected_programme_type = clean_text(selected_details["Course Type"])
    selected_course = clean_text(selected_details["Course Name"])
    course_code = clean_text(selected_details["Course Code"])

    # Teal styling is only applied inside the authenticated data-entry experience.
    st.markdown("""
    <style>
    .stApp {background-color:#F0FAF9;}
    [data-testid="stHeader"] {background-color:#F0FAF9;}
    h1,h2,h3 {color:#115E59;}
    div[data-testid="stMetric"] {background:#FFFFFF;border:1px solid #99D5CD;padding:12px;border-radius:10px;}
    div.stButton>button {background-color:#0F766E;color:white;border-radius:8px;border:1px solid #0F766E;}
    div.stButton>button:hover {background-color:#115E59;color:white;border-color:#115E59;}
    div[data-baseweb="tab-list"] {gap:8px;}
    div[data-baseweb="tab"] {background-color:#D9F0EC;border-radius:8px 8px 0 0;color:#115E59;}
    div[data-baseweb="tab"][aria-selected="true"] {background-color:#0F766E;color:white;}
    .app-footer {text-align:center;color:#115E59;padding:18px 0 8px 0;font-size:13px;}
    </style>
    """, unsafe_allow_html=True)

    back_col, course_col = st.columns([1, 4])
    with back_col:
        if st.button("← Change Course", key="back_to_course_selection"):
            st.session_state["data_entry_unlocked"] = False
            st.rerun()
    with course_col:
        st.caption(
            f"Selected course: **{selected_course}**  |  "
            f"Course Code: **{course_code}**  |  "
            f"Department: **{selected_department}**"
        )

    st.title("CO-PO Data Entry Dashboard")
    st.caption("Course Outcome Assessment Data Entry System")

    if not ROSTER_FILE.exists():
        st.error(f"Required student roster file not found: {ROSTER_FILE.name}. Keep it in the same folder as app.py.")
        st.stop()
    try:
        student_df = load_student_data(str(ROSTER_FILE))
    except Exception as exc:
        st.error(f"Unable to load csv-4.csv: {exc}")
        st.stop()

    matching_students = student_df[
        (student_df["Subject"].apply(normalise) == normalise(selected_department)) &
        (student_df["Category"].apply(normalise) == normalise(selected_programme_type)) &
        (student_df["Program Title"].apply(normalise) == normalise(selected_course))
    ].copy()

    st.metric("Students in selected course", len(matching_students))
    if matching_students.empty:
        st.warning(
            "No students match the selected teacher course in csv-4.csv. "
            "Check the Subject, Category and Program Title values."
        )

    tab_data_entry, tab_edit_assessment = st.tabs(["Mark Entry", "Edit score"])

    # =====================================================
    # TAB 1: MARK ENTRY
    # =====================================================
    with tab_data_entry:
        st.divider()
        st.subheader("Assessment and Data Entry")
        a1, a2, a3, a4 = st.columns([1.0, 1.25, 1.35, 1.45])
        with a1:
            assessment_type = st.selectbox(
                "Assessment Type", options=[""] + ASSESSMENT_TYPES,
                index=0, format_func=lambda x: "Select Assessment" if x == "" else x,
                key="assessment_type_v3"
            )
        with a2:
            selected_assessment_date = st.date_input(
                "Assessment Date", value=date.today(), format="DD/MM/YYYY",
                key="assessment_date_v3"
            )
        with a3:
            course_component = st.selectbox(
                "Component Type", options=[""] + COMPONENT_TYPES,
                index=0, format_func=lambda x: "Select Component" if x == "" else x,
                key="component_type_v3"
            )
        with a4:
            entry_method = st.selectbox(
                "Data Entry Method",
                options=["", "Direct Entry", "Google Classroom", "Moodle"],
                index=0, format_func=lambda x: "Select Entry Method" if x == "" else x,
                key="entry_method_v4"
            )

        selected_cos, co_max_marks = [], {}
        number_of_cos, upload_selected_co = None, None

        if entry_method == "Direct Entry":
            st.markdown("#### Direct Entry Settings")
            d1, d2 = st.columns([1, 2])
            with d1:
                number_of_cos = st.number_input(
                    "Number of COs in course", min_value=1, max_value=20,
                    value=4, step=1, key="number_of_cos_v3"
                )
            available_cos = [f"CO{i}" for i in range(1, int(number_of_cos) + 1)]
            with d2:
                selected_cos = st.multiselect(
                    "Select COs in assessment", options=available_cos, default=[],
                    placeholder="Select one or more COs",
                    key=f"selected_cos_v3_{normalise(selected_course)}_{normalise(assessment_type)}"
                )
            if selected_cos:
                st.write("Maximum mark for each selected CO")
                max_cols = st.columns(min(len(selected_cos), 5))
                for index, co in enumerate(selected_cos):
                    with max_cols[index % len(max_cols)]:
                        co_max_marks[co] = st.number_input(
                            f"{co} Maximum Mark", min_value=0.0, value=0.0,
                            step=0.5, format="%.2f",
                            key=f"direct_max_mark_{normalise(selected_course)}_{normalise(assessment_type)}_{co}"
                        )
        elif entry_method in ["Google Classroom", "Moodle"]:
            upload_selected_co = st.selectbox(
                "Select CO in assessment", options=[f"CO{i}" for i in range(1, 21)],
                index=0,
                key=f"upload_selected_co_{normalise(selected_course)}_{normalise(assessment_type)}_{entry_method.lower().replace(' ', '_')}"
            )

        base_context = "_".join([
            normalise(selected_department), normalise(selected_programme_type),
            normalise(selected_course), normalise(course_code),
            normalise(assessment_type), selected_assessment_date.strftime("%Y%m%d"),
            normalise(course_component), normalise(entry_method),
            normalise(upload_selected_co or "")
        ])

        if not entry_method:
            st.info("Please select a Data Entry Method.")

        # -------------------------------------------------
        # DIRECT ENTRY
        # -------------------------------------------------
        elif entry_method == "Direct Entry":
            st.markdown("#### Direct Entry")
            direct_context = f"{base_context}_direct"
            submission_key = f"direct_submitted_{direct_context}"
            report_key = f"direct_report_{direct_context}"
            table_key = f"direct_marks_{direct_context}"
            edit_mode_key = f"direct_edit_mode_{direct_context}"
            is_submitted = st.session_state.get(submission_key, False)

            if not assessment_type:
                st.info("Please select an Assessment Type.")
            elif not course_component:
                st.info("Please select a Component Type.")
            elif not selected_cos:
                st.info("Please select at least one CO.")
            elif any(float(co_max_marks.get(co, 0.0)) <= 0 for co in selected_cos):
                st.warning("Enter a maximum mark greater than zero for every selected CO.")
            else:
                selected_student_rows = matching_students[
                    ["Admission No", "Student Name"]
                ].drop_duplicates().reset_index(drop=True)
                if selected_student_rows.empty:
                    st.warning("No students were found for this course in csv-4.csv.")
                else:
                    st.write(
                        "Enter marks obtained for each student. Maximum marks are prefilled "
                        "from the settings and can be changed for individual students."
                    )
                    if table_key not in st.session_state:
                        st.session_state[table_key] = make_blank_entry(
                            selected_student_rows, selected_cos, co_max_marks
                        )
                    current_entry = st.session_state[table_key].copy()
                    expected_columns = ["Admission No", "Student Name"] + [
                        col for co in selected_cos
                        for col in (f"{co} Mark Obtained", f"{co} Maximum Mark")
                    ]
                    if list(current_entry.columns) != expected_columns or len(current_entry) != len(selected_student_rows):
                        rebuilt = make_blank_entry(selected_student_rows, selected_cos, co_max_marks)
                        for col in expected_columns:
                            if col in current_entry.columns:
                                old_values = current_entry[col].tolist()
                                for i in range(min(len(old_values), len(rebuilt))):
                                    rebuilt.at[i, col] = old_values[i]
                        st.session_state[table_key] = rebuilt

                    edited_marks = st.data_editor(
                        st.session_state[table_key], use_container_width=True,
                        hide_index=True, num_rows="fixed",
                        column_config=make_entry_columns(selected_cos),
                        disabled=is_submitted,
                        key=f"direct_marks_editor_{direct_context}"
                    )
                    st.session_state[table_key] = edited_marks.copy()

                    invalid_rows, invalid_max_rows = [], []
                    for co in selected_cos:
                        obtained_col, maximum_col = f"{co} Mark Obtained", f"{co} Maximum Mark"
                        obtained = pd.to_numeric(edited_marks[obtained_col], errors="coerce")
                        maximum = pd.to_numeric(edited_marks[maximum_col], errors="coerce")
                        invalid_max = maximum.isna() | (maximum <= 0)
                        invalid = obtained.isna() | (obtained < 0) | (obtained > maximum)
                        invalid_max_rows.extend(edited_marks.loc[invalid_max, "Admission No"].astype(str).tolist())
                        invalid_rows.extend(edited_marks.loc[invalid, "Admission No"].astype(str).tolist())

                    if invalid_max_rows:
                        st.error("Maximum marks must be greater than zero. Please correct: " + ", ".join(sorted(set(invalid_max_rows))))
                    if invalid_rows:
                        st.error("Obtained marks cannot be negative or greater than the individual maximum mark. Please correct: " + ", ".join(sorted(set(invalid_rows))))

                    if not is_submitted and st.button("Submit", key=f"direct_submit_button_{direct_context}"):
                        if invalid_rows or invalid_max_rows:
                            st.error("Please correct invalid marks before submitting.")
                        else:
                            date_text = selected_assessment_date.strftime("%d/%m/%Y")
                            report_rows, sheet_values = [], []
                            for _, student_row in edited_marks.iterrows():
                                for co in selected_cos:
                                    obtained_mark = float(student_row[f"{co} Mark Obtained"])
                                    maximum_mark = float(student_row[f"{co} Maximum Mark"])
                                    report_rows.append({
                                        "Admission No": student_row["Admission No"],
                                        "Student Name": student_row["Student Name"],
                                        "Program": selected_programme_type,
                                        "Course Code": course_code,
                                        "Course Name": selected_course,
                                        "Component Type": course_component,
                                        "Assessment Type": assessment_type,
                                        "Assessment Date": date_text,
                                        "CO Mark Obtained": obtained_mark,
                                        "CO Maximum Mark": maximum_mark,
                                    })
                                    sheet_values.append([
                                        str(student_row["Admission No"]), str(student_row["Student Name"]),
                                        str(selected_programme_type), str(course_code), str(selected_course),
                                        generate_assessment_id(assessment_type, selected_assessment_date, co, course_component),
                                        obtained_mark, maximum_mark, "", "Pending"
                                    ])
                            report_df = pd.DataFrame(report_rows)
                            is_edit = st.session_state.get(edit_mode_key, False)
                            if not is_edit:
                                duplicate_status, duplicate_message = check_google_sheets_duplicates(selected_department, sheet_values)
                                if duplicate_status == "duplicate":
                                    st.warning("This data has already been recorded for this assessment and date. Please check the existing record.")
                                elif duplicate_status != "clear":
                                    st.error(f"Duplicate check failed: {duplicate_message}")
                                else:
                                    success, message = upload_to_google_sheets(selected_department, sheet_values, is_edit=False)
                                    if success:
                                        st.session_state[report_key] = report_df
                                        st.session_state["_google_sheet_upload_status"] = (True, message)
                                        st.session_state[submission_key] = True
                                        st.session_state[edit_mode_key] = False
                                        st.rerun()
                                    else:
                                        st.error(f"Google Sheets upload failed: {message}")
                            else:
                                success, message = upload_to_google_sheets(selected_department, sheet_values, is_edit=True)
                                if success:
                                    st.session_state[report_key] = report_df
                                    st.session_state["_google_sheet_upload_status"] = (True, message)
                                    st.session_state[submission_key] = True
                                    st.session_state[edit_mode_key] = False
                                    st.rerun()
                                else:
                                    st.error(f"Google Sheets upload failed: {message}")

                    if is_submitted:
                        show_final_report(report_key)
                        if st.button("Edit CO Table", key=f"direct_edit_co_{direct_context}"):
                            st.session_state[edit_mode_key] = True
                            st.session_state[submission_key] = False
                            st.rerun()

        # -------------------------------------------------
        # GOOGLE CLASSROOM / MOODLE UPLOAD
        # -------------------------------------------------
        elif entry_method in ["Google Classroom", "Moodle"]:
            st.markdown(f"#### {entry_method} Data Upload")
            upload_context = f"{base_context}_{normalise(entry_method)}_{normalise(upload_selected_co or '')}"
            submission_key = f"upload_submitted_{upload_context}"
            report_key = f"upload_report_{upload_context}"
            data_key = f"upload_processed_data_{upload_context}"
            is_submitted = st.session_state.get(submission_key, False)

            if not assessment_type:
                st.info("Please select an Assessment Type before uploading.")
            elif not course_component:
                st.info("Please select a Component Type before uploading.")
            elif not upload_selected_co:
                st.info("Please select a CO before uploading.")
            else:
                uploaded_file = st.file_uploader(
                    f"Upload {entry_method} marks file", type=["csv", "xlsx"],
                    key=f"upload_file_{upload_context}", disabled=is_submitted
                )
                if uploaded_file is not None and not is_submitted:
                    try:
                        fingerprint = (uploaded_file.name, uploaded_file.size)
                        fingerprint_key = f"{data_key}_fingerprint"
                        if st.session_state.get(fingerprint_key) != fingerprint:
                            uploaded_file.seek(0)
                            processed_upload = process_marks_upload(
                                uploaded_file, matching_students, selected_assessment_date
                            )
                            st.session_state[data_key] = processed_upload.copy()
                            st.session_state[f"{data_key}_filename"] = uploaded_file.name
                            st.session_state[f"{data_key}_maximum_message"] = processed_upload.attrs.get(
                                "maximum_message", "Maximum marks detected."
                            )
                            st.session_state[fingerprint_key] = fingerprint
                            st.success(f"{entry_method} file uploaded and processed successfully.")
                    except Exception as exc:
                        st.error(f"Unable to process the uploaded file: {exc}")

                if data_key in st.session_state:
                    processed_result = st.session_state[data_key].copy()
                    st.info(st.session_state.get(f"{data_key}_maximum_message", "Maximum marks detected automatically."))
                    st.metric("Number of uploaded records", len(processed_result))
                    unmatched = int((processed_result["Student Name"].astype(str).str.strip() == "").sum())
                    if unmatched:
                        st.warning(f"{unmatched} record(s) could not be matched with csv-4.csv. Please check the admission numbers.")

                    if not is_submitted:
                        st.subheader("Processed Student Details")
                        processed_result = st.data_editor(
                            processed_result, use_container_width=True, hide_index=True,
                            num_rows="fixed", key=f"upload_processed_editor_{upload_context}",
                            column_config={
                                "Admission No": st.column_config.TextColumn("Admission No"),
                                "Student Name": st.column_config.TextColumn("Student Name"),
                                "Obtained CO": st.column_config.NumberColumn("Obtained CO", format="%.2f", min_value=0),
                                "Max CO": st.column_config.NumberColumn("Max CO", format="%.2f", min_value=0, disabled=True),
                                "Date": st.column_config.TextColumn("Date", disabled=True),
                            }
                        )
                        st.session_state[data_key] = processed_result.copy()

                        if st.button("Submit", key=f"upload_submit_button_{upload_context}"):
                            obtained = pd.to_numeric(processed_result["Obtained CO"], errors="coerce")
                            maximum = pd.to_numeric(processed_result["Max CO"], errors="coerce")
                            if obtained.isna().any():
                                st.error("Please correct missing or invalid obtained marks before submitting.")
                            elif maximum.isna().any() or (maximum <= 0).any():
                                st.error("Maximum marks are missing or invalid. Please check the uploaded file.")
                            elif (obtained < 0).any() or (obtained > maximum).any():
                                st.error("Obtained marks cannot be negative or greater than the detected maximum mark.")
                            else:
                                date_text = selected_assessment_date.strftime("%d/%m/%Y")
                                report_df = pd.DataFrame({
                                    "Admission No": processed_result["Admission No"],
                                    "Student Name": processed_result["Student Name"],
                                    "Program": selected_programme_type,
                                    "Course Code": course_code,
                                    "Course Name": selected_course,
                                    "Component Type": course_component,
                                    "Assessment Type": assessment_type,
                                    "Assessment Date": date_text,
                                    "CO Mark Obtained": obtained,
                                    "CO Maximum Mark": maximum,
                                })
                                try:
                                    assessment_id = generate_assessment_id(
                                        assessment_type, selected_assessment_date,
                                        upload_selected_co, course_component
                                    )
                                    sheet_values = []
                                    for _, row in report_df.iterrows():
                                        sheet_values.append([
                                            str(row["Admission No"]), str(row["Student Name"]),
                                            str(row["Program"]), str(row["Course Code"]),
                                            str(row["Course Name"]), assessment_id,
                                            float(row["CO Mark Obtained"]),
                                            float(row["CO Maximum Mark"]), "", "Pending"
                                        ])
                                    duplicate_status, duplicate_message = check_google_sheets_duplicates(
                                        selected_department, sheet_values
                                    )
                                    if duplicate_status == "duplicate":
                                        st.warning("This data has already been recorded for this assessment and date. Please check the existing record.")
                                    elif duplicate_status != "clear":
                                        st.error(f"Duplicate check failed: {duplicate_message}")
                                    else:
                                        success, message = upload_to_google_sheets(
                                            selected_department, sheet_values, is_edit=False
                                        )
                                        if success:
                                            st.session_state[report_key] = report_df
                                            st.session_state["_google_sheet_upload_status"] = (True, message)
                                            st.session_state[submission_key] = True
                                            st.rerun()
                                        else:
                                            st.error(f"Google Sheets upload failed: {message}")
                                except Exception as exc:
                                    st.error(f"Submission failed: {exc}")
                    else:
                        show_final_report(report_key)
                else:
                    st.info(
                        f"Upload the {entry_method} marks file after selecting the CO. "
                        "The maximum mark will be detected automatically from the uploaded file."
                    )

        if "_google_sheet_upload_status" in st.session_state:
            ok, message = st.session_state["_google_sheet_upload_status"]
            if ok:
                st.success("Confirmed – Google Sheets updated successfully!")
            else:
                st.error(f"Google Sheets upload failed: {message}")

    # =====================================================
    # TAB 2: EDIT SCORE
    # =====================================================
    with tab_edit_assessment:
        st.subheader("Edit score")
        st.caption("Find submitted student assessment records and update Obtained Mark or Maximum Mark.")
        course_context = "_".join([
            normalise(selected_programme_type), normalise(selected_course), normalise(course_code)
        ])
        records_key = f"edit_assessment_records_{course_context}"
        edit_mode_key = f"edit_assessment_mode_{course_context}"

        if st.button("Load Assessment Details", key=f"load_assessment_{course_context}"):
            with st.spinner("Loading records from Google Sheets..."):
                success, message, records = fetch_course_assessments(
                    selected_programme_type, course_code, selected_course
                )
            if success:
                parsed_records = []
                assessment_map = {"P1": "PA1", "P2": "PA2", "LE": "LE", "LM": "LM", "ND": "ND"}
                component_map = {"T": "Theory", "P": "Practical", "R": "Project", "V": "Viva", "I": "Internship"}
                pattern = r"^(P1|P2|LE|LM|ND)(\d{6})(CO\d+)(T|P|R|V|I)$"
                for record in records:
                    values = record.get("values", [])
                    if len(values) < 8:
                        continue
                    assessment_id = str(values[5]).strip()
                    match = re.fullmatch(pattern, assessment_id)
                    if not match:
                        continue
                    assessment_code, date_code, co, component_code = match.groups()
                    try:
                        date_text = datetime.strptime(date_code, "%d%m%y").strftime("%d/%m/%Y")
                    except ValueError:
                        continue
                    obtained = pd.to_numeric(values[6], errors="coerce")
                    maximum = pd.to_numeric(values[7], errors="coerce")
                    try:
                        row_number = int(record["rowNumber"])
                    except (KeyError, TypeError, ValueError):
                        continue
                    parsed_records.append({
                        "rowNumber": row_number,
                        "expected": values[:6],
                        "Admission No": str(values[0]),
                        "Student Name": str(values[1]),
                        "CO": co,
                        "Assessment ID": assessment_id,
                        "Assessment Type": assessment_map[assessment_code],
                        "Assessment Date": date_text,
                        "Component Type": component_map[component_code],
                        "Obtained Mark": float(obtained) if pd.notna(obtained) else 0.0,
                        "Maximum Mark": float(maximum) if pd.notna(maximum) else 0.0,
                    })
                st.session_state[records_key] = parsed_records
                st.session_state[edit_mode_key] = False
                st.success(message or "Assessment records loaded.")
            else:
                st.error(message)

        if records_key in st.session_state:
            all_records = st.session_state[records_key]
            if not all_records:
                st.warning("No valid assessment records were found for this course.")
            else:
                records_df = pd.DataFrame(all_records)
                f1, f2, f3 = st.columns(3)
                with f1:
                    assessment_options = sorted(records_df["Assessment Type"].unique().tolist())
                    selected_edit_assessment = st.selectbox(
                        "Assessment Type", assessment_options,
                        key=f"edit_assessment_type_{course_context}"
                    )
                with f2:
                    date_options = sorted(
                        records_df.loc[records_df["Assessment Type"] == selected_edit_assessment, "Assessment Date"].unique().tolist(),
                        key=lambda x: datetime.strptime(x, "%d/%m/%Y")
                    )
                    selected_edit_date = st.selectbox(
                        "Assessment Date", date_options,
                        key=f"edit_assessment_date_{course_context}_{selected_edit_assessment}"
                    )
                with f3:
                    component_options = sorted(records_df.loc[
                        (records_df["Assessment Type"] == selected_edit_assessment) &
                        (records_df["Assessment Date"] == selected_edit_date),
                        "Component Type"
                    ].unique().tolist())
                    selected_edit_component = st.selectbox(
                        "Component Type", component_options,
                        key=f"edit_component_{course_context}_{selected_edit_assessment}_{selected_edit_date}"
                    )

                filtered = records_df[
                    (records_df["Assessment Type"] == selected_edit_assessment) &
                    (records_df["Assessment Date"] == selected_edit_date) &
                    (records_df["Component Type"] == selected_edit_component)
                ].copy()
                st.markdown("### Student Assessment Records")
                st.metric("Number of records", len(filtered))
                display_columns = ["Admission No", "Student Name", "CO", "Obtained Mark", "Maximum Mark"]
                original_records = {int(row["rowNumber"]): row for row in all_records}

                if not st.session_state.get(edit_mode_key, False):
                    st.dataframe(filtered[display_columns], use_container_width=True, hide_index=True)
                    if st.button("Edit", key=f"enable_edit_{course_context}"):
                        st.session_state[edit_mode_key] = True
                        st.rerun()
                else:
                    st.info("You can now change the Obtained Mark and Maximum Mark columns.")
                    editable = filtered[display_columns].copy()
                    editable.index = filtered["rowNumber"].astype(int)
                    edited = st.data_editor(
                        editable, use_container_width=True, hide_index=True, num_rows="fixed",
                        key=f"assessment_editor_{course_context}",
                        column_config={
                            "Admission No": st.column_config.TextColumn("Admission No", disabled=True),
                            "Student Name": st.column_config.TextColumn("Student Name", disabled=True),
                            "CO": st.column_config.TextColumn("CO", disabled=True),
                            "Obtained Mark": st.column_config.NumberColumn("Obtained Mark", min_value=0.0, step=0.5, format="%.2f"),
                            "Maximum Mark": st.column_config.NumberColumn("Maximum Mark", min_value=0.0, step=0.5, format="%.2f"),
                        }
                    )
                    save_col, cancel_col = st.columns(2)
                    with save_col:
                        if st.button("Save Changes", key=f"save_assessment_changes_{course_context}"):
                            updates, errors = [], []
                            for row_number, row in edited.iterrows():
                                try:
                                    obtained, maximum = float(row["Obtained Mark"]), float(row["Maximum Mark"])
                                except (ValueError, TypeError):
                                    errors.append(f"Invalid marks in row {row_number}.")
                                    continue
                                if pd.isna(obtained) or pd.isna(maximum) or obtained < 0 or maximum <= 0 or obtained > maximum:
                                    errors.append(f"Check marks for Admission No {row['Admission No']}.")
                                    continue
                                original = original_records.get(int(row_number))
                                if original is None:
                                    errors.append(f"Original record not found for row {row_number}.")
                                    continue
                                if obtained != float(original["Obtained Mark"]) or maximum != float(original["Maximum Mark"]):
                                    updates.append({
                                        "rowNumber": int(row_number),
                                        "expected": original["expected"],
                                        "obtained": obtained,
                                        "maximum": maximum,
                                    })
                            if errors:
                                for error in errors:
                                    st.error(error)
                            elif not updates:
                                st.info("No changes were made.")
                            else:
                                with st.spinner("Saving changes to Google Sheets..."):
                                    ok, message = update_course_assessments(updates)
                                if ok:
                                    st.success(message)
                                    st.session_state.pop(records_key, None)
                                    st.session_state.pop(edit_mode_key, None)
                                    st.rerun()
                                else:
                                    st.error(message)
                    with cancel_col:
                        if st.button("Cancel", key=f"cancel_assessment_edit_{course_context}"):
                            st.session_state[edit_mode_key] = False
                            st.rerun()

    st.markdown("""
    <div class="app-footer">
      Developed by MIMAMSA | Department of Statistics
    </div>
    """, unsafe_allow_html=True)
