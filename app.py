import streamlit as st
import pandas as pd
import re
import base64
import os
import io
import unicodedata
import json
import urllib.request
from datetime import date, datetime
from pathlib import Path

# ==================================================
# 1. PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="CO-PO Management Internal",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)
st.write("NEW VERSION - DECEMBER 2026")

# ==================================================
# 2. SESSION STATE INITIALIZATION
# ==================================================

defaults = {
    "logged_in": False,
    "user_role": None,
    "user_name": None,
    "user_email": None,
    "teacher_courses": None,
    "selected_course_details": None
}

for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value

# ==================================================
# 3. HELPER FUNCTIONS
# ==================================================

def normalize_email(value):
    """Remove surrounding spaces and convert an email to lowercase."""
    return str(value).strip().lower()

def logout_user():

    # Clear application login information

    st.session_state["logged_in"] = False
    st.session_state["user_role"] = None
    st.session_state["user_name"] = None
    st.session_state["user_email"] = None
    st.session_state["teacher_courses"] = None
    st.session_state["selected_course_details"] = None

    # Clear all teacher dropdown selections

    for key in list(st.session_state.keys()):

        if key.startswith("teacher_"):
            del st.session_state[key]

    # End Google authentication
    # Streamlit handles the logout rerun.

    st.logout()

# ==================================================
# 4. GOOGLE AUTHENTICATION
# ==================================================

if not st.user.is_logged_in:

    # Clear previous application session
    st.session_state["logged_in"] = False
    st.session_state["user_role"] = None
    st.session_state["user_name"] = None
    st.session_state["user_email"] = None
    st.session_state["teacher_courses"] = None
    st.session_state["selected_course_details"] = None

    # Clear previous teacher dropdown selections
    for key in list(st.session_state.keys()):
        if key.startswith("teacher_"):
            del st.session_state[key]

    # Show the designed front page only before Google login
    st.markdown("""
    <style>

    .stApp {
        background: linear-gradient(
            135deg,
            #20243A,
            #343B50,
            #20243A
        );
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

    /* Button styling */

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
    
    </style>
    """, unsafe_allow_html=True)


# ==================================================
# LOGIN PAGE DESIGN
# ==================================================

    st.markdown("""
    <style>

    /* Keep the description below the Login control */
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

    /* Style only the Login button, not dashboard buttons */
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

    /* Streamlit puts the button label inside a paragraph */
    div.st-key-login_button button p {
        font-size: 44px !important;
        font-weight: 800 !important;
        line-height: 1.2 !important;
    }

    /* Show Login and description after the texts above */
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

    logo_path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "Logo1.webp.png"
    )

    with open(logo_path, "rb") as logo_file:
        logo_base64 = base64.b64encode(logo_file.read()).decode()

    st.html(f"""
    <div class="intro-container">
        <div class="app-name">
            MIMAMSA PACE
        </div>

        <div class="developer-info">
            <div class="developer-name">
                Processing and Assessment for Continuous Evaluation
            </div>

            <div class="department">
                Department of Statistics
            </div>

            <div class="college">
                B.C.M. College, Kottayam (Autonomous)
            </div>

            <img
                src="data:image/png;base64,{logo_base64}"
                class="college-logo"
            />
        </div>
    </div>
    """)

    # Keep Login in the horizontal centre of the page.
    left_space, login_column, right_space = st.columns([1, 2, 1])

    with login_column:
        login_clicked = st.button("Login", key="login_button", use_container_width=True)

    if login_clicked:
        st.login()

    # This description remains directly below the Login heading.
    st.markdown("""
    <div class="login-container">
        <p>
            Sign in using your institutional Google account
            to access the academic management portal.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.stop()


# ==================================================
# 10. VERIFY GOOGLE ACCOUNT
# ==================================================

email = normalize_email(
    st.user.get("email", "")
)

email_verified = st.user.get(
    "email_verified", False
)


if (
    not email
    or email_verified is not True
    or not email.endswith("@bcmcollege.ac.in")
):

    st.session_state["logged_in"] = False

    st.error(
        "Access denied. Please sign in using your verified "
        "BCM College institutional Google account."
    )

    if st.button("Sign out"):
        logout_user()

    st.stop()

# ==================================================
# 5. LOAD DATA FILES
# ==================================================

@st.cache_data
def load_data():

    # Teacher details and course details

    teachers = pd.read_excel(
        "teachers.xlsx",
        dtype=str
    )

    # Student details

    students = pd.read_csv(
        "students.csv",
        dtype=str,
        encoding="utf-8-sig",
        keep_default_na=False
    )

    # Normalize column names

    teachers.columns = (
        teachers.columns.str.strip().str.lower()
    )

    students.columns = (
        students.columns.str.strip().str.lower()
    )

    # Handle missing Excel values

    teachers = teachers.fillna("")

    return teachers, students


try:

    teachers, students = load_data()

except Exception as e:

    st.error("Unable to load the required data files.")
    st.error(str(e))
    st.stop()


# ==================================================
# 6. REQUIRED COLUMN VALIDATION
# ==================================================

teacher_required = [
    "course code",
    "semester",
    "course name",
    "course type",
    "offering department",
    "teacher name",
    "email id"
]

student_required = [
    "first name [required]",
    "last name [required]",
    "email address [required]"
]


missing_teacher = [
    col for col in teacher_required
    if col not in teachers.columns
]

missing_student = [
    col for col in student_required
    if col not in students.columns
]


if missing_teacher or missing_student:

    st.error(
        "Some required columns are missing from the data files."
    )

    if missing_teacher:
        st.write(
            "Missing teachers.xlsx columns:",
            missing_teacher
        )

    if missing_student:
        st.write(
            "Missing students.csv columns:",
            missing_student
        )

    st.stop()

# ==================================================
# 11. IDENTIFY TEACHER OR STUDENT
# ==================================================

# Match teacher using institutional email

teacher_record = teachers[
    teachers["email id"].apply(normalize_email)
    == email
].copy()


# Match student using institutional email

student_record = students[
    students["email address [required]"].apply(
        normalize_email
    )
    == email
].copy()


# --------------------------------------------------
# CHECK DUPLICATE REGISTRATION
# --------------------------------------------------

if (
    not teacher_record.empty
    and not student_record.empty
):

    st.session_state["logged_in"] = False

    st.error(
        "This email appears in both teacher and student records. "
        "Please contact the administrator."
    )

    if st.button("Sign out"):
        logout_user()

    st.stop()


# ==================================================
# 12. TEACHER IDENTIFICATION
# ==================================================

elif not teacher_record.empty:

    # Retrieve teacher name from Excel

    teacher_name = str(
        teacher_record["teacher name"].iloc[0]
    ).strip()

    if not teacher_name:

        st.error(
            "Teacher name is missing in teachers.xlsx."
        )

        if st.button("Sign out"):
            logout_user()

        st.stop()

    # All courses belonging to this teacher's email

    matching_courses = teacher_record.copy()

    st.session_state["logged_in"] = True
    st.session_state["user_role"] = "Teacher"
    st.session_state["user_name"] = teacher_name
    st.session_state["user_email"] = email
    st.session_state["teacher_courses"] = matching_courses


# ==================================================
# 13. STUDENT IDENTIFICATION
# ==================================================

elif not student_record.empty:

    student = student_record.iloc[0]

    student_name = (
        str(student["first name [required]"]).strip()
        + " "
        + str(student["last name [required]"]).strip()
    ).strip()

    st.session_state["logged_in"] = True
    st.session_state["user_role"] = "Student"
    st.session_state["user_name"] = student_name
    st.session_state["user_email"] = email

    # Clear any previous teacher data

    st.session_state["teacher_courses"] = None
    st.session_state["selected_course_details"] = None


# ==================================================
# 14. UNREGISTERED USER
# ==================================================

else:

    st.session_state["logged_in"] = False

    st.error(
        "Your institutional email is authenticated, but it is not "
        "registered in the college teacher or student records."
    )

    if st.button("Sign out"):
        logout_user()

    st.stop()

# ==================================================
# 15. DROPDOWN RESET FUNCTIONS
# ==================================================

def reset_after_course_type():

    # Changing Course Type resets Semester and Course Name

    st.session_state.pop(
        "teacher_semester", None
    )

    st.session_state.pop(
        "teacher_course_name", None
    )

    st.session_state["selected_course_details"] = None


def reset_after_semester():

    # Changing Semester resets Course Name

    st.session_state.pop(
        "teacher_course_name", None
    )

    st.session_state["selected_course_details"] = None


# ==================================================
# 16. LOGGED-IN USER PAGE
# ==================================================

if st.session_state["logged_in"]:

    # --------------------------------------------------
    # TOP-RIGHT LOGOUT BUTTON
    # --------------------------------------------------

    header_col, logout_col = st.columns([8, 1])

    with logout_col:

        if st.button(
            "Logout",
            key="top_logout",
            use_container_width=True
        ):

            logout_user()

    st.success(
        f"Welcome, {st.session_state['user_name']}"
    )

    st.caption(
        f"Role: {st.session_state['user_role']}"
    )


    # ==================================================
    # 17. TEACHER DASHBOARD
    # ==================================================

    if st.session_state["user_role"] == "Teacher":

        st.divider()

        st.subheader("Teacher Dashboard")

        # Retrieve assigned courses

        matching_courses = (
            st.session_state["teacher_courses"].copy()
        )

        # --------------------------------------------------
        # CLEAN COURSE DATA
        # --------------------------------------------------

        columns_to_clean = [
            "course type",
            "semester",
            "course name",
            "course code"
        ]

        for col in columns_to_clean:

            matching_courses[col] = (
                matching_courses[col]
                .astype(str)
                .str.strip()
            )

        # Remove incomplete course records

        matching_courses = matching_courses[
            (matching_courses["course type"] != "")
            & (matching_courses["semester"] != "")
            & (matching_courses["course name"] != "")
            & (matching_courses["course code"] != "")
        ].copy()


        if matching_courses.empty:

            st.error(
                "No complete course information is available "
                "for this teacher. Please check teachers.xlsx."
            )

        else:

            # --------------------------------------------------
            # COURSE DETAILS BOX
            # --------------------------------------------------

            with st.container(border=True):

                st.markdown(
                    '<div class="section-title">'
                    '📚 COURSE DETAILS'
                    '</div>',
                    unsafe_allow_html=True
                )

                st.write(
                    "Select your assigned course details."
                )


                # ==========================================
                # DROPDOWN 1: COURSE TYPE
                # ==========================================

                course_types = sorted(
                    matching_courses["course type"]
                    .unique()
                    .tolist(),
                    key=str.lower
                )

                selected_course_type = st.selectbox(
                    "Course Type",
                    course_types,
                    index=None,
                    placeholder="Select Course Type",
                    key="teacher_course_type",
                    on_change=reset_after_course_type
                )


                # ==========================================
                # DROPDOWN 2: SEMESTER
                # ==========================================

                def semester_sort(value):

                    value = str(value).strip()

                    match = re.search(r"\d+", value)

                    if match:

                        return (
                            0,
                            int(match.group())
                        )

                    return (
                        1,
                        value.lower()
                    )


                # Initially no Semester is selected

                if selected_course_type is not None:

                    type_courses = matching_courses[
                        matching_courses["course type"]
                        == selected_course_type
                    ].copy()

                    semesters = sorted(
                        type_courses["semester"]
                        .unique()
                        .tolist(),
                        key=semester_sort
                    )

                else:

                    type_courses = matching_courses.iloc[0:0].copy()
                    semesters = []


                selected_semester = st.selectbox(
                    "Semester",
                    semesters,
                    index=None,
                    placeholder="Select Semester",
                    key="teacher_semester",
                    disabled=(selected_course_type is None),
                    on_change=reset_after_semester
                )


                # ==========================================
                # DROPDOWN 3: COURSE NAME
                # ==========================================

                if selected_semester is not None:

                    semester_courses = type_courses[
                        type_courses["semester"]
                        == selected_semester
                    ].copy()

                    course_names = sorted(
                        semester_courses["course name"]
                        .unique()
                        .tolist(),
                        key=str.lower
                    )

                else:

                    semester_courses = matching_courses.iloc[0:0].copy()
                    course_names = []


                selected_course_name = st.selectbox(
                    "Course Name",
                    course_names,
                    index=None,
                    placeholder="Select Course Name",
                    key="teacher_course_name",
                    disabled=(selected_semester is None)
                )


                # ==========================================
                # AUTOMATIC COURSE CODE
                # ==========================================

                if selected_course_name is not None:

                    selected_course = semester_courses[
                        semester_courses["course name"]
                        == selected_course_name
                    ].copy()

                else:

                    selected_course = semester_courses.iloc[0:0].copy()


                if not selected_course.empty:

                    course_codes = (
                        selected_course["course code"]
                        .unique()
                        .tolist()
                    )

                    if len(course_codes) == 1:

                        selected_course_code = course_codes[0]

                        st.text_input(
                            "Course Code",
                            value=selected_course_code,
                            disabled=True,
                            key=(
                                "teacher_course_code_"
                                + re.sub(
                                    r"[^a-zA-Z0-9_]",
                                    "_",
                                    selected_course_code
                                )
                            )
                        )

                        # Save selected course details

                        st.session_state[
                            "selected_course_details"
                        ] = {

                            "Teacher Name":
                                st.session_state["user_name"],

                            "Email ID":
                                st.session_state["user_email"],

                            "Offering Department":
                                str(
                                    selected_course[
                                        "offering department"
                                    ].iloc[0]
                                ).strip(),

                            "Course Type":
                                selected_course_type,

                            "Semester":
                                selected_semester,

                            "Course Name":
                                selected_course_name,

                            "Course Code":
                                selected_course_code
                        }

                    else:

                        st.session_state[
                            "selected_course_details"
                        ] = None

                        st.warning(
                            "Multiple course codes are associated "
                            "with this course name and semester. "
                            "Please check teachers.xlsx."
                        )

                else:

                    # No course selected: keep Course Code blank

                    st.text_input(
                        "Course Code",
                        value="",
                        disabled=True,
                        key="teacher_course_code_empty"
                    )

                    st.session_state[
                        "selected_course_details"
                    ] = None


                # ==========================================
                # CONTINUE TO DATA ENTRY
                # ==========================================

                st.divider()

                if st.button(
                    "Continue to Data Entry",
                    use_container_width=True
                ):

                    selected_details = st.session_state.get(
                        "selected_course_details"
                    )

                    if selected_details:

                        st.success(
                            "Course details selected successfully."
                        )

                        st.write(selected_details)

                        st.info(
                            "The Data Entry module can be connected "
                            "here when your teammate's module is ready."
                        )

                    else:

                        st.warning(
                            "Please select valid course details."
                        )


    # ==================================================
    # 18. STUDENT DASHBOARD
    # ==================================================

    elif st.session_state["user_role"] == "Student":

        st.divider()

        st.subheader("Student Dashboard")

        st.info(
            "Student login successful. "
            "The final marksheet module can be connected here."
        )
