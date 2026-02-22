import os
import datetime
import streamlit as st

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    st.error("Missing dependency: install with `pip install openpyxl streamlit`")
    st.stop()

HEADERS = [
    "Name", "Age", "Email", "Phone", "Position", "Department", "Start Date",
    "Salary", "Task Details", "Task Type", "SU/CT", "Team", "Circle", "Location",
    "Project Details", "Validity", "Requestor", "Requestor ID", "Notes", "Date Submitted"
]

EXCEL_FILE = os.path.join(os.path.dirname(__file__) or os.getcwd(), "hiring_data.xlsx")
SHEET_NAME = "Hiring"

def ensure_workbook(path: str):
    if not os.path.exists(path):
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        ws.append(HEADERS)
        wb.save(path)
        return
    wb = load_workbook(path)
    if SHEET_NAME not in wb.sheetnames:
        ws = wb.create_sheet(SHEET_NAME)
        ws.append(HEADERS)
        wb.save(path)
        return
    ws = wb[SHEET_NAME]
    first_row = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    if first_row != HEADERS:
        ws.insert_rows(1)
        for col, val in enumerate(HEADERS, start=1):
            ws.cell(row=1, column=col, value=val)
        wb.save(path)

def append_row(path: str, values: list):
    ensure_workbook(path)
    wb = load_workbook(path)
    ws = wb[SHEET_NAME]
    ws.append(values)
    wb.save(path)

st.title("HR Hiring Form (Web)")

with st.form("hire"):
    name = st.text_input("Name")
    age = st.text_input("Age")
    email = st.text_input("Email")
    phone = st.text_input("Phone")
    position = st.text_input("Position")
    department = st.text_input("Department")
    start_date = st.text_input("Start Date (YYYY-MM-DD)")
    salary = st.text_input("Salary")
    task_details = st.text_area("Task Details")
    task_type = st.text_input("Task Type")
    su_ct = st.text_input("SU/CT")
    team = st.text_input("Team")
    circle = st.text_input("Circle")
    location = st.text_input("Location")
    project_details = st.text_area("Project Details")
    validity = st.text_input("Validity")
    requestor = st.text_input("Requestor")
    requestor_id = st.text_input("Requestor ID")
    notes = st.text_area("Notes")
    submitted = st.form_submit_button("Save to Excel")

if submitted:
    if not name or not position:
        st.warning("Please enter at least Name and Position.")
    else:
        row = [
            name, age, email, phone, position, department, start_date, salary,
            task_details, task_type, su_ct, team, circle, location, project_details,
            validity, requestor, requestor_id, notes,
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ]
        try:
            append_row(EXCEL_FILE, row)
            st.success(f"Saved to {EXCEL_FILE}")
        except Exception as e:
            st.error(f"Failed to save: {e}")
