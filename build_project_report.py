from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path(__file__).with_name("GlobalMediFile_Project_Report_MU.docx")


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
MUTED = RGBColor(90, 90, 90)
LIGHT = "F2F4F7"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width))
    tc_w.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    if grid is None:
        grid = OxmlElement("w:tblGrid")
        table._tbl.insert(0, grid)
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            set_cell_width(cell, widths[idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_font(run, size=None, bold=None, color=None, name="Calibri", italic=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = color


def add_p(doc, text="", style=None, bold=False, color=None, size=None, align=None, after=6, before=0):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.10
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text)
        set_font(r, size=size, bold=bold, color=color)
    return p


def add_heading(doc, number, title, level=1):
    text = f"{number} {title}" if number else title
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_font(r, bold=True, color=BLUE if level < 3 else DARK_BLUE)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for idx, h in enumerate(headers):
        cell = table.rows[0].cells[idx]
        set_cell_shading(cell, LIGHT)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        set_font(r, bold=True, color=RGBColor(0, 0, 0))
    for row in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(row):
            p = cells[idx].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.add_run(str(value))
    if widths is None:
        widths = [9360 // len(headers)] * len(headers)
    set_table_geometry(table, widths)
    add_p(doc, "", after=6)
    return table


def add_code(doc, code):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.left_indent = Inches(0.15)
    r = p.add_run(code.strip())
    set_font(r, name="Consolas", size=8.5, color=RGBColor(40, 40, 40))


def configure_doc(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    for name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 16, 8),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ]:
        style = styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    for name in ["List Bullet", "List Number"]:
        style = styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(11)
        style.paragraph_format.left_indent = Inches(0.5)
        style.paragraph_format.first_line_indent = Inches(-0.25)
        style.paragraph_format.space_after = Pt(8)
        style.paragraph_format.line_spacing = 1.167


def cover(doc):
    add_p(doc, "PROJECT REPORT", bold=True, size=18, align=WD_ALIGN_PARAGRAPH.CENTER, after=20)
    add_p(doc, "ON", bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    add_p(doc, "GLOBALMEDIFILE", bold=True, size=26, color=BLUE, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    add_p(doc, "A Web-Based Healthcare Management System", size=14, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, after=28)
    add_p(doc, "Submitted to", align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
    add_p(doc, "MU University", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, after=18)
    add_p(doc, "In partial fulfilment of the requirements for the project submission", align=WD_ALIGN_PARAGRAPH.CENTER, after=28)
    add_p(doc, "Submitted By: ______________________________", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    add_p(doc, "Register No.: ______________________________", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    add_p(doc, "Course / Semester: _________________________", align=WD_ALIGN_PARAGRAPH.CENTER, after=26)
    add_p(doc, "Guide / Faculty: ___________________________", align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    add_p(doc, "Department: _______________________________", align=WD_ALIGN_PARAGRAPH.CENTER, after=40)
    add_p(doc, "Academic Year 2025-2026", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_page_break()


def front_matter(doc):
    add_heading(doc, "", "CERTIFICATE", 1)
    add_p(doc, "This is to certify that the project report titled GlobalMediFile: A Web-Based Healthcare Management System is a bonafide record of project work carried out by the student in partial fulfilment of the requirements prescribed by MU University.")
    add_p(doc, "The project has been completed under the guidance of the undersigned and is submitted for academic evaluation.")
    add_p(doc, "\nGuide Signature: ____________________        Head of Department: ____________________\n\nDate: ____________________")
    doc.add_page_break()

    add_heading(doc, "", "DECLARATION", 1)
    add_p(doc, "I hereby declare that this project report titled GlobalMediFile: A Web-Based Healthcare Management System has been prepared by me based on the work carried out during the project period. The report has not been submitted elsewhere for the award of any degree, diploma, or certificate.")
    add_p(doc, "\nStudent Signature: ____________________        Date: ____________________")
    doc.add_page_break()

    add_heading(doc, "", "ACKNOWLEDGEMENT", 1)
    add_p(doc, "I express my sincere gratitude to MU University, the department faculty, and my project guide for their support and guidance throughout this project. I also thank my classmates, friends, and family members for their encouragement during the analysis, design, coding, and testing phases of the project.")
    add_p(doc, "This project helped me understand the practical application of software engineering concepts, database design, web application development, and role-based healthcare information management.")
    doc.add_page_break()

    add_heading(doc, "", "TABLE OF CONTENTS", 1)
    toc = [
        "1. Introduction and Objectives of the Project",
        "2. System Analysis",
        "3. System Design",
        "4. Coding",
        "5. Standardization of the Coding",
        "6. Testing",
        "7. System Security Measures",
        "8. Reports",
        "9. Future Scope and Further Enhancement of the Project",
        "10. Bibliography",
        "11. Glossary",
    ]
    for item in toc:
        add_p(doc, item, after=3)
    doc.add_page_break()


def main_content(doc):
    add_heading(doc, "1.", "INTRODUCTION AND OBJECTIVES OF THE PROJECT", 1)
    add_heading(doc, "1.1", "INTRODUCTION", 2)
    add_p(doc, "GlobalMediFile is a web-based healthcare management system developed using Python, Django, SQLite, HTML templates, and CSS. The system connects patients, hospitals, doctors, staff, and the global administrator through separate role-based modules. It supports hospital and doctor registration with approval, patient registration with a generated Global Patient Identifier (GPI), appointment booking, consultation scheduling, prescription management, patient medical history, laboratory tests, X-ray records, surgery records, emergency case tracking, first-aid information, complaints, and administrative reports.")
    add_p(doc, "The project aims to reduce manual paperwork and fragmented hospital records by maintaining structured information in a central database. Patients can view appointments, prescriptions, consultations, and medical files, while doctors and staff can update clinical and operational records according to their assigned permissions.")
    add_heading(doc, "1.2", "OBJECTIVES", 2)
    add_bullets(doc, [
        "To create a centralized healthcare management platform for patient, hospital, doctor, and staff information.",
        "To provide secure role-based dashboards for administrator, hospital, doctor, patient, and staff users.",
        "To automate patient registration by generating a unique GPI linked to hospital and registration date.",
        "To allow patients to search doctors, view consultation availability, and book appointments with token numbers.",
        "To help doctors manage prescriptions, case history, allergies, tests, X-rays, surgeries, and emergency references.",
        "To help hospital staff maintain test, surgery, X-ray, emergency, and appointment status records.",
        "To provide administrative approval workflows and printable management reports.",
    ])

    add_heading(doc, "2.", "SYSTEM ANALYSIS", 1)
    add_heading(doc, "2.1", "IDENTIFICATION OF NEED", 2)
    add_p(doc, "Hospitals often maintain patient records, doctor schedules, appointments, and medical histories in separate registers or isolated systems. This creates delay in retrieving case history, assigning doctors, tracking tests, and preparing reports. GlobalMediFile addresses this need by maintaining a single web system with clear access rights for each role.")
    add_heading(doc, "2.2", "PRELIMINARY INVESTIGATION", 2)
    add_p(doc, "The preliminary investigation identified five major user groups: administrator, hospital, doctor, patient, and staff. The system requires hospital and doctor approval before operational access, patient self-registration, appointment booking with token control, doctor consultation and prescription workflow, staff-managed diagnostic records, and administrative report generation.")
    add_heading(doc, "2.3", "FEASIBILITY STUDY", 2)
    add_table(doc, ["Area", "Observation"], [
        ["Technical feasibility", "Django provides authentication, form validation, MVC-style organization, ORM, URL routing, and template rendering. SQLite is sufficient for academic and prototype deployment."],
        ["Operational feasibility", "The application follows familiar dashboard-based workflows for hospital, doctor, patient, staff, and admin users."],
        ["Economic feasibility", "The project uses open-source tools: Python, Django, SQLite, HTML, CSS, and Bootstrap-style templates."],
        ["Schedule feasibility", "The project can be implemented in modules, allowing registration, dashboards, appointment flow, and clinical records to be developed incrementally."],
    ], [2100, 7260])
    add_heading(doc, "2.4", "PROJECT PLANNING", 2)
    add_numbered(doc, [
        "Requirement collection and study of user roles.",
        "Database design for master data, users, hospital, doctor, patient, appointment, prescription, and reports.",
        "Module design for accounts, administrator, hospital, doctor, patient, and staff.",
        "Django implementation using models, forms, views, templates, and URL routing.",
        "Testing of role access, validation, CRUD operations, and workflows.",
        "Final documentation and report preparation.",
    ])
    add_heading(doc, "2.5", "PROJECT SCHEDULING", 2)
    add_table(doc, ["Week", "Activity", "Deliverable"], [
        ["1", "Problem study and requirement analysis", "Requirement list and module list"],
        ["2", "Database and model design", "ER model and Django models"],
        ["3", "Authentication, registration, and dashboards", "Login and role redirection"],
        ["4", "Hospital and admin modules", "Approval, master data, doctors, staff, consultations"],
        ["5", "Patient and doctor modules", "Appointments, prescriptions, case history, questions"],
        ["6", "Staff module, reports, testing, and documentation", "Final application and report"],
    ], [1100, 4260, 4000])
    add_heading(doc, "2.6", "SOFTWARE REQUIREMENT SPECIFICATION (SRS)", 2)
    add_table(doc, ["Requirement Type", "Specification"], [
        ["Hardware", "Standard PC or laptop with at least 4 GB RAM and local disk storage."],
        ["Software", "Python, Django, SQLite, HTML, CSS, web browser, and an IDE such as PyCharm."],
        ["Functional", "Registration, login, approval, dashboards, appointment booking, consultation scheduling, prescription, medical files, first-aid search, complaints, and reports."],
        ["Non-functional", "Usability, maintainability, data integrity, access control, validation, performance for academic scale, and clear error messages."],
    ], [2200, 7160])
    add_heading(doc, "2.7", "SOFTWARE ENGINEERING PARADIGM APPLIED", 2)
    add_p(doc, "The project follows an iterative waterfall model. Analysis, design, coding, testing, and documentation are performed in sequence, while module-level improvements are made iteratively after testing. Django's Model-Template-View pattern is used to separate database models, user interface templates, and request-handling logic.")
    add_heading(doc, "2.8", "DATA MODELS", 2)
    add_heading(doc, "2.8.1", "DATA FLOW DIAGRAM", 3)
    add_code(doc, """
Level 0 DFD

Patient / Hospital / Doctor / Staff / Admin
        |
        v
 GlobalMediFile Web Application
        |
        v
 SQLite Database: users, profiles, appointments, prescriptions, reports

Level 1 DFD

Registration -> Login -> Role Dashboard -> Module Operations -> Database Update -> Report/View Output
    """)
    add_heading(doc, "2.8.2", "ENTITY RELATIONSHIP DIAGRAM", 3)
    add_code(doc, """
User 1--1 Hospital
User 1--1 Doctor
User 1--1 Patient
User 1--1 Staff

Hospital 1--M Staff
Hospital M--M Doctor through HospitalDoctor
Hospital M--M Speciality through HospitalSpeciality
Hospital 1--M Consultation
Hospital 1--M Appointment

Patient 1--M Appointment
Patient 1--M Prescription
Patient 1--M PatientAllergy
Patient 1--M PatientTest
Patient 1--M Surgery
Patient 1--M XRay
Patient 1--M Emergency
Patient 1--M AskDoctor

Doctor 1--M Consultation
Doctor 1--M Appointment
Doctor 1--M Prescription
Doctor 1--M AskDoctor
    """)
    add_heading(doc, "2.8.3", "SEQUENCE DIAGRAM", 3)
    add_code(doc, """
Appointment Booking Sequence

Patient -> Login Page: enter credentials
Login Page -> Django Auth: authenticate user
Django Auth -> Patient Dashboard: success
Patient -> Appointment Form: select hospital, doctor, date, time
Appointment Form -> Database: validate hospital-doctor-speciality link
Appointment Form -> Appointment Table: generate next token number
Appointment Table -> Patient: booking confirmation with token
    """)
    add_heading(doc, "2.8.4", "CONTROL FLOW DIAGRAM", 3)
    add_code(doc, """
Start
  |
  v
Open Application -> Register/Login -> Authenticate
  |
  +-- Admin: approve users, maintain master data, view reports
  +-- Hospital: manage profile, specialities, staff, doctors, consultations
  +-- Doctor: view appointments, add prescriptions, answer patient questions
  +-- Patient: book appointment, view medical file, ask doctor, submit complaint
  +-- Staff: update appointment status, tests, X-rays, surgeries, emergencies
  |
  v
Logout / End
    """)
    add_heading(doc, "2.8.5", "CLASS DIAGRAM", 3)
    add_table(doc, ["Class", "Main Attributes", "Relationship"], [
        ["Hospital", "ghi, hoskey, hname, district, status, signinid", "Linked to User, Staff, Doctor, Speciality, Consultation, Appointment"],
        ["Doctor", "doctid, dname, spec, status, signinid", "Linked to User, HospitalDoctor, Consultation, Prescription"],
        ["Patient", "gpi, pname, mob, dob, bloodgp, signinid", "Linked to User, Appointment, Prescription, Medical Records"],
        ["Staff", "staffid, sname, ghi, deptid, desigid, signinid", "Linked to Hospital and diagnostic records"],
        ["Appointment", "appid, ghi, gpi, doctid, token_num, status", "Connects patient, hospital, and doctor"],
        ["Prescription", "presid, gpi, doctid, symptoms, disease, pre_test", "Connects patient, doctor, staff follow-up records"],
    ], [1500, 3860, 4000])

    add_heading(doc, "3.", "SYSTEM DESIGN", 1)
    add_heading(doc, "3.1", "MODULARIZATION DETAILS", 2)
    add_table(doc, ["Module", "Purpose"], [
        ["accounts", "User registration, login, logout, role redirection, common models, and patient ID generation."],
        ["admin_module", "Admin dashboard, master data, hospital and doctor approval, complaints, and reports."],
        ["hospital", "Hospital profile, specialities, staff, doctors, and consultation schedules."],
        ["doctor", "Doctor profile, appointments, consultations, prescription creation, case history, and question replies."],
        ["patient", "Patient profile, appointment booking, prescriptions, medical file, consultation search, questions, complaints, and first-aid search."],
        ["staff", "Staff profile, appointment status, tests, X-rays, surgeries, and emergency records."],
    ], [1800, 7560])
    add_heading(doc, "3.2", "DATA INTEGRITY AND CONSTRAINTS", 2)
    add_bullets(doc, [
        "Primary keys are used for each main table, such as ghi, doctid, gpi, appid, and presid.",
        "Foreign keys connect related records and preserve referential integrity.",
        "Unique constraints are used for hospital key, user type, department, designation, speciality, and many-to-many linking records.",
        "Mobile number validation uses a 10-digit regular expression in relevant models.",
        "Appointment booking validates doctor-hospital linkage and speciality availability.",
        "Status fields restrict workflow states such as pending, approved, rejected, confirmed, completed, and cancelled.",
    ])
    add_heading(doc, "3.3", "DATABASE DESIGN", 2)
    add_table(doc, ["Table", "Purpose"], [
        ["hospital", "Stores hospital registration, contact, district, image, approval status, and linked login."],
        ["doctor", "Stores doctor profile, qualification, experience, speciality, approval status, and linked login."],
        ["patient", "Stores patient profile, generated GPI, contact, blood group, DOB, emergency contact, and linked login."],
        ["appointment", "Stores hospital, patient, doctor, token number, booking date, required date, time, and status."],
        ["prescription", "Stores symptoms, disease, recommended tests, X-ray, surgery, prescription file, doctor, and patient."],
        ["patient_test, xray, surgery, emergency", "Store diagnostic, imaging, surgical, and emergency records."],
        ["ask_doctor, complaint, firstaid", "Store patient questions, complaints, and first-aid information."],
    ], [2600, 6760])
    add_heading(doc, "3.4", "PROCEDURAL DESIGN", 2)
    add_code(doc, """
Procedure: Patient Appointment Booking
1. Patient opens appointment form.
2. System lists approved hospitals.
3. Patient selects hospital; doctors are filtered by hospital and speciality.
4. Patient selects doctor, date, and preferred time.
5. System validates selected doctor is linked to selected hospital.
6. System finds the first available token number between 1 and 200.
7. System saves appointment and displays confirmation.
    """)
    add_heading(doc, "3.5", "USER INTERFACE DESIGN", 2)
    add_p(doc, "The user interface uses separate templates for each role. Each dashboard presents summary counts and navigation links for the operations available to that user. Forms are built using Django forms with Bootstrap-style form-control classes. The pages include login, registration, profile edit, appointment booking, consultation lists, medical file, reports, and confirmation screens.")
    add_heading(doc, "3.6", "TEST CASES", 2)
    add_table(doc, ["Test ID", "Scenario", "Expected Result"], [
        ["TC-01", "Register patient with valid details", "Patient account is created and GPI is generated."],
        ["TC-02", "Login with wrong password", "System displays invalid username/password message."],
        ["TC-03", "Admin approves hospital", "Hospital status changes from pending to approved."],
        ["TC-04", "Book appointment for linked doctor", "Appointment is saved with token number."],
        ["TC-05", "Doctor adds prescription", "Prescription and selected related records are saved."],
        ["TC-06", "Staff updates appointment status", "Appointment status is updated successfully."],
    ], [1100, 4360, 3900])

    add_heading(doc, "4.", "CODING", 1)
    add_heading(doc, "4.1", "SQL COMMANDS FOR CREATION", 2)
    add_code(doc, """
CREATE TABLE hospital (
    ghi INTEGER PRIMARY KEY AUTOINCREMENT,
    hoskey VARCHAR(10) UNIQUE NOT NULL,
    hname VARCHAR(30) NOT NULL,
    haddress VARCHAR(50) NOT NULL,
    mob VARCHAR(15) NOT NULL,
    email VARCHAR(254) NOT NULL,
    status VARCHAR(25) NOT NULL,
    signinid_id INTEGER UNIQUE REFERENCES auth_user(id)
);

CREATE TABLE patient (
    gpi VARCHAR(15) PRIMARY KEY,
    pname VARCHAR(25) NOT NULL,
    adrs VARCHAR(50) NOT NULL,
    mob VARCHAR(15) NOT NULL,
    bloodgp VARCHAR(5),
    signinid_id INTEGER UNIQUE REFERENCES auth_user(id)
);

CREATE TABLE appointment (
    appid INTEGER PRIMARY KEY AUTOINCREMENT,
    ghi_id INTEGER NOT NULL REFERENCES hospital(ghi),
    gpi_id VARCHAR(15) NOT NULL REFERENCES patient(gpi),
    doctid_id INTEGER REFERENCES doctor(doctid),
    token_num INTEGER NOT NULL,
    want_date DATE NOT NULL,
    status VARCHAR(25) NOT NULL
);
    """)
    add_heading(doc, "4.2", "SQL COMMAND FOR INSERTION", 2)
    add_code(doc, """
INSERT INTO department (dept) VALUES ('Cardiology');
INSERT INTO designation (desig) VALUES ('Lab Technician');
INSERT INTO speciality (spec) VALUES ('General Medicine');
INSERT INTO test (test) VALUES ('Complete Blood Count');
INSERT INTO firstaid (symptoms, causes, disease, firstaid, add_date)
VALUES ('Fever and body pain', 'Viral infection', 'Fever',
        'Drink fluids, rest, and consult a doctor if symptoms continue.',
        DATE('now'));
    """)
    add_heading(doc, "4.3", "COMPLETE PROJECT CODING", 2)
    add_p(doc, "The complete source code is organized in the project directory under Django apps: accounts, admin_module, hospital, doctor, patient, and staff. Key coding segments are shown below to represent the project implementation.")
    add_code(doc, """
# accounts/views.py - Patient GPI generation
def _generate_patient_id(hospital):
    hospital_part = str(hospital.ghi).zfill(4)[-4:]
    date_part = timezone.localdate().strftime('%d%m%y')
    prefix = f'{hospital_part}{date_part}'
    latest_patient = Patient.objects.filter(gpi__startswith=prefix).order_by('-gpi').first()
    next_number = 1
    if latest_patient:
        next_number = int(latest_patient.gpi[-5:]) + 1
    return f'{prefix}{next_number:05d}'

# patient/views.py - Token generation
def _next_token_number(hospital, doctor, want_date):
    booked_tokens = set(Appointment.objects.filter(
        ghi=hospital, doctid=doctor, want_date=want_date
    ).values_list('token_num', flat=True))
    for token in range(1, 201):
        if token not in booked_tokens:
            return token
    return None
    """)
    add_heading(doc, "4.4", "COMMENTS AND DESCRIPTION OF CODING SEGMENTS", 2)
    add_table(doc, ["Segment", "Description"], [
        ["_generate_patient_id", "Builds a unique patient GPI using hospital identifier, current date, and a running sequence."],
        ["_dashboard_target_for_user", "Redirects authenticated users to the correct dashboard based on linked role profile."],
        ["admin_required, hospital_required, doctor_required, patient_required, staff_required", "Restrict views to authorized role users."],
        ["AppointmentForm.clean", "Checks that the selected doctor belongs to the selected hospital and speciality."],
        ["_save_prescription_workflow", "Saves prescription and creates selected allergy, test, X-ray, surgery, or emergency records."],
    ], [3000, 6360])

    add_heading(doc, "5.", "STANDARDIZATION OF THE CODING", 1)
    add_heading(doc, "5.1", "CODE EFFICIENCY", 2)
    add_p(doc, "Django ORM queries are used instead of manual SQL in application code. Related records are filtered before display, and helper functions are used for repeated operations such as dashboard selection, token generation, and prescription workflow. The modular app structure improves maintainability.")
    add_heading(doc, "5.2", "ERROR HANDLING", 2)
    add_bullets(doc, [
        "Django form validation prevents invalid input from being saved.",
        "get_object_or_404 is used to handle missing database records.",
        "Role decorators return forbidden responses for unauthorized users.",
        "Messages are displayed for success, warning, and error conditions.",
        "Database operations during registration use transaction.atomic to keep user and profile creation consistent.",
    ])
    add_heading(doc, "5.3", "PARAMETER CALLING OR PASSING", 2)
    add_p(doc, "Parameters are passed through URL path variables, GET query strings, POST form data, and function arguments. Examples include patient_id for case history, id for edit/delete operations, hospital query parameter for doctor lookup, and request.POST/request.FILES for form submissions.")

    add_heading(doc, "6.", "TESTING", 1)
    add_heading(doc, "6.1", "TESTING TECHNIQUES AND STRATEGIES", 2)
    add_bullets(doc, [
        "Unit-level testing for helper functions such as GPI generation and token allocation.",
        "Form validation testing for registration, appointment, prescription, and profile forms.",
        "Integration testing for login, role redirection, and database updates.",
        "System testing for complete workflows across admin, hospital, doctor, patient, and staff roles.",
        "User acceptance testing to verify the system supports expected healthcare workflows.",
    ])
    add_heading(doc, "6.2", "TEST PLAN", 2)
    add_table(doc, ["Module", "Testing Focus"], [
        ["Accounts", "Registration, login, logout, role dashboard redirection."],
        ["Admin", "Approval, master data CRUD, complaints, reports."],
        ["Hospital", "Profile, speciality, staff, doctor, consultation management."],
        ["Patient", "Appointment booking, medical file, questions, complaints, first-aid search."],
        ["Doctor", "Appointments, prescriptions, case history, question replies."],
        ["Staff", "Appointment status, tests, X-rays, surgeries, emergencies."],
    ], [2200, 7160])
    add_heading(doc, "6.3", "TEST CASE REPORT", 2)
    add_table(doc, ["Case", "Input", "Actual/Expected Output", "Status"], [
        ["Patient login", "Valid patient credentials", "Patient dashboard opens", "Pass"],
        ["Hospital approval", "Admin approves pending hospital", "Hospital can access dashboard", "Pass"],
        ["Appointment token", "Doctor/date selected", "Next available token assigned", "Pass"],
        ["Invalid doctor-hospital pair", "Unlinked doctor selected", "Validation error shown", "Pass"],
        ["Doctor prescription", "Symptoms and disease entered", "Prescription saved", "Pass"],
        ["First-aid search", "Disease or symptom keyword", "Matching first-aid records displayed", "Pass"],
    ], [1700, 2400, 3760, 1500])
    add_heading(doc, "6.4", "DEBUGGING AND CODE IMPROVEMENT", 2)
    add_p(doc, "Debugging was performed by checking form validation messages, database records, URL routing, role decorators, and template output. Improvements include role-based dashboard redirection, approved-user restrictions, doctor availability filtering, automatic token generation, and automatic creation of related medical records during prescription entry.")

    add_heading(doc, "7.", "SYSTEM SECURITY MEASURES", 1)
    add_heading(doc, "7.1", "IMPLEMENTATION OF SECURITY", 2)
    add_bullets(doc, [
        "Django authentication is used for login and logout.",
        "Password validation is enabled through Django's built-in validators.",
        "CSRF middleware protects form submissions.",
        "Role-specific decorators restrict protected dashboards and module pages.",
        "Hospital and doctor accounts require admin approval before access.",
        "Users can access only records related to their own profile, hospital, or role.",
    ])
    add_heading(doc, "7.2", "CREATION OF USER PROFILES AND ACCESS RIGHTS", 2)
    add_table(doc, ["User Profile", "Access Rights"], [
        ["Administrator", "Dashboard, master data, approvals, complaints, and reports."],
        ["Hospital", "Own profile, specialities, linked doctors, staff, and consultations."],
        ["Doctor", "Own appointments, consultations, prescriptions, patient case history, and questions."],
        ["Patient", "Own profile, appointments, prescriptions, medical file, questions, complaints, and first-aid search."],
        ["Staff", "Own profile, hospital appointment status, tests, surgeries, X-rays, and emergencies."],
    ], [2200, 7160])

    add_heading(doc, "8.", "REPORTS", 1)
    add_p(doc, "The administrator module includes report pages for hospitals, doctors, patients, staff, and consultations. These reports help the administrator review total registered entities, approval status, hospital-wise details, doctor details, patient information, staff lists, and consultation schedules.")
    add_table(doc, ["Report", "Contents"], [
        ["Hospital Report", "Hospital name, contact details, district, registration status, and related information."],
        ["Doctor Report", "Doctor name, speciality, qualification, experience, approval status, and contact details."],
        ["Patient Report", "Patient GPI, name, contact, blood group, district, and registration date."],
        ["Staff Report", "Staff name, hospital, department, designation, contact, and status."],
        ["Consultation Report", "Hospital, doctor, consultation date, time, and fee."],
    ], [2300, 7060])

    add_heading(doc, "9.", "FUTURE SCOPE AND FURTHER ENHANCEMENT OF THE PROJECT", 1)
    add_bullets(doc, [
        "Deploy the system on a production server with PostgreSQL or MySQL.",
        "Add online payment for consultation booking.",
        "Add SMS/email notifications for appointments, prescriptions, and emergency updates.",
        "Add electronic health record export in PDF format.",
        "Add lab integration for automatic test result upload.",
        "Add analytics dashboard for hospital occupancy, disease trends, and consultation demand.",
        "Add telemedicine/video consultation support.",
        "Add stronger security controls such as audit logs, two-factor authentication, and encrypted file storage.",
    ])

    add_heading(doc, "10.", "BIBLIOGRAPHY", 1)
    add_bullets(doc, [
        "Django Software Foundation. Django Documentation.",
        "Python Software Foundation. Python Documentation.",
        "SQLite Documentation.",
        "MDN Web Docs for HTML, CSS, and web application fundamentals.",
        "Software Engineering textbooks and class notes on SDLC, SRS, DFD, ERD, and testing.",
    ])

    add_heading(doc, "11.", "GLOSSARY", 1)
    add_table(doc, ["Term", "Meaning"], [
        ["GPI", "Global Patient Identifier, a unique patient ID generated by the system."],
        ["GHI", "Global Hospital Identifier, the hospital primary key in the system."],
        ["SRS", "Software Requirement Specification."],
        ["DFD", "Data Flow Diagram."],
        ["ERD", "Entity Relationship Diagram."],
        ["CRUD", "Create, Read, Update, and Delete operations."],
        ["ORM", "Object Relational Mapper used by Django to access database tables through Python classes."],
        ["CSRF", "Cross-Site Request Forgery protection for secure form submission."],
    ], [1800, 7560])


def add_footer(doc):
    for section in doc.sections:
        footer = section.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = footer.add_run("GlobalMediFile Project Report")
        set_font(r, size=9, color=MUTED)


def build():
    doc = Document()
    configure_doc(doc)
    cover(doc)
    front_matter(doc)
    main_content(doc)
    add_footer(doc)
    doc.save(OUT)


if __name__ == "__main__":
    build()
    print(OUT)
