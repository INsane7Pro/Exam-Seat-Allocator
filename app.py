from flask import Flask, render_template, request, send_file, redirect, url_for, session
import pandas as pd
import os

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

app.secret_key = "examplanner"

UPLOAD_FOLDER = os.path.abspath("uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

USERNAME = "admin"
PASSWORD = "12345"


# =========================
# LOGIN
# =========================
@app.route("/", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        if username == USERNAME and password == PASSWORD:

            session["logged_in"] = True
            return redirect(url_for("index"))

        else:
            return "❌ Invalid Username or Password"

    return render_template("login.html")


# =========================
# INDEX
# =========================
@app.route("/index")
def index():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    return render_template("index.html")


# =========================
# GENERATE SEATING
# =========================
@app.route("/generate", methods=["POST"])
def generate():

    if not session.get("logged_in"):
        return redirect(url_for("login"))

    students_file = request.files["students"]
    rooms_file = request.files["rooms"]

    if not students_file:
        return "❌ Upload Student File"

    if not rooms_file:
        return "❌ Upload Room File"

    students_path = os.path.join(
        UPLOAD_FOLDER,
        students_file.filename
    )

    rooms_path = os.path.join(
        UPLOAD_FOLDER,
        rooms_file.filename
    )

    students_file.save(students_path)
    rooms_file.save(rooms_path)

    # =========================
    # LOAD ALL SHEETS FROM STUDENT EXCEL
    # =========================
    all_sheets = pd.read_excel(
        students_path,
        sheet_name=None
    )

    students = pd.concat(
        all_sheets.values(),
        ignore_index=True
    )

    rooms = pd.read_excel(rooms_path)

    total_students = len(students)

    # =========================
    # DETAINED STUDENTS
    # =========================
    detained_students = pd.DataFrame()

    if "Attendance" in students.columns:

        detained_students = students[
            students["Attendance"] < 75
        ]

        students = students[
            students["Attendance"] >= 75
        ]

    # =========================
    # SORT STUDENTS
    # =========================
    students = students.sort_values(
        by=["Branch", "Semester", "RollNo"]
    )

    # =========================
    # BRANCH GROUPS
    # =========================
    branches = ["CSE", "ECE", "EE", "CE", "ME"]

    branch_groups = {}

    for branch in branches:

        branch_groups[branch] = students[
            students["Branch"] == branch
        ].to_dict("records")

    # =========================
    # ROOM COMBINATIONS
    # =========================
    room_combinations = [

        ("CSE", "ECE"),
        ("EE", "CE"),
        ("ME", "CSE"),
        ("ECE", "EE"),
        ("CE", "ME")

    ]

    # =========================
    # EXCEL WORKBOOK
    # =========================
    wb = Workbook()

    default_sheet = wb.active
    wb.remove(default_sheet)

    room_index = 0

    # =========================
    # RESULT DATA
    # =========================
    seating_data = []

    # =========================
    # CREATE ROOMS
    # =========================
    for _, room in rooms.iterrows():

        room_no = room["RoomNo"]

        rows = int(room["Rows"])
        cols = int(room["Columns"])

        total_seats = rows * cols

        branch1, branch2 = room_combinations[
            room_index % len(room_combinations)
        ]

        room_students = []

        # =========================
        # ALTERNATE STUDENT ALLOCATION
        # =========================
        while len(room_students) < total_seats:

            added = False

            if len(branch_groups[branch1]) > 0:

                room_students.append(
                    branch_groups[branch1].pop(0)
                )

                added = True

            if len(room_students) < total_seats:

                if len(branch_groups[branch2]) > 0:

                    room_students.append(
                        branch_groups[branch2].pop(0)
                    )

                    added = True

            if not added:
                break

        # =========================
        # SAVE RESULT DATA
        # =========================
        local_seat = 1

        for student in room_students:

            seating_data.append({

                "Room": room_no,
                "Seat": local_seat,
                "RollNo": student["RollNo"],
                "Branch": student["Branch"],
                "Semester": student["Semester"]

            })

            local_seat += 1

        # =========================
        # CREATE SHEET
        # =========================
        ws = wb.create_sheet(
            title=str(room_no)
        )

        bold = Font(
            bold=True,
            size=12
        )

        center = Alignment(
            horizontal="center",
            vertical="center"
        )

        thin = Side(style="thin")

        border = Border(
            left=thin,
            right=thin,
            top=thin,
            bottom=thin
        )

        # =========================
        # TITLE
        # =========================
        ws.merge_cells(
            start_row=1,
            start_column=1,
            end_row=1,
            end_column=cols + 1
        )

        ws["A1"] = "MS-Ist Examination Seating Plan"

        ws["A1"].font = Font(
            bold=True,
            size=14
        )

        ws["A1"].alignment = center

        # =========================
        # ROOM NUMBER
        # =========================
        ws.merge_cells(
            start_row=2,
            start_column=1,
            end_row=2,
            end_column=cols + 1
        )

        ws["A2"] = f"Room No : {room_no}"

        ws["A2"].font = bold
        ws["A2"].alignment = center

        # =========================
        # TABLE HEADER
        # =========================
        start_row_excel = 4

        sn_cell = ws.cell(
            row=start_row_excel,
            column=1
        )

        sn_cell.value = "S.N"

        sn_cell.font = bold
        sn_cell.alignment = center
        sn_cell.border = border

        # =========================
        # COLUMN HEADERS
        # =========================
        for c in range(cols):

            cell = ws.cell(
                row=start_row_excel,
                column=c + 2
            )

            cell.value = f"Column-{c + 1}"

            cell.font = bold
            cell.alignment = center
            cell.border = border

        # =========================
        # BRANCH + SEMESTER ROW
        # =========================
        branch_row = start_row_excel + 1

        for c in range(cols):

            cell = ws.cell(
                row=branch_row,
                column=c + 2
            )

            if c % 2 == 0:
                current_branch = branch1
            else:
                current_branch = branch2

            semester = ""

            for student in room_students:

                if student["Branch"] == current_branch:

                    semester = str(
                        student["Semester"]
                    )

                    break

            if semester != "":

                cell.value = (
                    f"{current_branch} - Sem {semester}"
                )

            else:

                cell.value = current_branch

            cell.font = bold
            cell.alignment = center
            cell.border = border

        # =========================
        # STUDENT DATA
        # =========================
        pointer = 0

        for r in range(rows):

            excel_row = r + 6

            row_no = ws.cell(
                row=excel_row,
                column=1
            )

            row_no.value = r + 1

            row_no.font = bold
            row_no.alignment = center
            row_no.border = border

            for c in range(cols):

                cell = ws.cell(
                    row=excel_row,
                    column=c + 2
                )

                if pointer < len(room_students):

                    cell.value = str(
                        room_students[pointer]["RollNo"]
                    )

                    pointer += 1

                cell.alignment = center
                cell.border = border

        # =========================
        # FOOTER
        # =========================
        footer_row = rows + 8

        ws.merge_cells(
            start_row=footer_row,
            start_column=1,
            end_row=footer_row,
            end_column=3
        )

        ws.cell(
            row=footer_row,
            column=1
        ).value = (
            f"Total Candidates = {len(room_students)}"
        )

        ws.cell(
            row=footer_row,
            column=1
        ).font = bold

        # =========================
        # COLUMN WIDTH
        # =========================
        for col in range(1, cols + 3):

            ws.column_dimensions[
                get_column_letter(col)
            ].width = 20

        room_index += 1

    # =========================
    # SAVE EXCEL
    # =========================
    output_path = os.path.join(
        UPLOAD_FOLDER,
        "final_seating_plan.xlsx"
    )

    wb.save(output_path)

    # =========================
    # RENDER RESULT
    # =========================
    return render_template(

        "result.html",

        total_students=total_students,

        allocated_students=len(seating_data),

        detained=detained_students.to_dict("records"),

        rooms_used=len(rooms),

        seats_filled=len(seating_data),

        data=seating_data
    )


# =========================
# DOWNLOAD
# =========================
@app.route("/download")
def download():

    path = os.path.join(
        UPLOAD_FOLDER,
        "final_seating_plan.xlsx"
    )

    return send_file(
        path,
        as_attachment=True
    )


# =========================
# LOGOUT
# =========================
@app.route("/logout")
def logout():

    session.clear()

    return redirect(url_for("login"))


# =========================
# RUN APP
# =========================
if __name__ == "__main__":

    app.run(debug=True)