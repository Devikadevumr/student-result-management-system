from flask import Flask, render_template, request, redirect, url_for, flash, session
from flask import send_file
from openpyxl import Workbook
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
import io
import sqlite3

app = Flask(__name__)
app.secret_key = "secret123"   # keep only ONE secret key

# ---------------- DATABASE ----------------

def get_db_connection():
    return sqlite3.connect('students.db')

def create_table():
    conn = get_db_connection()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS results (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            university_no TEXT UNIQUE,
            name TEXT,
            department TEXT,
            password TEXT,
            marks INTEGER,
            grade TEXT
        )
    """)
    conn.commit()
    conn.close()

# ---------------- UTIL ----------------

def calculate_grade(marks):
    marks = int(marks)
    if marks >= 90:
        return "A"
    elif marks >= 75:
        return "B"
    elif marks >= 50:
        return "C"
    else:
        return "Fail"

ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = "admin123"

# ---------------- HOME ----------------

@app.route('/')
def home():
    return render_template("index.html")

# ---------------- ADMIN LOGIN ----------------

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session['admin'] = True
            flash("Login successful")
            return redirect(url_for('add_result'))
        else:
            flash("Invalid username or password")
            return redirect(url_for('login'))

    return render_template("login.html")

# ---------------- ADD RESULT (ADMIN) ----------------

@app.route('/add', methods=['GET', 'POST'])
def add_result():

    if 'admin' not in session:
        return redirect(url_for('login'))

    if request.method == 'POST':
        university_no = request.form['university_no']
        name = request.form['name']
        department = request.form['department']
        marks = int(request.form['marks'])
        grade = calculate_grade(marks)

        # 🔐 auto-generate password
        password = university_no + "@123"

        conn = get_db_connection()

        existing = conn.execute(
            "SELECT * FROM results WHERE university_no = ?",
            (university_no,)
        ).fetchone()

        if existing:
            conn.close()
            flash("This University Number already exists")
            return redirect(url_for('add_result'))

        conn.execute("""
            INSERT INTO results
            (university_no, name, department, password, marks, grade)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (university_no, name, department, password, marks, grade))

        conn.commit()
        conn.close()

        flash("Result saved successfully")
        return redirect(url_for('add_result'))

    return render_template("add_result.html")

# ---------------- EDIT RESULT (ADMIN) ----------------

@app.route('/edit/<int:id>', methods=['GET', 'POST'])
def edit_result(id):

    if 'admin' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()

    if request.method == 'POST':
        name = request.form['name']
        department = request.form['department']
        marks = int(request.form['marks'])
        grade = calculate_grade(marks)

        conn.execute("""
            UPDATE results
            SET name = ?, department = ?, marks = ?, grade = ?
            WHERE id = ?
        """, (name, department, marks, grade, id))

        conn.commit()
        conn.close()

        flash("Student result updated successfully")
        return redirect(url_for('view_results'))

    # GET → fetch existing data
    result = conn.execute(
        "SELECT * FROM results WHERE id = ?",
        (id,)
    ).fetchone()
    conn.close()

    return render_template("edit_result.html", result=result)


# ---------------- VIEW RESULTS (ADMIN) ----------------

@app.route('/view')
def view_results():
    if 'admin' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()

    cse_results = conn.execute("""
        SELECT id, university_no, name, department, marks, grade
        FROM results
        WHERE department = 'CSE'
        ORDER BY CAST(university_no AS INTEGER) ASC
    """).fetchall()

    civil_results = conn.execute("""
        SELECT id, university_no, name, department, marks, grade
        FROM results
        WHERE department = 'Civil'
        ORDER BY CAST(university_no AS INTEGER) ASC
    """).fetchall()

    conn.close()

    return render_template(
        "view_results.html",
        cse_results=cse_results,
        civil_results=civil_results
    )
# ---------------- SEARCH STUDENT (ADMIN) ----------------
@app.route('/search', methods=['POST'])
def search_student():

    if 'admin' not in session:
        return redirect(url_for('login'))

    university_no = request.form['university_no']

    conn = get_db_connection()
    student = conn.execute("""
        SELECT id, university_no, name, department, marks, grade
        FROM results
        WHERE university_no = ?
    """, (university_no,)).fetchone()
    conn.close()

    return render_template(
        "search_result.html",
        student=student,
        university_no=university_no
    )


# ---------------- DELETE RESULT (ADMIN) ----------------
@app.route('/delete/<int:id>')
def delete_result(id):

    # 🔒 Admin protection
    if 'admin' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    conn.execute("DELETE FROM results WHERE id = ?", (id,))
    conn.commit()
    conn.close()

    flash("Student record deleted successfully")
    return redirect(url_for('view_results'))


# ---------------- STUDENT LOGIN ----------------

@app.route('/student-login', methods=['GET', 'POST'])
def student_login():
    if request.method == 'POST':
        university_no = request.form['university_no']
        department = request.form['department']

        password = request.form['password']

        conn = get_db_connection()
        student = conn.execute("""
            SELECT * FROM results
            WHERE university_no = ?
            AND department = ?
            AND password = ?
        """, (university_no, department, password)).fetchone()
        conn.close()

        if student:
            session['student'] = university_no
            return redirect(url_for('student_result'))
        else:
           
            flash("Enter valid credentials")
            return redirect(url_for('student_login'))

    return render_template("student_login.html")

# ---------------- STUDENT RESULT ----------------

@app.route('/student-result')
def student_result():
    if 'student' not in session:
        return redirect(url_for('student_login'))

    university_no = session['student']

    conn = get_db_connection()
    result = conn.execute(
        "SELECT * FROM results WHERE university_no = ?",
        (university_no,)
    ).fetchone()
    conn.close()

    return render_template("student_result.html", result=result)

# ---------------- EXPORT EXCEL ----------------

@app.route('/export/excel')
def export_excel():
    if 'admin' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    results = conn.execute(
        "SELECT * FROM results ORDER BY university_no ASC"
    ).fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.append(["ID", "University No", "Name", "Department", "Password", "Marks", "Grade"])

    for row in results:
        ws.append(row)

    file = io.BytesIO()
    wb.save(file)
    file.seek(0)

    return send_file(file, as_attachment=True, download_name="student_results.xlsx")

# ---------------- EXPORT PDF ----------------

@app.route('/export/pdf')
def export_pdf():
    if 'admin' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    results = conn.execute(
        "SELECT * FROM results ORDER BY university_no ASC"
    ).fetchall()
    conn.close()

    file = io.BytesIO()
    pdf = canvas.Canvas(file, pagesize=letter)
    y = 750

    for row in results:
        pdf.drawString(50, y, f"{row[1]} | {row[2]} | {row[3]} | {row[5]} | {row[6]}")
        y -= 20

    pdf.save()
    file.seek(0)

    return send_file(file, as_attachment=True, download_name="student_results.pdf")

# ---------------- LOGOUT ----------------

@app.route('/logout')
def logout():
    session.clear()
    flash("Logged out successfully")
    return redirect(url_for('home'))

@app.route('/student-logout')
def student_logout():
    session.pop('student', None)
    flash("Student logged out successfully")
    return redirect(url_for('home'))

# ---------------- MAIN ----------------

if __name__ == "__main__":
    create_table()
    app.run(debug=True)
