from flask import Flask, render_template, request, redirect, session, flash, Response, send_file
import sqlite3
from datetime import datetime, date
import hashlib, io, pickle
import face_recognition
import numpy as np
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
import os

app = Flask(__name__)
app.secret_key = "smart_school_2024_vip"
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "smart_school.db")

def get_db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn

def hash_password(pw):
    return hashlib.sha256(pw.encode()).hexdigest()

def calc_grade(marks, total):
    pct = (marks / total) * 100 if total > 0 else 0
    if pct >= 90: return "A+", "Outstanding"
    elif pct >= 80: return "A", "Excellent"
    elif pct >= 70: return "B", "Good"
    elif pct >= 60: return "C", "Satisfactory"
    elif pct >= 50: return "D", "Pass"
    else: return "F", "Fail"

def get_settings():
    try:
        conn = get_db()
        cur = conn.cursor()
        cur.execute("SELECT * FROM school_settings LIMIT 1")
        row = cur.fetchone()
        conn.close()
        return dict(row) if row else {}
    except:
        return {}

def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.executescript("""
        CREATE TABLE IF NOT EXISTS school_settings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            school_name TEXT,
            address TEXT,
            phone TEXT,
            email TEXT,
            bank_name TEXT,
            account_no TEXT,
            account_title TEXT,
            branch_name TEXT,
            logo BLOB
        );
        CREATE TABLE IF NOT EXISTS members (
            roll_no TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            role TEXT DEFAULT 'Student',
            class_grade TEXT,
            photo BLOB,
            face_encoding BLOB,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS fees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            roll_no TEXT,
            month TEXT,
            amount REAL DEFAULT 0,
            due_date TEXT,
            fee_type TEXT DEFAULT 'Tuition',
            paid INTEGER DEFAULT 0,
            paid_date TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            roll_no TEXT,
            date TEXT,
            in_time TEXT,
            out_time TEXT,
            duration TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS teachers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id TEXT UNIQUE NOT NULL,
            name TEXT NOT NULL,
            subject TEXT,
            class_grade TEXT,
            phone TEXT,
            email TEXT,
            password TEXT,
            salary REAL DEFAULT 0,
            join_date TEXT,
            status TEXT DEFAULT 'Active',
            photo BLOB,
            face_encoding BLOB,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS teacher_attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id TEXT,
            date TEXT,
            in_time TEXT,
            out_time TEXT,
            duration TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS salary_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id TEXT,
            month TEXT,
            basic REAL DEFAULT 0,
            allowance REAL DEFAULT 0,
            deduction REAL DEFAULT 0,
            net_salary REAL DEFAULT 0,
            paid INTEGER DEFAULT 0,
            paid_date TEXT,
            remarks TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_name TEXT NOT NULL,
            class_grade TEXT,
            subject TEXT,
            total_marks INTEGER DEFAULT 100,
            exam_date TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS results (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            roll_no TEXT,
            exam_id INTEGER,
            marks INTEGER DEFAULT 0,
            grade TEXT,
            remarks TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS parents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            father_name TEXT NOT NULL,
            phone TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            student_roll TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS notices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            message TEXT,
            target TEXT DEFAULT 'All',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS complaints (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            parent_id INTEGER,
            subject TEXT,
            message TEXT,
            reply TEXT,
            status TEXT DEFAULT 'Pending',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            category TEXT,
            amount REAL DEFAULT 0,
            expense_date TEXT,
            paid_to TEXT,
            remarks TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS leave_requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id TEXT,
            leave_date TEXT,
            reason TEXT,
            status TEXT DEFAULT 'Pending',
            approved_by TEXT,
            approved_at TIMESTAMP,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS principal (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            name TEXT NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    cur.execute("SELECT id FROM principal WHERE username='principal'")
    if not cur.fetchone():
        cur.execute("INSERT INTO principal(username,password,name) VALUES(?,?,?)",
                    ("principal", hash_password("principal123"), "School Principal"))
    conn.commit()
    conn.close()
    print("Database initialized!")

# ═══════════════════════════════════════════════
#  HOME
# ═══════════════════════════════════════════════
@app.route("/")
def home():
    return render_template("home.html")

# ═══════════════════════════════════════════════
#  ADMIN LOGIN / LOGOUT
# ═══════════════════════════════════════════════
@app.route("/admin/login", methods=["GET","POST"])
def admin_login():
    if request.method == "POST":
        u = request.form.get("username","").strip()
        p = request.form.get("password","").strip()
        if u == "admin" and p == "school123":
            session["admin"] = True
            return redirect("/admin/dashboard")
        flash("Wrong credentials!", "error")
    return render_template("admin/login.html")

@app.route("/admin/logout")
def admin_logout():
    session.pop("admin", None)
    return redirect("/")

# ═══════════════════════════════════════════════
#  ADMIN DASHBOARD
# ═══════════════════════════════════════════════
@app.route("/admin/dashboard")
def admin_dashboard():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM members WHERE role='Student'")
    total_students = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM members WHERE role!='Student'")
    total_staff = cur.fetchone()[0]
    today = date.today().strftime("%Y-%m-%d")
    cur.execute("SELECT COUNT(*) FROM attendance WHERE date=?", (today,))
    today_present = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0")
    total_due = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1")
    total_collected = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM parents")
    total_parents = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM complaints WHERE status='Pending'")
    pending_complaints = cur.fetchone()[0]
    try:
        cur.execute("SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=strftime('%Y-%m','now')")
        monthly_expenses = cur.fetchone()[0]
    except:
        monthly_expenses = 0
    cur.execute("""SELECT a.*,m.name,m.class_grade FROM attendance a
                   JOIN members m ON a.roll_no=m.roll_no
                   WHERE a.date=? ORDER BY a.in_time DESC LIMIT 10""", (today,))
    recent_attendance = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT f.*,m.name FROM fees f
                   JOIN members m ON f.roll_no=m.roll_no
                   WHERE f.paid=1 ORDER BY f.paid_date DESC LIMIT 10""")
    recent_payments = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/dashboard.html",
        total_students=total_students, total_staff=total_staff,
        today_present=today_present, total_due=total_due,
        total_collected=total_collected, total_parents=total_parents,
        pending_complaints=pending_complaints, monthly_expenses=monthly_expenses,
        recent_attendance=recent_attendance, recent_payments=recent_payments,
        today=today)

# ═══════════════════════════════════════════════
#  SETTINGS
# ═══════════════════════════════════════════════
@app.route("/admin/settings", methods=["GET","POST"])
def admin_settings():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        logo_bytes = None
        logo_file = request.files.get("logo")
        if logo_file and logo_file.filename != "":
            logo_bytes = logo_file.read()
        cur.execute("SELECT id FROM school_settings LIMIT 1")
        existing = cur.fetchone()
        if existing:
            if logo_bytes:
                cur.execute("""UPDATE school_settings SET school_name=?,address=?,
                    phone=?,email=?,bank_name=?,account_no=?,
                    account_title=?,branch_name=?,logo=? WHERE id=?""",
                    (request.form["school_name"],request.form["address"],
                     request.form["phone"],request.form["email"],
                     request.form["bank_name"],request.form["account_no"],
                     request.form["account_title"],request.form["branch_name"],
                     logo_bytes,existing[0]))
            else:
                cur.execute("""UPDATE school_settings SET school_name=?,address=?,
                    phone=?,email=?,bank_name=?,account_no=?,
                    account_title=?,branch_name=? WHERE id=?""",
                    (request.form["school_name"],request.form["address"],
                     request.form["phone"],request.form["email"],
                     request.form["bank_name"],request.form["account_no"],
                     request.form["account_title"],request.form["branch_name"],
                     existing[0]))
        else:
            cur.execute("""INSERT INTO school_settings
                (school_name,address,phone,email,bank_name,account_no,account_title,branch_name,logo)
                VALUES(?,?,?,?,?,?,?,?,?)""",
                (request.form["school_name"],request.form["address"],
                 request.form["phone"],request.form["email"],
                 request.form["bank_name"],request.form["account_no"],
                 request.form["account_title"],request.form["branch_name"],
                 logo_bytes))
        conn.commit(); flash("Settings saved!", "success")
    cur.execute("SELECT * FROM school_settings LIMIT 1")
    row = cur.fetchone()
    settings = dict(row) if row else {}
    conn.close()
    return render_template("admin/settings.html", settings=settings)

@app.route("/school/logo")
def school_logo():
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT logo FROM school_settings LIMIT 1")
    row = cur.fetchone(); conn.close()
    if row and row[0]: return Response(bytes(row[0]), mimetype="image/jpeg")
    return "", 404

# ═══════════════════════════════════════════════
#  REGISTER
# ═══════════════════════════════════════════════
@app.route("/admin/register", methods=["GET","POST"])
def admin_register():
    if not session.get("admin"): return redirect("/admin/login")
    if request.method == "POST":
        roll_no = request.form["roll_no"].strip()
        name = request.form["name"].strip()
        role = request.form["role"]
        class_grade = request.form["class_grade"].strip()
        photo_file = request.files.get("photo")
        if not photo_file or photo_file.filename == "":
            flash("Please select a photo!", "error")
            return render_template("admin/register.html")
        try:
            photo_bytes = photo_file.read()
            img = Image.open(io.BytesIO(photo_bytes)).convert("RGB")
            img_array = np.array(img)
            face_locs = face_recognition.face_locations(img_array)
            if not face_locs:
                flash("No face detected!", "error")
                return render_template("admin/register.html")
            encs = face_recognition.face_encodings(img_array, face_locs)
            if not encs:
                flash("Could not encode face.", "error")
                return render_template("admin/register.html")
            face_enc_bytes = pickle.dumps(encs[0])
            conn = get_db(); cur = conn.cursor()
            cur.execute("SELECT roll_no FROM members WHERE roll_no=?", (roll_no,))
            if cur.fetchone():
                flash(f"Roll No '{roll_no}' already exists!", "error")
                conn.close()
                return render_template("admin/register.html")
            cur.execute("""INSERT INTO members
                (roll_no,name,role,class_grade,photo,face_encoding)
                VALUES(?,?,?,?,?,?)""",
                (roll_no,name,role,class_grade,photo_bytes,face_enc_bytes))
            conn.commit(); conn.close()
            flash(f"✔ {name} registered!", "success")
            return redirect("/admin/register")
        except Exception as e:
            flash(f"Error: {str(e)}", "error")
    return render_template("admin/register.html")

# ═══════════════════════════════════════════════
#  STUDENTS
# ═══════════════════════════════════════════════
@app.route("/admin/students")
def admin_students():
    if not session.get("admin"): return redirect("/admin/login")
    search = request.args.get("search","")
    cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = "SELECT roll_no,name,class_grade,role FROM members WHERE 1=1"
    p = []
    if search:
        q += " AND (name LIKE ? OR roll_no LIKE ?)"
        p += [f"%{search}%", f"%{search}%"]
    if cf: q += " AND class_grade=?"; p.append(cf)
    q += " ORDER BY class_grade,name"
    cur.execute(q, p)
    students = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/students.html",
        students=students, classes=classes, search=search, class_filter=cf)

@app.route("/admin/student/<roll_no>")
def admin_student_profile(roll_no):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
    row = cur.fetchone()
    if not row:
        flash("Student not found!", "error"); conn.close()
        return redirect("/admin/students")
    student = dict(row)
    cur.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date", (roll_no,))
    fees = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT * FROM attendance WHERE roll_no=? ORDER BY date DESC LIMIT 30", (roll_no,))
    attendance = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as paid,
        IFNULL(SUM(CASE WHEN paid=0 THEN amount ELSE 0 END),0) as due
        FROM fees WHERE roll_no=?""", (roll_no,))
    fee_summary = dict(cur.fetchone())
    month_prefix = date.today().strftime("%Y-%m")
    cur.execute("SELECT COUNT(*) FROM attendance WHERE roll_no=? AND date LIKE ?",
                (roll_no, month_prefix+"%"))
    month_attendance = cur.fetchone()[0]
    try:
        cur.execute("""SELECT r.*,e.exam_name,e.subject,e.total_marks,e.exam_date
                       FROM results r JOIN exams e ON r.exam_id=e.id
                       WHERE r.roll_no=? ORDER BY e.exam_date DESC""", (roll_no,))
        results = [dict(r) for r in cur.fetchall()]
    except:
        results = []
    conn.close()
    return render_template("admin/student_profile.html",
        student=student, fees=fees, attendance=attendance,
        fee_summary=fee_summary, month_attendance=month_attendance, results=results)

@app.route("/admin/student/edit/<roll_no>", methods=["GET","POST"])
def admin_edit_student(roll_no):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        name = request.form["name"].strip()
        class_grade = request.form["class_grade"].strip()
        role = request.form["role"]
        photo_file = request.files.get("photo")
        if photo_file and photo_file.filename != "":
            try:
                photo_bytes = photo_file.read()
                img = Image.open(io.BytesIO(photo_bytes)).convert("RGB")
                img_array = np.array(img)
                face_locs = face_recognition.face_locations(img_array)
                if not face_locs:
                    flash("No face in photo!", "error")
                    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
                    student = dict(cur.fetchone()); conn.close()
                    return render_template("admin/edit_student.html", student=student)
                encs = face_recognition.face_encodings(img_array, face_locs)
                face_enc_bytes = pickle.dumps(encs[0])
                cur.execute("""UPDATE members SET name=?,class_grade=?,role=?,
                    photo=?,face_encoding=? WHERE roll_no=?""",
                    (name,class_grade,role,photo_bytes,face_enc_bytes,roll_no))
            except Exception as e:
                flash(f"Error: {e}", "error"); conn.close()
                return redirect(f"/admin/student/edit/{roll_no}")
        else:
            cur.execute("UPDATE members SET name=?,class_grade=?,role=? WHERE roll_no=?",
                        (name,class_grade,role,roll_no))
        conn.commit(); flash("Updated!", "success")
        conn.close()
        return redirect(f"/admin/student/{roll_no}")
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
    student = dict(cur.fetchone()); conn.close()
    return render_template("admin/edit_student.html", student=student)

@app.route("/admin/student/delete/<roll_no>")
def admin_delete_student(roll_no):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    try: cur.execute("DELETE FROM results WHERE roll_no=?", (roll_no,))
    except: pass
    cur.execute("DELETE FROM fees WHERE roll_no=?", (roll_no,))
    cur.execute("DELETE FROM attendance WHERE roll_no=?", (roll_no,))
    cur.execute("DELETE FROM members WHERE roll_no=?", (roll_no,))
    conn.commit(); conn.close()
    flash("Deleted!", "success")
    return redirect("/admin/students")

@app.route("/student/photo/<roll_no>")
def student_photo(roll_no):
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT photo FROM members WHERE roll_no=?", (roll_no,))
    row = cur.fetchone(); conn.close()
    if row and row[0]: return Response(bytes(row[0]), mimetype="image/jpeg")
    return "", 404

# ═══════════════════════════════════════════════
#  FEES
# ═══════════════════════════════════════════════
@app.route("/admin/fees")
def admin_fees():
    if not session.get("admin"): return redirect("/admin/login")
    sf = request.args.get("status","all"); cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT f.*,m.name,m.class_grade FROM fees f
           JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"""
    p = []
    if sf == "paid": q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " ORDER BY f.paid,f.due_date"
    cur.execute(q, p)
    fees = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1")
    tp = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0")
    tu = cur.fetchone()[0]
    conn.close()
    return render_template("admin/fees.html", fees=fees, classes=classes,
        status_filter=sf, class_filter=cf, total_paid=tp, total_unpaid=tu)

@app.route("/admin/fees/add", methods=["GET","POST"])
def admin_add_fee():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        roll_no = request.form.get("roll_no","").strip()
        if not roll_no:
            flash("Please select a student!", "error")
            cur.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY class_grade,name")
            students = [dict(r) for r in cur.fetchall()]; conn.close()
            return render_template("admin/add_fee.html", students=students)
        cur.execute("INSERT INTO fees(roll_no,month,amount,due_date,fee_type) VALUES(?,?,?,?,?)",
            (roll_no,request.form["month"],request.form["amount"],
             request.form["due_date"],request.form["fee_type"]))
        conn.commit(); flash("Fee added!", "success")
        conn.close()
        return redirect("/admin/fees")
    cur.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY class_grade,name")
    students = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/add_fee.html", students=students)

@app.route("/admin/fees/bulk", methods=["GET","POST"])
def admin_bulk_fee():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cg = request.form["class_grade"]
        cur.execute("SELECT roll_no FROM members WHERE class_grade=? AND role='Student'", (cg,))
        sts = cur.fetchall()
        for s in sts:
            cur.execute("INSERT INTO fees(roll_no,month,amount,due_date,fee_type) VALUES(?,?,?,?,?)",
                (s[0],request.form["month"],request.form["amount"],
                 request.form["due_date"],request.form["fee_type"]))
        conn.commit(); flash(f"Fee added for {len(sts)} students!", "success")
        conn.close(); return redirect("/admin/fees")
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/bulk_fee.html", classes=classes)

@app.route("/admin/fees/pay/<int:fid>")
def admin_pay_fee(fid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("UPDATE fees SET paid=1,paid_date=? WHERE id=?",
                (date.today().strftime("%Y-%m-%d"), fid))
    conn.commit(); conn.close()
    flash("Paid!", "success"); return redirect("/admin/fees")

@app.route("/admin/fees/delete/<int:fid>")
def admin_delete_fee(fid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM fees WHERE id=?", (fid,))
    conn.commit(); conn.close()
    flash("Deleted!", "success"); return redirect("/admin/fees")

@app.route("/admin/fee-report")
def admin_fee_report():
    if not session.get("admin"): return redirect("/admin/login")
    cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT m.roll_no,m.name,m.class_grade,
           IFNULL(SUM(CASE WHEN f.paid=1 THEN f.amount ELSE 0 END),0) as total_paid,
           IFNULL(SUM(CASE WHEN f.paid=0 THEN f.amount ELSE 0 END),0) as total_due,
           IFNULL(SUM(f.amount),0) as total_fee
           FROM members m LEFT JOIN fees f ON m.roll_no=f.roll_no
           WHERE m.role='Student'"""
    p = []
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    report = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/fee_report.html",
        report=report, classes=classes, class_filter=cf)

@app.route("/admin/voucher/<int:fid>")
def admin_voucher(fid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT f.*,m.name,m.class_grade,m.roll_no,m.role
                   FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE f.id=?""", (fid,))
    row = cur.fetchone()
    if not row:
        flash("Fee not found!", "error"); conn.close()
        return redirect("/admin/fees")
    fee = dict(row)
    cur.execute("SELECT father_name,phone FROM parents WHERE student_roll=?", (fee["roll_no"],))
    pr = cur.fetchone()
    parent = dict(pr) if pr else None
    settings = get_settings()
    conn.close()
    return render_template("admin/voucher.html", fee=fee, parent=parent,
        settings=settings,
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"),
        voucher_no=f"VCH-{fid:06d}")

@app.route("/admin/class-vouchers/<class_grade>")
def admin_class_vouchers(class_grade):
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT f.*,m.name,m.class_grade,m.roll_no,
           p.father_name,p.phone
           FROM fees f JOIN members m ON f.roll_no=m.roll_no
           LEFT JOIN parents p ON p.student_roll=m.roll_no
           WHERE m.class_grade=?"""
    params = [class_grade]
    if month: q += " AND f.month=?"; params.append(month)
    q += " ORDER BY m.name,f.month"
    cur.execute(q, params)
    fees = [dict(r) for r in cur.fetchall()]
    settings = get_settings()
    cur.execute("SELECT DISTINCT month FROM fees ORDER BY month DESC")
    months = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/class_vouchers.html",
        fees=fees, class_grade=class_grade, settings=settings,
        selected_month=month, months=months,
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"))

# ═══════════════════════════════════════════════
#  ATTENDANCE
# ═══════════════════════════════════════════════
@app.route("/admin/attendance")
def admin_attendance():
    if not session.get("admin"): return redirect("/admin/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT a.*,m.name,m.class_grade FROM attendance a
           JOIN members m ON a.roll_no=m.roll_no WHERE a.date=?"""
    p = [sd]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    records = [dict(r) for r in cur.fetchall()]
    aq = """SELECT roll_no,name,class_grade FROM members
            WHERE role='Student' AND roll_no NOT IN
            (SELECT roll_no FROM attendance WHERE date=?)"""
    ap = [sd]
    if cf: aq += " AND class_grade=?"; ap.append(cf)
    aq += " ORDER BY class_grade,name"
    cur.execute(aq, ap)
    absent = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/attendance.html",
        records=records, absent=absent, classes=classes,
        selected_date=sd, class_filter=cf)

@app.route("/admin/attendance/report")
def admin_attendance_report():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT m.roll_no,m.name,m.class_grade,COUNT(a.id) as total_present
           FROM members m LEFT JOIN attendance a
           ON m.roll_no=a.roll_no AND a.date LIKE ?
           WHERE m.role='Student'"""
    p = [month+"%"]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    report = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/attendance_report.html",
        report=report, classes=classes, selected_month=month, class_filter=cf)

@app.route("/admin/attendance/student-pdf/<roll_no>")
def student_attendance_pdf(roll_no):
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
    student = dict(cur.fetchone())
    cur.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date",
                (roll_no, month+"%"))
    records = [dict(r) for r in cur.fetchall()]
    settings = get_settings()
    conn.close()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=15*mm,
        leftMargin=15*mm, topMargin=15*mm, bottomMargin=15*mm)
    story = []
    school_name = settings.get("school_name","National School System") if settings else "National School System"
    story.append(Paragraph(school_name, ParagraphStyle('h', fontSize=16,
        fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=4)))
    story.append(Paragraph(f"Attendance Report — {month}", ParagraphStyle('t',
        fontSize=12, alignment=TA_CENTER, textColor=colors.HexColor("#64748B"), spaceAfter=12)))
    story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#6366F1")))
    story.append(Spacer(1, 8))
    info_data = [
        ["Student:", student["name"], "Roll No:", student["roll_no"]],
        ["Class:", student["class_grade"], "Present:", f"{len(records)} Days"],
    ]
    info_table = Table(info_data, colWidths=[30*mm,55*mm,30*mm,55*mm])
    info_table.setStyle(TableStyle([
        ('FONTNAME',(0,0),(-1,-1),'Helvetica'),
        ('FONTNAME',(0,0),(0,-1),'Helvetica-Bold'),
        ('FONTNAME',(2,0),(2,-1),'Helvetica-Bold'),
        ('FONTSIZE',(0,0),(-1,-1),10),
        ('BACKGROUND',(0,0),(-1,-1),colors.HexColor("#F8FAFC")),
        ('PADDING',(0,0),(-1,-1),8),
        ('GRID',(0,0),(-1,-1),0.5,colors.HexColor("#E2E8F0")),
    ]))
    story.append(info_table)
    story.append(Spacer(1, 12))
    headers = ["#","Date","Day","In","Out","Duration","Status"]
    data = [headers]
    for i,r in enumerate(records,1):
        d = r["date"]
        try:
            day_name = datetime.strptime(d, "%Y-%m-%d").strftime("%A")
        except:
            day_name = ""
        status = "Full Day" if r.get("out_time") and r["out_time"] != "--:--" else "Present"
        data.append([str(i),str(d),day_name,
            r.get("in_time","--") or "--",
            r.get("out_time","--") or "--",
            r.get("duration","--") or "--", status])
    t = Table(data, colWidths=[10*mm,28*mm,25*mm,25*mm,25*mm,25*mm,25*mm])
    t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),colors.HexColor("#1E293B")),
        ('TEXTCOLOR',(0,0),(-1,0),colors.white),
        ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
        ('FONTSIZE',(0,0),(-1,-1),9),
        ('ALIGN',(0,0),(-1,-1),'CENTER'),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor("#F8FAFC")]),
        ('GRID',(0,0),(-1,-1),0.5,colors.HexColor("#E2E8F0")),
        ('PADDING',(0,0),(-1,-1),6),
    ]))
    story.append(t)
    story.append(Spacer(1, 10))
    story.append(Paragraph(f"Generated: {datetime.now().strftime('%d-%m-%Y %I:%M %p')}",
        ParagraphStyle('f',fontSize=8,alignment=TA_CENTER,textColor=colors.HexColor("#94A3B8"))))
    doc.build(story); buf.seek(0)
    return send_file(buf, mimetype="application/pdf",
        download_name=f"attendance_{roll_no}_{month}.pdf", as_attachment=False)

@app.route("/admin/attendance/excel")
def attendance_excel():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cf = request.args.get("class","")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT m.roll_no,m.name,m.class_grade,COUNT(a.id) as total_present
           FROM members m LEFT JOIN attendance a ON m.roll_no=a.roll_no AND a.date LIKE ?
           WHERE m.role='Student'"""
    p = [month+"%"]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    report = [dict(r) for r in cur.fetchall()]
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Attendance {month}"
    hf = Font(bold=True,color="FFFFFF",size=11)
    hfill = PatternFill("solid",fgColor="1E293B")
    border = Border(left=Side(style='thin',color="E2E8F0"),right=Side(style='thin',color="E2E8F0"),
                   top=Side(style='thin',color="E2E8F0"),bottom=Side(style='thin',color="E2E8F0"))
    ws.merge_cells("A1:E1")
    ws["A1"] = f"Attendance Report — {month}"
    ws["A1"].font = Font(bold=True,size=14,color="1E293B")
    ws["A1"].alignment = Alignment(horizontal="center")
    for col,h in enumerate(["#","Roll No","Name","Class","Days Present"],1):
        cell = ws.cell(row=2,column=col,value=h)
        cell.font = hf; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    for i,r in enumerate(report,1):
        fill = PatternFill("solid",fgColor="F8FAFC" if i%2==0 else "FFFFFF")
        for col,val in enumerate([i,r["roll_no"],r["name"],r["class_grade"],r["total_present"]],1):
            cell = ws.cell(row=i+2,column=col,value=val)
            cell.fill = fill; cell.border = border
            cell.alignment = Alignment(horizontal="center" if col!=3 else "left")
    for col,w in [(1,5),(2,15),(3,30),(4,15),(5,15)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"attendance_{month}.xlsx", as_attachment=True)

@app.route("/admin/fees/excel")
def fees_excel():
    if not session.get("admin"): return redirect("/admin/login")
    cf = request.args.get("class",""); sf = request.args.get("status","all")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT f.*,m.name,m.class_grade FROM fees f
           JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"""
    p = []
    if sf == "paid": q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    fees = [dict(r) for r in cur.fetchall()]
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Fee Report"
    hf = Font(bold=True,color="FFFFFF",size=10)
    hfill = PatternFill("solid",fgColor="1E293B")
    pf = PatternFill("solid",fgColor="D1FAE5")
    uf = PatternFill("solid",fgColor="FEE2E2")
    border = Border(left=Side(style='thin',color="E2E8F0"),right=Side(style='thin',color="E2E8F0"),
                   top=Side(style='thin',color="E2E8F0"),bottom=Side(style='thin',color="E2E8F0"))
    ws.merge_cells("A1:J1")
    ws["A1"] = "Fee Collection Report"
    ws["A1"].font = Font(bold=True,size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col,h in enumerate(["#","Roll","Name","Class","Month","Type","Amount","Due","Status","Paid Date"],1):
        cell = ws.cell(row=2,column=col,value=h)
        cell.font = hf; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    for i,f in enumerate(fees,1):
        fill = pf if f["paid"] else uf
        for col,val in enumerate([i,f["roll_no"],f["name"],f["class_grade"],
            f["month"],f.get("fee_type","Tuition"),f["amount"],str(f["due_date"]),
            "PAID" if f["paid"] else "UNPAID",
            str(f["paid_date"]) if f["paid_date"] else ""],1):
            cell = ws.cell(row=i+2,column=col,value=val)
            if col in [6,7,9]: cell.fill = fill
            cell.border = border
    for col,w in [(1,5),(2,14),(3,28),(4,14),(5,16),(6,14),(7,12),(8,14),(9,10),(10,14)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name="fees_report.xlsx", as_attachment=True)

@app.route("/admin/fees/pdf")
def fees_pdf():
    if not session.get("admin"): return redirect("/admin/login")
    cf = request.args.get("class",""); sf = request.args.get("status","all")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT f.*,m.name,m.class_grade FROM fees f
           JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"""
    p = []
    if sf == "paid": q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " ORDER BY m.class_grade,m.name"
    cur.execute(q, p)
    fees = [dict(r) for r in cur.fetchall()]
    settings = get_settings(); conn.close()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=12*mm,
        leftMargin=12*mm, topMargin=12*mm, bottomMargin=12*mm)
    story = []
    school_name = settings.get("school_name","National School") if settings else "National School"
    story.append(Paragraph(school_name, ParagraphStyle('h',fontSize=16,
        fontName='Helvetica-Bold',alignment=TA_CENTER,spaceAfter=4)))
    story.append(Paragraph("Fee Collection Report", ParagraphStyle('t',fontSize=12,
        alignment=TA_CENTER,textColor=colors.HexColor("#64748B"),spaceAfter=10)))
    story.append(HRFlowable(width="100%",thickness=2,color=colors.HexColor("#6366F1")))
    story.append(Spacer(1,10))
    data = [["#","Roll","Name","Class","Month","Type","Amount","Due","Status","Paid"]]
    for i,f in enumerate(fees,1):
        data.append([str(i),f["roll_no"],f["name"][:25],f["class_grade"],
            f["month"],f.get("fee_type","Tuition"),f"Rs {f['amount']:,}",
            str(f["due_date"]),"✔ PAID" if f["paid"] else "✘ UNPAID",
            str(f["paid_date"]) if f["paid_date"] else "--"])
    t = Table(data, colWidths=[10*mm,22*mm,45*mm,22*mm,25*mm,22*mm,22*mm,22*mm,20*mm,22*mm],
        repeatRows=1)
    t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),colors.HexColor("#1E293B")),
        ('TEXTCOLOR',(0,0),(-1,0),colors.white),
        ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),
        ('FONTSIZE',(0,0),(-1,-1),8),
        ('ALIGN',(0,0),(-1,-1),'CENTER'),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor("#F8FAFC")]),
        ('GRID',(0,0),(-1,-1),0.4,colors.HexColor("#E2E8F0")),
        ('PADDING',(0,0),(-1,-1),5),
    ]))
    story.append(t)
    doc.build(story); buf.seek(0)
    return send_file(buf, mimetype="application/pdf",
        download_name="fees_report.pdf", as_attachment=False)

# ═══════════════════════════════════════════════
#  EXAMS & RESULTS
# ═══════════════════════════════════════════════
@app.route("/admin/exams")
def admin_exams():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM exams ORDER BY exam_date DESC")
    exams = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/exams.html", exams=exams)

@app.route("/admin/exams/add", methods=["GET","POST"])
def admin_add_exam():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cur.execute("""INSERT INTO exams(exam_name,class_grade,subject,total_marks,exam_date)
            VALUES(?,?,?,?,?)""",
            (request.form["exam_name"],request.form["class_grade"],
             request.form["subject"],request.form["total_marks"],request.form["exam_date"]))
        conn.commit(); flash("Exam created!", "success")
        conn.close(); return redirect("/admin/exams")
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/add_exam.html", classes=classes)

@app.route("/admin/exams/delete/<int:eid>")
def admin_delete_exam(eid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM results WHERE exam_id=?", (eid,))
    cur.execute("DELETE FROM exams WHERE id=?", (eid,))
    conn.commit(); conn.close()
    flash("Deleted!", "success"); return redirect("/admin/exams")

@app.route("/admin/results/<int:exam_id>", methods=["GET","POST"])
def admin_results(exam_id):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM exams WHERE id=?", (exam_id,))
    row = cur.fetchone()
    if not row:
        flash("Exam not found!", "error"); conn.close()
        return redirect("/admin/exams")
    exam = dict(row)
    if request.method == "POST":
        cur.execute("DELETE FROM results WHERE exam_id=?", (exam_id,))
        roll_nos = request.form.getlist("roll_no")
        marks_list = request.form.getlist("marks")
        remarks_list = request.form.getlist("remarks")
        for rn, mk, rm in zip(roll_nos, marks_list, remarks_list):
            mk = int(mk) if mk else 0
            gr, desc = calc_grade(mk, exam["total_marks"])
            cur.execute("INSERT INTO results(roll_no,exam_id,marks,grade,remarks) VALUES(?,?,?,?,?)",
                        (rn, exam_id, mk, gr, rm if rm else ""))
        conn.commit(); flash("Results saved!", "success")
        conn.close()
        return redirect(f"/admin/results/{exam_id}")
    cur.execute("""SELECT m.roll_no,m.name,r.marks,r.grade,r.remarks
                   FROM members m LEFT JOIN results r
                   ON m.roll_no=r.roll_no AND r.exam_id=?
                   WHERE m.class_grade=? AND m.role='Student'
                   ORDER BY m.name""", (exam_id, exam["class_grade"]))
    students = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/results.html", exam=exam, students=students)

@app.route("/admin/result-report")
def admin_result_report():
    if not session.get("admin"): return redirect("/admin/login")
    cf = request.args.get("class",""); ef = request.args.get("exam","")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT DISTINCT class_grade FROM members ORDER BY class_grade")
    classes = [r[0] for r in cur.fetchall()]
    cur.execute("SELECT * FROM exams ORDER BY exam_date DESC")
    exams = [dict(r) for r in cur.fetchall()]
    report = []
    if ef:
        q = """SELECT r.*,m.name,m.class_grade,e.exam_name,e.subject,e.total_marks
               FROM results r JOIN members m ON r.roll_no=m.roll_no
               JOIN exams e ON r.exam_id=e.id WHERE r.exam_id=?"""
        p = [ef]
        if cf: q += " AND m.class_grade=?"; p.append(cf)
        q += " ORDER BY r.marks DESC"
        cur.execute(q, p)
        report = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/result_report.html",
        report=report, classes=classes, exams=exams, class_filter=cf, exam_filter=ef)

@app.route("/admin/result-card/<roll_no>/<int:exam_id>")
def result_card(roll_no, exam_id):
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
    student = dict(cur.fetchone())
    cur.execute("SELECT * FROM exams WHERE id=?", (exam_id,))
    exam = dict(cur.fetchone())
    cur.execute("SELECT * FROM results WHERE roll_no=? AND exam_id=?", (roll_no, exam_id))
    result = dict(cur.fetchone())
    settings = get_settings(); conn.close()
    pct = int((result["marks"]/exam["total_marks"])*100) if result and exam else 0
    return render_template("result_card.html", student=student, exam=exam,
        result=result, settings=settings, pct=pct,
        print_date=datetime.now().strftime("%d-%m-%Y"))

# ═══════════════════════════════════════════════
#  TEACHERS
# ═══════════════════════════════════════════════
@app.route("/admin/teachers")
def admin_teachers():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    search = request.args.get("search","")
    q = "SELECT * FROM teachers WHERE 1=1"
    p = []
    if search:
        q += " AND (name LIKE ? OR employee_id LIKE ? OR subject LIKE ?)"
        p += [f"%{search}%",f"%{search}%",f"%{search}%"]
    q += " ORDER BY name"
    cur.execute(q, p)
    teachers = [dict(r) for r in cur.fetchall()]
    today = date.today().strftime("%Y-%m-%d")
    cur.execute("SELECT COUNT(*) FROM teacher_attendance WHERE date=?", (today,))
    today_present = cur.fetchone()[0]
    total = len(teachers)
    conn.close()
    return render_template("admin/teachers.html",
        teachers=teachers, today_present=today_present,
        total=total, search=search)

@app.route("/admin/teachers/add", methods=["GET","POST"])
def admin_add_teacher():
    if not session.get("admin"): return redirect("/admin/login")
    if request.method == "POST":
        photo_file = request.files.get("photo")
        photo_bytes = None; face_enc_bytes = None
        if photo_file and photo_file.filename != "":
            photo_bytes = photo_file.read()
            try:
                img = Image.open(io.BytesIO(photo_bytes)).convert("RGB")
                img_array = np.array(img)
                face_locs = face_recognition.face_locations(img_array)
                if face_locs:
                    encs = face_recognition.face_encodings(img_array, face_locs)
                    if encs: face_enc_bytes = pickle.dumps(encs[0])
            except: pass
        conn = get_db(); cur = conn.cursor()
        cur.execute("SELECT employee_id FROM teachers WHERE employee_id=?",
                    (request.form["employee_id"],))
        if cur.fetchone():
            flash("Employee ID already exists!", "error")
            conn.close()
            return render_template("admin/add_teacher.html")
        cur.execute("""INSERT INTO teachers
            (employee_id,name,subject,class_grade,phone,email,
             password,salary,join_date,photo,face_encoding)
            VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
            (request.form["employee_id"],request.form["name"],
             request.form.get("subject",""),request.form.get("class_grade",""),
             request.form.get("phone",""),request.form.get("email",""),
             hash_password(request.form["password"]),
             request.form.get("salary",0) or 0,
             request.form.get("join_date") or None,
             photo_bytes, face_enc_bytes))
        conn.commit(); conn.close()
        flash(f"✔ {request.form['name']} added!", "success")
        return redirect("/admin/teachers")
    return render_template("admin/add_teacher.html")

@app.route("/admin/teachers/edit/<int:tid>", methods=["GET","POST"])
def admin_edit_teacher(tid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        photo_file = request.files.get("photo")
        if photo_file and photo_file.filename != "":
            try:
                photo_bytes = photo_file.read()
                img = Image.open(io.BytesIO(photo_bytes)).convert("RGB")
                img_array = np.array(img)
                face_locs = face_recognition.face_locations(img_array)
                face_enc_bytes = None
                if face_locs:
                    encs = face_recognition.face_encodings(img_array, face_locs)
                    if encs: face_enc_bytes = pickle.dumps(encs[0])
                cur.execute("""UPDATE teachers SET name=?,subject=?,class_grade=?,
                    phone=?,email=?,salary=?,status=?,photo=?,face_encoding=?
                    WHERE id=?""",
                    (request.form["name"],request.form.get("subject",""),
                     request.form.get("class_grade",""),request.form.get("phone",""),
                     request.form.get("email",""),request.form.get("salary",0) or 0,
                     request.form.get("status","Active"),photo_bytes,face_enc_bytes,tid))
            except Exception as e:
                flash(f"Photo error: {e}","error")
                cur.execute("SELECT * FROM teachers WHERE id=?",(tid,))
                teacher = dict(cur.fetchone()); conn.close()
                return render_template("admin/edit_teacher.html", teacher=teacher)
        else:
            cur.execute("""UPDATE teachers SET name=?,subject=?,class_grade=?,
                phone=?,email=?,salary=?,status=? WHERE id=?""",
                (request.form["name"],request.form.get("subject",""),
                 request.form.get("class_grade",""),request.form.get("phone",""),
                 request.form.get("email",""),request.form.get("salary",0) or 0,
                 request.form.get("status","Active"),tid))
        if request.form.get("new_password"):
            cur.execute("UPDATE teachers SET password=? WHERE id=?",
                        (hash_password(request.form["new_password"]),tid))
        conn.commit(); flash("Updated!","success")
        conn.close()
        return redirect("/admin/teachers")
    cur.execute("SELECT * FROM teachers WHERE id=?",(tid,))
    teacher = dict(cur.fetchone()); conn.close()
    return render_template("admin/edit_teacher.html", teacher=teacher)

@app.route("/admin/teachers/delete/<int:tid>")
def admin_delete_teacher(tid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT employee_id FROM teachers WHERE id=?",(tid,))
    row = cur.fetchone()
    if row:
        eid = row[0]
        cur.execute("DELETE FROM salary_records WHERE employee_id=?",(eid,))
        cur.execute("DELETE FROM teacher_attendance WHERE employee_id=?",(eid,))
    cur.execute("DELETE FROM teachers WHERE id=?",(tid,))
    conn.commit(); conn.close()
    flash("Deleted!","success"); return redirect("/admin/teachers")

@app.route("/teacher/photo/<employee_id>")
def teacher_photo(employee_id):
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT photo FROM teachers WHERE employee_id=?",(employee_id,))
    row = cur.fetchone(); conn.close()
    if row and row[0]: return Response(bytes(row[0]), mimetype="image/jpeg")
    return "", 404

@app.route("/admin/teacher-attendance")
def admin_teacher_attendance():
    if not session.get("admin"): return redirect("/admin/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT ta.*,t.name,t.subject FROM teacher_attendance ta
                   JOIN teachers t ON ta.employee_id=t.employee_id
                   WHERE ta.date=? ORDER BY t.name""", (sd,))
    records = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT employee_id,name,subject FROM teachers
                   WHERE status='Active' AND employee_id NOT IN
                   (SELECT employee_id FROM teacher_attendance WHERE date=?)
                   ORDER BY name""", (sd,))
    absent = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/teacher_attendance.html",
        records=records, absent=absent, selected_date=sd)

@app.route("/admin/teacher-attendance/report")
def admin_teacher_attendance_report():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT t.employee_id,t.name,t.subject,t.class_grade,
                   COUNT(ta.id) as total_present
                   FROM teachers t LEFT JOIN teacher_attendance ta
                   ON t.employee_id=ta.employee_id AND ta.date LIKE ?
                   WHERE t.status='Active'
                   GROUP BY t.employee_id,t.name,t.subject,t.class_grade
                   ORDER BY t.name""", (month+"%",))
    report = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/teacher_attendance_report.html",
        report=report, selected_month=month)

@app.route("/admin/teacher-attendance/excel")
def teacher_attendance_excel():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT t.employee_id,t.name,t.subject,COUNT(ta.id) as total_present
                   FROM teachers t LEFT JOIN teacher_attendance ta
                   ON t.employee_id=ta.employee_id AND ta.date LIKE ?
                   GROUP BY t.employee_id,t.name,t.subject ORDER BY t.name""", (month+"%",))
    report = [dict(r) for r in cur.fetchall()]
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Teacher Att {month}"
    hf = Font(bold=True,color="FFFFFF"); hfill = PatternFill("solid",fgColor="1E293B")
    border = Border(left=Side(style='thin',color="E2E8F0"),right=Side(style='thin',color="E2E8F0"),
                   top=Side(style='thin',color="E2E8F0"),bottom=Side(style='thin',color="E2E8F0"))
    ws.merge_cells("A1:D1")
    ws["A1"] = f"Teacher Attendance — {month}"
    ws["A1"].font = Font(bold=True,size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col,h in enumerate(["Employee ID","Name","Subject","Days Present"],1):
        cell = ws.cell(row=2,column=col,value=h)
        cell.font = hf; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    for i,r in enumerate(report,1):
        for col,val in enumerate([r["employee_id"],r["name"],r["subject"],r["total_present"]],1):
            cell = ws.cell(row=i+2,column=col,value=val); cell.border = border
            cell.fill = PatternFill("solid",fgColor="F8FAFC" if i%2==0 else "FFFFFF")
    for col,w in [(1,16),(2,28),(3,20),(4,16)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"teacher_attendance_{month}.xlsx", as_attachment=True)

@app.route("/admin/salary")
def admin_salary():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT t.*,
        (SELECT sr.net_salary FROM salary_records sr WHERE sr.employee_id=t.employee_id AND sr.month=? LIMIT 1) as net_salary,
        (SELECT sr.paid FROM salary_records sr WHERE sr.employee_id=t.employee_id AND sr.month=? LIMIT 1) as is_paid,
        (SELECT sr.id FROM salary_records sr WHERE sr.employee_id=t.employee_id AND sr.month=? LIMIT 1) as salary_id
        FROM teachers t ORDER BY t.name""", (month,month,month))
    teachers = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=1",(month,))
    paid_total = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=0",(month,))
    due_total = cur.fetchone()[0]
    conn.close()
    return render_template("admin/salary.html",
        teachers=teachers, selected_month=month,
        paid_total=paid_total, due_total=due_total)

@app.route("/admin/salary/add/<employee_id>", methods=["GET","POST"])
def admin_add_salary(employee_id):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE employee_id=?",(employee_id,))
    row = cur.fetchone()
    if not row:
        flash("Teacher not found!","error"); conn.close()
        return redirect("/admin/salary")
    teacher = dict(row)
    if request.method == "POST":
        basic     = int(request.form.get("basic",0) or 0)
        allowance = int(request.form.get("allowance",0) or 0)
        deduction = int(request.form.get("deduction",0) or 0)
        net       = basic + allowance - deduction
        month     = request.form["month"]
        remarks   = request.form.get("remarks","")
        cur.execute("SELECT id FROM salary_records WHERE employee_id=? AND month=?",
                    (employee_id, month))
        existing = cur.fetchone()
        if existing:
            cur.execute("""UPDATE salary_records SET basic=?,allowance=?,
                deduction=?,net_salary=?,remarks=? WHERE id=?""",
                (basic,allowance,deduction,net,remarks,existing[0]))
        else:
            cur.execute("""INSERT INTO salary_records
                (employee_id,month,basic,allowance,deduction,net_salary,remarks)
                VALUES(?,?,?,?,?,?,?)""",
                (employee_id,month,basic,allowance,deduction,net,remarks))
        conn.commit(); flash("Salary saved!","success")
        conn.close()
        return redirect("/admin/salary")
    today_month = date.today().strftime("%Y-%m")
    conn.close()
    return render_template("admin/add_salary.html",
        teacher=teacher, today_month=today_month)

@app.route("/admin/salary/pay/<int:sid>")
def admin_pay_salary(sid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("UPDATE salary_records SET paid=1,paid_date=? WHERE id=?",
                (date.today().strftime("%Y-%m-%d"), sid))
    conn.commit(); conn.close()
    flash("Paid!","success"); return redirect("/admin/salary")

@app.route("/admin/salary/excel")
def salary_excel():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT t.name,t.employee_id,t.subject,
                   IFNULL(sr.basic,0) as basic,IFNULL(sr.allowance,0) as allowance,
                   IFNULL(sr.deduction,0) as deduction,IFNULL(sr.net_salary,0) as net_salary,
                   IFNULL(sr.paid,0) as paid,sr.paid_date,sr.remarks
                   FROM teachers t LEFT JOIN salary_records sr
                   ON t.employee_id=sr.employee_id AND sr.month=? ORDER BY t.name""", (month,))
    data = [dict(r) for r in cur.fetchall()]
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Salary {month}"
    hf = Font(bold=True,color="FFFFFF"); hfill = PatternFill("solid",fgColor="1E293B")
    border = Border(left=Side(style='thin',color="E2E8F0"),right=Side(style='thin',color="E2E8F0"),
                   top=Side(style='thin',color="E2E8F0"),bottom=Side(style='thin',color="E2E8F0"))
    ws.merge_cells("A1:J1")
    ws["A1"] = f"Salary Report — {month}"
    ws["A1"].font = Font(bold=True,size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col,h in enumerate(["Emp ID","Name","Subject","Basic","Allowance","Deduction",
                            "Net Salary","Status","Paid Date","Remarks"],1):
        cell = ws.cell(row=2,column=col,value=h)
        cell.font = hf; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    for i,r in enumerate(data,1):
        pf = PatternFill("solid",fgColor="D1FAE5" if r.get("paid") else "FEE2E2")
        for col,val in enumerate([r["employee_id"],r["name"],r["subject"],r["basic"],
            r["allowance"],r["deduction"],r["net_salary"],
            "PAID" if r.get("paid") else "UNPAID",
            str(r["paid_date"]) if r.get("paid_date") else "",r.get("remarks","")],1):
            cell = ws.cell(row=i+2,column=col,value=val)
            if col in [4,5,6,7]: cell.fill = pf
            cell.border = border
    for col,w in [(1,14),(2,25),(3,18),(4,12),(5,14),(6,14),(7,14),(8,10),(9,14),(10,20)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"salary_{month}.xlsx", as_attachment=True)

@app.route("/admin/expenses", methods=["GET","POST"])
def admin_expenses():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cur.execute("""INSERT INTO expenses(title,category,amount,expense_date,paid_to,remarks)
            VALUES(?,?,?,?,?,?)""",
            (request.form["title"],request.form["category"],request.form["amount"],
             request.form["expense_date"],request.form.get("paid_to",""),
             request.form.get("remarks","")))
        conn.commit(); flash("Expense added!","success")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cat = request.args.get("category","")
    q = "SELECT * FROM expenses WHERE strftime('%Y-%m',expense_date)=?"
    p = [month]
    if cat: q += " AND category=?"; p.append(cat)
    q += " ORDER BY expense_date DESC"
    cur.execute(q, p)
    expenses = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=?",(month,))
    total = cur.fetchone()[0]
    cur.execute("SELECT DISTINCT category FROM expenses ORDER BY category")
    categories = [r[0] for r in cur.fetchall()]
    conn.close()
    return render_template("admin/expenses.html",
        expenses=expenses, total=total, categories=categories,
        selected_month=month, cat_filter=cat)

@app.route("/admin/expenses/delete/<int:eid>")
def admin_delete_expense(eid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM expenses WHERE id=?",(eid,))
    conn.commit(); conn.close()
    flash("Deleted!","success"); return redirect("/admin/expenses")

@app.route("/admin/expenses/excel")
def expenses_excel():
    if not session.get("admin"): return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM expenses WHERE strftime('%Y-%m',expense_date)=? ORDER BY expense_date",(month,))
    expenses = [dict(r) for r in cur.fetchall()]
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Expenses {month}"
    hf = Font(bold=True,color="FFFFFF"); hfill = PatternFill("solid",fgColor="DC2626")
    border = Border(left=Side(style='thin',color="E2E8F0"),right=Side(style='thin',color="E2E8F0"),
                   top=Side(style='thin',color="E2E8F0"),bottom=Side(style='thin',color="E2E8F0"))
    ws.merge_cells("A1:G1")
    ws["A1"] = f"Expenses Report — {month}"
    ws["A1"].font = Font(bold=True,size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col,h in enumerate(["#","Title","Category","Amount","Date","Paid To","Remarks"],1):
        cell = ws.cell(row=2,column=col,value=h)
        cell.font = hf; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center"); cell.border = border
    for i,e in enumerate(expenses,1):
        for col,val in enumerate([i,e["title"],e["category"],e["amount"],
            str(e["expense_date"]),e.get("paid_to",""),e.get("remarks","")],1):
            cell = ws.cell(row=i+2,column=col,value=val); cell.border = border
            cell.fill = PatternFill("solid",fgColor="F8FAFC" if i%2==0 else "FFFFFF")
    for col,w in [(1,5),(2,35),(3,18),(4,12),(5,14),(6,20),(7,25)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"expenses_{month}.xlsx", as_attachment=True)

# ═══════════════════════════════════════════════
#  NOTICES
# ═══════════════════════════════════════════════
@app.route("/admin/notices", methods=["GET","POST"])
def admin_notices():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cur.execute("INSERT INTO notices(title,message,target) VALUES(?,?,?)",
            (request.form["title"],request.form["message"],request.form["target"]))
        conn.commit(); flash("Notice posted!", "success")
    cur.execute("SELECT * FROM notices ORDER BY created_at DESC")
    notices = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/notices.html", notices=notices)

@app.route("/admin/notices/delete/<int:nid>")
def admin_delete_notice(nid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("DELETE FROM notices WHERE id=?",(nid,))
    conn.commit(); conn.close()
    flash("Deleted!","success"); return redirect("/admin/notices")

# ═══════════════════════════════════════════════
#  COMPLAINTS
# ═══════════════════════════════════════════════
@app.route("/admin/complaints")
def admin_complaints():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT c.*,p.father_name,p.phone,m.name as student_name
                   FROM complaints c JOIN parents p ON c.parent_id=p.id
                   JOIN members m ON p.student_roll=m.roll_no
                   ORDER BY c.created_at DESC""")
    complaints = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/complaints.html", complaints=complaints)

@app.route("/admin/complaints/reply/<int:cid>", methods=["POST"])
def admin_reply_complaint(cid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("UPDATE complaints SET reply=?,status='Replied' WHERE id=?",
                (request.form["reply"], cid))
    conn.commit(); conn.close()
    flash("Reply sent!","success"); return redirect("/admin/complaints")

# ═══════════════════════════════════════════════
#  PARENTS
# ═══════════════════════════════════════════════
@app.route("/admin/parents", methods=["GET","POST"])
def admin_parents():
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cur.execute("INSERT INTO parents(father_name,phone,password,student_roll) VALUES(?,?,?,?)",
            (request.form["father_name"],request.form["phone"],
             hash_password(request.form["password"]),request.form["student_roll"]))
        conn.commit(); flash("Account created!","success")
    cur.execute("""SELECT p.*,m.name as student_name,m.class_grade
                   FROM parents p JOIN members m ON p.student_roll=m.roll_no
                   ORDER BY m.class_grade,m.name""")
    parents = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY name")
    students = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("admin/parents.html", parents=parents, students=students)

@app.route("/admin/parent/delete/<int:pid>")
def admin_delete_parent(pid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    try: cur.execute("DELETE FROM complaints WHERE parent_id=?",(pid,))
    except: pass
    cur.execute("DELETE FROM parents WHERE id=?",(pid,))
    conn.commit(); conn.close()
    flash("Deleted!","success"); return redirect("/admin/parents")

# ═══════════════════════════════════════════════
#  PRINCIPAL PORTAL
# ═══════════════════════════════════════════════
@app.route("/principal/login", methods=["GET","POST"])
def principal_login():
    if request.method == "POST":
        conn = get_db(); cur = conn.cursor()
        cur.execute("SELECT * FROM principal WHERE username=? AND password=?",
            (request.form["username"], hash_password(request.form["password"])))
        row = cur.fetchone(); conn.close()
        if row:
            p = dict(row)
            session["principal_id"]   = p["id"]
            session["principal_name"] = p["name"]
            return redirect("/principal/dashboard")
        flash("Wrong credentials!", "error")
    return render_template("principal/login.html")

@app.route("/principal/logout")
def principal_logout():
    session.pop("principal_id", None)
    session.pop("principal_name", None)
    return redirect("/")

@app.route("/principal/dashboard")
def principal_dashboard():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    conn = get_db(); cur = conn.cursor()
    today = date.today().strftime("%Y-%m-%d")
    cur.execute("SELECT COUNT(*) FROM members WHERE role='Student'")
    total_students = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM teachers WHERE status='Active'")
    total_teachers = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM attendance WHERE date=?", (today,))
    today_students = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM teacher_attendance WHERE date=?", (today,))
    today_teachers = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'")
    pending_leaves = cur.fetchone()[0]
    cur.execute("""SELECT lr.*, t.name, t.subject 
                   FROM leave_requests lr 
                   JOIN teachers t ON lr.employee_id=t.employee_id 
                   WHERE lr.status='Pending' 
                   ORDER BY lr.created_at DESC""")
    leave_requests = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT a.*,m.name,m.class_grade FROM attendance a
                   JOIN members m ON a.roll_no=m.roll_no
                   WHERE a.date=? ORDER BY a.in_time DESC LIMIT 10""", (today,))
    recent_attendance = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT ta.*,t.name,t.subject FROM teacher_attendance ta
                   JOIN teachers t ON ta.employee_id=t.employee_id
                   WHERE ta.date=? ORDER BY ta.in_time DESC""", (today,))
    teacher_attendance = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("principal/dashboard.html",
        total_students=total_students, total_teachers=total_teachers,
        today_students=today_students, today_teachers=today_teachers,
        pending_leaves=pending_leaves, leave_requests=leave_requests,
        recent_attendance=recent_attendance,
        teacher_attendance=teacher_attendance,
        principal_name=session["principal_name"], today=today)

@app.route("/principal/leaves")
def principal_leaves():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    status_f = request.args.get("status","all")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT lr.*, t.name, t.subject, t.class_grade
           FROM leave_requests lr
           JOIN teachers t ON lr.employee_id=t.employee_id WHERE 1=1"""
    p = []
    if status_f == "pending":   q += " AND lr.status='Pending'"
    elif status_f == "approved": q += " AND lr.status='Approved'"
    elif status_f == "rejected": q += " AND lr.status='Rejected'"
    q += " ORDER BY lr.created_at DESC"
    cur.execute(q, p)
    leaves = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'")
    pending_count = cur.fetchone()[0]
    conn.close()
    return render_template("principal/leaves.html",
        leaves=leaves, pending_count=pending_count, status_filter=status_f)

@app.route("/principal/leaves/approve/<int:lid>")
def principal_approve_leave(lid):
    if not session.get("principal_id"):
        return redirect("/principal/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""UPDATE leave_requests SET status='Approved',
                   approved_by=?, approved_at=datetime('now') WHERE id=?""",
                (session["principal_name"], lid))
    conn.commit(); conn.close()
    flash("Leave approved!", "success")
    return redirect("/principal/leaves")

@app.route("/principal/leaves/reject/<int:lid>")
def principal_reject_leave(lid):
    if not session.get("principal_id"):
        return redirect("/principal/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""UPDATE leave_requests SET status='Rejected',
                   approved_by=?, approved_at=datetime('now') WHERE id=?""",
                (session["principal_name"], lid))
    conn.commit(); conn.close()
    flash("Leave rejected!", "success")
    return redirect("/principal/leaves")

@app.route("/principal/attendance")
def principal_attendance():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT a.*,m.name,m.class_grade FROM attendance a
                   JOIN members m ON a.roll_no=m.roll_no WHERE a.date=?
                   ORDER BY m.class_grade,m.name""", (sd,))
    student_att = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT ta.*,t.name,t.subject FROM teacher_attendance ta
                   JOIN teachers t ON ta.employee_id=t.employee_id
                   WHERE ta.date=? ORDER BY t.name""", (sd,))
    teacher_att = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT roll_no,name,class_grade FROM members
                   WHERE role='Student' AND roll_no NOT IN
                   (SELECT roll_no FROM attendance WHERE date=?)
                   ORDER BY class_grade,name""", (sd,))
    absent_students = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT employee_id,name,subject FROM teachers
                   WHERE status='Active' AND employee_id NOT IN
                   (SELECT employee_id FROM teacher_attendance WHERE date=?)
                   ORDER BY name""", (sd,))
    absent_teachers = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("principal/attendance.html",
        student_att=student_att, teacher_att=teacher_att,
        absent_students=absent_students, absent_teachers=absent_teachers,
        selected_date=sd, principal_name=session["principal_name"])

@app.route("/principal/reports")
def principal_reports():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    conn = get_db(); cur = conn.cursor()
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1 AND strftime('%Y-%m',paid_date)=?", (month,))
    fee_collected = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0")
    fee_pending = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=1", (month,))
    salary_paid = cur.fetchone()[0]
    cur.execute("SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=?", (month,))
    expenses = cur.fetchone()[0]
    cur.execute("""SELECT m.class_grade, COUNT(m.roll_no) as total_students,
                   COUNT(a.roll_no) as present_today
                   FROM members m LEFT JOIN attendance a
                   ON m.roll_no=a.roll_no AND a.date=?
                   WHERE m.role='Student'
                   GROUP BY m.class_grade ORDER BY m.class_grade""",
                (date.today().strftime("%Y-%m-%d"),))
    class_report = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("principal/reports.html",
        fee_collected=fee_collected, fee_pending=fee_pending,
        salary_paid=salary_paid, expenses=expenses,
        class_report=class_report, selected_month=month,
        principal_name=session["principal_name"])

# ═══════════════════════════════════════════════
#  TEACHER PORTAL
# ═══════════════════════════════════════════════
@app.route("/teacher/login", methods=["GET","POST"])
def teacher_login():
    if request.method == "POST":
        conn = get_db(); cur = conn.cursor()
        cur.execute("SELECT * FROM teachers WHERE employee_id=? AND password=?",
                    (request.form["employee_id"], hash_password(request.form["password"])))
        row = cur.fetchone(); conn.close()
        if row:
            teacher = dict(row)
            session["teacher_id"]   = teacher["id"]
            session["teacher_name"] = teacher["name"]
            session["employee_id"]  = teacher["employee_id"]
            session["class_grade"]  = teacher["class_grade"]
            return redirect("/teacher/dashboard")
        flash("Wrong Employee ID or password!", "error")
    return render_template("teacher/login.html")

@app.route("/teacher/logout")
def teacher_logout():
    for k in ["teacher_id","teacher_name","employee_id","class_grade"]:
        session.pop(k, None)
    return redirect("/")

@app.route("/teacher/dashboard")
def teacher_dashboard():
    if not session.get("teacher_id"): return redirect("/teacher/login")
    emp_id = session["employee_id"]
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE employee_id=?", (emp_id,))
    teacher = dict(cur.fetchone())
    today = date.today().strftime("%Y-%m-%d")
    cur.execute("SELECT * FROM teacher_attendance WHERE employee_id=? AND date=?",
                (emp_id, today))
    row = cur.fetchone()
    today_att = dict(row) if row else None
    month_prefix = date.today().strftime("%Y-%m")
    cur.execute("SELECT COUNT(*) FROM teacher_attendance WHERE employee_id=? AND date LIKE ?",
                (emp_id, month_prefix+"%"))
    month_present = cur.fetchone()[0]
    cur.execute("SELECT * FROM salary_records WHERE employee_id=? ORDER BY month DESC LIMIT 6",
                (emp_id,))
    salary_records = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT * FROM notices WHERE target='All' OR target='Teachers' 
                   ORDER BY created_at DESC LIMIT 5""")
    notices = [dict(r) for r in cur.fetchall()]
    try:
        cur.execute("SELECT * FROM exams WHERE class_grade=? ORDER BY exam_date DESC",
                    (teacher["class_grade"],))
        recent_exams = [dict(r) for r in cur.fetchall()]
        exams_count = len(recent_exams)
    except:
        recent_exams = []; exams_count = 0
    cur.execute("""SELECT COUNT(*) FROM leave_requests 
                   WHERE employee_id=? AND status='Approved'""", (emp_id,))
    leave_count = cur.fetchone()[0]
    cur.execute("""SELECT * FROM leave_requests WHERE employee_id=? 
                   ORDER BY created_at DESC""", (emp_id,))
    leaves = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("teacher/dashboard.html",
        teacher=teacher, today_att=today_att,
        month_present=month_present, salary_records=salary_records,
        notices=notices, recent_exams=recent_exams,
        exams_count=exams_count, leave_count=leave_count,
        leaves=leaves, teacher_name=session["teacher_name"])

@app.route("/teacher/attendance")
def teacher_attendance():
    if not session.get("teacher_id"): return redirect("/teacher/login")
    emp_id = session["employee_id"]
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM teacher_attendance WHERE employee_id=? AND date LIKE ? ORDER BY date",
                (emp_id, month+"%"))
    records = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM teacher_attendance WHERE employee_id=? AND date LIKE ?",
                (emp_id, month+"%"))
    total_days = cur.fetchone()[0]
    cur.execute("""SELECT strftime('%Y-%m',date) as month, COUNT(*) as days_present
                   FROM teacher_attendance WHERE employee_id=?
                   GROUP BY strftime('%Y-%m',date) ORDER BY month DESC""", (emp_id,))
    monthly_summary = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("teacher/attendance.html",
        records=records, total_days=total_days, selected_month=month,
        monthly_summary=monthly_summary, teacher_name=session["teacher_name"])

@app.route("/teacher/salary")
def teacher_salary():
    if not session.get("teacher_id"): return redirect("/teacher/login")
    emp_id = session["employee_id"]
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM salary_records WHERE employee_id=? ORDER BY month DESC", (emp_id,))
    records = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT IFNULL(SUM(net_salary),0) as total_earned,
                   IFNULL(SUM(CASE WHEN paid=1 THEN net_salary ELSE 0 END),0) as total_paid,
                   IFNULL(SUM(CASE WHEN paid=0 THEN net_salary ELSE 0 END),0) as total_pending
                   FROM salary_records WHERE employee_id=?""", (emp_id,))
    row = cur.fetchone()
    stats = dict(row) if row else {"total_earned":0,"total_paid":0,"total_pending":0}
    conn.close()
    return render_template("teacher/salary.html",
        records=records, stats=stats, teacher_name=session["teacher_name"])

@app.route("/teacher/notices")
def teacher_notices():
    if not session.get("teacher_id"): return redirect("/teacher/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM notices WHERE target='All' OR target='Teachers' ORDER BY created_at DESC")
    notices = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("teacher/notices.html",
        notices=notices, teacher_name=session["teacher_name"])

@app.route("/teacher/leave", methods=["GET","POST"])
def teacher_leave():
    if not session.get("teacher_id"): return redirect("/teacher/login")
    emp_id = session["employee_id"]
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        leave_date = request.form["leave_date"]
        reason = request.form["reason"]
        cur.execute("SELECT id FROM leave_requests WHERE employee_id=? AND leave_date=?",
                    (emp_id, leave_date))
        if cur.fetchone():
            flash("Already applied for this date!", "error")
        else:
            cur.execute("INSERT INTO leave_requests(employee_id,leave_date,reason) VALUES(?,?,?)",
                        (emp_id, leave_date, reason))
            conn.commit()
            flash("Leave application submitted!", "success")
    cur.execute("SELECT * FROM leave_requests WHERE employee_id=? ORDER BY created_at DESC", (emp_id,))
    leaves = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT 
        SUM(CASE WHEN status='Approved' THEN 1 ELSE 0 END) as approved,
        SUM(CASE WHEN status='Pending' THEN 1 ELSE 0 END) as pending,
        SUM(CASE WHEN status='Rejected' THEN 1 ELSE 0 END) as rejected
        FROM leave_requests WHERE employee_id=?""", (emp_id,))
    row = cur.fetchone()
    stats = dict(row) if row else {"approved":0,"pending":0,"rejected":0}
    conn.close()
    return render_template("teacher/leave.html",
        leaves=leaves, stats=stats,
        teacher_name=session["teacher_name"])

@app.route("/teacher/exams")
def teacher_exams():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE employee_id=?", (session["employee_id"],))
    teacher = dict(cur.fetchone())
    cur.execute("SELECT * FROM exams WHERE class_grade=? ORDER BY exam_date DESC",
                (teacher["class_grade"],))
    exams = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("teacher/exams.html",
        exams=exams, teacher=teacher,
        teacher_name=session["teacher_name"])

@app.route("/teacher/exams/add", methods=["GET","POST"])
def teacher_add_exam():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE employee_id=?", (session["employee_id"],))
    teacher = dict(cur.fetchone())
    if request.method == "POST":
        try:
            cur.execute("""INSERT INTO exams
                (exam_name,class_grade,subject,total_marks,exam_date)
                VALUES(?,?,?,?,?)""",
                (request.form["exam_name"],
                 teacher["class_grade"],
                 request.form["subject"],
                 request.form["total_marks"],
                 request.form["exam_date"]))
            conn.commit()
            flash("Exam created!", "success")
            conn.close()
            return redirect("/teacher/exams")
        except Exception as e:
            flash(f"Error: {e}", "error")
            conn.close()
            return render_template("teacher/add_exam.html",
                teacher=teacher, teacher_name=session["teacher_name"])
    conn.close()
    return render_template("teacher/add_exam.html",
        teacher=teacher, teacher_name=session["teacher_name"])

@app.route("/teacher/results/<int:exam_id>", methods=["GET","POST"])
def teacher_results(exam_id):
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM exams WHERE id=?", (exam_id,))
    row = cur.fetchone()
    if not row:
        flash("Exam not found!", "error")
        conn.close()
        return redirect("/teacher/exams")
    exam = dict(row)
    if request.method == "POST":
        try:
            cur.execute("DELETE FROM results WHERE exam_id=?", (exam_id,))
            roll_nos     = request.form.getlist("roll_no")
            marks_list   = request.form.getlist("marks")
            remarks_list = request.form.getlist("remarks")
            for rn, mk, rm in zip(roll_nos, marks_list, remarks_list):
                mk = int(mk) if mk else 0
                gr, desc = calc_grade(mk, exam["total_marks"])
                cur.execute("INSERT INTO results(roll_no,exam_id,marks,grade,remarks) VALUES(?,?,?,?,?)",
                    (rn, exam_id, mk, gr, rm or ""))
            conn.commit()
            flash("Results saved!", "success")
        except Exception as e:
            flash(f"Error: {e}", "error")
        conn.close()
        return redirect(f"/teacher/results/{exam_id}")
    cur.execute("""SELECT m.roll_no, m.name, r.marks, r.grade, r.remarks
                   FROM members m LEFT JOIN results r
                   ON m.roll_no=r.roll_no AND r.exam_id=?
                   WHERE m.class_grade=? AND m.role='Student'
                   ORDER BY m.name""",
                (exam_id, exam["class_grade"]))
    students = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("teacher/results.html",
        exam=exam, students=students,
        teacher_name=session["teacher_name"])

# ═══════════════════════════════════════════════
#  PARENT PORTAL
# ═══════════════════════════════════════════════
@app.route("/parent/login", methods=["GET","POST"])
def parent_login():
    if request.method == "POST":
        conn = get_db(); cur = conn.cursor()
        cur.execute("SELECT * FROM parents WHERE phone=? AND password=?",
                    (request.form["phone"], hash_password(request.form["password"])))
        row = cur.fetchone(); conn.close()
        if row:
            parent = dict(row)
            session["parent_id"]    = parent["id"]
            session["parent_name"]  = parent["father_name"]
            session["student_roll"] = parent["student_roll"]
            return redirect("/parent/dashboard")
        flash("Wrong phone or password!", "error")
    return render_template("parent/login.html")

@app.route("/parent/logout")
def parent_logout():
    session.clear(); return redirect("/")

@app.route("/parent/dashboard")
def parent_dashboard():
    if not session.get("parent_id"): return redirect("/parent/login")
    roll = session["student_roll"]
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll,))
    student = dict(cur.fetchone())
    cur.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date LIMIT 5", (roll,))
    fees = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as total_paid,
        IFNULL(SUM(CASE WHEN paid=0 THEN amount ELSE 0 END),0) as total_due
        FROM fees WHERE roll_no=?""", (roll,))
    summary = dict(cur.fetchone())
    month_prefix = date.today().strftime("%Y-%m")
    cur.execute("SELECT COUNT(*) FROM attendance WHERE roll_no=? AND date LIKE ?",
                (roll, month_prefix+"%"))
    month_present = cur.fetchone()[0]
    cur.execute("""SELECT * FROM notices WHERE target='All' OR target='Parents'
                   ORDER BY created_at DESC LIMIT 3""")
    notices = [dict(r) for r in cur.fetchall()]
    try:
        cur.execute("""SELECT r.*,e.exam_name,e.subject,e.total_marks
                       FROM results r JOIN exams e ON r.exam_id=e.id
                       WHERE r.roll_no=? ORDER BY e.exam_date DESC LIMIT 3""", (roll,))
        recent_results = [dict(r) for r in cur.fetchall()]
    except:
        recent_results = []
    conn.close()
    return render_template("parent/dashboard.html",
        student=student, fees=fees,
        total_paid=summary["total_paid"], total_due=summary["total_due"],
        month_present=month_present, parent_name=session["parent_name"],
        notices=notices, recent_results=recent_results)

@app.route("/parent/attendance")
def parent_attendance():
    if not session.get("parent_id"): return redirect("/parent/login")
    roll = session["student_roll"]
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date",
                (roll, month+"%"))
    records = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM attendance WHERE roll_no=? AND date LIKE ?",
                (roll, month+"%"))
    total_days = cur.fetchone()[0]
    cur.execute("""SELECT strftime('%Y-%m',date) as month,COUNT(*) as days_present
                   FROM attendance WHERE roll_no=?
                   GROUP BY strftime('%Y-%m',date) ORDER BY month DESC""", (roll,))
    monthly_summary = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("parent/attendance.html",
        records=records, total_days=total_days, selected_month=month,
        parent_name=session["parent_name"], monthly_summary=monthly_summary)

@app.route("/parent/results")
def parent_results():
    if not session.get("parent_id"): return redirect("/parent/login")
    roll = session["student_roll"]
    conn = get_db(); cur = conn.cursor()
    try:
        cur.execute("""SELECT r.*,e.exam_name,e.subject,e.total_marks,e.exam_date,e.class_grade
                       FROM results r JOIN exams e ON r.exam_id=e.id
                       WHERE r.roll_no=? ORDER BY e.exam_date DESC""", (roll,))
        results = [dict(r) for r in cur.fetchall()]
        cur.execute("""SELECT strftime('%Y-%m',e.exam_date) as month,
                       COUNT(*) as total_tests,
                       ROUND(AVG(CAST(r.marks AS FLOAT)/e.total_marks*100),1) as avg_pct,
                       SUM(r.marks) as total_marks,SUM(e.total_marks) as grand_total
                       FROM results r JOIN exams e ON r.exam_id=e.id
                       WHERE r.roll_no=? GROUP BY strftime('%Y-%m',e.exam_date)
                       ORDER BY month DESC""", (roll,))
        monthly_stats = [dict(r) for r in cur.fetchall()]
        cur.execute("""SELECT COUNT(*) as total_exams,
                       IFNULL(ROUND(AVG(CAST(r.marks AS FLOAT)/e.total_marks*100),1),0) as avg_pct,
                       SUM(CASE WHEN r.grade IN ('A+','A') THEN 1 ELSE 0 END) as a_count,
                       SUM(CASE WHEN r.grade='F' THEN 1 ELSE 0 END) as f_count
                       FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=?""", (roll,))
        row = cur.fetchone()
        stats = dict(row) if row else {"total_exams":0,"avg_pct":0,"a_count":0,"f_count":0}
    except:
        results = []; monthly_stats = []
        stats = {"total_exams":0,"avg_pct":0,"a_count":0,"f_count":0}
    conn.close()
    return render_template("parent/results.html",
        results=results, stats=stats, monthly_stats=monthly_stats,
        parent_name=session["parent_name"])

@app.route("/parent/notices")
def parent_notices():
    if not session.get("parent_id"): return redirect("/parent/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM notices WHERE target='All' OR target='Parents' ORDER BY created_at DESC")
    notices = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("parent/notices.html",
        notices=notices, parent_name=session["parent_name"])

@app.route("/parent/complaint", methods=["GET","POST"])
def parent_complaint():
    if not session.get("parent_id"): return redirect("/parent/login")
    conn = get_db(); cur = conn.cursor()
    if request.method == "POST":
        cur.execute("INSERT INTO complaints(parent_id,subject,message) VALUES(?,?,?)",
                    (session["parent_id"],request.form["subject"],request.form["message"]))
        conn.commit(); flash("Submitted!","success")
    cur.execute("SELECT * FROM complaints WHERE parent_id=? ORDER BY created_at DESC",
                (session["parent_id"],))
    complaints = [dict(r) for r in cur.fetchall()]
    conn.close()
    return render_template("parent/complaint.html",
        complaints=complaints, parent_name=session["parent_name"])

@app.route("/parent/voucher/<int:fid>")
def parent_voucher(fid):
    if not session.get("parent_id"): return redirect("/parent/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT f.*,m.name,m.class_grade,m.roll_no FROM fees f
                   JOIN members m ON f.roll_no=m.roll_no
                   WHERE f.id=? AND f.roll_no=?""",
                (fid, session["student_roll"]))
    row = cur.fetchone()
    fee = dict(row) if row else None
    cur.execute("SELECT father_name,phone FROM parents WHERE student_roll=?",
                (session["student_roll"],))
    pr = cur.fetchone()
    parent = dict(pr) if pr else None
    settings = get_settings(); conn.close()
    if not fee: return redirect("/parent/dashboard")
    return render_template("admin/voucher.html", fee=fee, parent=parent,
        settings=settings,
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"),
        voucher_no=f"VCH-{fid:06d}")

@app.route("/parent/fees")
def parent_fees():
    if not session.get("parent_id"): return redirect("/parent/login")
    roll = session["student_roll"]
    conn = get_db(); cur = conn.cursor()
    cur.execute("""SELECT f.*,m.name,m.class_grade FROM fees f 
                   JOIN members m ON f.roll_no=m.roll_no 
                   WHERE f.roll_no=? ORDER BY due_date DESC""", (roll,))
    fees = [dict(r) for r in cur.fetchall()]
    cur.execute("""SELECT IFNULL(SUM(amount),0) as total_due, 
                   IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as paid_total 
                   FROM fees WHERE roll_no=?""", (roll,))
    row = cur.fetchone()
    summary = dict(row) if row else {"total_due":0,"paid_total":0}
    conn.close()
    return render_template("parent/fees.html", fees=fees, summary=summary, parent_name=session["parent_name"])

@app.route("/parent/result-card/<int:exam_id>")
def parent_result_card(exam_id):
    if not session.get("parent_id"): return redirect("/parent/login")
    roll = session["student_roll"]
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT * FROM members WHERE roll_no=?", (roll,))
    student = dict(cur.fetchone())
    cur.execute("SELECT * FROM exams WHERE id=?", (exam_id,))
    exam = dict(cur.fetchone())
    cur.execute("SELECT * FROM results WHERE roll_no=? AND exam_id=?", (roll, exam_id))
    row = cur.fetchone()
    result = dict(row) if row else None
    settings = get_settings(); conn.close()
    if not result: return redirect("/parent/results")
    pct = int((result["marks"]/exam["total_marks"])*100) if result and exam else 0
    return render_template("result_card.html",
        student=student, exam=exam, result=result,
        settings=settings, pct=pct,
        print_date=datetime.now().strftime("%d-%m-%Y"))

# ═══════════════════════════════════════════════
#  LEAVE MANAGEMENT (Admin)
# ═══════════════════════════════════════════════
@app.route("/admin/leaves")
def admin_leaves():
    if not session.get("admin"): return redirect("/admin/login")
    status_filter = request.args.get("status", "all")
    conn = get_db(); cur = conn.cursor()
    q = """SELECT lr.*, t.name, t.subject, t.class_grade 
           FROM leave_requests lr 
           JOIN teachers t ON lr.employee_id = t.employee_id 
           WHERE 1=1"""
    p = []
    if status_filter == "pending": q += " AND lr.status='Pending'"
    elif status_filter == "approved": q += " AND lr.status='Approved'"
    elif status_filter == "rejected": q += " AND lr.status='Rejected'"
    q += " ORDER BY lr.created_at DESC"
    cur.execute(q, p)
    leaves = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'")
    pending_count = cur.fetchone()[0]
    conn.close()
    return render_template("admin/leaves.html", 
        leaves=leaves, pending_count=pending_count,
        status_filter=status_filter)

@app.route("/admin/leaves/approve/<int:lid>")
def admin_approve_leave(lid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""UPDATE leave_requests 
                   SET status='Approved', approved_by='Admin', approved_at=datetime('now') 
                   WHERE id=?""", (lid,))
    conn.commit(); conn.close()
    flash("Leave approved!", "success")
    return redirect("/admin/leaves")

@app.route("/admin/leaves/reject/<int:lid>")
def admin_reject_leave(lid):
    if not session.get("admin"): return redirect("/admin/login")
    conn = get_db(); cur = conn.cursor()
    cur.execute("""UPDATE leave_requests 
                   SET status='Rejected', approved_by='Admin', approved_at=datetime('now') 
                   WHERE id=?""", (lid,))
    conn.commit(); conn.close()
    flash("Leave rejected!", "success")
    return redirect("/admin/leaves")

# ═══════════════════════════════════════════════
#  STUDENT MONTHLY ATTENDANCE REPORT (Admin)
# ═══════════════════════════════════════════════
@app.route("/admin/student-monthly-report")
def admin_student_monthly_report():
    if not session.get("admin"): return redirect("/admin/login")
    roll_no = request.args.get("roll_no", "")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    conn = get_db(); cur = conn.cursor()
    cur.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY class_grade,name")
    students = [dict(r) for r in cur.fetchall()]
    student = None; records = []; total_days = 0
    fee_status = []; results = []
    if roll_no:
        cur.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,))
        row = cur.fetchone()
        student = dict(row) if row else None
        cur.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date",
                    (roll_no, month + "%"))
        records = [dict(r) for r in cur.fetchall()]
        total_days = len(records)
        cur.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date", (roll_no,))
        fee_status = [dict(r) for r in cur.fetchall()]
        try:
            cur.execute("""SELECT r.*,e.exam_name,e.subject,e.total_marks 
                          FROM results r JOIN exams e ON r.exam_id=e.id 
                          WHERE r.roll_no=? AND e.exam_date LIKE ?
                          ORDER BY e.exam_date""", (roll_no, month + "%"))
            results = [dict(r) for r in cur.fetchall()]
        except:
            results = []
    conn.close()
    return render_template("admin/student_monthly_report.html",
        students=students, student=student, records=records,
        total_days=total_days, fee_status=fee_status,
        results=results, selected_roll=roll_no, selected_month=month)

# ═══════════════════════════════════════════════
#  RUN
# ═══════════════════════════════════════════════
if __name__ == "__main__":
    init_db()
    app.run(host="0.0.0.0", port=5000, debug=True, threaded=True)