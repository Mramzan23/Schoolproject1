# app.py - Complete Ready to Run
from flask import (Flask, render_template, request, redirect,
                   session, flash, Response, send_file)
import sqlite3
from datetime import datetime, date
import hashlib
import io
import pickle
import os

# ── Optional Libraries ──
try:
    import face_recognition
    import numpy as np
    from PIL import Image
    FACE_ON = True
except ImportError:
    FACE_ON = False

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                 Paragraph, Spacer, HRFlowable)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER

# ── App Config ──
app = Flask(__name__)
app.secret_key = "smart_school_sqlite_2024_secret"
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

DB_PATH = "smart_school.db"

# ══════════════════════════════════════════
#  DB HELPERS
# ══════════════════════════════════════════
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn

def R(row):
    """Single row → dict"""
    return dict(row) if row else None

def Rs(rows):
    """Multiple rows → list of dicts"""
    return [dict(r) for r in rows]

def hp(pw):
    """Hash password"""
    return hashlib.sha256(pw.encode()).hexdigest()

def grade(marks, total):
    p = (marks / total * 100) if total > 0 else 0
    if p >= 90: return "A+", "Outstanding"
    if p >= 80: return "A",  "Excellent"
    if p >= 70: return "B",  "Good"
    if p >= 60: return "C",  "Satisfactory"
    if p >= 50: return "D",  "Pass"
    return "F", "Fail"

def settings():
    try:
        c = get_db()
        r = c.execute("SELECT * FROM school_settings LIMIT 1").fetchone()
        c.close()
        return dict(r) if r else {}
    except:
        return {}

# ══════════════════════════════════════════
#  HOME
# ══════════════════════════════════════════
@app.route("/")
def home():
    return render_template("home.html")

# ══════════════════════════════════════════
#  ADMIN
# ══════════════════════════════════════════
@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        if (request.form.get("username") == "admin" and
                request.form.get("password") == "school123"):
            session["admin"] = True
            return redirect("/admin/dashboard")
        flash("Wrong credentials!", "error")
    return render_template("admin/login.html")

@app.route("/admin/logout")
def admin_logout():
    session.pop("admin", None)
    return redirect("/")

# ── Dashboard ──
@app.route("/admin/dashboard")
def admin_dashboard():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    today = date.today().strftime("%Y-%m-%d")
    
    data = {
        "total_students":    db.execute("SELECT COUNT(*) FROM members WHERE role='Student'").fetchone()[0],
        "total_staff":       db.execute("SELECT COUNT(*) FROM members WHERE role!='Student'").fetchone()[0],
        "today_present":     db.execute("SELECT COUNT(*) FROM attendance WHERE date=?", (today,)).fetchone()[0],
        "total_due":         db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0").fetchone()[0],
        "total_collected":   db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1").fetchone()[0],
        "total_parents":     db.execute("SELECT COUNT(*) FROM parents").fetchone()[0],
        "pending_complaints":db.execute("SELECT COUNT(*) FROM complaints WHERE status='Pending'").fetchone()[0],
        "monthly_expenses":  db.execute(
            "SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=strftime('%Y-%m','now')"
        ).fetchone()[0],
        "recent_attendance": Rs(db.execute(
            "SELECT a.*,m.name,m.class_grade FROM attendance a JOIN members m ON a.roll_no=m.roll_no WHERE a.date=? ORDER BY a.in_time DESC LIMIT 10",
            (today,)).fetchall()),
        "recent_payments": Rs(db.execute(
            "SELECT f.*,m.name FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE f.paid=1 ORDER BY f.paid_date DESC LIMIT 10"
        ).fetchall()),
        "today": today
    }
    db.close()
    return render_template("admin/dashboard.html", **data)

# ── Settings ──
@app.route("/admin/settings", methods=["GET", "POST"])
def admin_settings():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        logo = request.files.get("logo")
        logo_bytes = logo.read() if logo and logo.filename else None
        ex = db.execute("SELECT id FROM school_settings LIMIT 1").fetchone()
        fields = (request.form.get("school_name",""),
                  request.form.get("address",""),
                  request.form.get("phone",""),
                  request.form.get("email",""),
                  request.form.get("bank_name",""),
                  request.form.get("account_no",""),
                  request.form.get("account_title",""),
                  request.form.get("branch_name",""))
        if ex:
            if logo_bytes:
                db.execute("UPDATE school_settings SET school_name=?,address=?,phone=?,email=?,bank_name=?,account_no=?,account_title=?,branch_name=?,logo=? WHERE id=?",
                           (*fields, logo_bytes, ex["id"]))
            else:
                db.execute("UPDATE school_settings SET school_name=?,address=?,phone=?,email=?,bank_name=?,account_no=?,account_title=?,branch_name=? WHERE id=?",
                           (*fields, ex["id"]))
        else:
            db.execute("INSERT INTO school_settings(school_name,address,phone,email,bank_name,account_no,account_title,branch_name,logo) VALUES(?,?,?,?,?,?,?,?,?)",
                       (*fields, logo_bytes))
        db.commit()
        flash("Settings saved!", "success")
    s = R(db.execute("SELECT * FROM school_settings LIMIT 1").fetchone()) or {}
    db.close()
    return render_template("admin/settings.html", settings=s)

@app.route("/school/logo")
def school_logo():
    db = get_db()
    row = db.execute("SELECT logo FROM school_settings LIMIT 1").fetchone()
    db.close()
    if row and row["logo"]:
        return Response(row["logo"], mimetype="image/jpeg")
    return "", 404

# ── Register ──
@app.route("/admin/register", methods=["GET", "POST"])
def admin_register():
    if not session.get("admin"):
        return redirect("/admin/login")
    if request.method == "POST":
        rn   = request.form["roll_no"].strip()
        name = request.form["name"].strip()
        role = request.form["role"]
        cg   = request.form["class_grade"].strip()
        f    = request.files.get("photo")
        photo_b = enc_b = None
        if f and f.filename:
            photo_b = f.read()
            if FACE_ON:
                try:
                    img = Image.open(io.BytesIO(photo_b)).convert("RGB")
                    arr = __import__("numpy").array(img)
                    locs = face_recognition.face_locations(arr)
                    if locs:
                        e = face_recognition.face_encodings(arr, locs)
                        if e: enc_b = pickle.dumps(e[0])
                except: pass
        db = get_db()
        if db.execute("SELECT 1 FROM members WHERE roll_no=?", (rn,)).fetchone():
            flash(f"Roll No {rn} already exists!", "error")
        else:
            db.execute("INSERT INTO members(roll_no,name,role,class_grade,photo,face_encoding) VALUES(?,?,?,?,?,?)",
                       (rn, name, role, cg, photo_b, enc_b))
            db.commit()
            flash(f"✔ {name} registered!", "success")
        db.close()
    return render_template("admin/register.html")

# ── Students ──
@app.route("/admin/students")
def admin_students():
    if not session.get("admin"):
        return redirect("/admin/login")
    s  = request.args.get("search", "")
    cf = request.args.get("class", "")
    db = get_db()
    q  = "SELECT roll_no,name,class_grade,role FROM members WHERE 1=1"
    p  = []
    if s:  q += " AND (name LIKE ? OR roll_no LIKE ?)"; p += [f"%{s}%", f"%{s}%"]
    if cf: q += " AND class_grade=?"; p.append(cf)
    q += " ORDER BY class_grade,name"
    students = Rs(db.execute(q, p).fetchall())
    classes  = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/students.html",
        students=students, classes=classes, search=s, class_filter=cf)

@app.route("/admin/student/<roll_no>")
def admin_student_profile(roll_no):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,)).fetchone())
    if not student:
        flash("Not found!", "error"); db.close(); return redirect("/admin/students")
    fees     = Rs(db.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date", (roll_no,)).fetchall())
    att      = Rs(db.execute("SELECT * FROM attendance WHERE roll_no=? ORDER BY date DESC LIMIT 30", (roll_no,)).fetchall())
    fsumm    = R(db.execute(
        "SELECT IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as paid, IFNULL(SUM(CASE WHEN paid=0 THEN amount ELSE 0 END),0) as due FROM fees WHERE roll_no=?",
        (roll_no,)).fetchone())
    mp       = db.execute("SELECT COUNT(*) FROM attendance WHERE roll_no=? AND date LIKE ?",
                          (roll_no, date.today().strftime("%Y-%m") + "%")).fetchone()[0]
    results  = Rs(db.execute(
        "SELECT r.*,e.exam_name,e.subject,e.total_marks,e.exam_date FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=? ORDER BY e.exam_date DESC",
        (roll_no,)).fetchall())
    db.close()
    return render_template("admin/student_profile.html",
        student=student, fees=fees, attendance=att,
        fee_summary=fsumm, month_attendance=mp, results=results)

@app.route("/admin/student/edit/<roll_no>", methods=["GET", "POST"])
def admin_edit_student(roll_no):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        name = request.form["name"].strip()
        cg   = request.form["class_grade"].strip()
        role = request.form["role"]
        f    = request.files.get("photo")
        if f and f.filename:
            pb = f.read(); eb = None
            if FACE_ON:
                try:
                    img = Image.open(io.BytesIO(pb)).convert("RGB")
                    arr = __import__("numpy").array(img)
                    locs = face_recognition.face_locations(arr)
                    if locs:
                        e = face_recognition.face_encodings(arr, locs)
                        if e: eb = pickle.dumps(e[0])
                except: pass
            db.execute("UPDATE members SET name=?,class_grade=?,role=?,photo=?,face_encoding=? WHERE roll_no=?",
                       (name, cg, role, pb, eb, roll_no))
        else:
            db.execute("UPDATE members SET name=?,class_grade=?,role=? WHERE roll_no=?",
                       (name, cg, role, roll_no))
        db.commit(); flash("Updated!", "success"); db.close()
        return redirect(f"/admin/student/{roll_no}")
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,)).fetchone())
    db.close()
    return render_template("admin/edit_student.html", student=student)

@app.route("/admin/student/delete/<roll_no>")
def admin_delete_student(roll_no):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    for t in ["results","fees","attendance","members"]:
        col = "roll_no"
        db.execute(f"DELETE FROM {t} WHERE {col}=?", (roll_no,))
    db.commit(); db.close()
    flash("Deleted!", "success")
    return redirect("/admin/students")

@app.route("/student/photo/<roll_no>")
def student_photo(roll_no):
    db = get_db()
    row = db.execute("SELECT photo FROM members WHERE roll_no=?", (roll_no,)).fetchone()
    db.close()
    if row and row["photo"]: return Response(row["photo"], mimetype="image/jpeg")
    return "", 404

# ── Fees ──
@app.route("/admin/fees")
def admin_fees():
    if not session.get("admin"):
        return redirect("/admin/login")
    sf = request.args.get("status", "all")
    cf = request.args.get("class", "")
    db = get_db()
    q  = "SELECT f.*,m.name,m.class_grade FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"
    p  = []
    if sf == "paid":   q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " ORDER BY f.paid,f.due_date"
    fees    = Rs(db.execute(q, p).fetchall())
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    tp = db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1").fetchone()[0]
    tu = db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0").fetchone()[0]
    db.close()
    return render_template("admin/fees.html",
        fees=fees, classes=classes, status_filter=sf,
        class_filter=cf, total_paid=tp, total_unpaid=tu)

@app.route("/admin/fees/add", methods=["GET", "POST"])
def admin_add_fee():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        rn = request.form.get("roll_no", "").strip()
        if not rn:
            flash("Select a student!", "error")
        else:
            db.execute("INSERT INTO fees(roll_no,month,amount,due_date,fee_type) VALUES(?,?,?,?,?)",
                       (rn, request.form["month"], request.form["amount"],
                        request.form["due_date"], request.form["fee_type"]))
            db.commit(); flash("Fee added!", "success"); db.close()
            return redirect("/admin/fees")
    students = Rs(db.execute(
        "SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY class_grade,name"
    ).fetchall())
    db.close()
    return render_template("admin/add_fee.html", students=students)

@app.route("/admin/fees/bulk", methods=["GET", "POST"])
def admin_bulk_fee():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        cg  = request.form["class_grade"]
        sts = db.execute("SELECT roll_no FROM members WHERE class_grade=? AND role='Student'", (cg,)).fetchall()
        for s in sts:
            db.execute("INSERT INTO fees(roll_no,month,amount,due_date,fee_type) VALUES(?,?,?,?,?)",
                       (s["roll_no"], request.form["month"], request.form["amount"],
                        request.form["due_date"], request.form["fee_type"]))
        db.commit(); flash(f"Fee added for {len(sts)} students!", "success")
        db.close(); return redirect("/admin/fees")
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/bulk_fee.html", classes=classes)

@app.route("/admin/fees/pay/<int:fid>")
def admin_pay_fee(fid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("UPDATE fees SET paid=1,paid_date=? WHERE id=?", (date.today().strftime("%Y-%m-%d"), fid))
    db.commit(); db.close(); flash("Paid!", "success")
    return redirect("/admin/fees")

@app.route("/admin/fees/delete/<int:fid>")
def admin_delete_fee(fid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("DELETE FROM fees WHERE id=?", (fid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/fees")

@app.route("/admin/fee-report")
def admin_fee_report():
    if not session.get("admin"):
        return redirect("/admin/login")
    cf = request.args.get("class", "")
    db = get_db()
    q  = """SELECT m.roll_no,m.name,m.class_grade,
            IFNULL(SUM(CASE WHEN f.paid=1 THEN f.amount ELSE 0 END),0) as total_paid,
            IFNULL(SUM(CASE WHEN f.paid=0 THEN f.amount ELSE 0 END),0) as total_due,
            IFNULL(SUM(f.amount),0) as total_fee
            FROM members m LEFT JOIN fees f ON m.roll_no=f.roll_no
            WHERE m.role='Student'"""
    p = []
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    report  = Rs(db.execute(q, p).fetchall())
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/fee_report.html",
        report=report, classes=classes, class_filter=cf)

@app.route("/admin/voucher/<int:fid>")
def admin_voucher(fid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db  = get_db()
    fee = R(db.execute(
        "SELECT f.*,m.name,m.class_grade,m.roll_no,m.role FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE f.id=?",
        (fid,)).fetchone())
    if not fee:
        flash("Not found!", "error"); db.close(); return redirect("/admin/fees")
    parent = R(db.execute("SELECT father_name,phone FROM parents WHERE student_roll=?", (fee["roll_no"],)).fetchone())
    db.close()
    return render_template("admin/voucher.html",
        fee=fee, parent=parent, settings=settings(),
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"),
        voucher_no=f"VCH-{fid:06d}")

@app.route("/admin/class-vouchers/<class_grade>")
def admin_class_vouchers(class_grade):
    if not session.get("admin"):
        return redirect("/admin/login")
    month = request.args.get("month", "")
    db    = get_db()
    q     = """SELECT f.*,m.name,m.class_grade,m.roll_no,p.father_name,p.phone
               FROM fees f JOIN members m ON f.roll_no=m.roll_no
               LEFT JOIN parents p ON p.student_roll=m.roll_no
               WHERE m.class_grade=?"""
    params = [class_grade]
    if month: q += " AND f.month=?"; params.append(month)
    q += " ORDER BY m.name,f.month"
    fees   = Rs(db.execute(q, params).fetchall())
    months = [r["month"] for r in db.execute("SELECT DISTINCT month FROM fees ORDER BY month DESC").fetchall()]
    db.close()
    return render_template("admin/class_vouchers.html",
        fees=fees, class_grade=class_grade, settings=settings(),
        selected_month=month, months=months,
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"))

# ── Attendance ──
@app.route("/admin/attendance")
def admin_attendance():
    if not session.get("admin"):
        return redirect("/admin/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    cf = request.args.get("class", "")
    db = get_db()
    q  = "SELECT a.*,m.name,m.class_grade FROM attendance a JOIN members m ON a.roll_no=m.roll_no WHERE a.date=?"
    p  = [sd]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    records = Rs(db.execute(q + " ORDER BY m.class_grade,m.name", p).fetchall())
    aq = "SELECT roll_no,name,class_grade FROM members WHERE role='Student' AND roll_no NOT IN (SELECT roll_no FROM attendance WHERE date=?)"
    ap = [sd]
    if cf: aq += " AND class_grade=?"; ap.append(cf)
    absent  = Rs(db.execute(aq + " ORDER BY class_grade,name", ap).fetchall())
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/attendance.html",
        records=records, absent=absent, classes=classes,
        selected_date=sd, class_filter=cf)

@app.route("/admin/attendance/report")
def admin_attendance_report():
    if not session.get("admin"):
        return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cf    = request.args.get("class", "")
    db    = get_db()
    q     = """SELECT m.roll_no,m.name,m.class_grade,COUNT(a.id) as total_present
               FROM members m LEFT JOIN attendance a ON m.roll_no=a.roll_no AND a.date LIKE ?
               WHERE m.role='Student'"""
    p = [month + "%"]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    report  = Rs(db.execute(q, p).fetchall())
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/attendance_report.html",
        report=report, classes=classes, selected_month=month, class_filter=cf)

@app.route("/admin/attendance/student-pdf/<roll_no>")
def student_attendance_pdf(roll_no):
    if not session.get("admin"):
        return redirect("/admin/login")
    month   = request.args.get("month", date.today().strftime("%Y-%m"))
    db      = get_db()
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,)).fetchone())
    records = Rs(db.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date",
                             (roll_no, month + "%")).fetchall())
    db.close()
    s = settings()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=15*mm,
                            leftMargin=15*mm, topMargin=15*mm, bottomMargin=15*mm)
    story = []
    story.append(Paragraph(s.get("school_name","Smart School"),
        ParagraphStyle("h", fontSize=16, fontName="Helvetica-Bold", alignment=TA_CENTER, spaceAfter=4)))
    story.append(Paragraph(f"Attendance Report — {month}",
        ParagraphStyle("t", fontSize=12, alignment=TA_CENTER, textColor=colors.HexColor("#64748B"), spaceAfter=10)))
    story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#6366F1")))
    story.append(Spacer(1, 8))
    it = Table([
        ["Student:", student["name"],    "Roll No:", student["roll_no"]],
        ["Class:",   student["class_grade"] or "", "Present:", f"{len(records)} Days"]
    ], colWidths=[30*mm, 55*mm, 30*mm, 55*mm])
    it.setStyle(TableStyle([
        ("FONTNAME",(0,0),(-1,-1),"Helvetica"),
        ("FONTNAME",(0,0),(0,-1),"Helvetica-Bold"),
        ("FONTNAME",(2,0),(2,-1),"Helvetica-Bold"),
        ("FONTSIZE",(0,0),(-1,-1),10),
        ("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#F8FAFC")),
        ("PADDING",(0,0),(-1,-1),8),
        ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#E2E8F0")),
    ]))
    story.append(it); story.append(Spacer(1, 12))
    data = [["#","Date","Day","In","Out","Duration","Status"]]
    for i, r in enumerate(records, 1):
        try: dn = datetime.strptime(str(r["date"]), "%Y-%m-%d").strftime("%A")
        except: dn = ""
        data.append([str(i), str(r["date"]), dn,
            r.get("in_time") or "--", r.get("out_time") or "--",
            r.get("duration") or "--", "Present"])
    t = Table(data, colWidths=[10*mm,28*mm,25*mm,25*mm,25*mm,25*mm,25*mm])
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1E293B")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("FONTSIZE",(0,0),(-1,-1),9),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white, colors.HexColor("#F8FAFC")]),
        ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#E2E8F0")),
        ("PADDING",(0,0),(-1,-1),6),
    ]))
    story.append(t)
    doc.build(story); buf.seek(0)
    return send_file(buf, mimetype="application/pdf",
        download_name=f"att_{roll_no}_{month}.pdf", as_attachment=False)

@app.route("/admin/attendance/excel")
def attendance_excel():
    if not session.get("admin"):
        return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    cf    = request.args.get("class", "")
    db    = get_db()
    q     = """SELECT m.roll_no,m.name,m.class_grade,COUNT(a.id) as total_present
               FROM members m LEFT JOIN attendance a ON m.roll_no=a.roll_no AND a.date LIKE ?
               WHERE m.role='Student'"""
    p = [month + "%"]
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    q += " GROUP BY m.roll_no,m.name,m.class_grade ORDER BY m.class_grade,m.name"
    report = Rs(db.execute(q, p).fetchall()); db.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Att {month}"
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1E293B")
    bd = Border(left=Side(style="thin",color="E2E8F0"), right=Side(style="thin",color="E2E8F0"),
                top=Side(style="thin",color="E2E8F0"), bottom=Side(style="thin",color="E2E8F0"))
    ws.merge_cells("A1:E1"); ws["A1"] = f"Attendance — {month}"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col, h in enumerate(["#","Roll No","Name","Class","Days Present"], 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal="center"); c.border = bd
    for i, r in enumerate(report, 1):
        fill = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF")
        for col, val in enumerate([i,r["roll_no"],r["name"],r["class_grade"],r["total_present"]], 1):
            c = ws.cell(row=i+2, column=col, value=val)
            c.fill = fill; c.border = bd
    for col, w in [(1,5),(2,15),(3,30),(4,15),(5,15)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"attendance_{month}.xlsx", as_attachment=True)

@app.route("/admin/fees/excel")
def fees_excel():
    if not session.get("admin"):
        return redirect("/admin/login")
    cf = request.args.get("class",""); sf = request.args.get("status","all")
    db = get_db()
    q  = "SELECT f.*,m.name,m.class_grade FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"
    p  = []
    if sf == "paid": q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    fees = Rs(db.execute(q + " ORDER BY m.class_grade,m.name", p).fetchall()); db.close()
    wb   = openpyxl.Workbook(); ws = wb.active; ws.title = "Fees"
    hf   = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1E293B")
    pf   = PatternFill("solid", fgColor="D1FAE5"); uf = PatternFill("solid", fgColor="FEE2E2")
    bd   = Border(left=Side(style="thin",color="E2E8F0"), right=Side(style="thin",color="E2E8F0"),
                  top=Side(style="thin",color="E2E8F0"), bottom=Side(style="thin",color="E2E8F0"))
    ws.merge_cells("A1:J1"); ws["A1"] = "Fee Report"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col, h in enumerate(["#","Roll","Name","Class","Month","Type","Amount","Due","Status","Paid Date"], 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal="center"); c.border = bd
    for i, f in enumerate(fees, 1):
        fill = pf if f["paid"] else uf
        for col, val in enumerate([i,f["roll_no"],f["name"],f["class_grade"],f["month"],
            f.get("fee_type","Tuition"),f["amount"],str(f["due_date"]),
            "PAID" if f["paid"] else "UNPAID", str(f["paid_date"]) if f.get("paid_date") else ""], 1):
            c = ws.cell(row=i+2, column=col, value=val)
            if col in [6,7,9]: c.fill = fill
            c.border = bd
    for col, w in [(1,5),(2,14),(3,28),(4,14),(5,16),(6,14),(7,12),(8,14),(9,10),(10,14)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name="fees.xlsx", as_attachment=True)

@app.route("/admin/fees/pdf")
def fees_pdf():
    if not session.get("admin"):
        return redirect("/admin/login")
    cf = request.args.get("class",""); sf = request.args.get("status","all")
    db = get_db()
    q  = "SELECT f.*,m.name,m.class_grade FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE 1=1"
    p  = []
    if sf == "paid": q += " AND f.paid=1"
    elif sf == "unpaid": q += " AND f.paid=0"
    if cf: q += " AND m.class_grade=?"; p.append(cf)
    fees = Rs(db.execute(q + " ORDER BY m.class_grade,m.name", p).fetchall())
    s    = settings(); db.close()
    buf  = io.BytesIO()
    doc  = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=12*mm,
                              leftMargin=12*mm, topMargin=12*mm, bottomMargin=12*mm)
    story = []
    story.append(Paragraph(s.get("school_name","School"),
        ParagraphStyle("h", fontSize=16, fontName="Helvetica-Bold", alignment=TA_CENTER, spaceAfter=4)))
    story.append(Paragraph("Fee Report",
        ParagraphStyle("t", fontSize=12, alignment=TA_CENTER, textColor=colors.HexColor("#64748B"), spaceAfter=10)))
    story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor("#6366F1")))
    story.append(Spacer(1, 10))
    data = [["#","Roll","Name","Class","Month","Type","Amount","Due","Status","Paid"]]
    for i, f in enumerate(fees, 1):
        data.append([str(i), f["roll_no"], f["name"][:25], f["class_grade"] or "",
            f["month"] or "", f.get("fee_type","Tuition"),
            f"Rs {f['amount']:,.0f}", str(f["due_date"]) if f["due_date"] else "",
            "✔ PAID" if f["paid"] else "✘ DUE",
            str(f["paid_date"]) if f.get("paid_date") else "--"])
    t = Table(data, colWidths=[10*mm,22*mm,45*mm,22*mm,25*mm,22*mm,22*mm,22*mm,20*mm,22*mm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1E293B")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("FONTSIZE",(0,0),(-1,-1),8),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white, colors.HexColor("#F8FAFC")]),
        ("GRID",(0,0),(-1,-1),0.4,colors.HexColor("#E2E8F0")),
        ("PADDING",(0,0),(-1,-1),5),
    ]))
    story.append(t); doc.build(story); buf.seek(0)
    return send_file(buf, mimetype="application/pdf",
        download_name="fees.pdf", as_attachment=False)

# ── Exams ──
@app.route("/admin/exams")
def admin_exams():
    if not session.get("admin"):
        return redirect("/admin/login")
    db    = get_db()
    exams = Rs(db.execute("SELECT * FROM exams ORDER BY exam_date DESC").fetchall())
    db.close()
    return render_template("admin/exams.html", exams=exams)

@app.route("/admin/exams/add", methods=["GET", "POST"])
def admin_add_exam():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        db.execute("INSERT INTO exams(exam_name,class_grade,subject,total_marks,exam_date) VALUES(?,?,?,?,?)",
                   (request.form["exam_name"], request.form["class_grade"],
                    request.form["subject"], request.form["total_marks"], request.form["exam_date"]))
        db.commit(); flash("Exam created!", "success"); db.close()
        return redirect("/admin/exams")
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    db.close()
    return render_template("admin/add_exam.html", classes=classes)

@app.route("/admin/exams/delete/<int:eid>")
def admin_delete_exam(eid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("DELETE FROM results WHERE exam_id=?", (eid,))
    db.execute("DELETE FROM exams WHERE id=?", (eid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/exams")

@app.route("/admin/results/<int:exam_id>", methods=["GET", "POST"])
def admin_results(exam_id):
    if not session.get("admin"):
        return redirect("/admin/login")
    db   = get_db()
    exam = R(db.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone())
    if not exam:
        flash("Not found!", "error"); db.close(); return redirect("/admin/exams")
    if request.method == "POST":
        db.execute("DELETE FROM results WHERE exam_id=?", (exam_id,))
        for rn, mk, rm in zip(request.form.getlist("roll_no"),
                               request.form.getlist("marks"),
                               request.form.getlist("remarks")):
            mk = int(mk) if mk else 0
            gr, _ = grade(mk, exam["total_marks"])
            db.execute("INSERT INTO results(roll_no,exam_id,marks,grade,remarks) VALUES(?,?,?,?,?)",
                       (rn, exam_id, mk, gr, rm or ""))
        db.commit(); flash("Saved!", "success"); db.close()
        return redirect(f"/admin/results/{exam_id}")
    students = Rs(db.execute(
        "SELECT m.roll_no,m.name,r.marks,r.grade,r.remarks FROM members m LEFT JOIN results r ON m.roll_no=r.roll_no AND r.exam_id=? WHERE m.class_grade=? AND m.role='Student' ORDER BY m.name",
        (exam_id, exam["class_grade"])).fetchall())
    db.close()
    return render_template("admin/results.html", exam=exam, students=students)

@app.route("/admin/result-report")
def admin_result_report():
    if not session.get("admin"):
        return redirect("/admin/login")
    cf = request.args.get("class",""); ef = request.args.get("exam","")
    db = get_db()
    classes = [r["class_grade"] for r in db.execute(
        "SELECT DISTINCT class_grade FROM members WHERE class_grade IS NOT NULL ORDER BY class_grade"
    ).fetchall()]
    exams   = Rs(db.execute("SELECT * FROM exams ORDER BY exam_date DESC").fetchall())
    report  = []
    if ef:
        q = "SELECT r.*,m.name,m.class_grade,e.exam_name,e.subject,e.total_marks FROM results r JOIN members m ON r.roll_no=m.roll_no JOIN exams e ON r.exam_id=e.id WHERE r.exam_id=?"
        p = [ef]
        if cf: q += " AND m.class_grade=?"; p.append(cf)
        report = Rs(db.execute(q + " ORDER BY r.marks DESC", p).fetchall())
    db.close()
    return render_template("admin/result_report.html",
        report=report, classes=classes, exams=exams,
        class_filter=cf, exam_filter=ef)

@app.route("/admin/result-card/<roll_no>/<int:exam_id>")
def result_card(roll_no, exam_id):
    db      = get_db()
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll_no,)).fetchone())
    exam    = R(db.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone())
    result  = R(db.execute("SELECT * FROM results WHERE roll_no=? AND exam_id=?", (roll_no, exam_id)).fetchone())
    db.close()
    pct = int(result["marks"] / exam["total_marks"] * 100) if result and exam and exam["total_marks"] else 0
    return render_template("result_card.html",
        student=student, exam=exam, result=result, settings=settings(),
        pct=pct, print_date=datetime.now().strftime("%d-%m-%Y"))

# ── Teachers ──
@app.route("/admin/teachers")
def admin_teachers():
    if not session.get("admin"):
        return redirect("/admin/login")
    s  = request.args.get("search","")
    db = get_db()
    q  = "SELECT * FROM teachers WHERE 1=1"
    p  = []
    if s: q += " AND (name LIKE ? OR employee_id LIKE ? OR subject LIKE ?)"; p += [f"%{s}%"]*3
    teachers     = Rs(db.execute(q + " ORDER BY name", p).fetchall())
    today_present = db.execute("SELECT COUNT(*) FROM teacher_attendance WHERE date=?",
                               (date.today().strftime("%Y-%m-%d"),)).fetchone()[0]
    db.close()
    return render_template("admin/teachers.html",
        teachers=teachers, today_present=today_present, total=len(teachers), search=s)

@app.route("/admin/teachers/add", methods=["GET", "POST"])
def admin_add_teacher():
    if not session.get("admin"):
        return redirect("/admin/login")
    if request.method == "POST":
        f = request.files.get("photo"); pb = eb = None
        if f and f.filename:
            pb = f.read()
            if FACE_ON:
                try:
                    img = Image.open(io.BytesIO(pb)).convert("RGB")
                    arr = __import__("numpy").array(img)
                    locs = face_recognition.face_locations(arr)
                    if locs:
                        e = face_recognition.face_encodings(arr, locs)
                        if e: eb = pickle.dumps(e[0])
                except: pass
        db = get_db()
        if db.execute("SELECT 1 FROM teachers WHERE employee_id=?", (request.form["employee_id"],)).fetchone():
            flash("Employee ID exists!", "error"); db.close()
            return render_template("admin/add_teacher.html")
        db.execute("""INSERT INTO teachers
            (employee_id,name,subject,class_grade,phone,email,password,salary,join_date,photo,face_encoding)
            VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
            (request.form["employee_id"], request.form["name"],
             request.form.get("subject",""), request.form.get("class_grade",""),
             request.form.get("phone",""), request.form.get("email",""),
             hp(request.form["password"]),
             request.form.get("salary",0) or 0,
             request.form.get("join_date") or None, pb, eb))
        db.commit(); db.close()
        flash(f"✔ {request.form['name']} added!", "success")
        return redirect("/admin/teachers")
    return render_template("admin/add_teacher.html")

@app.route("/admin/teachers/edit/<int:tid>", methods=["GET", "POST"])
def admin_edit_teacher(tid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        f = request.files.get("photo")
        if f and f.filename:
            pb = f.read(); eb = None
            if FACE_ON:
                try:
                    img = Image.open(io.BytesIO(pb)).convert("RGB")
                    arr = __import__("numpy").array(img)
                    locs = face_recognition.face_locations(arr)
                    if locs:
                        e = face_recognition.face_encodings(arr, locs)
                        if e: eb = pickle.dumps(e[0])
                except: pass
            db.execute("""UPDATE teachers SET name=?,subject=?,class_grade=?,phone=?,
                email=?,salary=?,status=?,photo=?,face_encoding=? WHERE id=?""",
                (request.form["name"], request.form.get("subject",""),
                 request.form.get("class_grade",""), request.form.get("phone",""),
                 request.form.get("email",""), request.form.get("salary",0) or 0,
                 request.form.get("status","Active"), pb, eb, tid))
        else:
            db.execute("""UPDATE teachers SET name=?,subject=?,class_grade=?,
                phone=?,email=?,salary=?,status=? WHERE id=?""",
                (request.form["name"], request.form.get("subject",""),
                 request.form.get("class_grade",""), request.form.get("phone",""),
                 request.form.get("email",""), request.form.get("salary",0) or 0,
                 request.form.get("status","Active"), tid))
        if request.form.get("new_password"):
            db.execute("UPDATE teachers SET password=? WHERE id=?",
                       (hp(request.form["new_password"]), tid))
        db.commit(); flash("Updated!", "success"); db.close()
        return redirect("/admin/teachers")
    teacher = R(db.execute("SELECT * FROM teachers WHERE id=?", (tid,)).fetchone())
    db.close()
    return render_template("admin/edit_teacher.html", teacher=teacher)

@app.route("/admin/teachers/delete/<int:tid>")
def admin_delete_teacher(tid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    t  = R(db.execute("SELECT employee_id FROM teachers WHERE id=?", (tid,)).fetchone())
    if t:
        for tbl in ["salary_records","teacher_attendance","leave_requests"]:
            db.execute(f"DELETE FROM {tbl} WHERE employee_id=?", (t["employee_id"],))
    db.execute("DELETE FROM teachers WHERE id=?", (tid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/teachers")

@app.route("/teacher/photo/<employee_id>")
def teacher_photo(employee_id):
    db  = get_db()
    row = db.execute("SELECT photo FROM teachers WHERE employee_id=?", (employee_id,)).fetchone()
    db.close()
    if row and row["photo"]: return Response(row["photo"], mimetype="image/jpeg")
    return "", 404

# ── Teacher Attendance ──
@app.route("/admin/teacher-attendance")
def admin_teacher_attendance():
    if not session.get("admin"):
        return redirect("/admin/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    db = get_db()
    records = Rs(db.execute(
        "SELECT ta.*,t.name,t.subject FROM teacher_attendance ta JOIN teachers t ON ta.employee_id=t.employee_id WHERE ta.date=? ORDER BY t.name",
        (sd,)).fetchall())
    absent  = Rs(db.execute(
        "SELECT employee_id,name,subject FROM teachers WHERE status='Active' AND employee_id NOT IN (SELECT employee_id FROM teacher_attendance WHERE date=?) ORDER BY name",
        (sd,)).fetchall())
    db.close()
    return render_template("admin/teacher_attendance.html",
        records=records, absent=absent, selected_date=sd)

@app.route("/admin/teacher-attendance/report")
def admin_teacher_attendance_report():
    if not session.get("admin"):
        return redirect("/admin/login")
    month  = request.args.get("month", date.today().strftime("%Y-%m"))
    db     = get_db()
    report = Rs(db.execute(
        "SELECT t.employee_id,t.name,t.subject,t.class_grade,COUNT(ta.id) as total_present FROM teachers t LEFT JOIN teacher_attendance ta ON t.employee_id=ta.employee_id AND ta.date LIKE ? WHERE t.status='Active' GROUP BY t.employee_id,t.name,t.subject,t.class_grade ORDER BY t.name",
        (month + "%",)).fetchall())
    db.close()
    return render_template("admin/teacher_attendance_report.html",
        report=report, selected_month=month)

@app.route("/admin/teacher-attendance/excel")
def teacher_attendance_excel():
    if not session.get("admin"):
        return redirect("/admin/login")
    month  = request.args.get("month", date.today().strftime("%Y-%m"))
    db     = get_db()
    report = Rs(db.execute(
        "SELECT t.employee_id,t.name,t.subject,COUNT(ta.id) as total_present FROM teachers t LEFT JOIN teacher_attendance ta ON t.employee_id=ta.employee_id AND ta.date LIKE ? GROUP BY t.employee_id,t.name,t.subject ORDER BY t.name",
        (month + "%",)).fetchall())
    db.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"T-Att {month}"
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1E293B")
    bd = Border(left=Side(style="thin",color="E2E8F0"), right=Side(style="thin",color="E2E8F0"),
                top=Side(style="thin",color="E2E8F0"), bottom=Side(style="thin",color="E2E8F0"))
    ws.merge_cells("A1:D1"); ws["A1"] = f"Teacher Attendance — {month}"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col, h in enumerate(["Employee ID","Name","Subject","Days Present"], 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal="center"); c.border = bd
    for i, r in enumerate(report, 1):
        for col, val in enumerate([r["employee_id"],r["name"],r["subject"],r["total_present"]], 1):
            c = ws.cell(row=i+2, column=col, value=val)
            c.fill = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF"); c.border = bd
    for col, w in [(1,16),(2,28),(3,20),(4,16)]: ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"t_att_{month}.xlsx", as_attachment=True)

# ── Salary ──
@app.route("/admin/salary")
def admin_salary():
    if not session.get("admin"):
        return redirect("/admin/login")
    month    = request.args.get("month", date.today().strftime("%Y-%m"))
    db       = get_db()
    teachers = Rs(db.execute("SELECT * FROM teachers ORDER BY name").fetchall())
    for t in teachers:
        sal = R(db.execute("SELECT * FROM salary_records WHERE employee_id=? AND month=? LIMIT 1",
                            (t["employee_id"], month)).fetchone())
        t["net_salary"] = sal["net_salary"] if sal else None
        t["is_paid"]    = sal["paid"]       if sal else None
        t["salary_id"]  = sal["id"]         if sal else None
    paid_total = db.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=1", (month,)).fetchone()[0]
    due_total  = db.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=0", (month,)).fetchone()[0]
    db.close()
    return render_template("admin/salary.html",
        teachers=teachers, selected_month=month,
        paid_total=paid_total, due_total=due_total)

@app.route("/admin/salary/add/<employee_id>", methods=["GET", "POST"])
def admin_add_salary(employee_id):
    if not session.get("admin"):
        return redirect("/admin/login")
    db      = get_db()
    teacher = R(db.execute("SELECT * FROM teachers WHERE employee_id=?", (employee_id,)).fetchone())
    if not teacher:
        flash("Not found!", "error"); db.close(); return redirect("/admin/salary")
    if request.method == "POST":
        basic     = int(request.form.get("basic",0) or 0)
        allowance = int(request.form.get("allowance",0) or 0)
        deduction = int(request.form.get("deduction",0) or 0)
        net       = basic + allowance - deduction
        month     = request.form["month"]
        remarks   = request.form.get("remarks","")
        ex = R(db.execute("SELECT id FROM salary_records WHERE employee_id=? AND month=?",
                           (employee_id, month)).fetchone())
        if ex:
            db.execute("UPDATE salary_records SET basic=?,allowance=?,deduction=?,net_salary=?,remarks=? WHERE id=?",
                       (basic, allowance, deduction, net, remarks, ex["id"]))
        else:
            db.execute("INSERT INTO salary_records(employee_id,month,basic,allowance,deduction,net_salary,remarks) VALUES(?,?,?,?,?,?,?)",
                       (employee_id, month, basic, allowance, deduction, net, remarks))
        db.commit(); flash("Saved!", "success"); db.close()
        return redirect("/admin/salary")
    db.close()
    return render_template("admin/add_salary.html",
        teacher=teacher, today_month=date.today().strftime("%Y-%m"))

@app.route("/admin/salary/pay/<int:sid>")
def admin_pay_salary(sid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("UPDATE salary_records SET paid=1,paid_date=? WHERE id=?",
               (date.today().strftime("%Y-%m-%d"), sid))
    db.commit(); db.close(); flash("Paid!", "success")
    return redirect("/admin/salary")

@app.route("/admin/salary/excel")
def salary_excel():
    if not session.get("admin"):
        return redirect("/admin/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    db    = get_db()
    data  = Rs(db.execute(
        "SELECT t.name,t.employee_id,t.subject,IFNULL(sr.basic,0) as basic,IFNULL(sr.allowance,0) as allowance,IFNULL(sr.deduction,0) as deduction,IFNULL(sr.net_salary,0) as net_salary,IFNULL(sr.paid,0) as paid,sr.paid_date,sr.remarks FROM teachers t LEFT JOIN salary_records sr ON t.employee_id=sr.employee_id AND sr.month=? ORDER BY t.name",
        (month,)).fetchall())
    db.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Salary {month}"
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="1E293B")
    bd = Border(left=Side(style="thin",color="E2E8F0"), right=Side(style="thin",color="E2E8F0"),
                top=Side(style="thin",color="E2E8F0"), bottom=Side(style="thin",color="E2E8F0"))
    ws.merge_cells("A1:J1"); ws["A1"] = f"Salary — {month}"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col, h in enumerate(["Emp ID","Name","Subject","Basic","Allowance","Deduction","Net","Status","Paid Date","Remarks"], 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal="center"); c.border = bd
    for i, r in enumerate(data, 1):
        pf = PatternFill("solid", fgColor="D1FAE5" if r.get("paid") else "FEE2E2")
        for col, val in enumerate([r["employee_id"],r["name"],r["subject"],r["basic"],r["allowance"],
            r["deduction"],r["net_salary"],"PAID" if r.get("paid") else "UNPAID",
            str(r["paid_date"]) if r.get("paid_date") else "",r.get("remarks","")], 1):
            c = ws.cell(row=i+2, column=col, value=val)
            if col in [4,5,6,7]: c.fill = pf
            c.border = bd
    for col, w in [(1,14),(2,25),(3,18),(4,12),(5,14),(6,14),(7,14),(8,10),(9,14),(10,20)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"salary_{month}.xlsx", as_attachment=True)

# ── Expenses ──
@app.route("/admin/expenses", methods=["GET", "POST"])
def admin_expenses():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        db.execute("INSERT INTO expenses(title,category,amount,expense_date,paid_to,remarks) VALUES(?,?,?,?,?,?)",
                   (request.form["title"], request.form["category"], request.form["amount"],
                    request.form["expense_date"], request.form.get("paid_to",""), request.form.get("remarks","")))
        db.commit(); flash("Expense added!", "success")
    month      = request.args.get("month", date.today().strftime("%Y-%m"))
    cat        = request.args.get("category","")
    q          = "SELECT * FROM expenses WHERE strftime('%Y-%m',expense_date)=?"
    p          = [month]
    if cat: q += " AND category=?"; p.append(cat)
    expenses   = Rs(db.execute(q + " ORDER BY expense_date DESC", p).fetchall())
    total      = db.execute("SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=?", (month,)).fetchone()[0]
    categories = [r["category"] for r in db.execute("SELECT DISTINCT category FROM expenses ORDER BY category").fetchall()]
    db.close()
    return render_template("admin/expenses.html",
        expenses=expenses, total=total, categories=categories,
        selected_month=month, cat_filter=cat)

@app.route("/admin/expenses/delete/<int:eid>")
def admin_delete_expense(eid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("DELETE FROM expenses WHERE id=?", (eid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/expenses")

@app.route("/admin/expenses/excel")
def expenses_excel():
    if not session.get("admin"):
        return redirect("/admin/login")
    month    = request.args.get("month", date.today().strftime("%Y-%m"))
    db       = get_db()
    expenses = Rs(db.execute(
        "SELECT * FROM expenses WHERE strftime('%Y-%m',expense_date)=? ORDER BY expense_date", (month,)
    ).fetchall()); db.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"Expenses {month}"
    hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor="DC2626")
    bd = Border(left=Side(style="thin",color="E2E8F0"), right=Side(style="thin",color="E2E8F0"),
                top=Side(style="thin",color="E2E8F0"), bottom=Side(style="thin",color="E2E8F0"))
    ws.merge_cells("A1:G1"); ws["A1"] = f"Expenses — {month}"
    ws["A1"].font = Font(bold=True, size=14); ws["A1"].alignment = Alignment(horizontal="center")
    for col, h in enumerate(["#","Title","Category","Amount","Date","Paid To","Remarks"], 1):
        c = ws.cell(row=2, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal="center"); c.border = bd
    for i, e in enumerate(expenses, 1):
        for col, val in enumerate([i,e["title"],e["category"],e["amount"],
            str(e["expense_date"]),e.get("paid_to",""),e.get("remarks","")], 1):
            c = ws.cell(row=i+2, column=col, value=val)
            c.fill = PatternFill("solid", fgColor="F8FAFC" if i%2==0 else "FFFFFF"); c.border = bd
    for col, w in [(1,5),(2,35),(3,18),(4,12),(5,14),(6,20),(7,25)]:
        ws.column_dimensions[chr(64+col)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        download_name=f"expenses_{month}.xlsx", as_attachment=True)

# ── Notices ──
@app.route("/admin/notices", methods=["GET", "POST"])
def admin_notices():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        db.execute("INSERT INTO notices(title,message,target) VALUES(?,?,?)",
                   (request.form["title"], request.form["message"], request.form["target"]))
        db.commit(); flash("Posted!", "success")
    notices = Rs(db.execute("SELECT * FROM notices ORDER BY created_at DESC").fetchall())
    db.close()
    return render_template("admin/notices.html", notices=notices)

@app.route("/admin/notices/delete/<int:nid>")
def admin_delete_notice(nid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("DELETE FROM notices WHERE id=?", (nid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/notices")

# ── Complaints ──
@app.route("/admin/complaints")
def admin_complaints():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    complaints = Rs(db.execute(
        "SELECT c.*,p.father_name,p.phone,m.name as student_name FROM complaints c JOIN parents p ON c.parent_id=p.id JOIN members m ON p.student_roll=m.roll_no ORDER BY c.created_at DESC"
    ).fetchall())
    db.close()
    return render_template("admin/complaints.html", complaints=complaints)

@app.route("/admin/complaints/reply/<int:cid>", methods=["POST"])
def admin_reply_complaint(cid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("UPDATE complaints SET reply=?,status='Replied' WHERE id=?",
               (request.form["reply"], cid))
    db.commit(); db.close(); flash("Replied!", "success")
    return redirect("/admin/complaints")

# ── Parents ──
@app.route("/admin/parents", methods=["GET", "POST"])
def admin_parents():
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    if request.method == "POST":
        db.execute("INSERT INTO parents(father_name,phone,password,student_roll) VALUES(?,?,?,?)",
                   (request.form["father_name"], request.form["phone"],
                    hp(request.form["password"]), request.form["student_roll"]))
        db.commit(); flash("Created!", "success")
    parents  = Rs(db.execute(
        "SELECT p.*,m.name as student_name,m.class_grade FROM parents p JOIN members m ON p.student_roll=m.roll_no ORDER BY m.class_grade,m.name"
    ).fetchall())
    students = Rs(db.execute(
        "SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY name"
    ).fetchall())
    db.close()
    return render_template("admin/parents.html", parents=parents, students=students)

@app.route("/admin/parent/delete/<int:pid>")
def admin_delete_parent(pid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("DELETE FROM complaints WHERE parent_id=?", (pid,))
    db.execute("DELETE FROM parents WHERE id=?", (pid,))
    db.commit(); db.close(); flash("Deleted!", "success")
    return redirect("/admin/parents")

# ── Leave Admin ──
@app.route("/admin/leaves")
def admin_leaves():
    if not session.get("admin"):
        return redirect("/admin/login")
    sf = request.args.get("status","all")
    db = get_db()
    q  = "SELECT lr.*,t.name,t.subject,t.class_grade FROM leave_requests lr JOIN teachers t ON lr.employee_id=t.employee_id WHERE 1=1"
    p  = []
    if sf == "pending":  q += " AND lr.status='Pending'"
    elif sf == "approved": q += " AND lr.status='Approved'"
    elif sf == "rejected": q += " AND lr.status='Rejected'"
    leaves        = Rs(db.execute(q + " ORDER BY lr.created_at DESC", p).fetchall())
    pending_count = db.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'").fetchone()[0]
    db.close()
    return render_template("admin/leaves.html",
        leaves=leaves, pending_count=pending_count, status_filter=sf)

@app.route("/admin/leaves/approve/<int:lid>")
def admin_approve_leave(lid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("UPDATE leave_requests SET status='Approved',approved_by='Admin',approved_at=datetime('now') WHERE id=?", (lid,))
    db.commit(); db.close(); flash("Approved!", "success")
    return redirect("/admin/leaves")

@app.route("/admin/leaves/reject/<int:lid>")
def admin_reject_leave(lid):
    if not session.get("admin"):
        return redirect("/admin/login")
    db = get_db()
    db.execute("UPDATE leave_requests SET status='Rejected',approved_by='Admin',approved_at=datetime('now') WHERE id=?", (lid,))
    db.commit(); db.close(); flash("Rejected!", "success")
    return redirect("/admin/leaves")

# ── Student Monthly Report ──
@app.route("/admin/student-monthly-report")
def admin_student_monthly_report():
    if not session.get("admin"):
        return redirect("/admin/login")
    rn    = request.args.get("roll_no","")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    db    = get_db()
    students   = Rs(db.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' ORDER BY class_grade,name").fetchall())
    student    = records = fee_status = results = None
    total_days = 0
    if rn:
        student    = R(db.execute("SELECT * FROM members WHERE roll_no=?", (rn,)).fetchone())
        records    = Rs(db.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date", (rn, month+"%")).fetchall())
        total_days = len(records)
        fee_status = Rs(db.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date", (rn,)).fetchall())
        results    = Rs(db.execute(
            "SELECT r.*,e.exam_name,e.subject,e.total_marks FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=? AND e.exam_date LIKE ? ORDER BY e.exam_date",
            (rn, month+"%")).fetchall())
    db.close()
    return render_template("admin/student_monthly_report.html",
        students=students, student=student, records=records or [],
        total_days=total_days, fee_status=fee_status or [],
        results=results or [], selected_roll=rn, selected_month=month)

# ══════════════════════════════════════════
#  PRINCIPAL
# ══════════════════════════════════════════
@app.route("/principal/login", methods=["GET", "POST"])
def principal_login():
    if request.method == "POST":
        db = get_db()
        p  = R(db.execute("SELECT * FROM principal WHERE username=? AND password=?",
                           (request.form["username"], hp(request.form["password"]))).fetchone())
        db.close()
        if p:
            session["principal_id"]   = p["id"]
            session["principal_name"] = p["name"]
            return redirect("/principal/dashboard")
        flash("Wrong credentials!", "error")
    return render_template("principal/login.html")

@app.route("/principal/logout")
def principal_logout():
    session.pop("principal_id", None); session.pop("principal_name", None)
    return redirect("/")

@app.route("/principal/dashboard")
def principal_dashboard():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    db    = get_db()
    today = date.today().strftime("%Y-%m-%d")
    data  = {
        "total_students":  db.execute("SELECT COUNT(*) FROM members WHERE role='Student'").fetchone()[0],
        "total_teachers":  db.execute("SELECT COUNT(*) FROM teachers WHERE status='Active'").fetchone()[0],
        "today_students":  db.execute("SELECT COUNT(*) FROM attendance WHERE date=?", (today,)).fetchone()[0],
        "today_teachers":  db.execute("SELECT COUNT(*) FROM teacher_attendance WHERE date=?", (today,)).fetchone()[0],
        "pending_leaves":  db.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'").fetchone()[0],
        "leave_requests":  Rs(db.execute(
            "SELECT lr.*,t.name,t.subject FROM leave_requests lr JOIN teachers t ON lr.employee_id=t.employee_id WHERE lr.status='Pending' ORDER BY lr.created_at DESC"
        ).fetchall()),
        "recent_attendance": Rs(db.execute(
            "SELECT a.*,m.name,m.class_grade FROM attendance a JOIN members m ON a.roll_no=m.roll_no WHERE a.date=? ORDER BY a.in_time DESC LIMIT 10",
            (today,)).fetchall()),
        "teacher_attendance": Rs(db.execute(
            "SELECT ta.*,t.name,t.subject FROM teacher_attendance ta JOIN teachers t ON ta.employee_id=t.employee_id WHERE ta.date=? ORDER BY ta.in_time DESC",
            (today,)).fetchall()),
        "principal_name": session["principal_name"],
        "today": today
    }
    db.close()
    return render_template("principal/dashboard.html", **data)

@app.route("/principal/leaves")
def principal_leaves():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    sf = request.args.get("status","all")
    db = get_db()
    q  = "SELECT lr.*,t.name,t.subject,t.class_grade FROM leave_requests lr JOIN teachers t ON lr.employee_id=t.employee_id WHERE 1=1"
    p  = []
    if sf == "pending":  q += " AND lr.status='Pending'"
    elif sf == "approved": q += " AND lr.status='Approved'"
    elif sf == "rejected": q += " AND lr.status='Rejected'"
    leaves        = Rs(db.execute(q + " ORDER BY lr.created_at DESC", p).fetchall())
    pending_count = db.execute("SELECT COUNT(*) FROM leave_requests WHERE status='Pending'").fetchone()[0]
    db.close()
    return render_template("principal/leaves.html",
        leaves=leaves, pending_count=pending_count, status_filter=sf)

@app.route("/principal/leaves/approve/<int:lid>")
def principal_approve_leave(lid):
    if not session.get("principal_id"):
        return redirect("/principal/login")
    db = get_db()
    db.execute("UPDATE leave_requests SET status='Approved',approved_by=?,approved_at=datetime('now') WHERE id=?",
               (session["principal_name"], lid))
    db.commit(); db.close(); flash("Approved!", "success")
    return redirect("/principal/leaves")

@app.route("/principal/leaves/reject/<int:lid>")
def principal_reject_leave(lid):
    if not session.get("principal_id"):
        return redirect("/principal/login")
    db = get_db()
    db.execute("UPDATE leave_requests SET status='Rejected',approved_by=?,approved_at=datetime('now') WHERE id=?",
               (session["principal_name"], lid))
    db.commit(); db.close(); flash("Rejected!", "success")
    return redirect("/principal/leaves")

@app.route("/principal/attendance")
def principal_attendance():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    sd = request.args.get("date", date.today().strftime("%Y-%m-%d"))
    db = get_db()
    data = {
        "student_att":    Rs(db.execute("SELECT a.*,m.name,m.class_grade FROM attendance a JOIN members m ON a.roll_no=m.roll_no WHERE a.date=? ORDER BY m.class_grade,m.name", (sd,)).fetchall()),
        "teacher_att":    Rs(db.execute("SELECT ta.*,t.name,t.subject FROM teacher_attendance ta JOIN teachers t ON ta.employee_id=t.employee_id WHERE ta.date=? ORDER BY t.name", (sd,)).fetchall()),
        "absent_students":Rs(db.execute("SELECT roll_no,name,class_grade FROM members WHERE role='Student' AND roll_no NOT IN (SELECT roll_no FROM attendance WHERE date=?) ORDER BY class_grade,name", (sd,)).fetchall()),
        "absent_teachers":Rs(db.execute("SELECT employee_id,name,subject FROM teachers WHERE status='Active' AND employee_id NOT IN (SELECT employee_id FROM teacher_attendance WHERE date=?) ORDER BY name", (sd,)).fetchall()),
        "selected_date":  sd,
        "principal_name": session["principal_name"]
    }
    db.close()
    return render_template("principal/attendance.html", **data)

@app.route("/principal/reports")
def principal_reports():
    if not session.get("principal_id"):
        return redirect("/principal/login")
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    today = date.today().strftime("%Y-%m-%d")
    db    = get_db()
    data  = {
        "fee_collected": db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=1 AND strftime('%Y-%m',paid_date)=?", (month,)).fetchone()[0],
        "fee_pending":   db.execute("SELECT IFNULL(SUM(amount),0) FROM fees WHERE paid=0").fetchone()[0],
        "salary_paid":   db.execute("SELECT IFNULL(SUM(net_salary),0) FROM salary_records WHERE month=? AND paid=1", (month,)).fetchone()[0],
        "expenses":      db.execute("SELECT IFNULL(SUM(amount),0) FROM expenses WHERE strftime('%Y-%m',expense_date)=?", (month,)).fetchone()[0],
        "class_report":  Rs(db.execute(
            "SELECT m.class_grade,COUNT(m.roll_no) as total_students,COUNT(a.roll_no) as present_today FROM members m LEFT JOIN attendance a ON m.roll_no=a.roll_no AND a.date=? WHERE m.role='Student' GROUP BY m.class_grade ORDER BY m.class_grade",
            (today,)).fetchall()),
        "selected_month": month,
        "principal_name": session["principal_name"]
    }
    db.close()
    return render_template("principal/reports.html", **data)

# ══════════════════════════════════════════
#  TEACHER PORTAL
# ══════════════════════════════════════════
@app.route("/teacher/login", methods=["GET", "POST"])
def teacher_login():
    if request.method == "POST":
        db = get_db()
        t  = R(db.execute("SELECT * FROM teachers WHERE employee_id=? AND password=?",
                           (request.form["employee_id"], hp(request.form["password"]))).fetchone())
        db.close()
        if t:
            session["teacher_id"]   = t["id"]
            session["teacher_name"] = t["name"]
            session["employee_id"]  = t["employee_id"]
            session["class_grade"]  = t["class_grade"]
            return redirect("/teacher/dashboard")
        flash("Wrong ID or password!", "error")
    return render_template("teacher/login.html")

@app.route("/teacher/logout")
def teacher_logout():
    for k in ["teacher_id","teacher_name","employee_id","class_grade"]:
        session.pop(k, None)
    return redirect("/")

@app.route("/teacher/dashboard")
def teacher_dashboard():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    eid   = session["employee_id"]
    today = date.today().strftime("%Y-%m-%d")
    mp    = date.today().strftime("%Y-%m")
    db    = get_db()
    teacher      = R(db.execute("SELECT * FROM teachers WHERE employee_id=?", (eid,)).fetchone())
    today_att    = R(db.execute("SELECT * FROM teacher_attendance WHERE employee_id=? AND date=?", (eid, today)).fetchone())
    month_present= db.execute("SELECT COUNT(*) FROM teacher_attendance WHERE employee_id=? AND date LIKE ?", (eid, mp+"%")).fetchone()[0]
    salary_records=Rs(db.execute("SELECT * FROM salary_records WHERE employee_id=? ORDER BY month DESC LIMIT 6", (eid,)).fetchall())
    notices      = Rs(db.execute("SELECT * FROM notices WHERE target='All' OR target='Teachers' ORDER BY created_at DESC LIMIT 5").fetchall())
    exams_count  = db.execute("SELECT COUNT(*) FROM exams WHERE class_grade=?", (teacher["class_grade"],)).fetchone()[0]
    recent_exams = Rs(db.execute("SELECT * FROM exams WHERE class_grade=? ORDER BY exam_date DESC LIMIT 4", (teacher["class_grade"],)).fetchall())
    leave_count  = db.execute("SELECT COUNT(*) FROM leave_requests WHERE employee_id=? AND status='Approved'", (eid,)).fetchone()[0]
    leaves       = Rs(db.execute("SELECT * FROM leave_requests WHERE employee_id=? ORDER BY created_at DESC", (eid,)).fetchall())
    db.close()
    return render_template("teacher/dashboard.html",
        teacher=teacher, today_att=today_att, month_present=month_present,
        salary_records=salary_records, notices=notices, recent_exams=recent_exams,
        exams_count=exams_count, leave_count=leave_count, leaves=leaves,
        teacher_name=session["teacher_name"])

@app.route("/teacher/attendance")
def teacher_attendance():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    eid   = session["employee_id"]
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    db    = get_db()
    records    = Rs(db.execute("SELECT * FROM teacher_attendance WHERE employee_id=? AND date LIKE ? ORDER BY date", (eid, month+"%")).fetchall())
    total_days = len(records)
    monthly    = Rs(db.execute("SELECT strftime('%Y-%m',date) as month,COUNT(*) as days_present FROM teacher_attendance WHERE employee_id=? GROUP BY strftime('%Y-%m',date) ORDER BY month DESC", (eid,)).fetchall())
    db.close()
    return render_template("teacher/attendance.html",
        records=records, total_days=total_days, selected_month=month,
        monthly_summary=monthly, teacher_name=session["teacher_name"])

@app.route("/teacher/salary")
def teacher_salary():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    eid = session["employee_id"]
    db  = get_db()
    records = Rs(db.execute("SELECT * FROM salary_records WHERE employee_id=? ORDER BY month DESC", (eid,)).fetchall())
    stats   = R(db.execute(
        "SELECT IFNULL(SUM(net_salary),0) as total_earned, IFNULL(SUM(CASE WHEN paid=1 THEN net_salary ELSE 0 END),0) as total_paid, IFNULL(SUM(CASE WHEN paid=0 THEN net_salary ELSE 0 END),0) as total_pending FROM salary_records WHERE employee_id=?",
        (eid,)).fetchone())
    db.close()
    return render_template("teacher/salary.html",
        records=records, stats=stats, teacher_name=session["teacher_name"])

@app.route("/teacher/notices")
def teacher_notices():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    db = get_db()
    notices = Rs(db.execute("SELECT * FROM notices WHERE target='All' OR target='Teachers' ORDER BY created_at DESC").fetchall())
    db.close()
    return render_template("teacher/notices.html",
        notices=notices, teacher_name=session["teacher_name"])

@app.route("/teacher/leave", methods=["GET", "POST"])
def teacher_leave():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    eid = session["employee_id"]
    db  = get_db()
    if request.method == "POST":
        ld = request.form["leave_date"]
        if db.execute("SELECT 1 FROM leave_requests WHERE employee_id=? AND leave_date=?", (eid, ld)).fetchone():
            flash("Already applied!", "error")
        else:
            db.execute("INSERT INTO leave_requests(employee_id,leave_date,reason) VALUES(?,?,?)",
                       (eid, ld, request.form["reason"]))
            db.commit(); flash("Submitted!", "success")
    leaves = Rs(db.execute("SELECT * FROM leave_requests WHERE employee_id=? ORDER BY created_at DESC", (eid,)).fetchall())
    stats  = R(db.execute(
        "SELECT SUM(CASE WHEN status='Approved' THEN 1 ELSE 0 END) as approved, SUM(CASE WHEN status='Pending' THEN 1 ELSE 0 END) as pending, SUM(CASE WHEN status='Rejected' THEN 1 ELSE 0 END) as rejected FROM leave_requests WHERE employee_id=?",
        (eid,)).fetchone()) or {"approved":0,"pending":0,"rejected":0}
    db.close()
    return render_template("teacher/leave.html",
        leaves=leaves, stats=stats, teacher_name=session["teacher_name"])

@app.route("/teacher/exams")
def teacher_exams():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    db      = get_db()
    teacher = R(db.execute("SELECT * FROM teachers WHERE employee_id=?", (session["employee_id"],)).fetchone())
    exams   = Rs(db.execute("SELECT * FROM exams WHERE class_grade=? ORDER BY exam_date DESC", (teacher["class_grade"],)).fetchall())
    db.close()
    return render_template("teacher/exams.html",
        exams=exams, teacher=teacher, teacher_name=session["teacher_name"])

@app.route("/teacher/exams/add", methods=["GET", "POST"])
def teacher_add_exam():
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    db      = get_db()
    teacher = R(db.execute("SELECT * FROM teachers WHERE employee_id=?", (session["employee_id"],)).fetchone())
    if request.method == "POST":
        db.execute("INSERT INTO exams(exam_name,class_grade,subject,total_marks,exam_date) VALUES(?,?,?,?,?)",
                   (request.form["exam_name"], teacher["class_grade"],
                    request.form["subject"], request.form["total_marks"], request.form["exam_date"]))
        db.commit(); flash("Created!", "success"); db.close()
        return redirect("/teacher/exams")
    db.close()
    return render_template("teacher/add_exam.html",
        teacher=teacher, teacher_name=session["teacher_name"])

@app.route("/teacher/results/<int:exam_id>", methods=["GET", "POST"])
def teacher_results(exam_id):
    if not session.get("teacher_id"):
        return redirect("/teacher/login")
    db   = get_db()
    exam = R(db.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone())
    if not exam:
        flash("Not found!", "error"); db.close(); return redirect("/teacher/exams")
    if request.method == "POST":
        db.execute("DELETE FROM results WHERE exam_id=?", (exam_id,))
        for rn, mk, rm in zip(request.form.getlist("roll_no"),
                               request.form.getlist("marks"),
                               request.form.getlist("remarks")):
            mk = int(mk) if mk else 0
            gr, _ = grade(mk, exam["total_marks"])
            db.execute("INSERT INTO results(roll_no,exam_id,marks,grade,remarks) VALUES(?,?,?,?,?)",
                       (rn, exam_id, mk, gr, rm or ""))
        db.commit(); flash("Saved!", "success"); db.close()
        return redirect(f"/teacher/results/{exam_id}")
    students = Rs(db.execute(
        "SELECT m.roll_no,m.name,r.marks,r.grade,r.remarks FROM members m LEFT JOIN results r ON m.roll_no=r.roll_no AND r.exam_id=? WHERE m.class_grade=? AND m.role='Student' ORDER BY m.name",
        (exam_id, exam["class_grade"])).fetchall())
    db.close()
    return render_template("teacher/results.html",
        exam=exam, students=students, teacher_name=session["teacher_name"])

# ══════════════════════════════════════════
#  PARENT PORTAL
# ══════════════════════════════════════════
@app.route("/parent/login", methods=["GET", "POST"])
def parent_login():
    if request.method == "POST":
        db = get_db()
        p  = R(db.execute("SELECT * FROM parents WHERE phone=? AND password=?",
                           (request.form["phone"], hp(request.form["password"]))).fetchone())
        db.close()
        if p:
            session["parent_id"]    = p["id"]
            session["parent_name"]  = p["father_name"]
            session["student_roll"] = p["student_roll"]
            return redirect("/parent/dashboard")
        flash("Wrong phone or password!", "error")
    return render_template("parent/login.html")

@app.route("/parent/logout")
def parent_logout():
    session.clear(); return redirect("/")

@app.route("/parent/dashboard")
def parent_dashboard():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    roll = session["student_roll"]
    mp   = date.today().strftime("%Y-%m")
    db   = get_db()
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll,)).fetchone())
    fees    = Rs(db.execute("SELECT * FROM fees WHERE roll_no=? ORDER BY paid,due_date LIMIT 5", (roll,)).fetchall())
    summary = R(db.execute(
        "SELECT IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as total_paid, IFNULL(SUM(CASE WHEN paid=0 THEN amount ELSE 0 END),0) as total_due FROM fees WHERE roll_no=?",
        (roll,)).fetchone())
    month_present = db.execute("SELECT COUNT(*) FROM attendance WHERE roll_no=? AND date LIKE ?", (roll, mp+"%")).fetchone()[0]
    notices = Rs(db.execute("SELECT * FROM notices WHERE target='All' OR target='Parents' ORDER BY created_at DESC LIMIT 3").fetchall())
    results = Rs(db.execute(
        "SELECT r.*,e.exam_name,e.subject,e.total_marks FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=? ORDER BY e.exam_date DESC LIMIT 3",
        (roll,)).fetchall())
    db.close()
    return render_template("parent/dashboard.html",
        student=student, fees=fees,
        total_paid=summary["total_paid"], total_due=summary["total_due"],
        month_present=month_present, parent_name=session["parent_name"],
        notices=notices, recent_results=results)

@app.route("/parent/fees")
def parent_fees():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    roll = session["student_roll"]
    db   = get_db()
    fees    = Rs(db.execute("SELECT f.*,m.name,m.class_grade FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE f.roll_no=? ORDER BY due_date DESC", (roll,)).fetchall())
    summary = R(db.execute("SELECT IFNULL(SUM(amount),0) as total_due,IFNULL(SUM(CASE WHEN paid=1 THEN amount ELSE 0 END),0) as paid_total FROM fees WHERE roll_no=?", (roll,)).fetchone())
    db.close()
    return render_template("parent/fees.html",
        fees=fees, summary=summary, parent_name=session["parent_name"])

@app.route("/parent/attendance")
def parent_attendance():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    roll  = session["student_roll"]
    month = request.args.get("month", date.today().strftime("%Y-%m"))
    db    = get_db()
    records    = Rs(db.execute("SELECT * FROM attendance WHERE roll_no=? AND date LIKE ? ORDER BY date", (roll, month+"%")).fetchall())
    total_days = len(records)
    monthly    = Rs(db.execute("SELECT strftime('%Y-%m',date) as month,COUNT(*) as days_present FROM attendance WHERE roll_no=? GROUP BY strftime('%Y-%m',date) ORDER BY month DESC", (roll,)).fetchall())
    db.close()
    return render_template("parent/attendance.html",
        records=records, total_days=total_days, selected_month=month,
        parent_name=session["parent_name"], monthly_summary=monthly)

@app.route("/parent/results")
def parent_results():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    roll = session["student_roll"]
    db   = get_db()
    results = Rs(db.execute(
        "SELECT r.*,e.exam_name,e.subject,e.total_marks,e.exam_date,e.class_grade FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=? ORDER BY e.exam_date DESC",
        (roll,)).fetchall())
    stats = R(db.execute(
        "SELECT COUNT(*) as total_exams, IFNULL(ROUND(AVG(CAST(r.marks AS FLOAT)/e.total_marks*100),1),0) as avg_pct, SUM(CASE WHEN r.grade IN ('A+','A') THEN 1 ELSE 0 END) as a_count, SUM(CASE WHEN r.grade='F' THEN 1 ELSE 0 END) as f_count FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=?",
        (roll,)).fetchone()) or {"total_exams":0,"avg_pct":0,"a_count":0,"f_count":0}
    monthly = Rs(db.execute(
        "SELECT strftime('%Y-%m',e.exam_date) as month,COUNT(*) as total_tests,ROUND(AVG(CAST(r.marks AS FLOAT)/e.total_marks*100),1) as avg_pct FROM results r JOIN exams e ON r.exam_id=e.id WHERE r.roll_no=? GROUP BY strftime('%Y-%m',e.exam_date) ORDER BY month DESC",
        (roll,)).fetchall())
    db.close()
    return render_template("parent/results.html",
        results=results, stats=stats, monthly_stats=monthly,
        parent_name=session["parent_name"])

@app.route("/parent/notices")
def parent_notices():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    db = get_db()
    notices = Rs(db.execute("SELECT * FROM notices WHERE target='All' OR target='Parents' ORDER BY created_at DESC").fetchall())
    db.close()
    return render_template("parent/notices.html",
        notices=notices, parent_name=session["parent_name"])

@app.route("/parent/complaint", methods=["GET", "POST"])
def parent_complaint():
    if not session.get("parent_id"):
        return redirect("/parent/login")
    db = get_db()
    if request.method == "POST":
        db.execute("INSERT INTO complaints(parent_id,subject,message) VALUES(?,?,?)",
                   (session["parent_id"], request.form["subject"], request.form["message"]))
        db.commit(); flash("Submitted!", "success")
    complaints = Rs(db.execute("SELECT * FROM complaints WHERE parent_id=? ORDER BY created_at DESC", (session["parent_id"],)).fetchall())
    db.close()
    return render_template("parent/complaint.html",
        complaints=complaints, parent_name=session["parent_name"])

@app.route("/parent/voucher/<int:fid>")
def parent_voucher(fid):
    if not session.get("parent_id"):
        return redirect("/parent/login")
    db  = get_db()
    fee = R(db.execute(
        "SELECT f.*,m.name,m.class_grade,m.roll_no FROM fees f JOIN members m ON f.roll_no=m.roll_no WHERE f.id=? AND f.roll_no=?",
        (fid, session["student_roll"])).fetchone())
    parent = R(db.execute("SELECT father_name,phone FROM parents WHERE student_roll=?", (session["student_roll"],)).fetchone())
    db.close()
    if not fee: return redirect("/parent/dashboard")
    return render_template("admin/voucher.html",
        fee=fee, parent=parent, settings=settings(),
        print_date=datetime.now().strftime("%d-%m-%Y %I:%M %p"),
        voucher_no=f"VCH-{fid:06d}")

@app.route("/parent/result-card/<int:exam_id>")
def parent_result_card(exam_id):
    if not session.get("parent_id"):
        return redirect("/parent/login")
    roll = session["student_roll"]
    db   = get_db()
    student = R(db.execute("SELECT * FROM members WHERE roll_no=?", (roll,)).fetchone())
    exam    = R(db.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone())
    result  = R(db.execute("SELECT * FROM results WHERE roll_no=? AND exam_id=?", (roll, exam_id)).fetchone())
    db.close()
    if not result: return redirect("/parent/results")
    pct = int(result["marks"] / exam["total_marks"] * 100) if exam and exam["total_marks"] else 0
    return render_template("result_card.html",
        student=student, exam=exam, result=result, settings=settings(),
        pct=pct, print_date=datetime.now().strftime("%d-%m-%Y"))

# ══════════════════════════════════════════
#  RUN
# ══════════════════════════════════════════
if __name__ == "__main__":
    # DB khud ban jayega agar nahi hai
    from init_db import init_database
    if not os.path.exists(DB_PATH):
        init_database()
    app.run(host="0.0.0.0", port=5000, debug=False, threaded=True)