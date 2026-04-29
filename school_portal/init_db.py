# init_db.py
import sqlite3
import hashlib

DB_PATH = "smart_school.db"

def hash_password(pw):
    return hashlib.sha256(pw.encode()).hexdigest()

def init_database():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    
    cur.execute("""CREATE TABLE IF NOT EXISTS school_settings (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        school_name TEXT DEFAULT 'Smart School System',
        address TEXT,
        phone TEXT,
        email TEXT,
        bank_name TEXT,
        account_no TEXT,
        account_title TEXT,
        branch_name TEXT,
        logo BLOB
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS members (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        roll_no TEXT UNIQUE NOT NULL,
        name TEXT NOT NULL,
        role TEXT DEFAULT 'Student',
        class_grade TEXT,
        photo BLOB,
        face_encoding BLOB,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS fees (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        roll_no TEXT,
        month TEXT,
        amount REAL DEFAULT 0,
        due_date TEXT,
        fee_type TEXT DEFAULT 'Tuition',
        paid INTEGER DEFAULT 0,
        paid_date TEXT,
        FOREIGN KEY(roll_no) REFERENCES members(roll_no)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        roll_no TEXT,
        date TEXT,
        in_time TEXT,
        out_time TEXT,
        duration TEXT,
        FOREIGN KEY(roll_no) REFERENCES members(roll_no)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS teachers (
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
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS teacher_attendance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id TEXT,
        date TEXT,
        in_time TEXT,
        out_time TEXT,
        duration TEXT,
        FOREIGN KEY(employee_id) REFERENCES teachers(employee_id)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS exams (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        exam_name TEXT,
        class_grade TEXT,
        subject TEXT,
        total_marks INTEGER DEFAULT 100,
        exam_date TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS results (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        roll_no TEXT,
        exam_id INTEGER,
        marks INTEGER DEFAULT 0,
        grade TEXT,
        remarks TEXT,
        FOREIGN KEY(roll_no) REFERENCES members(roll_no),
        FOREIGN KEY(exam_id) REFERENCES exams(id)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS parents (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        father_name TEXT,
        phone TEXT,
        password TEXT,
        student_roll TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(student_roll) REFERENCES members(roll_no)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS notices (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT,
        message TEXT,
        target TEXT DEFAULT 'All',
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS complaints (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        parent_id INTEGER,
        subject TEXT,
        message TEXT,
        reply TEXT,
        status TEXT DEFAULT 'Pending',
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(parent_id) REFERENCES parents(id)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS salary_records (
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
        FOREIGN KEY(employee_id) REFERENCES teachers(employee_id)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT,
        category TEXT,
        amount REAL DEFAULT 0,
        expense_date TEXT,
        paid_to TEXT,
        remarks TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS leave_requests (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        employee_id TEXT,
        leave_date TEXT,
        reason TEXT,
        status TEXT DEFAULT 'Pending',
        approved_by TEXT,
        approved_at TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(employee_id) REFERENCES teachers(employee_id)
    )""")
    
    cur.execute("""CREATE TABLE IF NOT EXISTS principal (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE,
        password TEXT,
        name TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    
    # ── Default Data ──
    cur.execute("SELECT COUNT(*) FROM school_settings")
    if cur.fetchone()[0] == 0:
        cur.execute("""INSERT INTO school_settings 
            (school_name, address, phone, email) 
            VALUES (?, ?, ?, ?)""",
            ("Smart School System", "Main Campus, City", 
             "0300-1234567", "info@school.com"))
    
    cur.execute("SELECT COUNT(*) FROM principal")
    if cur.fetchone()[0] == 0:
        cur.execute("""INSERT INTO principal (username, password, name) 
            VALUES (?, ?, ?)""",
            ("principal", hash_password("principal123"), "School Principal"))
    
    # Sample Teacher
    cur.execute("SELECT COUNT(*) FROM teachers")
    if cur.fetchone()[0] == 0:
        cur.execute("""INSERT INTO teachers 
            (employee_id, name, subject, class_grade, phone, password, salary, status) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            ("T001", "Demo Teacher", "Mathematics", "10",
             "0300-0000001", hash_password("teacher123"), 50000, "Active"))
    
    # Sample Student
    cur.execute("SELECT COUNT(*) FROM members")
    if cur.fetchone()[0] == 0:
        cur.execute("""INSERT INTO members 
            (roll_no, name, role, class_grade) 
            VALUES (?, ?, ?, ?)""",
            ("S001", "Demo Student", "Student", "10"))
    
    conn.commit()
    conn.close()
    
    print("=" * 50)
    print("✅  Database Ready: smart_school.db")
    print("=" * 50)
    print("🔐 Admin Login:")
    print("   URL      : /admin/login")
    print("   Username : admin")
    print("   Password : school123")
    print("-" * 50)
    print("🔐 Principal Login:")
    print("   URL      : /principal/login")
    print("   Username : principal")
    print("   Password : principal123")
    print("-" * 50)
    print("🔐 Teacher Login:")
    print("   URL      : /teacher/login")
    print("   Emp ID   : T001")
    print("   Password : teacher123")
    print("=" * 50)

if __name__ == "__main__":
    init_database()