# database.py  (PostgreSQL / Supabase version)
# ------------------------------------------------------------------
# Ye file Supabase ke asli schema (pg_dump, 15-Dec-2026) se banayi gayi hai.
# init_db() baar baar chalane se bhi koi nuqsan nahi: sab kuch IF NOT EXISTS
# ya "pehle check phir add" ke usool par hai.
# ------------------------------------------------------------------
import os
import hashlib
import psycopg2
import psycopg2.extras


# ========== DATABASE CONFIG ==========
# Sab settings environment variables se aati hain (Windows/Linux/hosting sab pe kaam karega).
# Supabase ke liye: DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD set karein
# (Session pooler wali details). Password kabhi code mein na likhein.

DB_CONFIG = {
    'host': os.environ.get('DB_HOST', 'localhost').strip(),
    'port': os.environ.get('DB_PORT', '5432').strip(),
    'dbname': os.environ.get('DB_NAME', 'shah_data').strip(),
    'user': os.environ.get('DB_USER', 'postgres').strip(),
    'password': os.environ.get('DB_PASSWORD', 'abdu'),
    'sslmode': os.environ.get('DB_SSLMODE', 'prefer').strip(),  # Supabase par 'require' bhi chal jata hai
}


def get_connection_string():
    """Backward-compatible helper (kept for reference), asal connection get_db() mein hoti hai."""
    return (
        f"host={DB_CONFIG['host']} port={DB_CONFIG['port']} "
        f"dbname={DB_CONFIG['dbname']} user={DB_CONFIG['user']} "
        f"password={DB_CONFIG['password']}"
    )


def get_db():
    try:
        conn = psycopg2.connect(
            host=DB_CONFIG['host'],
            port=DB_CONFIG['port'],
            dbname=DB_CONFIG['dbname'],
            user=DB_CONFIG['user'],
            password=DB_CONFIG['password'],
            sslmode=DB_CONFIG['sslmode'],
        )
        return conn
    except Exception as e:
        print(f"Database connection error: {e}")
        print("Please check:")
        print("1. PostgreSQL server is running")
        print(f"2. Host/Port sahi hai: {DB_CONFIG['host']}:{DB_CONFIG['port']}")
        print(f"3. Database '{DB_CONFIG['dbname']}' exists")
        print("4. psycopg2-binary installed hai (pip install psycopg2-binary)")
        print("5. DB_HOST / DB_PORT / DB_NAME / DB_USER / DB_PASSWORD env vars set hain")
        raise


def fetchall_dict(cursor):
    """Convert psycopg2 rows to list of dictionaries"""
    if cursor.description is None:
        return []
    columns = [column[0] for column in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def fetchone_dict(cursor):
    """Convert single psycopg2 row to dictionary"""
    row = cursor.fetchone()
    if row:
        columns = [column[0] for column in cursor.description]
        return dict(zip(columns, row))
    return None


def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()


# ==================================================================
# 1) TABLES  (sirf columns + primary key + CHECK; foreign keys / unique
#    neeche CONSTRAINTS mein hain taake table ka order masla na bane)
# ==================================================================
TABLES = [
    # schools
    """
    CREATE TABLE IF NOT EXISTS schools (
        id SERIAL PRIMARY KEY,
        name VARCHAR(200) NOT NULL,
        address VARCHAR(500),
        phone VARCHAR(50),
        email VARCHAR(100),
        logo VARCHAR(255),
        latitude DECIMAL(10,8),
        longitude DECIMAL(11,8),
        city VARCHAR(100),
        is_active BOOLEAN DEFAULT TRUE,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # users
    """
    CREATE TABLE IF NOT EXISTS users (
        id SERIAL PRIMARY KEY,
        school_id INT,
        username VARCHAR(100) NOT NULL,
        password VARCHAR(255) NOT NULL,
        role VARCHAR(50) NOT NULL,
        full_name VARCHAR(200) NOT NULL,
        email VARCHAR(100),
        phone VARCHAR(20),
        is_active BOOLEAN DEFAULT TRUE,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_date TIMESTAMP,
        email_verified BOOLEAN DEFAULT FALSE,
        otp_code VARCHAR(6),
        otp_expires_at TIMESTAMP,
        otp_attempts INT DEFAULT 0,
        role_id INT
    )
    """,
    # roles
    """
    CREATE TABLE IF NOT EXISTS roles (
        id SERIAL PRIMARY KEY,
        school_id INT NOT NULL,
        role_name VARCHAR(100) NOT NULL,
        base_role VARCHAR(50) NOT NULL,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # app_pages
    """
    CREATE TABLE IF NOT EXISTS app_pages (
        id SERIAL PRIMARY KEY,
        code VARCHAR(20) NOT NULL,
        name VARCHAR(120) NOT NULL,
        endpoint VARCHAR(120) NOT NULL,
        extra_endpoints TEXT[] DEFAULT '{}'::text[] NOT NULL,
        page_type VARCHAR(20) DEFAULT 'form' NOT NULL,
        group_name VARCHAR(100) NOT NULL,
        sort_order INT DEFAULT 0 NOT NULL,
        allowed_roles TEXT[] NOT NULL,
        is_core BOOLEAN DEFAULT FALSE NOT NULL,
        show_in_menu BOOLEAN DEFAULT TRUE NOT NULL,
        is_active BOOLEAN DEFAULT TRUE NOT NULL,
        created_date TIMESTAMP DEFAULT NOW(),
        CONSTRAINT app_pages_page_type_check CHECK (page_type IN ('form', 'report', 'list', 'other'))
    )
    """,
    # role_pages
    """
    CREATE TABLE IF NOT EXISTS role_pages (
        role_id INT NOT NULL,
        page_id INT NOT NULL,
        school_id INT NOT NULL,
        PRIMARY KEY (role_id, page_id)
    )
    """,
    # classes
    """
    CREATE TABLE IF NOT EXISTS classes (
        id SERIAL PRIMARY KEY,
        school_id INT NOT NULL,
        class_name VARCHAR(100) NOT NULL,
        section VARCHAR(50),
        academic_year VARCHAR(20),
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # teachers
    """
    CREATE TABLE IF NOT EXISTS teachers (
        id SERIAL PRIMARY KEY,
        user_id INT NOT NULL,
        school_id INT NOT NULL,
        teacher_code VARCHAR(50),
        full_name VARCHAR(200) NOT NULL,
        email VARCHAR(100),
        phone VARCHAR(20),
        subject_specialization VARCHAR(200),
        qualification VARCHAR(200),
        joining_date DATE,
        salary DECIMAL(10,2),
        address VARCHAR(500),
        profile_pic VARCHAR(255),
        cnic VARCHAR(20),
        is_active BOOLEAN DEFAULT TRUE,
        created_by INT,
        updated_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_date TIMESTAMP
    )
    """,
    # students
    """
    CREATE TABLE IF NOT EXISTS students (
        id SERIAL PRIMARY KEY,
        user_id INT NOT NULL,
        school_id INT NOT NULL,
        student_code VARCHAR(50),
        full_name VARCHAR(200) NOT NULL,
        father_name VARCHAR(200),
        email VARCHAR(100),
        phone VARCHAR(20),
        date_of_birth DATE,
        gender VARCHAR(20),
        class_id INT,
        joining_date DATE,
        address_line1 VARCHAR(255),
        address_line2 VARCHAR(255),
        city VARCHAR(100),
        state VARCHAR(100),
        postal_code VARCHAR(20),
        medical_details TEXT,
        profile_pic VARCHAR(255),
        is_active BOOLEAN DEFAULT TRUE,
        created_by INT,
        updated_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_date TIMESTAMP
    )
    """,
    # subjects
    """
    CREATE TABLE IF NOT EXISTS subjects (
        id SERIAL PRIMARY KEY,
        school_id INT NOT NULL,
        class_id INT NOT NULL,
        subject_name VARCHAR(100) NOT NULL,
        total_marks INT DEFAULT 100,
        passing_marks INT DEFAULT 40,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # marks
    """
    CREATE TABLE IF NOT EXISTS marks (
        id SERIAL PRIMARY KEY,
        student_id INT NOT NULL,
        subject_id INT NOT NULL,
        class_id INT NOT NULL,
        school_id INT NOT NULL,
        teacher_id INT NOT NULL,
        obtained_marks DECIMAL(5,2) NOT NULL,
        exam_type VARCHAR(50) DEFAULT 'Annual',
        academic_year VARCHAR(20),
        entered_at TIMESTAMP DEFAULT NOW()
    )
    """,
    # teacher_classes
    """
    CREATE TABLE IF NOT EXISTS teacher_classes (
        id SERIAL PRIMARY KEY,
        teacher_id INT NOT NULL,
        class_id INT NOT NULL,
        school_id INT NOT NULL,
        is_primary BOOLEAN DEFAULT FALSE,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # teacher_subjects
    """
    CREATE TABLE IF NOT EXISTS teacher_subjects (
        id SERIAL PRIMARY KEY,
        teacher_id INT NOT NULL,
        subject_id INT NOT NULL,
        school_id INT NOT NULL,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # student_parents
    """
    CREATE TABLE IF NOT EXISTS student_parents (
        id SERIAL PRIMARY KEY,
        student_id INT NOT NULL,
        parent_name VARCHAR(200),
        relation VARCHAR(50),
        occupation VARCHAR(200),
        phone VARCHAR(20),
        email VARCHAR(100),
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # student_siblings
    """
    CREATE TABLE IF NOT EXISTS student_siblings (
        id SERIAL PRIMARY KEY,
        student_id INT NOT NULL,
        sibling_name VARCHAR(200),
        age INT,
        class VARCHAR(100),
        school_name VARCHAR(200),
        sibling_student_id INT,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # student_attendance
    """
    CREATE TABLE IF NOT EXISTS student_attendance (
        id SERIAL PRIMARY KEY,
        student_id INT NOT NULL,
        class_id INT NOT NULL,
        school_id INT NOT NULL,
        attendance_date DATE NOT NULL,
        status VARCHAR(20) DEFAULT 'Present',
        remarks VARCHAR(500),
        marked_by INT,
        created_by INT,
        updated_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_date TIMESTAMP
    )
    """,
    # teacher_attendance
    """
    CREATE TABLE IF NOT EXISTS teacher_attendance (
        id SERIAL PRIMARY KEY,
        teacher_id INT NOT NULL,
        school_id INT NOT NULL,
        attendance_date DATE NOT NULL,
        status VARCHAR(20) DEFAULT 'Present',
        remarks VARCHAR(500),
        marked_by INT,
        created_by INT,
        updated_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_date TIMESTAMP
    )
    """,
    # fee_collections
    """
    CREATE TABLE IF NOT EXISTS fee_collections (
        id SERIAL PRIMARY KEY,
        student_id INT NOT NULL,
        school_id INT NOT NULL,
        class_id INT NOT NULL,
        month VARCHAR(20) NOT NULL,
        year INT NOT NULL,
        amount DECIMAL(10,2) NOT NULL,
        payment_mode VARCHAR(50),
        transaction_reference VARCHAR(100),
        remarks VARCHAR(500),
        receipt_number VARCHAR(50),
        collected_by INT,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # teacher_salary_payments
    """
    CREATE TABLE IF NOT EXISTS teacher_salary_payments (
        id SERIAL PRIMARY KEY,
        teacher_id INT NOT NULL,
        school_id INT NOT NULL,
        month INT NOT NULL,
        year INT NOT NULL,
        paid_amount DECIMAL(12,2) NOT NULL,
        payment_date DATE DEFAULT CURRENT_DATE NOT NULL,
        payment_mode VARCHAR(20) NOT NULL,
        bank_account_reference VARCHAR(100),
        bank_account_detail TEXT,
        remarks TEXT,
        receipt_number VARCHAR(50),
        paid_by INT,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        CONSTRAINT teacher_salary_payments_payment_mode_check CHECK (payment_mode IN ('Cash', 'Bank Transfer'))
    )
    """,
    # notices
    """
    CREATE TABLE IF NOT EXISTS notices (
        id SERIAL PRIMARY KEY,
        school_id INT NOT NULL,
        title VARCHAR(200) NOT NULL,
        body TEXT,
        image_path VARCHAR(255),
        is_active BOOLEAN DEFAULT TRUE,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW(),
        updated_by INT,
        updated_date TIMESTAMP
    )
    """,
    # notice_recipients
    """
    CREATE TABLE IF NOT EXISTS notice_recipients (
        id SERIAL PRIMARY KEY,
        notice_id INT NOT NULL,
        role VARCHAR(50) NOT NULL
    )
    """,
    # parent_children
    """
    CREATE TABLE IF NOT EXISTS parent_children (
        id SERIAL PRIMARY KEY,
        parent_user_id INT NOT NULL,
        student_id INT NOT NULL,
        school_id INT NOT NULL,
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # teacher_documents
    """
    CREATE TABLE IF NOT EXISTS teacher_documents (
        id SERIAL PRIMARY KEY,
        teacher_id INT NOT NULL,
        document_type VARCHAR(100),
        document_name VARCHAR(200),
        file_path VARCHAR(255),
        created_by INT,
        created_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # staging_classes
    """
    CREATE TABLE IF NOT EXISTS staging_classes (
        id SERIAL PRIMARY KEY,
        school_id INT,
        class_name VARCHAR(100),
        section VARCHAR(50),
        academic_year VARCHAR(20),
        validation_status VARCHAR(20),
        error_message VARCHAR(500),
        uploaded_by INT,
        uploaded_date TIMESTAMP DEFAULT NOW()
    )
    """,
    # staging_teachers
    """
    CREATE TABLE IF NOT EXISTS staging_teachers (
        id SERIAL PRIMARY KEY,
        school_id INT,
        full_name VARCHAR(200),
        email VARCHAR(100),
        phone VARCHAR(20),
        subject_specialization VARCHAR(200),
        qualification VARCHAR(200),
        joining_date DATE,
        username VARCHAR(100),
        password VARCHAR(255),
        cnic VARCHAR(20),
        validation_status VARCHAR(20),
        error_message VARCHAR(500),
        uploaded_by INT,
        uploaded_date TIMESTAMP DEFAULT NOW(),
        address TEXT,
        role_id INT
    )
    """,
    # staging_students
    """
    CREATE TABLE IF NOT EXISTS staging_students (
        id SERIAL PRIMARY KEY,
        school_id INT,
        class_id INT,
        full_name VARCHAR(200),
        father_name VARCHAR(200),
        email VARCHAR(100),
        phone VARCHAR(20),
        date_of_birth DATE,
        gender VARCHAR(20),
        username VARCHAR(100),
        password VARCHAR(255),
        address_line1 VARCHAR(255),
        city VARCHAR(100),
        medical_details TEXT,
        validation_status VARCHAR(20),
        error_message VARCHAR(500),
        uploaded_by INT,
        uploaded_date TIMESTAMP DEFAULT NOW(),
        joining_date DATE,
        role_id INT
    )
    """,
]


# ==================================================================
# 2) MIGRATIONS - purane databases mein naye columns lagane ke liye
#    (naye database mein ye kuch nahi karte, column pehle se maujood hota hai)
# ==================================================================
MIGRATIONS = [
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS email_verified BOOLEAN DEFAULT FALSE",
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS otp_code VARCHAR(6)",
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS otp_expires_at TIMESTAMP",
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS otp_attempts INT DEFAULT 0",
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS role_id INT",
    "ALTER TABLE staging_teachers ADD COLUMN IF NOT EXISTS role_id INT",
    "ALTER TABLE staging_students ADD COLUMN IF NOT EXISTS role_id INT",
]


# ==================================================================
# 3) CONSTRAINTS: (table, constraint_name, definition)
#    Pehle UNIQUE, phir FOREIGN KEY. Naam pehle se maujood ho to skip.
# ==================================================================
CONSTRAINTS = [
    # ---- UNIQUE
    ("app_pages", "app_pages_code_key", "UNIQUE (code)"),
    ("app_pages", "app_pages_endpoint_key", "UNIQUE (endpoint)"),
    ("fee_collections", "fee_collections_receipt_number_key", "UNIQUE (receipt_number)"),
    ("parent_children", "parent_children_parent_user_id_student_id_key", "UNIQUE (parent_user_id, student_id)"),
    ("roles", "roles_id_school_uk", "UNIQUE (id, school_id)"),
    ("roles", "roles_school_name_uk", "UNIQUE (school_id, role_name)"),
    ("student_attendance", "student_attendance_student_id_attendance_date_key", "UNIQUE (student_id, attendance_date)"),
    ("students", "students_student_code_key", "UNIQUE (student_code)"),
    ("teacher_attendance", "teacher_attendance_teacher_id_attendance_date_key", "UNIQUE (teacher_id, attendance_date)"),
    ("teacher_classes", "teacher_classes_teacher_id_class_id_key", "UNIQUE (teacher_id, class_id)"),
    ("teacher_salary_payments", "teacher_salary_payments_teacher_id_month_year_key", "UNIQUE (teacher_id, month, year)"),
    ("teacher_subjects", "teacher_subjects_teacher_id_subject_id_key", "UNIQUE (teacher_id, subject_id)"),
    ("teachers", "teachers_teacher_code_key", "UNIQUE (teacher_code)"),
    ("users", "users_username_key", "UNIQUE (username)"),

    # ---- FOREIGN KEYS
    ("classes", "classes_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id)"),
    ("fee_collections", "fee_collections_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("fee_collections", "fee_collections_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id)"),
    ("marks", "marks_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("marks", "marks_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE"),
    ("marks", "marks_subject_id_fkey", "FOREIGN KEY (subject_id) REFERENCES subjects(id)"),
    ("marks", "marks_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id)"),
    ("notice_recipients", "notice_recipients_notice_id_fkey", "FOREIGN KEY (notice_id) REFERENCES notices(id)"),
    ("notices", "notices_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id)"),
    ("parent_children", "parent_children_parent_user_id_fkey", "FOREIGN KEY (parent_user_id) REFERENCES users(id)"),
    ("parent_children", "parent_children_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id)"),
    ("role_pages", "role_pages_page_id_fkey", "FOREIGN KEY (page_id) REFERENCES app_pages(id) ON DELETE CASCADE"),
    ("role_pages", "role_pages_role_id_fkey", "FOREIGN KEY (role_id) REFERENCES roles(id) ON DELETE CASCADE"),
    ("roles", "roles_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id) ON DELETE CASCADE"),
    ("student_attendance", "student_attendance_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("student_attendance", "student_attendance_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id)"),
    ("student_parents", "student_parents_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id)"),
    ("student_siblings", "student_siblings_sibling_student_id_fkey", "FOREIGN KEY (sibling_student_id) REFERENCES students(id)"),
    ("student_siblings", "student_siblings_student_id_fkey", "FOREIGN KEY (student_id) REFERENCES students(id)"),
    ("students", "students_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("students", "students_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id)"),
    ("students", "students_user_id_fkey", "FOREIGN KEY (user_id) REFERENCES users(id)"),
    ("subjects", "subjects_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("subjects", "subjects_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id)"),
    ("teacher_attendance", "teacher_attendance_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id)"),
    ("teacher_classes", "teacher_classes_class_id_fkey", "FOREIGN KEY (class_id) REFERENCES classes(id)"),
    ("teacher_classes", "teacher_classes_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id)"),
    ("teacher_documents", "teacher_documents_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id)"),
    ("teacher_salary_payments", "teacher_salary_payments_created_by_fkey", "FOREIGN KEY (created_by) REFERENCES users(id)"),
    ("teacher_salary_payments", "teacher_salary_payments_paid_by_fkey", "FOREIGN KEY (paid_by) REFERENCES users(id)"),
    ("teacher_salary_payments", "teacher_salary_payments_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id) ON DELETE CASCADE"),
    ("teacher_salary_payments", "teacher_salary_payments_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id) ON DELETE CASCADE"),
    ("teacher_subjects", "teacher_subjects_subject_id_fkey", "FOREIGN KEY (subject_id) REFERENCES subjects(id)"),
    ("teacher_subjects", "teacher_subjects_teacher_id_fkey", "FOREIGN KEY (teacher_id) REFERENCES teachers(id)"),
    ("teachers", "teachers_school_id_fkey", "FOREIGN KEY (school_id) REFERENCES schools(id)"),
    ("teachers", "teachers_user_id_fkey", "FOREIGN KEY (user_id) REFERENCES users(id)"),
    ("users", "users_role_school_fk", "FOREIGN KEY (role_id, school_id) REFERENCES roles(id, school_id)"),
]


# ==================================================================
# 4) INDEXES
# ==================================================================
INDEXES = [
    "CREATE INDEX IF NOT EXISTS idx_salary_school ON teacher_salary_payments (school_id)",
    "CREATE INDEX IF NOT EXISTS idx_salary_teacher ON teacher_salary_payments (teacher_id)",
    "CREATE INDEX IF NOT EXISTS ix_role_pages_page ON role_pages (page_id)",
    "CREATE UNIQUE INDEX IF NOT EXISTS ux_app_pages_code_ci ON app_pages (UPPER(code))",
]


# ==================================================================
# 5) ROW LEVEL SECURITY (Supabase par ye tables API se band rakhne ke liye)
# ==================================================================
RLS_TABLES = ["app_pages", "role_pages"]


def _run(cursor, conn, sql, label=""):
    """Ek statement chalao; fail ho to rollback karke aage barho."""
    try:
        cursor.execute(sql)
        conn.commit()
        return True
    except Exception as e:
        conn.rollback()
        print(f"Error {label}: {e}")
        return False


def _add_constraint(cursor, conn, table, name, definition):
    cursor.execute(
        "SELECT 1 FROM pg_constraint WHERE conname = %s "
        "AND conrelid = %s::regclass",
        (name, f"public.{table}"),
    )
    exists = cursor.fetchone() is not None
    conn.commit()
    if exists:
        return
    if _run(cursor, conn, f"ALTER TABLE {table} ADD CONSTRAINT {name} {definition}",
            f"adding constraint {name}"):
        print(f"Constraint added: {name}")


def init_db():
    try:
        conn = get_db()
        cursor = conn.cursor()
        print("Connected to database successfully!")
    except Exception as e:
        print(f"Failed to connect: {e}")
        return

    # 1) Tables
    for table_sql in TABLES:
        _run(cursor, conn, table_sql, "creating table")
    print("Tables created/verified successfully")

    # 2) Migrations (purane DB ke liye)
    for sql in MIGRATIONS:
        _run(cursor, conn, sql, "migration")

    # 3) Constraints (unique + foreign keys)
    for table, name, definition in CONSTRAINTS:
        _add_constraint(cursor, conn, table, name, definition)

    # 4) Indexes
    for sql in INDEXES:
        _run(cursor, conn, sql, "creating index")

    # 5) Row level security
    for t in RLS_TABLES:
        _run(cursor, conn, f"ALTER TABLE {t} ENABLE ROW LEVEL SECURITY", f"RLS on {t}")

    # 6) Default admin user
    try:
        cursor.execute("SELECT id FROM users WHERE username=%s", ('admin',))
        if not cursor.fetchone():
            cursor.execute("""
                INSERT INTO users (username, password, role, full_name, is_active)
                VALUES (%s, %s, 'admin', %s, TRUE)
            """, ('admin', hash_password('admin@123'), 'System Administrator'))
            conn.commit()
            print("Default admin created: username='admin', password='admin@123'")
    except Exception as e:
        print(f"Error creating admin user: {e}")
        conn.rollback()

    conn.close()
    print("Database initialized successfully!")


if __name__ == "__main__":
    init_db()
