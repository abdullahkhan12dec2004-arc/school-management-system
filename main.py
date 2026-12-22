"""
app.py - Flask Application Routes
School Management System with Role-Based Access
"""
from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify

from flask import request, redirect, url_for, flash, session, send_file
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from functools import wraps
from flask import abort
from access import init_access
import datetime
import os
import psycopg2
from database import get_db, fetchall_dict, fetchone_dict, hash_password, init_db
from reports import reports_bp
import pandas as pd
import hashlib
from flask_mail import Mail, Message
import random
import string
import requests




def env(key, default=''):
    return (os.environ.get(key) or default).strip()

app = Flask(__name__)
app.secret_key = env('SECRET_KEY')
if not app.secret_key:
    raise RuntimeError("SECRET_KEY environment variable is not set")
from flask_wtf import CSRFProtect
csrf = CSRFProtect(app)    
app.register_blueprint(reports_bp)
UPLOAD_FOLDER = 'static/uploads/logos'
IMAGE_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

def env(key, default=''):
    return (os.environ.get(key) or default).strip()

app.config['MAIL_SERVER'] = env('MAIL_SERVER', 'smtp.gmail.com')
app.config['MAIL_PORT'] = int(env('MAIL_PORT', '587'))
app.config['MAIL_USERNAME'] = env('MAIL_USERNAME')
app.config['MAIL_PASSWORD'] = env('MAIL_PASSWORD').replace(' ', '')
app.config['MAIL_DEFAULT_SENDER'] = env('MAIL_USERNAME')

mail = Mail(app)
#############################################################################
PRIVATE_UPLOAD_FOLDER = os.path.join(os.getcwd(), 'private_uploads')
TEACHER_DOCS_FOLDER = os.path.join(PRIVATE_UPLOAD_FOLDER, 'teacher_docs')
###########################################################################################
def get_active_school_id():
    # Sirf Super Admin school switch kar sakta hai
    if session.get('role') == 'admin':
        return session.get('active_school_id') or session.get('school_id')
    # Baaqi sab hamesha sirf apna school
    return session.get('school_id')
    
@app.before_request
def enforce_school_scope():
    if not session.get('user_id') or request.endpoint in ('static', 'logout', 'logout_force'):
        return
    conn = get_db(); c = conn.cursor()
    c.execute("""SELECT COALESCE(r.base_role, u.role), u.school_id, u.is_active, s.is_active
                 FROM users u
                 LEFT JOIN roles r ON r.id=u.role_id AND r.school_id=u.school_id
                 LEFT JOIN schools s ON s.id=u.school_id
                 WHERE u.id=%s""", (session['user_id'],))
    row = c.fetchone(); conn.close()
    if not row or not row[2] or (row[0] != 'admin' and not row[3]):
        session.clear()
        flash('Your account is not active.', 'error')
        return redirect(url_for('login'))
    session['role'], session['school_id'] = row[0], row[1]
    if row[0] != 'admin':
        session['active_school_id'] = row[1]




ALLOWED_TABLES = {'classes', 'students', 'teachers', 'subjects', 'users', 'notices', 'roles'}

def belongs_to_school(c, table, row_id, school_id=None):
    """True agar record current school ka hai."""
    if table not in ALLOWED_TABLES:
        return False
    school_id = school_id or get_active_school_id()
    c.execute(f"SELECT 1 FROM {table} WHERE id=%s AND school_id=%s", (row_id, school_id))
    return c.fetchone() is not None


def get_my_teacher_id(c):
    c.execute("SELECT id FROM teachers WHERE user_id=%s", (session['user_id'],))
    r = c.fetchone()
    return r[0] if r else None
def valid_role_for(c, role_id, school_id, base_role):
    """Role maujood ho, isi school ka ho, aur sahi type ka ho."""
    if not role_id:
        return False
    c.execute("SELECT 1 FROM roles WHERE id=%s AND school_id=%s AND base_role=%s",
              (role_id, school_id, base_role))
    return c.fetchone() is not None
    
def get_roles_for(c, school_id, base_role):
    c.execute("SELECT id, role_name FROM roles WHERE school_id=%s AND base_role=%s ORDER BY role_name",
              (school_id, base_role))
    return fetchall_dict(c)
    

def teacher_has_class(c, class_id):
    tid = get_my_teacher_id(c)
    if not tid:
        return False
    c.execute("SELECT 1 FROM teacher_classes WHERE teacher_id=%s AND class_id=%s", (tid, class_id))
    return c.fetchone() is not None
###########################################################################################

def _read_excel_worker(file_bytes, header_row_index, max_rows):
    import io, pandas as pd
    df = pd.read_excel(
        io.BytesIO(file_bytes),
        engine="openpyxl",
        header=header_row_index,
        nrows=max_rows
    )
    return df 

def safe_read_excel(file_storage, header_row_index=2, max_rows=5000):
    import io
    file_storage.stream.seek(0)
    file_bytes = file_storage.stream.read()
    if not file_bytes:
        raise ValueError("Uploaded Excel file is empty.")
    if len(file_bytes) > 10 * 1024 * 1024:
        raise ValueError("The Excel file is too large. The maximum allowed file size is 10 MB.")
    try:
        df = pd.read_excel(io.BytesIO(file_bytes), engine="openpyxl",
                           header=header_row_index, nrows=max_rows)
    except Exception as e:
        raise ValueError(f"The Excel file is corrupted or could not be read: {e}")
    df = df.dropna(how="all").reset_index(drop=True)
    df = df.dropna(axis=1, how="all")
    return df

def parse_flexible_date(raw_val):
    """
    Handles pandas Timestamp, python datetime/date, or plain string values
    coming straight from an Excel cell (BEFORE it gets str()'d by get_col()).
    Returns a python date object or None.
    """
    if raw_val is None:
        return None
    if isinstance(raw_val, float) and pd.isna(raw_val):
        return None
    if isinstance(raw_val, pd.Timestamp):
        return raw_val.date()
    if isinstance(raw_val, datetime.datetime):
        return raw_val.date()
    if isinstance(raw_val, datetime.date):
        return raw_val

    s = str(raw_val).strip()
    if not s or s.lower() in ('nan', 'none', ''):
        return None

    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%m/%d/%Y', '%Y/%m/%d'):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except (ValueError, TypeError):
            continue

    try:
        return pd.to_datetime(s, dayfirst=True).date()
    except Exception:
        return None


import hmac

def hash_otp(otp: str) -> str:
    return hmac.new(app.secret_key.encode(), otp.encode(), hashlib.sha256).hexdigest()

def verify_otp_value(entered: str, stored_hash: str) -> bool:
    return hmac.compare_digest(hash_otp(entered), stored_hash)




def generate_otp():
    return ''.join(random.choices(string.digits, k=6))


def send_otp_email(to_email, otp, full_name):
    """Returns True if email sent successfully, False otherwise."""
    try:
        r = requests.post(
            'https://api.brevo.com/v3/smtp/email',
            timeout=15,
            headers={
                'api-key': env('BREVO_API_KEY'),
                'content-type': 'application/json',
                'accept': 'application/json',
            },
            json={
                'sender': {'name': 'School Management System',
                           'email': env('MAIL_SENDER')},
                'to': [{'email': to_email, 'name': full_name}],
                'subject': 'School Registration - Email Verification OTP',
                'textContent': f"""Hello {full_name},

Your School Management System registration OTP code is: {otp}

This code is valid for 10 minutes. Do not share it with anyone.

If you did not register, please ignore this email.

Regards,
School Management System"""
            },
        )
        if r.status_code in (200, 201):
            return True
        print(f"OTP email send failed: {r.status_code} {r.text}")
        return False
    except Exception as e:
        print(f"OTP email send error: {type(e).__name__}: {e}")
        return False

#################################################
def all_belong_to_school(c, table, ids, school_id=None):
    """True agar saari ids current school ki hain."""
    if table not in ALLOWED_TABLES:
        return False
    try:
        ids = list({int(i) for i in ids})
    except (TypeError, ValueError):
        return False
    if not ids:
        return True
    school_id = school_id or get_active_school_id()
    c.execute(f"SELECT COUNT(*) FROM {table} WHERE id = ANY(%s) AND school_id=%s",
              (ids, school_id))
    return c.fetchone()[0] == len(ids)
###############################################


def allowed_file(filename, extensions=None):
    extensions = extensions or IMAGE_EXTENSIONS
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in extensions


# ========== DECORATORS ==========
def school_admin_only_required(f):
    """Only the School Admin can access this — the Super Admin (admin) cannot."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') != 'school_admin':
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            flash('Please log in first.', 'error')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated



def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') != 'admin':
            flash('Only the Admin can access this.', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)

    return decorated

def school_admin_or_super_admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        role = session.get('role')
        if role not in ['admin', 'school_admin']:
            flash('Only the Admin or School Admin can access this.', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated

def teacher_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') not in ['admin', 'school_admin', 'teacher']:
           
            flash('You do not have access to this page.', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)

    return decorated


EXCEL_EXTENSIONS = {'xlsx', 'xls'}


def hash_password(password):
    return generate_password_hash(password)

def verify_password(password, stored_hash):
    if stored_hash and (stored_hash.startswith('pbkdf2:') or stored_hash.startswith('scrypt:')):
        return check_password_hash(stored_hash, password)
    # legacy unsalted sha256 fallback
    legacy = hashlib.sha256(password.encode()).hexdigest()
    return hmac.compare_digest(legacy, stored_hash or '')    


def get_col(row_dict, *keys, default=''):
    import pandas as pd
    lower_map = {str(k).lower().strip(): v for k, v in row_dict.items()}

    def clean(val):
        if val is None:
            return None
        if isinstance(val, float):
            if pd.isna(val):
                return None
            if val.is_integer():
                val = int(val)          # 3001234567.0 -> 3001234567
        s = str(val).strip()
        if not s or s.lower() in ('nan', 'none', ''):
            return None
        return s

    for key in keys:
        s = clean(row_dict.get(key))
        if s is not None:
            return s
        s = clean(lower_map.get(str(key).lower().strip()))
        if s is not None:
            return s
    return default


def is_row_empty(row_dict):
    """
    Returns True if the row does not contain any meaningful value.
    """
    import pandas as pd
    skip_keys = {'school id', 'school_id', 'schoolid', 'class id', 'class_id', 'classid'}
    for k, val in row_dict.items():
        if str(k).lower().strip() in skip_keys:
            continue
        if val is not None and not (isinstance(val, float) and pd.isna(val)):
            s = str(val).strip()
            if s and s.lower() not in ('nan', 'none', ''):
                return False
    return True

def normalize_df_columns(df):
    df.columns = [str(col).strip().rstrip('*').strip() for col in df.columns]
    return df

def validate_classes_row(row_dict, school_id):
    errors = []
    class_name = get_col(row_dict,
                         'Class Name', 'class_name', 'ClassName',
                         'CLASS NAME', 'classname', 'class name')
    section    = get_col(row_dict,
                         'Section', 'section', 'SECTION')

    if not class_name:
        errors.append("Class Name is required")
    if not section:
        errors.append("Section is required")
    return errors


def validate_teacher_row(row_dict, conn):
    errors = []

    full_name    = get_col(row_dict, 'Full Name',    'full_name',    'FullName',    'FULL NAME')
    username     = get_col(row_dict, 'Username',     'username',     'USERNAME')
    password     = get_col(row_dict, 'Password',     'password',     'PASSWORD')
    phone        = get_col(row_dict, 'Phone',        'phone',        'PHONE',       'Phone No', 'phone_no')
    joining_date = get_col(row_dict, 'Joining Date', 'joining_date', 'JoiningDate', 'JOINING DATE')

    if not full_name:
        errors.append("Full Name is required")
    if not username:
        errors.append("Username is required")
    if not password:
        errors.append("Password is required")
    if not phone:
        errors.append("Phone No is required")
    if not joining_date:
        errors.append("Joining Date is required")

    if username:
        try:
            c = conn.cursor()
            c.execute("SELECT id FROM users WHERE username=%s", (username,))
            if c.fetchone():
                errors.append(f"Username '{username}' already exists")
        except Exception:
            pass

    return errors


def validate_student_row(row_dict, conn, school_id):
    errors = []

    full_name    = get_col(row_dict, 'Full Name', 'full_name', 'FullName', 'FULL NAME')
    username     = get_col(row_dict, 'Username',  'username',  'USERNAME')
    password     = get_col(row_dict, 'Password',  'password',  'PASSWORD')
    phone        = get_col(row_dict, 'Phone',     'phone',     'PHONE', 'Phone No', 'phone_no')
    class_id_val = get_col(row_dict, 'Class ID', 'class_id', 'ClassID', 'CLASS ID')

    if not full_name:
        errors.append("Full Name is required")
    if not username:
        errors.append("Username is required")
    if not password:
        errors.append("Password is required")
    if not phone:
        errors.append("Phone No is required")

    if not class_id_val:
        errors.append("Class ID is required")
    else:
        try:
            class_id_int = int(float(class_id_val))
        except (ValueError, TypeError):
            errors.append("Class ID must be a valid number")
        else:
            c = conn.cursor()
            c.execute("SELECT id FROM classes WHERE id=%s AND school_id=%s",
                      (class_id_int, school_id))
            if not c.fetchone():
                errors.append(f"Class ID '{class_id_val}' does not exist in this school")

    if username:
        c = conn.cursor()
        c.execute("SELECT id FROM users WHERE username=%s", (username,))
        if c.fetchone():
            errors.append(f"Username '{username}' already exists")

    return errors

def generate_excel_report(records, upload_type):
    """Generate validation report as Excel bytes for download."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = f"{upload_type}_validation"

    skip_cols = {'id', 'uploaded_by', 'uploaded_date'}
    if not records:
        ws['A1'] = "No records found"
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    headers = [k for k in records[0].keys() if k not in skip_cols]
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=ci, value=h.upper())
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", start_color="1F4E79")
        cell.alignment = Alignment(horizontal="center")

    for ri, rec in enumerate(records, 2):
        is_valid = rec.get('validation_status') == 'VALID'
        for ci, h in enumerate(headers, 1):
            cell = ws.cell(row=ri, column=ci, value=rec.get(h))
            if not is_valid:
                cell.fill = PatternFill("solid", start_color="FCE4D6")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


#########################################################################################
@app.route('/roles', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def manage_roles():
    school_id = get_active_school_id()
    conn = get_db(); c = conn.cursor()

    if request.method == 'POST':
        role_name = request.form.get('role_name', '').strip()
        base_role = request.form.get('base_role')
        if not role_name or base_role not in ('school_admin', 'teacher', 'student', 'parent'):
            flash('Valid role name and type required', 'error')
        else:
            try:
                c.execute("""INSERT INTO roles (school_id, role_name, base_role, created_by)
                             VALUES (%s,%s,%s,%s)""",
                          (school_id, role_name, base_role, session['user_id']))
                conn.commit()
                flash('Role created for your school!', 'success')
            except psycopg2.IntegrityError:
                conn.rollback()
                flash('This role already exists in your school', 'error')

    c.execute("SELECT * FROM roles WHERE school_id=%s ORDER BY role_name", (school_id,))
    roles_list = fetchall_dict(c)
    conn.close()
    return render_template('roles.html', roles=roles_list)


@app.route('/users/<int:user_id>/assign_role', methods=['POST'])
@login_required
@school_admin_only_required
def assign_role(user_id):
    school_id = get_active_school_id()
    role_id = request.form.get('role_id', type=int)
    conn = get_db(); c = conn.cursor()

    # 1) User bhi isi school ka ho AUR role bhi isi school ka ho
    if not role_id or \
       not belongs_to_school(c, 'users', user_id, school_id) or \
       not belongs_to_school(c, 'roles', role_id, school_id):
        conn.close()
        flash('Not allowed', 'error')
        return redirect(url_for('users'))

    # 2) Escalation rokne ke liye: user ka type aur role ka base_role match ho,
    #    aur 'admin' (super admin) user par koi role assign na ho
    c.execute("SELECT role FROM users WHERE id=%s AND school_id=%s AND role <> 'admin'",
              (user_id, school_id))
    u = c.fetchone()
    c.execute("SELECT base_role FROM roles WHERE id=%s AND school_id=%s",
              (role_id, school_id))
    r = c.fetchone()
    if not u or not r or u[0] != r[0]:
        conn.close()
        flash('Role is user type se match nahi karta', 'error')
        return redirect(url_for('users'))

    # 3) UPDATE mein bhi school_id, taake koi aur rasta na bache
    c.execute("UPDATE users SET role_id=%s WHERE id=%s AND school_id=%s",
              (role_id, user_id, school_id))
    conn.commit(); conn.close()
    flash('Role assigned', 'success')
    return redirect(url_for('users'))

############################################################################################

# ========== AUTH ROUTES ==========


@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'GET' and 'user_id' in session:
        session.clear()

    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')

        if not username or not password:
            flash('Both username and password are required.', 'error')
            return render_template('login.html')

        conn = None
        try:
            conn = get_db()
            c = conn.cursor()
            hashed = hash_password(password)
            c.execute("""
                 SELECT
                     u.id, u.full_name, u.school_id, u.role_id, u.password,
                     COALESCE(r.base_role, u.role) AS role,
                     s.is_active AS school_active
                 FROM users u
                 LEFT JOIN roles r ON r.id = u.role_id AND r.school_id = u.school_id
                 LEFT JOIN schools s ON s.id = u.school_id
                 WHERE u.username=%s AND u.is_active=TRUE
            """, (username,))
            user = fetchone_dict(c)

            if user and verify_password(password, user['password']):
                  # legacy hash hai to naye format mein upgrade kar dein
                if not user['password'].startswith(('pbkdf2:', 'scrypt:')):
                    c.execute("UPDATE users SET password=%s WHERE id=%s",
                         (generate_password_hash(password), user['id']))
                    conn.commit()

                if user['role'] != 'admin':
                   if not user['school_id'] or not user['school_active']:
                       flash('Your school account is not active.', 'error')
                       return render_template('login.html')
      

                session.clear()

                session['user_id'] = user['id']
                session['role'] = user['role']
                session['role_id'] = user['role_id']
                session['full_name'] = user['full_name']
                session['school_id'] = user['school_id']

                if user['role'] == 'student':
                    return redirect(url_for('my_result'))

                if user['role'] == 'parent':
                    return redirect(url_for('select_child'))

                if user['role'] in ('admin', 'school_admin'):
                    return redirect(url_for('select_school'))

                return redirect(url_for('dashboard'))

            flash('The username or password is incorrect.', 'error')

        except Exception as e:
            print(f"Login error: {e}")
            flash('Technical issue. Please try again.', 'error')

        finally:
            if conn:
                conn.close()

    return render_template('login.html')




@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


@app.route('/logout_force')
def logout_force():
    session.clear()
    return redirect(url_for('login'))


# ========== SELECT SCHOOL (Role Based) ==========
@app.route('/select_school', methods=['GET', 'POST'])
@login_required
def select_school():
    if session['role'] == 'student':
        return redirect(url_for('my_result'))
    if session['role'] == 'parent':
        return redirect(url_for('select_child'))

    conn = get_db()
    c = conn.cursor()

    if session['role'] == 'admin':
        c.execute("SELECT id, name, address, logo FROM schools ORDER BY name")
        schools = fetchall_dict(c)
    elif session['role'] == 'school_admin':
        c.execute("SELECT id, name, address, logo FROM schools WHERE id=%s", (session['school_id'],))
        schools = fetchall_dict(c)
        if len(schools) == 1:
            session['active_school_id'] = schools[0]['id']
            conn.close()
            return redirect(url_for('dashboard'))
    else:  # Teacher
        c.execute("SELECT id, name, address, logo FROM schools WHERE id=%s", (session['school_id'],))
        schools = fetchall_dict(c)
        if len(schools) == 1:
            session['active_school_id'] = schools[0]['id']
            conn.close()
            return redirect(url_for('dashboard'))

    if request.method == 'POST' and session['role'] == 'admin' :
        chosen = request.form.get('school_id')
        if chosen:
            c.execute("SELECT 1 FROM schools WHERE id=%s", (chosen,))
            if c.fetchone():
                session['active_school_id'] = int(chosen)
                conn.close()
                return redirect(url_for('dashboard'))
        flash('Please select a school', 'error')

    conn.close()
    return render_template('select_school.html', schools=schools, role=session['role'])

@app.route('/school/edit/<int:school_id>', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def edit_school(school_id):
    # School admin sirf apna school edit kar sakta hai
    if session.get('role') == 'school_admin' and school_id != session.get('school_id'):
        flash('You can only edit your own school.', 'error')
        return redirect(url_for('dashboard'))

    back_url = url_for('schools') if session.get('role') == 'admin' else url_for('dashboard')

    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM schools WHERE id=%s", (school_id,))
    school = fetchone_dict(c)

    if not school:
        flash('School not found.', 'error')
        conn.close()
        return redirect(back_url)

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        address = request.form.get('address', '')
        phone = request.form.get('phone', '')
        email = request.form.get('email', '')
        latitude = request.form.get('latitude', '')
        longitude = request.form.get('longitude', '')
        if latitude in ('', 'None'):
            latitude = None
        if longitude in ('', 'None'):
            longitude = None

        if not name:
            flash('The school name is required.', 'error')
            conn.close()
            return render_template('school_form.html', school=school)

        # Agar nayi logo upload nahi hui to purani wali rehne do
        logo = school.get('logo')
        if 'logo' in request.files:
            file = request.files['logo']
            if file and file.filename and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
                file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                logo = filename

        try:
            c.execute("""
                UPDATE schools
                SET name=%s, address=%s, phone=%s, email=%s, logo=%s,
                    latitude=%s, longitude=%s
                WHERE id=%s
            """, (name, address, phone, email, logo,
                  latitude, longitude, school_id))
            conn.commit()
        except psycopg2.Error as e:
            conn.rollback()
            print(f"edit_school UPDATE error: {e}")
            flash(f'School update could not be completed: {e}', 'error')
            conn.close()
            return render_template('school_form.html', school=school)
        finally:
            conn.close()
        flash('School details have been updated!', 'success')
        return redirect(back_url)

    conn.close()
    return render_template('school_form.html', school=school)


# ========== DASHBOARD (Role Based) ==========
@app.route('/dashboard')
@login_required
def dashboard():
    role = session['role']
    if role == 'student':
       return redirect(url_for('my_result'))
    if role == 'parent':
       return redirect(url_for('parent_dashboard'))

    conn = get_db()

    c = conn.cursor()

    if role == 'admin':
        school_id = get_active_school_id()
        stats = {}

        c.execute("SELECT COUNT(*) FROM schools")
        stats['schools'] = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM students WHERE school_id=%s", (school_id,))
        stats['students'] = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM teachers WHERE school_id=%s", (school_id,))
        stats['teachers'] = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM classes WHERE school_id=%s", (school_id,))
        stats['classes'] = c.fetchone()[0]

        c.execute("""
            SELECT
                c.id,
                c.class_name,
                c.section,
                COUNT(DISTINCT s.id) AS total_students,
                SUM(CASE WHEN sp.avg_pct >= 40 THEN 1 ELSE 0 END) AS passed,
                SUM(CASE WHEN sp.avg_pct < 40 OR sp.avg_pct IS NULL THEN 1 ELSE 0 END) AS failed
            FROM classes c
            LEFT JOIN students s ON s.class_id = c.id
            LEFT JOIN (
                SELECT m2.student_id,
                       AVG(m2.obtained_marks * 100.0 / sub2.total_marks) AS avg_pct
                FROM marks m2
                JOIN subjects sub2 ON m2.subject_id = sub2.id
                GROUP BY m2.student_id
            ) AS sp ON sp.student_id = s.id
            WHERE c.school_id = %s
            GROUP BY c.id, c.class_name, c.section
            ORDER BY c.class_name
        """, (school_id,))
        results = fetchall_dict(c)

        c.execute("SELECT * FROM schools WHERE id=%s", (school_id,))
        school = fetchone_dict(c)

    elif role == 'school_admin':
        school_id = session.get('school_id')
        session['active_school_id'] = school_id
        stats = {}

        c.execute("SELECT COUNT(*) FROM students WHERE school_id=%s", (school_id,))
        stats['students'] = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM teachers WHERE school_id=%s", (school_id,))
        stats['teachers'] = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM classes WHERE school_id=%s", (school_id,))
        stats['classes'] = c.fetchone()[0]
        stats['schools'] = 1

        c.execute("""
            SELECT
                c.id,
                c.class_name,
                c.section,
                COUNT(DISTINCT s.id) AS total_students,
                SUM(CASE WHEN sp.avg_pct >= 40 THEN 1 ELSE 0 END) AS passed,
                SUM(CASE WHEN sp.avg_pct < 40 OR sp.avg_pct IS NULL THEN 1 ELSE 0 END) AS failed
            FROM classes c
            LEFT JOIN students s ON s.class_id = c.id
            LEFT JOIN (
                SELECT m2.student_id,
                       AVG(m2.obtained_marks * 100.0 / sub2.total_marks) AS avg_pct
                FROM marks m2
                JOIN subjects sub2 ON m2.subject_id = sub2.id
                GROUP BY m2.student_id
            ) AS sp ON sp.student_id = s.id
            WHERE c.school_id = %s
            GROUP BY c.id, c.class_name, c.section
            ORDER BY c.class_name
        """, (school_id,))
        results = fetchall_dict(c)

        c.execute("SELECT * FROM schools WHERE id=%s", (school_id,))
        school = fetchone_dict(c)

    elif role == 'teacher':
        school_id = session.get('school_id')
        session['active_school_id'] = school_id

        stats = {'students': 0, 'teachers': 1, 'classes': 0, 'schools': 1}
        results = []
        school = None

        c.execute("SELECT id FROM teachers WHERE user_id=%s", (session['user_id'],))
        teacher_row = c.fetchone()

        if teacher_row:
            teacher_id = teacher_row[0]

            c.execute("""
                SELECT COUNT(DISTINCT s.id) as students
                FROM students s
                JOIN classes c ON s.class_id = c.id
                JOIN teacher_classes tc ON tc.class_id = c.id
                WHERE tc.teacher_id = %s
            """, (teacher_id,))
            stats['students'] = c.fetchone()[0] or 0

            c.execute("SELECT COUNT(DISTINCT class_id) FROM teacher_classes WHERE teacher_id=%s", (teacher_id,))
            stats['classes'] = c.fetchone()[0] or 0
            stats['teachers'] = 1
            stats['schools'] = 1

            c.execute("""
                SELECT
                    c.id,
                    c.class_name,
                    c.section,
                    COUNT(DISTINCT s.id) AS total_students,
                    SUM(CASE WHEN sp.avg_pct >= 40 THEN 1 ELSE 0 END) AS passed,
                    SUM(CASE WHEN sp.avg_pct < 40 OR sp.avg_pct IS NULL THEN 1 ELSE 0 END) AS failed
                FROM teacher_classes tc
                JOIN classes c ON tc.class_id = c.id
                LEFT JOIN students s ON s.class_id = c.id
                LEFT JOIN (
                    SELECT m2.student_id,
                           AVG(m2.obtained_marks * 100.0 / sub2.total_marks) AS avg_pct
                    FROM marks m2
                    JOIN subjects sub2 ON m2.subject_id = sub2.id
                    GROUP BY m2.student_id
                ) AS sp ON sp.student_id = s.id
                WHERE tc.teacher_id = %s
                GROUP BY c.id, c.class_name, c.section
                ORDER BY c.class_name
            """, (teacher_id,))
            results = fetchall_dict(c)

        if school_id:
            c.execute("SELECT * FROM schools WHERE id=%s", (school_id,))
            school = fetchone_dict(c)
    else:
        conn.close()
        abort(403)
    conn.close()
    return render_template('dashboard.html', stats=stats, results=results, school=school, role=role)
# ========== SCHOOLS (Only Admin) ==========
@app.route('/schools')
@login_required
@admin_required
def schools():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM schools ORDER BY name")
    schools_list = fetchall_dict(c)
    conn.close()
    return render_template('schools.html', schools=schools_list)

@app.route('/schools/add', methods=['GET', 'POST'])
@login_required
@admin_required
def add_school():
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        address = request.form.get('address', '')
        phone = request.form.get('phone', '')
        email = request.form.get('email', '')
        latitude = request.form.get('latitude', '')
        longitude = request.form.get('longitude', '')

        if not name:
            flash('School name is required', 'error')
            return render_template('school_form.html')

        logo = None
        if 'logo' in request.files:
            file = request.files['logo']
            if file and file.filename and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
                file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                logo = filename

        conn = get_db()
        c = conn.cursor()
        c.execute(
            """INSERT INTO schools 
               (name, address, phone, email, logo, latitude, longitude)
               VALUES (%s,%s,%s,%s,%s,%s,%s)""",
            (name, address, phone, email, logo,
             latitude if latitude else None,
             longitude if longitude else None)
        )
        conn.commit()
        conn.close()
        
        flash('School successfully added!', 'success')
        return redirect(url_for('schools'))

    return render_template('school_form.html')


# ========== TEACHERS (Admin + Teacher) ==========
@app.route('/teachers')
@login_required
@teacher_required
def teachers():
    conn = get_db()
    c = conn.cursor()

    if session['role'] in ('admin', 'school_admin'):
        school_id = get_active_school_id()
        c.execute("""
            SELECT t.*, s.name AS school_name
            FROM teachers t
            JOIN schools s ON t.school_id = s.id
            WHERE t.school_id = %s
            ORDER BY t.full_name
        """, (school_id,))
    else:  # Teacher
        school_id = session.get('school_id')
        c.execute("""
            SELECT t.*, s.name AS school_name
            FROM teachers t
            JOIN schools s ON t.school_id = s.id
            WHERE t.school_id = %s
            ORDER BY t.full_name
        """, (school_id,))

    teachers_list = fetchall_dict(c)
    conn.close()
    return render_template('teachers.html', teachers=teachers_list)


@app.route('/teachers/add', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def add_teacher():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, name FROM schools WHERE id=%s", (school_id,))
    schools_list = fetchall_dict(c)
    c.execute("SELECT id, role_name FROM roles WHERE school_id=%s AND base_role='teacher' ORDER BY role_name", (school_id,))
    teacher_roles = fetchall_dict(c)

    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        subject_spec = request.form.get('subject_specialization', '')
        qualification = request.form.get('qualification', '')
        joining_date = request.form.get('joining_date', '')
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        cnic = request.form.get('cnic', '').strip()
        address = request.form.get('address', '').strip()
        role_id = request.form.get('role_id', type=int)
        if not full_name or not username or not password:
           flash('Name, username, and password are required', 'error')
           conn.close()
           return render_template('teacher_form.html', schools=schools_list, roles=teacher_roles)

        if not valid_role_for(c, role_id, school_id, 'teacher'):
           flash('Please select a valid Role', 'error')
           conn.close()
           return render_template('teacher_form.html', schools=schools_list, roles=teacher_roles)

        try:
            c.execute(
                """INSERT INTO users
                   (school_id, username, password, role, role_id, full_name, email, phone)
                   VALUES (%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                (school_id, username, hash_password(password), 'teacher', role_id,
                 full_name, email, phone)
            )
            row = c.fetchone()
            conn.commit()
            user_id = int(row[0])
        except psycopg2.IntegrityError:
            conn.rollback()
            flash('This username already exists!', 'error')
            conn.close()
            return render_template('teacher_form.html', schools=schools_list, roles=teacher_roles)

        teacher_code = f"TCH-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
        c.execute(
            """INSERT INTO teachers
               (user_id, school_id, teacher_code, full_name, email, phone,
                subject_specialization, qualification, joining_date, cnic, address)
               VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
            (user_id, school_id, teacher_code, full_name, email, phone,
             subject_spec, qualification, joining_date or None, cnic, address)
        )
        conn.commit()
        conn.close()
        flash('Teacher successfully registered!', 'success')
        return redirect(url_for('teachers'))

    conn.close()
    return render_template('teacher_form.html', schools=schools_list, roles=teacher_roles)

# ========== STUDENTS (Admin + Teacher) ==========
@app.route('/students')
@login_required
@teacher_required
def students():
    conn = get_db()
    c = conn.cursor()

    if session['role'] in ('admin', 'school_admin'):
        school_id = get_active_school_id()
        c.execute("""
            SELECT st.*, c.class_name, c.section, s.name AS school_name
            FROM students st
            LEFT JOIN classes c ON st.class_id = c.id
            JOIN schools s ON st.school_id = s.id
            WHERE st.school_id = %s
            ORDER BY st.full_name
        """, (school_id,))
    
    else:  # Teacher
        school_id = get_active_school_id()
        c.execute("SELECT id FROM teachers WHERE user_id=%s AND school_id=%s",
                  (session['user_id'], school_id))
        teacher = c.fetchone()
        if teacher:
            c.execute("""
                SELECT DISTINCT st.*, c.class_name, c.section, s.name AS school_name
                FROM students st
                LEFT JOIN classes c ON st.class_id = c.id
                JOIN schools s ON st.school_id = s.id
                JOIN teacher_classes tc ON tc.class_id = c.id
                WHERE tc.teacher_id = %s AND st.school_id = %s
                ORDER BY st.full_name
            """, (teacher[0], school_id))       


        else:
            students_list = []
            conn.close()
            return render_template('students.html', students=[])

    students_list = fetchall_dict(c)
    conn.close()
    return render_template('students.html', students=students_list)


@app.route('/students/add', methods=['GET', 'POST'])
@login_required
@teacher_required
@school_admin_only_required
def add_student():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT id, class_name, section FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    classes_list = fetchall_dict(c)

    c.execute("SELECT id, full_name, student_code FROM students WHERE school_id=%s ORDER BY full_name", (school_id,))
    all_students = fetchall_dict(c)
    c.execute("SELECT id, role_name FROM roles WHERE school_id=%s AND base_role='student' ORDER BY role_name", (school_id,))
    student_roles = fetchall_dict(c)
    conn.close()

    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        father_name = request.form.get('father_name', '')
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        dob = request.form.get('date_of_birth', '') or None
        gender = request.form.get('gender', '')
        class_id = request.form.get('class_id', '') or None
        joining_date = request.form.get('joining_date', '') or None
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        role_id = request.form.get('role_id', type=int)
        address_line1 = request.form.get('address_line1', '')
        address_line2 = request.form.get('address_line2', '')
        city = request.form.get('city', '')
        state = request.form.get('state', '')
        postal_code = request.form.get('postal_code', '')
        medical_details = request.form.get('medical_details', '')

        if not full_name or not username or not password:
            flash('Name, username, and password are required', 'error')
            return render_template('student_form.html',
                                   classes=classes_list,
                                   all_students=all_students,
                                   roles=student_roles,
                                   now=datetime.datetime.now())

        conn = get_db()
        c = conn.cursor()

        if not valid_role_for(c, role_id, school_id, 'student'):
           flash('Please select a valid Role', 'error')
           conn.close()
           return render_template('student_form.html', classes=classes_list,
                           all_students=all_students, roles=student_roles,
                           now=datetime.datetime.now())
        try:
            c.execute("""
                INSERT INTO users 
                (school_id, username, password, role, role_id, full_name, email, phone)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id
            """, (school_id, username, hash_password(password), 'student', role_id,
                  full_name, email, phone))


            row = c.fetchone()
            user_id = int(row[0])

            profile_pic_filename = None
            if 'profile_pic' in request.files:
                file = request.files['profile_pic']
                if file and file.filename and allowed_file(file.filename):
                    profile_pic_filename = secure_filename(
                        f"student_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}_{file.filename}"
                    )
                    os.makedirs('static/uploads/students', exist_ok=True)
                    file.save(os.path.join('static/uploads/students', profile_pic_filename))

            student_code = f"STD-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"

            c.execute("""
                INSERT INTO students 
                (user_id, school_id, student_code, full_name, father_name, email,
                 phone, date_of_birth, gender, class_id, joining_date,
                 address_line1, address_line2, city, state, postal_code,
                 medical_details, profile_pic, created_by, created_date)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NOW()) RETURNING id
            """, (user_id, school_id, student_code, full_name, father_name, email,
                  phone, dob, gender, class_id, joining_date,
                  address_line1, address_line2, city, state, postal_code,
                  medical_details, profile_pic_filename, session['user_id']))

            student_id = c.fetchone()[0]

            parent_names = request.form.getlist('parent_name[]')
            parent_relations = request.form.getlist('parent_relation[]')
            parent_occupations = request.form.getlist('parent_occupation[]')
            parent_phones = request.form.getlist('parent_phone[]')
            parent_emails = request.form.getlist('parent_email[]')

            for i in range(len(parent_names)):
                if parent_names[i].strip():
                    c.execute("""
                        INSERT INTO student_parents 
                        (student_id, parent_name, relation, occupation, phone, email, created_by)
                        VALUES (%s,%s,%s,%s,%s,%s,%s)
                    """, (student_id, parent_names[i], parent_relations[i] if i < len(parent_relations) else 'Guardian',
                          parent_occupations[i] if i < len(parent_occupations) else '',
                          parent_phones[i] if i < len(parent_phones) else '',
                          parent_emails[i] if i < len(parent_emails) else '',
                          session['user_id']))

            sibling_names = request.form.getlist('sibling_name[]')
            sibling_ages = request.form.getlist('sibling_age[]')
            sibling_classes = request.form.getlist('sibling_class[]')
            sibling_schools = request.form.getlist('sibling_school_name[]')
            sibling_student_ids = request.form.getlist('sibling_student_id[]')

            for i in range(len(sibling_names)):
                if sibling_names[i].strip():
                    sib_student_id = sibling_student_ids[i] if sibling_student_ids and sibling_student_ids[i] else None
                    if sib_student_id == '' or sib_student_id == 'None':
                        sib_student_id = None

                    c.execute("""
                        INSERT INTO student_siblings 
                        (student_id, sibling_name, age, class, school_name, sibling_student_id, created_by)
                        VALUES (%s,%s,%s,%s,%s,%s,%s)
                    """, (student_id, sibling_names[i],
                          sibling_ages[i] if i < len(sibling_ages) else None,
                          sibling_classes[i] if i < len(sibling_classes) else '',
                          sibling_schools[i] if i < len(sibling_schools) else '',
                          sib_student_id, session['user_id']))

            conn.commit()
            flash('Student successfully registered!', 'success')
            return redirect(url_for('students'))

        except psycopg2.IntegrityError as e:
            conn.rollback()
            flash(f'Error: {str(e)}', 'error')
            print(f"IntegrityError: {e}")
        except Exception as e:
            conn.rollback()
            flash(f'Error: {str(e)}', 'error')
            print(f"Exception: {e}")
        finally:
            conn.close()

    return render_template('student_form.html',
                           classes=classes_list,
                           all_students=all_students,
                           roles=student_roles,
                           now=datetime.datetime.now())

# ========== CLASSES (Admin + Teacher) ==========
@app.route('/classes')
@login_required
@teacher_required
def classes():
    school_id = get_active_school_id()
    if not school_id:
        flash('Please select a school first', 'error')
        return redirect(url_for('select_school'))

    conn = get_db()
    c = conn.cursor()

    if session['role'] in ('admin', 'school_admin'):
        c.execute("""
            SELECT 
                c.*,
                s.name AS school_name,
                (SELECT COUNT(*) FROM students st WHERE st.class_id = c.id) AS student_count
            FROM classes c
            JOIN schools s ON c.school_id = s.id
            WHERE c.school_id = %s
            ORDER BY c.class_name
        """, (school_id,))
    else:  # Teacher
        c.execute("SELECT id FROM teachers WHERE user_id=%s AND school_id=%s",
                  (session['user_id'], school_id))
        teacher = c.fetchone()
        if not teacher:
            conn.close()
            return render_template('classes.html', classes=[])

        c.execute("""
            SELECT 
                c.*,
                s.name AS school_name,
                (SELECT COUNT(*) FROM students st WHERE st.class_id = c.id) AS student_count
            FROM classes c
            JOIN schools s ON c.school_id = s.id
            JOIN teacher_classes tc ON tc.class_id = c.id
            WHERE tc.teacher_id = %s AND c.school_id = %s
            ORDER BY c.class_name
        """, (teacher[0], school_id))

    classes_list = fetchall_dict(c)
    conn.close()
    return render_template('classes.html', classes=classes_list)


# ========== SUBJECTS (Admin + Teacher) ==========
@app.route('/subjects', methods=['GET', 'POST'])
@login_required
@teacher_required
def subjects():
    conn = get_db()
    c = conn.cursor()
    role = session['role']
    school_id = get_active_school_id()

    # Teacher ho to uska teacher_id nikalo
    teacher_id = None
    if role == 'teacher':
        teacher_id = get_my_teacher_id(c)
        if not teacher_id:
            conn.close()
            return render_template('subjects.html', subjects=[], classes=[])

    # ---------- POST: subject add ----------
    if request.method == 'POST':
        subject_name = request.form.get('subject_name', '').strip()
        class_id = request.form.get('class_id', type=int)
        total_marks = request.form.get('total_marks', 100)
        passing_marks = request.form.get('passing_marks', 40)

        if not subject_name or not class_id:
            flash('Subject name and class are required', 'error')
        elif not belongs_to_school(c, 'classes', class_id, school_id):
            flash('Invalid class', 'error')
        elif role == 'teacher' and not teacher_has_class(c, class_id):
            flash('You are not assigned to this class', 'error')
        else:
            c.execute(
                """INSERT INTO subjects (school_id, class_id, subject_name, total_marks, passing_marks)
                   VALUES (%s,%s,%s,%s,%s)""",
                (school_id, class_id, subject_name, total_marks, passing_marks)
            )
            conn.commit()
            flash('Subject added successfully!', 'success')

    # ---------- GET / dobara list dikhana ----------
    if role in ('admin', 'school_admin'):
        c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
        classes_list = fetchall_dict(c)

        c.execute("""
            SELECT sub.*, c.class_name, c.section
            FROM subjects sub
            JOIN classes c ON sub.class_id = c.id
            WHERE sub.school_id = %s
            ORDER BY c.class_name, sub.subject_name
        """, (school_id,))
        subjects_list = fetchall_dict(c)
    else:  # teacher
        c.execute("""
            SELECT DISTINCT c.id, c.class_name, c.section
            FROM classes c
            JOIN teacher_classes tc ON tc.class_id = c.id
            WHERE tc.teacher_id = %s AND c.school_id = %s
            ORDER BY c.class_name
        """, (teacher_id, school_id))
        classes_list = fetchall_dict(c)

        c.execute("""
            SELECT sub.id, sub.subject_name, sub.total_marks,
                   sub.passing_marks, sub.school_id, sub.class_id,
                   c.class_name, c.section
            FROM subjects sub
            JOIN classes c ON sub.class_id = c.id
            WHERE sub.school_id = %s
              AND sub.class_id IN (SELECT class_id FROM teacher_classes WHERE teacher_id = %s)
            ORDER BY c.class_name, sub.subject_name
        """, (school_id, teacher_id))
        subjects_list = fetchall_dict(c)

    conn.close()
    return render_template('subjects.html', subjects=subjects_list, classes=classes_list)


# ========== MARKS ENTRY (Admin + Teacher) ==========
@app.route('/marks', methods=['GET', 'POST'])
@login_required
@teacher_required
def marks():
    conn = get_db(); c = conn.cursor()
    role = session['role']
    school_id = get_active_school_id()

    teacher = None
    classes_list = []
    teachers_list = []

    if role in ('admin', 'school_admin'):
        c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
        classes_list = fetchall_dict(c)
        c.execute("SELECT * FROM teachers WHERE school_id=%s", (school_id,))
        teachers_list = fetchall_dict(c)
    else:
        c.execute("SELECT * FROM teachers WHERE user_id=%s", (session['user_id'],))
        teacher = fetchone_dict(c)
        if teacher:
            c.execute("""SELECT c.* FROM classes c
                         JOIN teacher_classes tc ON tc.class_id = c.id
                         WHERE tc.teacher_id = %s ORDER BY c.class_name""", (teacher['id'],))
            classes_list = fetchall_dict(c)

    if request.method == 'POST':
        def bail(msg):
            conn.close()
            flash(msg, 'error')
            return redirect(url_for('marks'))

        class_id   = request.form.get('class_id', type=int)
        subject_id = request.form.get('subject_id', type=int)
        exam_type  = request.form.get('exam_type', 'Annual')
        academic_year = request.form.get('academic_year', str(datetime.datetime.now().year))

        if not school_id:
            return bail('School not selected.')
        if not class_id or not subject_id or \
           not belongs_to_school(c, 'classes', class_id, school_id) or \
           not belongs_to_school(c, 'subjects', subject_id, school_id):
            return bail('Invalid class/subject')

        # subject isi class ka ho
        c.execute("SELECT total_marks FROM subjects WHERE id=%s AND class_id=%s",
                  (subject_id, class_id))
        subj = c.fetchone()
        if not subj:
            return bail('This subject does not belong to the selected class')
        total_marks = subj[0]

        # teacher_id
        if role == 'teacher':
            if not teacher or not teacher_has_class(c, class_id):
                return bail('You do not have permission to enter marks for this class')
            teacher_id = teacher['id']
        else:
            teacher_id = request.form.get('teacher_id', type=int)
            if teacher_id and not belongs_to_school(c, 'teachers', teacher_id, school_id):
                return bail('Invalid teacher')

        # sirf isi class + school ke students allowed
        c.execute("SELECT id FROM students WHERE class_id=%s AND school_id=%s", (class_id, school_id))
        valid_students = {r[0] for r in c.fetchall()}

        student_ids   = request.form.getlist('student_id[]')
        obtained_list = request.form.getlist('obtained_marks[]')

        saved = 0
        for sid, marks_val in zip(student_ids, obtained_list):
            if not marks_val.strip():
                continue
            try:
                sid = int(sid)
                mv = float(marks_val)
            except ValueError:
                return bail('Invalid student or marks value')
            if sid not in valid_students:
                return bail('A student in the list does not belong to this class')
            if mv < 0 or mv > total_marks:
                return bail(f'Marks must be between 0 and {total_marks}')

            c.execute("""SELECT id FROM marks WHERE student_id=%s AND subject_id=%s
                         AND exam_type=%s AND academic_year=%s""",
                      (sid, subject_id, exam_type, academic_year))
            existing = c.fetchone()
            if existing:
                c.execute("UPDATE marks SET obtained_marks=%s, entered_at=NOW() WHERE id=%s",
                          (mv, existing[0]))
            else:
                c.execute("""INSERT INTO marks (student_id, subject_id, class_id, school_id,
                                teacher_id, obtained_marks, exam_type, academic_year)
                             VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                          (sid, subject_id, class_id, school_id,
                           teacher_id, mv, exam_type, academic_year))
            saved += 1

        conn.commit(); conn.close()
        flash(f"{saved} students' marks have been saved!", 'success')
        return redirect(url_for('marks'))

    conn.close()
    return render_template('marks_entry.html', classes=classes_list, teachers=teachers_list,
                           teacher=teacher, role=role, now=datetime.datetime.now())


# ========== RESULT CARD (All Roles) ==========
@app.route('/result/<int:student_id>')
@login_required
def result_card(student_id):
    role = session['role']          # <-- PEHLE define karein
    conn = get_db()
    c = conn.cursor()

    # Admin bhi active school ke andar hi dekhe (wo school switch kar sakta hai)
    if not belongs_to_school(c, 'students', student_id):
        conn.close()
        flash('Not allowed', 'error')
        return redirect(url_for('dashboard'))



    if role == 'student':
        c.execute("SELECT id FROM students WHERE user_id=%s", (session['user_id'],))
        student_record = c.fetchone()
        if not student_record or student_record[0] != student_id:
            flash('You can only view your own result', 'error')
            conn.close()
            return redirect(url_for('dashboard'))
    elif role == 'teacher':
        c.execute("SELECT class_id FROM students WHERE id=%s", (student_id,))
        student_class = c.fetchone()
        if student_class:
            c.execute("""
                SELECT id FROM teacher_classes 
                WHERE teacher_id = (SELECT id FROM teachers WHERE user_id=%s) 
                AND class_id = %s
            """, (session['user_id'], student_class[0]))
            if not c.fetchone():
                flash('You can only view the results of students in your own class', 'error')
                conn.close()
                return redirect(url_for('dashboard'))



    elif role == 'parent':
           c.execute("""
              SELECT id FROM parent_children 
              WHERE parent_user_id=%s AND student_id=%s
           """, (session['user_id'], student_id))
           if not c.fetchone():
              flash('You cannot view this student\'s result', 'error')
              conn.close()
              return redirect(url_for('parent_dashboard'))
    exam_type = request.args.get('exam_type', 'Annual')
    academic_year = request.args.get('academic_year', str(datetime.datetime.now().year))

    c.execute("""
        SELECT st.*, c.class_name, c.section,
               s.name AS school_name,
               s.address AS school_address,
               s.logo AS school_logo
        FROM students st
        LEFT JOIN classes c ON st.class_id = c.id
        JOIN schools s ON st.school_id = s.id
        WHERE st.id = %s
    """, (student_id,))
    student = fetchone_dict(c)

    if not student:
        flash('Not find student', 'error')
        conn.close()
        return redirect(url_for('students' if role != 'student' else 'dashboard'))

    c.execute("""
        SELECT m.*, sub.subject_name, sub.total_marks, sub.passing_marks,
               t.full_name AS teacher_name
        FROM marks m
        JOIN subjects sub ON m.subject_id = sub.id
        LEFT JOIN teachers t ON m.teacher_id = t.id
        WHERE m.student_id = %s AND m.exam_type = %s AND m.academic_year = %s
        ORDER BY sub.subject_name
    """, (student_id, exam_type, academic_year))
    marks_data = fetchall_dict(c)

    total_obtained = sum(m['obtained_marks'] for m in marks_data)
    total_marks_sum = sum(m['total_marks'] for m in marks_data)
    percentage = (total_obtained / total_marks_sum * 100) if total_marks_sum > 0 else 0

    if percentage >= 90:
        grade = 'A+'
    elif percentage >= 80:
        grade = 'A'
    elif percentage >= 70:
        grade = 'B'
    elif percentage >= 60:
        grade = 'C'
    elif percentage >= 50:
        grade = 'D'
    else:
        grade = 'F'

    status = 'PASS' if (
            percentage >= 40 and all(m['obtained_marks'] >= m['passing_marks'] for m in marks_data)) else 'FAIL'

    class_teacher = None
    if student.get('class_id'):
        c.execute("""
            SELECT t.full_name
            FROM teacher_classes tc
            JOIN teachers t ON tc.teacher_id = t.id
            WHERE tc.class_id = %s AND tc.is_primary = TRUE
            LIMIT 1
        """, (student['class_id'],))
        class_teacher = fetchone_dict(c)

    conn.close()
    return render_template('result_card.html',
                           student=student,
                           marks=marks_data,
                           total_obtained=total_obtained,
                           total_marks=total_marks_sum,
                           percentage=round(percentage, 2),
                           grade=grade,
                           status=status,
                           class_teacher=class_teacher,
                           exam_type=exam_type,
                           academic_year=academic_year)


# ========== STUDENT MY RESULT ==========
@app.route('/my_result')
@login_required
def my_result():
    if session['role'] != 'student':
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM students WHERE user_id=%s", (session['user_id'],))
    student = fetchone_dict(c)
    conn.close()

    if student:
        return redirect(url_for('result_card', student_id=student['id']))

    flash('Your student record was not found', 'error')
    return redirect(url_for('dashboard'))


# ========== OTHER ROUTES (Admin Only) ==========
@app.route('/users')
@login_required
@school_admin_or_super_admin_required
def users():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()
    c.execute("""
        SELECT u.id, u.username, u.full_name, u.role, u.school_id,
             u.email, u.is_active, u.created_date,
             s.name AS school_name
        FROM users u
        LEFT JOIN schools s ON u.school_id = s.id
        WHERE u.school_id = %s
        ORDER BY u.role, u.full_name
    """, (school_id,))


    users_list = fetchall_dict(c)

    c.execute("SELECT * FROM roles WHERE school_id = %s ORDER BY role_name", (school_id,))
    roles = fetchall_dict(c)

    conn.close()
    return render_template('users.html', users=users_list, roles=roles)

@app.route('/users/toggle/<int:user_id>', methods=['POST'])
@login_required
@school_admin_or_super_admin_required
def toggle_user(user_id):
    school_id = get_active_school_id()
    if user_id == session['user_id']:
        flash('You cannot deactivate your own account', 'error')
        return redirect(url_for('users'))

    conn = get_db()
    c = conn.cursor()
    # super admin ho ya school admin, dono sirf active school ke users
    c.execute("SELECT is_active FROM users WHERE id=%s AND school_id=%s AND role <> 'admin'",
              (user_id, school_id))
    row = c.fetchone()
    if not row:
        conn.close()
        flash('User not found in your school', 'error')
        return redirect(url_for('users'))

    c.execute("UPDATE users SET is_active=%s WHERE id=%s", (not row[0], user_id))
    conn.commit()
    conn.close()
    flash('User status has been updated!', 'success')
    return redirect(url_for('users'))



@app.route('/assignments', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def assignments():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers_list = fetchall_dict(c)

    c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    classes_list = fetchall_dict(c)

    if request.method == 'POST':
        teacher_id = request.form.get('teacher_id', type=int)
        class_ids = request.form.getlist('class_ids')
        is_primary = bool(int(request.form.get('is_primary', 0)))

        if not teacher_id or not class_ids:
            flash('Please select both a teacher and a class', 'error')
        elif not belongs_to_school(c, 'teachers', teacher_id, school_id) or \
              not all_belong_to_school(c, 'classes', class_ids, school_id):
            flash('Invalid teacher or class', 'error')
        else:
            for class_id in class_ids:


                c.execute(
                    "SELECT id FROM teacher_classes WHERE teacher_id=%s AND class_id=%s",
                    (teacher_id, class_id)
                )
                if not c.fetchone():
                    c.execute(
                        "INSERT INTO teacher_classes (teacher_id, class_id, school_id, is_primary) VALUES (%s,%s,%s,%s)",
                        (teacher_id, class_id, school_id, is_primary)
                    )
            conn.commit()
            flash('Teacher has been assigned to the class!', 'success')

    c.execute("""
        SELECT tc.*, t.full_name AS teacher_name, c.class_name, c.section
        FROM teacher_classes tc
        JOIN teachers t ON tc.teacher_id = t.id
        JOIN classes c ON tc.class_id = c.id
        WHERE tc.school_id = %s
        ORDER BY t.full_name
    """, (school_id,))
    assignments_list = fetchall_dict(c)

    conn.close()
    return render_template('assignments.html',
                           teachers=teachers_list,
                           classes=classes_list,
                           assignments=assignments_list)


# ========== AJAX ENDPOINTS ==========
@app.route('/get_students/<int:class_id>')
@login_required
@teacher_required
def get_students(class_id):
    conn = get_db(); c = conn.cursor()
    school_id = get_active_school_id()

    if not belongs_to_school(c, 'classes', class_id, school_id):
        conn.close(); return jsonify([])
    if session['role'] == 'teacher' and not teacher_has_class(c, class_id):
        conn.close(); return jsonify([])

    c.execute("""SELECT id, full_name, student_code FROM students
                 WHERE class_id=%s AND school_id=%s ORDER BY full_name""",
              (class_id, school_id))
    students = fetchall_dict(c)
    conn.close()
    return jsonify(students)


@app.route('/get_subjects/<int:class_id>')
@login_required
@teacher_required
def get_subjects(class_id):
    conn = get_db(); c = conn.cursor()
    school_id = get_active_school_id()

    if not belongs_to_school(c, 'classes', class_id, school_id):
        conn.close(); return jsonify([])
    if session['role'] == 'teacher' and not teacher_has_class(c, class_id):
        conn.close(); return jsonify([])

    c.execute("SELECT * FROM subjects WHERE class_id=%s AND school_id=%s ORDER BY subject_name",
              (class_id, school_id))
    subjects_list = fetchall_dict(c)
    conn.close()
    return jsonify(subjects_list)


# ========== TEACHER SUBJECTS ASSIGNMENT ==========
@app.route('/teacher_subjects', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def teacher_subjects():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers_list = fetchall_dict(c)

    c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name, section", (school_id,))
    classes_list = fetchall_dict(c)

    if request.method == 'POST':
        teacher_id = request.form.get('teacher_id')
        if not belongs_to_school(c, 'teachers', teacher_id, school_id):
            conn.close()
            flash('Invalid teacher', 'error')
            return redirect(url_for('teacher_subjects'))
        subject_names   = request.form.getlist('subject_name[]')
        class_ids       = request.form.getlist('class_id[]')
        total_marks_l   = request.form.getlist('total_marks[]')
        passing_marks_l = request.form.getlist('passing_marks[]')

        if not teacher_id:
            flash('Please select a teacher', 'error')
            conn.close()
            return redirect(url_for('teacher_subjects'))

        saved = 0
        for i in range(len(subject_names)):
            name = subject_names[i].strip() if i < len(subject_names) else ''
            class_id = class_ids[i] if i < len(class_ids) else ''
            if not name or not class_id:
                continue
                # incomplete row, skip karo
            if not belongs_to_school(c, 'classes', class_id, school_id):
                continue

            total_marks = total_marks_l[i] if i < len(total_marks_l) and total_marks_l[i] else 100
            passing_marks = passing_marks_l[i] if i < len(passing_marks_l) and passing_marks_l[i] else 40

            # Subject already is class ke liye exist karta hai?
            c.execute("""
                SELECT id FROM subjects
                WHERE school_id=%s AND class_id=%s AND LOWER(subject_name)=LOWER(%s)
            """, (school_id, class_id, name))
            existing_subject = c.fetchone()

            if existing_subject:
                subject_id = existing_subject[0]
            else:
                c.execute("""
                    INSERT INTO subjects (school_id, class_id, subject_name, total_marks, passing_marks)
                    VALUES (%s,%s,%s,%s,%s) RETURNING id
                """, (school_id, class_id, name, total_marks, passing_marks))
                subject_id = c.fetchone()[0]

            # Already isi teacher ko assign hai?
            c.execute("""
                SELECT id FROM teacher_subjects WHERE teacher_id=%s AND subject_id=%s
            """, (teacher_id, subject_id))
            if not c.fetchone():
                c.execute("""
                    INSERT INTO teacher_subjects (teacher_id, subject_id, school_id)
                    VALUES (%s,%s,%s)
                """, (teacher_id, subject_id, school_id))
                saved += 1

        if saved == 0:
            flash('No valid subject row found — Subject Name and Class are both required', 'error')
        else:
            conn.commit()
            flash(f'{saved} subject(s) have been assigned to the teacher!', 'success')

        conn.close()
        return redirect(url_for('teacher_subjects'))

    conn.close()
    return render_template('teacher_subjects.html',
                           teachers=teachers_list,
                           classes=classes_list,
                           current_year=datetime.datetime.now().year)


@app.route('/get_teacher_subjects/<int:teacher_id>')
@login_required
@school_admin_only_required
def get_teacher_subjects(teacher_id):
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("""
        SELECT ts.id, sub.subject_name, c.class_name, c.section
        FROM teacher_subjects ts
        JOIN subjects sub ON ts.subject_id = sub.id
        JOIN classes c ON sub.class_id = c.id
        WHERE ts.teacher_id = %s AND ts.school_id = %s
        ORDER BY c.class_name, sub.subject_name
    """, (teacher_id, school_id))
    rows = fetchall_dict(c)
    conn.close()
    for r in rows:
        r['class_name'] = f"{r['class_name']}{' - ' + r['section'] if r.get('section') else ''}"
    return jsonify(rows)


@app.route('/remove_teacher_subject/<int:ts_id>', methods=['POST'])
@login_required
@school_admin_only_required
def remove_teacher_subject(ts_id):
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id FROM teacher_subjects WHERE id=%s AND school_id=%s", (ts_id, school_id))
    if not c.fetchone():
        conn.close()
        return jsonify({'success': False, 'error': 'not found'}), 404
    c.execute("DELETE FROM teacher_subjects WHERE id=%s", (ts_id,))
    conn.commit()
    conn.close()
    return jsonify({'success': True})


@app.route('/classes/add', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def add_class():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT id, name FROM schools WHERE id = %s", (school_id,))
    schools_list = fetchall_dict(c)

    if request.method == 'POST':
        class_name = request.form.get('class_name', '').strip()
        section = request.form.get('section', '')
        academic_year = request.form.get('academic_year', '')

        if not class_name:
            flash('Class name is required', 'error')
            conn.close()
            return render_template('class_form.html', schools=schools_list)

        c.execute(
            "INSERT INTO classes (school_id, class_name, section, academic_year) VALUES (%s,%s,%s,%s)",
            (school_id, class_name, section, academic_year)
        )
        conn.commit()
        conn.close()
        flash('Class successfully added!', 'success')
        return redirect(url_for('classes'))

    conn.close()
    return render_template('class_form.html', schools=schools_list, now=datetime.datetime.now())

@app.route('/classes/<int:class_id>/students')
@login_required
@teacher_required
def class_students(class_id):
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    if not belongs_to_school(c, 'classes', class_id, school_id):
        conn.close()
        flash('Class not found', 'error')
        return redirect(url_for('classes'))

    if session['role'] == 'teacher' and not teacher_has_class(c, class_id):
        conn.close()
        flash('You do not have access to this class', 'error')
        return redirect(url_for('classes'))

    c.execute("""
        SELECT c.*, s.name AS school_name
        FROM classes c
        JOIN schools s ON c.school_id = s.id
        WHERE c.id = %s AND c.school_id = %s
    """, (class_id, school_id))
    class_info = fetchone_dict(c)

    c.execute("""
        SELECT st.*, c.class_name, c.section
        FROM students st
        LEFT JOIN classes c ON st.class_id = c.id
        WHERE st.class_id = %s AND st.school_id = %s
        ORDER BY st.full_name
    """, (class_id, school_id))
    students_list = fetchall_dict(c)

    conn.close()
    return render_template('class_students.html',
                           students=students_list,
                           class_info=class_info)



# ========== STUDENT ENHANCED ROUTES ==========
@app.route('/students/<int:student_id>/edit', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def edit_student(student_id):
    conn = get_db()
    c = conn.cursor()

    school_id = get_active_school_id()
    c.execute("SELECT school_id FROM students WHERE id=%s", (student_id,))
    st_row = c.fetchone()
    if not st_row or st_row[0] != school_id:
       flash('Student not found', 'error')
       conn.close()
       return redirect(url_for('students'))



    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        father_name = request.form.get('father_name', '')
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        dob = request.form.get('date_of_birth', '') or None
        gender = request.form.get('gender', '')
        class_id = request.form.get('class_id', '') or None
        if class_id and not belongs_to_school(c, 'classes', class_id, school_id):
            conn.close()
            flash('Invalid class', 'error')
            return redirect(url_for('students'))
        address_line1 = request.form.get('address_line1', '')
        address_line2 = request.form.get('address_line2', '')
        city = request.form.get('city', '')
        state = request.form.get('state', '')
        postal_code = request.form.get('postal_code', '')
        medical_details = request.form.get('medical_details', '')

        profile_pic = None
        if 'profile_pic' in request.files:
            file = request.files['profile_pic']
            if file and file.filename and allowed_file(file.filename):
                filename = secure_filename(f"student_{student_id}_{file.filename}")
                os.makedirs('static/uploads/students', exist_ok=True)
                file.save(os.path.join('static/uploads/students', filename))
                profile_pic = filename

        if profile_pic:
            c.execute("""
                UPDATE students 
                SET full_name=%s, father_name=%s, email=%s, phone=%s,
                    date_of_birth=%s, gender=%s, class_id=%s,
                    address_line1=%s, address_line2=%s, city=%s, state=%s,
                    postal_code=%s, medical_details=%s, profile_pic=%s,
                    updated_by=%s, updated_date=NOW()
                WHERE id=%s
            """, (full_name, father_name, email, phone, dob, gender, class_id,
                  address_line1, address_line2, city, state, postal_code,
                  medical_details, profile_pic, session['user_id'], student_id))
        else:
            c.execute("""
                UPDATE students 
                SET full_name=%s, father_name=%s, email=%s, phone=%s,
                    date_of_birth=%s, gender=%s, class_id=%s,
                    address_line1=%s, address_line2=%s, city=%s, state=%s,
                    postal_code=%s, medical_details=%s,
                    updated_by=%s, updated_date=NOW()
                WHERE id=%s
            """, (full_name, father_name, email, phone, dob, gender, class_id,
                  address_line1, address_line2, city, state, postal_code,
                  medical_details, session['user_id'], student_id))

        parent_names = request.form.getlist('parent_name[]')
        parent_relations = request.form.getlist('parent_relation[]')
        parent_occupations = request.form.getlist('parent_occupation[]')
        parent_phones = request.form.getlist('parent_phone[]')
        parent_emails = request.form.getlist('parent_email[]')

        c.execute("DELETE FROM student_parents WHERE student_id=%s", (student_id,))

        for i in range(len(parent_names)):
            if parent_names[i].strip():
                c.execute("""
                    INSERT INTO student_parents 
                    (student_id, parent_name, relation, occupation, phone, email, created_by)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                """, (student_id, parent_names[i], parent_relations[i],
                      parent_occupations[i], parent_phones[i], parent_emails[i],
                      session['user_id']))

        sibling_names = request.form.getlist('sibling_name[]')
        sibling_ages = request.form.getlist('sibling_age[]')
        sibling_classes = request.form.getlist('sibling_class[]')
        sibling_schools = request.form.getlist('sibling_school_name[]')
        sibling_student_ids = request.form.getlist('sibling_student_id[]')

        c.execute("DELETE FROM student_siblings WHERE student_id=%s", (student_id,))

        for i in range(len(sibling_names)):
            if sibling_names[i].strip():
                sib_student_id = sibling_student_ids[i] if sibling_student_ids[i] else None
                c.execute("""
                    INSERT INTO student_siblings 
                    (student_id, sibling_name, age, class, school_name, 
                     sibling_student_id, created_by)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                """, (student_id, sibling_names[i], sibling_ages[i],
                      sibling_classes[i], sibling_schools[i],
                      sib_student_id, session['user_id']))

        conn.commit()
        conn.close()
        flash('Student details have been updated!', 'success')
        return redirect(url_for('students'))

    c.execute("""
        SELECT st.*, u.username 
        FROM students st 
        JOIN users u ON st.user_id = u.id 
        WHERE st.id = %s
    """, (student_id,))
    student = fetchone_dict(c)

    if not student:
        flash('Student not found', 'error')
        conn.close()
        return redirect(url_for('students'))

    c.execute("SELECT * FROM student_parents WHERE student_id=%s", (student_id,))
    parents = fetchall_dict(c)

    c.execute("""
        SELECT ss.*, s.full_name as linked_name 
        FROM student_siblings ss
        LEFT JOIN students s ON ss.sibling_student_id = s.id
        WHERE ss.student_id = %s
    """, (student_id,))
    siblings = fetchall_dict(c)

    c.execute("SELECT id, class_name, section FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    classes_list = fetchall_dict(c)

    c.execute("SELECT id, full_name, student_code FROM students WHERE school_id=%s ORDER BY full_name", (school_id,))
    all_students = fetchall_dict(c)

    conn.close()
    return render_template('student_edit.html',
                           student=student,
                           parents=parents,
                           siblings=siblings,
                           classes=classes_list,
                           all_students=all_students)


# ========== TEACHER ENHANCED ROUTES ==========
@app.route('/teachers/<int:teacher_id>/edit', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def edit_teacher(teacher_id):
    conn = get_db()
    c = conn.cursor()

    school_id = get_active_school_id()
    c.execute("SELECT school_id FROM teachers WHERE id=%s", (teacher_id,))
    t_row = c.fetchone()
    if not t_row or t_row[0] != school_id:
       flash('Teacher not found', 'error')
       conn.close()
       return redirect(url_for('teachers'))

    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        subject_spec = request.form.get('subject_specialization', '')
        qualification = request.form.get('qualification', '')
        salary = request.form.get('salary', '') or None
        address = request.form.get('address', '')
        joining_date = request.form.get('joining_date', '') or None
        cnic = request.form.get('cnic', '')

        profile_pic = None
        if 'profile_pic' in request.files:
            file = request.files['profile_pic']
            if file and file.filename and allowed_file(file.filename):
                filename = secure_filename(
                    f"teacher_{teacher_id}_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}_{file.filename}")
                os.makedirs('static/uploads/teachers', exist_ok=True)
                file.save(os.path.join('static/uploads/teachers', filename))
                profile_pic = filename

        if profile_pic:
            c.execute("""
                UPDATE teachers
                SET full_name=%s, email=%s, phone=%s, subject_specialization=%s,
                    qualification=%s, salary=%s, profile_pic=%s, address=%s,
                    joining_date=%s, cnic=%s,
                    updated_by=%s, updated_date=NOW()
                WHERE id=%s
            """, (full_name, email, phone, subject_spec, qualification,
                  salary, profile_pic, address, joining_date, cnic,
                  session['user_id'], teacher_id))
        else:
            c.execute("""
                UPDATE teachers
                SET full_name=%s, email=%s, phone=%s, subject_specialization=%s,
                    qualification=%s, salary=%s, address=%s,
                    joining_date=%s, cnic=%s,
                    updated_by=%s, updated_date=NOW()
                WHERE id=%s
            """, (full_name, email, phone, subject_spec, qualification,
                  salary, address, joining_date, cnic,
                  session['user_id'], teacher_id))

        doc_types = request.form.getlist('doc_type[]')
        doc_names = request.form.getlist('doc_name[]')

        if 'documents' in request.files:
            files = request.files.getlist('documents')
            for idx, file in enumerate(files):
                if file and file.filename:
                    ext = file.filename.rsplit('.', 1)[-1].lower()
                    allowed_docs = {'png', 'jpg', 'jpeg', 'gif', 'pdf', 'doc', 'docx'}
                    if ext in allowed_docs:
                        cert_filename = secure_filename(
                            f"doc_{teacher_id}_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}_{idx}_{file.filename}"
                        )
                        os.makedirs(TEACHER_DOCS_FOLDER, exist_ok=True)
                        file.save(os.path.join(TEACHER_DOCS_FOLDER, cert_filename))
                        doc_type = doc_types[idx] if idx < len(doc_types) else 'Document'
                        doc_name = doc_names[idx] if idx < len(doc_names) else file.filename
                        c.execute("""
                            INSERT INTO teacher_documents
                            (teacher_id, document_type, document_name, file_path, created_by)
                            VALUES (%s,%s,%s,%s,%s)
                        """, (teacher_id, doc_type, doc_name, cert_filename, session['user_id']))

        conn.commit()
        conn.close()
        flash('Teacher details have been updated!', 'success')
        return redirect(url_for('teachers'))

    c.execute("SELECT * FROM teachers WHERE id=%s", (teacher_id,))
    teacher = fetchone_dict(c)

    if not teacher:
        flash('Teacher not found ', 'error')
        conn.close()
        return redirect(url_for('teachers'))

    c.execute("SELECT * FROM teacher_documents WHERE teacher_id=%s ORDER BY id DESC", (teacher_id,))
    documents = fetchall_dict(c)

    conn.close()
    return render_template('teacher_edit.html', teacher=teacher, documents=documents)

#########################################################################################
@app.route('/teachers/document/<int:doc_id>/view')
@login_required
@teacher_required
def download_teacher_document(doc_id):
    conn = get_db(); c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT d.file_path, d.document_name, t.school_id, t.id as teacher_id, t.user_id
        FROM teacher_documents d
        JOIN teachers t ON t.id = d.teacher_id
        WHERE d.id=%s
    """, (doc_id,))
    row = fetchone_dict(c)
    conn.close()

    if not row or row['school_id'] != school_id:
        abort(404)

    # Teacher sirf apni khud ki document dekh sake
    if session['role'] == 'teacher' and row['user_id'] != session['user_id']:
        abort(403)

    filepath = os.path.join(TEACHER_DOCS_FOLDER, row['file_path'])
    if not os.path.exists(filepath):
        abort(404)
    return send_file(filepath, as_attachment=False, download_name=row['document_name'])

############################################################################################

@app.route('/teachers/document/delete/<int:doc_id>', methods=['POST'])
@login_required
@school_admin_only_required
def delete_teacher_document(doc_id):
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT d.file_path FROM teacher_documents d
        JOIN teachers t ON t.id = d.teacher_id
        WHERE d.id=%s AND t.school_id=%s
    """, (doc_id, school_id))
    row = c.fetchone()
    if row:
        filepath = os.path.join(TEACHER_DOCS_FOLDER, row[0])
        if os.path.exists(filepath):
            os.remove(filepath)
        c.execute("DELETE FROM teacher_documents WHERE id=%s", (doc_id,))
        conn.commit()
        flash('Document deleted successfully!', 'success')
    else:
        flash('Not allowed', 'error')    
    conn.close()
    return redirect(request.referrer or url_for('teachers'))


# ========== TEACHER ATTENDANCE (Admin only, all schools) ==========
@app.route('/attendance/teacher', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def teacher_attendance():
    school_id = get_active_school_id()
    today = datetime.date.today()

    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers = fetchall_dict(c)

    attendance_date = request.form.get('attendance_date', str(today)) \
        if request.method == 'POST' else str(today)

    existing = {}
    if attendance_date:
        c.execute("""
            SELECT teacher_id, status
            FROM teacher_attendance
            WHERE school_id=%s AND attendance_date=%s
        """, (school_id, attendance_date))
        for row in c.fetchall():
            existing[row[0]] = row[1]

    conn.close()
    return render_template('teacher_attendance.html',
                           teachers=teachers,
                           attendance_date=attendance_date,
                           existing=existing,
                           today=today)


@app.route('/attendance/teacher/save', methods=['POST'])
@login_required
@school_admin_or_super_admin_required
def save_teacher_attendance():
    school_id = get_active_school_id()
    attendance_date = request.form.get('attendance_date')
    marked_by = session['user_id']

    if not attendance_date:
        flash('Date is required', 'error')
        return redirect(url_for('teacher_attendance'))

    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT id FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers = c.fetchall()

    if not teachers:
        flash('No teacher found', 'error')
        conn.close()
        return redirect(url_for('teacher_attendance'))

    saved_count = 0
    for teacher_row in teachers:
        teacher_id = teacher_row[0]

        status = request.form.get(f'status_{teacher_id}', 'Present')

        # Postgres: INSERT ... ON CONFLICT (upsert) instead of SQL Server MERGE
        c.execute("""
            INSERT INTO teacher_attendance (teacher_id, school_id, attendance_date, status, marked_by)
            VALUES (%s, %s, %s, %s, %s)
            ON CONFLICT (teacher_id, attendance_date)
            DO UPDATE SET status = EXCLUDED.status, marked_by = EXCLUDED.marked_by
        """, (teacher_id, school_id, attendance_date, status, marked_by))

        saved_count += 1

    conn.commit()
    conn.close()
    flash(f'{saved_count} teachers\' attendance has been saved!', 'success')
    return redirect(url_for('teacher_attendance'))


# Teacher attendance history / report
@app.route('/attendance/teacher/report')
@login_required
@school_admin_or_super_admin_required
def teacher_attendance_report():
    school_id = get_active_school_id()
    month = request.args.get('month', datetime.date.today().strftime('%Y-%m'))

    conn = get_db()
    c = conn.cursor()

    c.execute("""
        SELECT t.full_name, t.id as teacher_id,
               ta.attendance_date, ta.status
        FROM teachers t
        LEFT JOIN teacher_attendance ta
            ON ta.teacher_id = t.id
            AND TO_CHAR(ta.attendance_date, 'YYYY-MM') = %s
        WHERE t.school_id = %s
        ORDER BY t.full_name, ta.attendance_date
    """, (month, school_id))
    rows = fetchall_dict(c)
    conn.close()

    from collections import defaultdict
    import calendar

    year_num, month_num = map(int, month.split('-'))
    days_in_month = calendar.monthrange(year_num, month_num)[1]
    dates = [f"{month}-{str(d).zfill(2)}" for d in range(1, days_in_month + 1)]

    teachers_map = defaultdict(lambda: {'name': '', 'attendance': {}})
    for row in rows:
        tid = row['teacher_id']
        teachers_map[tid]['name'] = row['full_name']
        if row['attendance_date']:
            date_str = str(row['attendance_date'])[:10]
            teachers_map[tid]['attendance'][date_str] = row['status']

    return render_template('teacher_attendance_report.html',
                           teachers_map=dict(teachers_map),
                           dates=dates,
                           month=month)


# ========== STUDENT ATTENDANCE (Admin + Teacher) ==========
@app.route('/attendance/student', methods=['GET', 'POST'])
@login_required
@teacher_required
def student_attendance():
    school_id = get_active_school_id()
    today = datetime.date.today()

    conn = get_db()
    c = conn.cursor()
    if session['role'] in ('admin', 'school_admin'):
        c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    else:
        tid = get_my_teacher_id(c)
        if not tid:
            conn.close()
            return render_template('student_attendance.html', classes=[], today=today)
        c.execute("""
            SELECT c.* FROM classes c
            JOIN teacher_classes tc ON tc.class_id = c.id
            WHERE tc.teacher_id = %s AND c.school_id = %s
            ORDER BY c.class_name
        """, (tid, school_id))
    classes_list = fetchall_dict(c)

    selected_class = None
    students = []
    attendance_date = str(today)
    existing = {}

    if request.method == 'POST':
        selected_class = request.form.get('class_id', type=int)
        attendance_date = request.form.get('attendance_date', str(today))

        # sirf wahi class jo upar ki allowed list mein hai
        if selected_class not in {cl['id'] for cl in classes_list}:
            selected_class = None

        if selected_class:
            c.execute("SELECT * FROM students WHERE class_id=%s AND school_id=%s ORDER BY full_name",
                      (selected_class, school_id))
            students = fetchall_dict(c)

            c.execute("""
                SELECT student_id, status, remarks
                FROM student_attendance
                WHERE class_id=%s AND school_id=%s AND attendance_date=%s
            """, (selected_class, school_id, attendance_date))
            for row in c.fetchall():
                existing[row[0]] = {'status': row[1], 'remarks': row[2] or ''}

    conn.close()
    return render_template('student_attendance.html',
                           classes=classes_list,
                           selected_class=selected_class,
                           students=students,
                           attendance_date=attendance_date,
                           existing=existing,
                           today=today)


@app.route('/attendance/student/save', methods=['POST'])
@login_required
@teacher_required
def save_student_attendance():
    class_id = request.form.get('class_id', type=int)
    attendance_date = request.form.get('attendance_date')
    school_id = get_active_school_id()
    marked_by = session['user_id']

    student_ids = request.form.getlist('student_id[]')
    statuses = request.form.getlist('status[]')
    remarks_list = request.form.getlist('remarks[]')

    if not attendance_date or not class_id or not student_ids:
        flash('Class, date, and student attendance are required', 'error')
        return redirect(url_for('student_attendance'))

    conn = get_db()
    c = conn.cursor()

    if not belongs_to_school(c, 'classes', class_id, school_id):
        conn.close()
        flash('Invalid class', 'error')
        return redirect(url_for('student_attendance'))
    if session['role'] == 'teacher' and not teacher_has_class(c, class_id):
        conn.close()
        flash('You do not have access to this class', 'error')
        return redirect(url_for('student_attendance'))

    c.execute("SELECT id FROM students WHERE class_id=%s AND school_id=%s", (class_id, school_id))
    valid_students = {r[0] for r in c.fetchall()}

    saved = 0
    for i, sid in enumerate(student_ids):
        try:
            sid = int(sid)
        except ValueError:
            continue
        if sid not in valid_students:
            conn.rollback()
            conn.close()
            flash('A student in the list does not belong to this class', 'error')
            return redirect(url_for('student_attendance'))

        status = statuses[i] if i < len(statuses) else 'Absent'
        remarks = remarks_list[i] if i < len(remarks_list) else ''
        c.execute("""
            INSERT INTO student_attendance
            (student_id, class_id, school_id, attendance_date,
             status, remarks, marked_by, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
            ON CONFLICT (student_id, attendance_date)
            DO UPDATE SET status = EXCLUDED.status,
                          remarks = EXCLUDED.remarks,
                          marked_by = EXCLUDED.marked_by,
                          updated_by = EXCLUDED.marked_by,
                          updated_date = NOW()
        """, (sid, class_id, school_id, attendance_date,
              status, remarks, marked_by, marked_by))
        saved += 1

    conn.commit()
    conn.close()
    flash(f"{saved} students' attendance has been saved!", 'success')
    return redirect(url_for('student_attendance'))





# ========== FEE COLLECTION ROUTE ==========
@app.route('/fee_collection', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def fee_collection():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    classes = fetchall_dict(c)

    if request.method == 'POST':
        class_id = request.form.get('class_id', type=int)
        if not class_id or not belongs_to_school(c, 'classes', class_id, school_id):
            conn.close()
            flash('Invalid class', 'error')
            return redirect(url_for('fee_collection'))

        attendance_date = request.form.get('attendance_date', datetime.date.today())

        c.execute("SELECT * FROM students WHERE class_id=%s AND school_id=%s ORDER BY full_name",
                  (class_id, school_id))
        students = fetchall_dict(c)
        conn.close()

        return render_template('fee_collection.html',
                               classes=classes,
                               selected_class=class_id,
                               students=students,
                               attendance_date=attendance_date,
                               now=datetime.datetime.now())

    conn.close()
    return render_template('fee_collection.html',
                           classes=classes,
                           now=datetime.datetime.now(),
                           students=[])


@app.route('/fee_collection/save', methods=['POST'])
@login_required
@school_admin_or_super_admin_required
def save_fee():
    school_id = get_active_school_id()
    student_id = request.form.get('student_id', type=int)
    class_id = request.form.get('class_id', type=int)
    month = request.form.get('month')
    year = request.form.get('year')
    payment_mode = request.form.get('payment_mode')
    transaction_reference = request.form.get('transaction_reference', '')
    remarks = request.form.get('remarks', '')
    try:
        amount = float(request.form.get('amount', ''))
        if amount <= 0:
            raise ValueError
    except ValueError:
        flash('Invalid amount', 'error')
        return redirect(url_for('fee_collection'))

    conn = get_db()
    c = conn.cursor()

    # student isi class + isi school ka hona chahiye
    if not student_id or not class_id or not belongs_to_school(c, 'classes', class_id, school_id):
        conn.close()
        flash('Invalid student/class', 'error')
        return redirect(url_for('fee_collection'))
    c.execute("SELECT 1 FROM students WHERE id=%s AND class_id=%s AND school_id=%s",
              (student_id, class_id, school_id))
    if not c.fetchone():
        conn.close()
        flash('Invalid student/class', 'error')
        return redirect(url_for('fee_collection'))

    collected_by = session['user_id']
    receipt_number = f"FEE-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"

    c.execute("""
        INSERT INTO fee_collections
        (student_id, school_id, class_id, month, year, amount,
         payment_mode, transaction_reference, remarks, collected_by,
         receipt_number, created_by)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id
    """, (student_id, school_id, class_id, month, year, amount,
          payment_mode, transaction_reference, remarks, collected_by,
          receipt_number, session['user_id']))
    fee_id = c.fetchone()[0]
    conn.commit()

    c.execute("""
        SELECT fc.*, s.full_name as student_name, s.student_code,
               c.class_name, u.full_name as collector_name,
               sc.name as school_name
        FROM fee_collections fc
        JOIN students s ON fc.student_id = s.id
        JOIN classes c ON fc.class_id = c.id
        JOIN users u ON fc.collected_by = u.id
        JOIN schools sc ON fc.school_id = sc.id
        WHERE fc.id = %s
    """, (fee_id,))
    receipt = fetchone_dict(c)
    conn.close()
    flash(f'Fee collection successful! Receipt: {receipt_number}', 'success')
    return render_template('fee_receipt.html', receipt=receipt)





@app.route('/teacher/<int:teacher_id>')
@login_required
@teacher_required
def view_teacher(teacher_id):
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM teachers WHERE id=%s", (teacher_id,))
    teacher = fetchone_dict(c)
    if not teacher:
        flash('Teacher nahi mila', 'error')


    school_id = get_active_school_id()

    c.execute("SELECT * FROM teachers WHERE id=%s", (teacher_id,))
    teacher = fetchone_dict(c)

    if not teacher:
        flash('Teacher not found', 'error')
        conn.close()
        return redirect(url_for('teachers'))

    if teacher.get('school_id') != school_id:
        flash('You do not have access to this teacher', 'error')

        conn.close()
        return redirect(url_for('teachers'))
    c.execute("SELECT * FROM teacher_documents WHERE teacher_id=%s ORDER BY id DESC", (teacher_id,))
    documents = fetchall_dict(c)


    conn.close()
    return render_template('view_teacher.html', teacher=teacher, documents=documents)


@app.route('/get_classes_by_school')
@login_required
@teacher_required
def get_classes_by_school():
    school_id = get_active_school_id()   # request.args se nahi
    if not school_id:
        return jsonify([])
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, class_name, section FROM classes WHERE school_id=%s ORDER BY class_name", (school_id,))
    classes = fetchall_dict(c)
    conn.close()
    return jsonify(classes)

@app.route('/get_teachers_by_school')
@login_required
@teacher_required
def get_teachers_by_school():
    school_id = get_active_school_id()   # request.args se nahi
    if not school_id:
        return jsonify([])
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, full_name, teacher_code FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers = fetchall_dict(c)
    conn.close()
    return jsonify(teachers)


################################################### notices ########################################
# ========== NOTICE BOARD ROUTES ==========

@app.route('/notices/manage', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def manage_notices():
    school_id = get_active_school_id()

    if not school_id:
        flash('School not found!', 'error')
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()

    if request.method == 'POST':
        title = request.form.get('title', '').strip()
        body = request.form.get('body', '')
        recipient_role = request.form.get('recipient_role', 'all')

        if not title:
            flash('Title is required', 'error')
            return redirect(url_for('manage_notices'))

        image_filename = None
        if 'notice_image' in request.files:
            file = request.files['notice_image']
            if file and file.filename and allowed_file(file.filename):
                filename = secure_filename(f"notice_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}_{file.filename}")
                os.makedirs('static/uploads/notices', exist_ok=True)
                file.save(os.path.join('static/uploads/notices', filename))
                image_filename = filename

        c.execute("""
            INSERT INTO notices (school_id, title, body, image_path, created_by, created_date)
            VALUES (%s, %s, %s, %s, %s, NOW()) RETURNING id
        """, (school_id, title, body, image_filename, session['user_id']))

        notice_id = c.fetchone()[0]

        c.execute("""
            INSERT INTO notice_recipients (notice_id, role)
            VALUES (%s, %s)
        """, (notice_id, recipient_role))

        conn.commit()
        flash('Notice publish ho gaya!', 'success')
        return redirect(url_for('manage_notices'))

    c.execute("""
        SELECT n.*, u.full_name as creator_name,
               TO_CHAR(n.created_date, 'DD-Mon-YYYY HH12:MI AM') as formatted_date
        FROM notices n
        JOIN users u ON n.created_by = u.id
        WHERE n.school_id = %s
        ORDER BY n.created_date DESC
    """, (school_id,))
    notices = fetchall_dict(c)
    conn.close()

    return render_template('manage_notices.html', notices=notices)


@app.route('/notices')
@login_required
def view_notices():
    school_id = get_active_school_id()
    role = session['role']

    if not school_id:
        flash('School not found!', 'error')
        return render_template('view_notices.html', notices=[])

    conn = get_db()
    c = conn.cursor()

    c.execute("""
        SELECT n.*, u.full_name as creator_name,
               TO_CHAR(n.created_date, 'DD-Mon-YYYY HH12:MI AM') as formatted_date
        FROM notices n
        JOIN users u ON n.created_by = u.id
        JOIN notice_recipients nr ON n.id = nr.notice_id
        WHERE n.school_id = %s 
          AND n.is_active = TRUE
          AND (nr.role = 'all' OR nr.role = %s)
        ORDER BY n.created_date DESC
    """, (school_id, role))

    notices = fetchall_dict(c)
    conn.close()

    return render_template('view_notices.html', notices=notices)


@app.route('/notices/delete/<int:notice_id>', methods=['POST'])
@login_required
@school_admin_only_required
def delete_notice(notice_id):
    conn = get_db()
    c = conn.cursor()

    school_id = get_active_school_id()
    c.execute("SELECT id FROM notices WHERE id=%s AND school_id=%s", (notice_id, school_id))
    if c.fetchone():
        c.execute("UPDATE notices SET is_active=FALSE WHERE id=%s", (notice_id,))
        conn.commit()
        flash('Notice deleted successfully!', 'success')
    else:
        flash('You cannot delete this notice', 'error')
    conn.close()
    return redirect(url_for('manage_notices'))


# ========== SCHOOL ADMIN SIGNUP (Public - koi bhi access kar sakta hai) ==========
@app.route('/school_admin_signup', methods=['GET', 'POST'])
def school_admin_signup():
    if 'user_id' in session and session.get('role') == 'admin':
        return redirect(url_for('schools'))

    if request.method == 'POST':
        school_name = request.form.get('name', '').strip()
        school_address = request.form.get('address', '')
        school_phone = request.form.get('phone', '')
        school_email = request.form.get('email', '')
        school_city = request.form.get('city', '')

        full_name = request.form.get('full_name', '').strip()
        admin_email = request.form.get('admin_email', '') or school_email
        admin_phone = request.form.get('admin_phone', '') or school_phone
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        confirm_password = request.form.get('confirm_password', '')

        if not school_name or not username or not password or not full_name:
            flash('School name, username, password, and full name are required', 'error')
            return render_template('school_form.html')

        if password != confirm_password:
            flash('Password and confirm password do not match', 'error')
            return render_template('school_form.html')

        conn = get_db()
        c = conn.cursor()
        try:
            c.execute("SELECT id FROM users WHERE username=%s", (username,))
            if c.fetchone():
                flash('This username already exists!', 'error')
                return render_template('school_form.html')

            logo = None
            if 'logo' in request.files:
                file = request.files['logo']
                if file and file.filename and allowed_file(file.filename):
                    filename = secure_filename(file.filename)
                    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
                    file.save(os.path.join(UPLOAD_FOLDER, filename))
                    logo = filename

            otp = generate_otp()
            otp_expiry = datetime.datetime.now() + datetime.timedelta(minutes=10)

            # Koi bhi DB insert nahi — sara data OTP verify hone tak session mein rehta hai
            session['pending_signup'] = {
                'school_name': school_name,
                'school_address': school_address,
                'school_phone': school_phone,
                'school_email': school_email,
                'school_city': school_city,
                'logo': logo,
                'full_name': full_name,
                'admin_email': admin_email,
                'admin_phone': admin_phone,
                'username': username,
                'password_hash': hash_password(password),
                'otp_hash': hash_otp(otp),
                'otp_expiry': otp_expiry.isoformat(),
                'otp_attempts': 0,
            }

            email_sent = send_otp_email(admin_email, otp, full_name)

            if email_sent:
                flash(f'An OTP has been sent to your email ({admin_email}). Please check your inbox and verify it.', 'success')
            else:
                flash('OTP email could not be sent. Please try "Resend OTP".', 'error')

            return redirect(url_for('verify_otp'))

        except Exception as e:
            flash(f'Error: {str(e)}', 'error')
        finally:
            conn.close()

    return render_template('school_form.html')


@app.route('/verify_otp', methods=['GET', 'POST'])
def verify_otp():
    pending = session.get('pending_signup')

    if not pending:
        flash('Your session has expired. Please register again.', 'error')
        return redirect(url_for('school_admin_signup'))

    email = pending['admin_email']

    if request.method == 'POST':
        entered_otp = request.form.get('otp', '').strip()

        if pending.get('otp_attempts', 0) >= 5:
            flash('Too many incorrect attempts. Please request a new OTP.', 'error')
            return render_template('verify_otp.html', email=email)

        expiry = datetime.datetime.fromisoformat(pending['otp_expiry'])
        if datetime.datetime.now() > expiry:
            flash('The OTP has expired. Please request a new OTP.', 'error')
            return render_template('verify_otp.html', email=email)

        if verify_otp_value(entered_otp, pending['otp_hash']):
            conn = get_db()
            c = conn.cursor()
            try:
                c.execute("""
                    INSERT INTO schools (name, address, phone, email, city, logo, is_active)
                    VALUES (%s, %s, %s, %s, %s, %s, FALSE) RETURNING id
                """, (pending['school_name'], pending['school_address'], pending['school_phone'],
                      pending['school_email'], pending['school_city'], pending['logo']))
                school_id = c.fetchone()[0]

                c.execute("""
                    INSERT INTO users
                      (school_id, username, password, role, full_name, email, phone,
                       is_active, email_verified)
                    VALUES (%s, %s, %s, 'school_admin_pending', %s, %s, %s, FALSE, TRUE)
                """, (
                    school_id, pending['username'], pending['password_hash'], pending['full_name'],
                    pending['admin_email'], pending['admin_phone']
                ))

                conn.commit()
                session.pop('pending_signup', None)

                flash('Email verified successfully! Please wait for Super Admin approval.', 'success')
                return redirect(url_for('login'))

            except psycopg2.IntegrityError:
                conn.rollback()
                flash('This username is already exist', 'error')
                return render_template('verify_otp.html', email=email)
            except Exception as e:
                conn.rollback()
                flash(f'Error: {str(e)}', 'error')
                return render_template('verify_otp.html', email=email)
            finally:
                conn.close()
        else:
            pending['otp_attempts'] = pending.get('otp_attempts', 0) + 1
            session['pending_signup'] = pending
            flash('Incorrect OTP. Please try again.', 'error')

    return render_template('verify_otp.html', email=email)




@app.route('/resend_otp')
def resend_otp():
    pending = session.get('pending_signup')

    if not pending:
        flash('Your session has expired. Please register again.', 'error')
        return redirect(url_for('school_admin_signup'))

    otp = generate_otp()
    otp_expiry = datetime.datetime.now() + datetime.timedelta(minutes=10)

    pending['otp_hash'] = hash_otp(otp)
    pending['otp_expiry'] = otp_expiry.isoformat()
    pending['otp_attempts'] = 0
    session['pending_signup'] = pending
    if send_otp_email(pending['admin_email'], otp, pending['full_name']):
        flash('A new OTP has been sent.', 'success')
    else:
        flash('OTP email could not be sent.', 'error')
    return redirect(url_for('verify_otp'))


# ========== SUPER ADMIN: Pending School Admins Dekhna aur Approve Karna ==========
@app.route('/super/pending_admins')
@login_required
def pending_admins():
    if session.get('role') != 'admin':
        flash('You cannot view this page', 'error')
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()

    c.execute("""
        SELECT u.id as user_id, u.username, u.full_name, u.email, u.phone, u.created_date,
               s.id as school_id, s.name as school_name, s.address as school_address, 
               s.phone as school_phone, s.email as school_email, s.city as school_city
        FROM users u
        JOIN schools s ON u.school_id = s.id
        WHERE u.role = 'school_admin_pending'
          AND u.is_active = FALSE
          AND u.email_verified = TRUE
        ORDER BY u.created_date DESC
    """)
    pending_list = fetchall_dict(c)
    conn.close()

    return render_template('pending_admins.html', pending_list=pending_list)


@app.route('/super/approve_admin/<int:user_id>', methods=['GET', 'POST'])
@login_required
def approve_admin(user_id):

    if session.get('role') != 'admin':
        flash('You cannot approve this', 'error')
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()

    try:
        c.execute("""
           UPDATE users 
           SET role = 'school_admin', is_active = TRUE, updated_date = NOW()
           WHERE id = %s AND role = 'school_admin_pending'
        """, (user_id,))

        if c.rowcount == 0:
           conn.rollback()
           flash('Admin not found or already approved.', 'error')
           return redirect(url_for('pending_admins'))

        c.execute("""
            UPDATE schools 
            SET is_active = TRUE 
            WHERE id = (SELECT school_id FROM users WHERE id = %s)
        """, (user_id,))

        conn.commit()
        flash('School Admin approved successfully! They can now log in.', 'success')
    except Exception as e:
        conn.rollback()
        flash(f'Error: {str(e)}', 'error')
    finally:
        conn.close()

    return redirect(url_for('pending_admins'))


@app.route('/super/reject_admin/<int:user_id>', methods=['POST'])
@login_required
def reject_admin(user_id):
    if session.get('role') != 'admin':
        flash('Aap reject nahi kar sakte', 'error')
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()

    try:
        c.execute("SELECT school_id FROM users WHERE id = %s", (user_id,))
        row = c.fetchone()
        school_id = row[0] if row else None

        c.execute("DELETE FROM users WHERE id = %s AND role = 'school_admin_pending'", (user_id,))

        if school_id:
            c.execute("DELETE FROM schools WHERE id = %s", (school_id,))

        conn.commit()
        flash('School Admin request rejected and deleted!', 'success')
    except Exception as e:
        conn.rollback()
        flash(f'Error: {str(e)}', 'error')
    finally:
        conn.close()

    return redirect(url_for('pending_admins'))


# ========== PARENT MANAGEMENT (School Admin only) ==========

@app.route('/parents', methods=['GET'])
@login_required
@school_admin_only_required
def parents():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("""
        SELECT u.id, u.username, u.full_name, u.email, u.phone, u.is_active,
               COUNT(pc.student_id) as child_count
        FROM users u
        LEFT JOIN parent_children pc ON pc.parent_user_id = u.id
        WHERE u.role = 'parent' AND u.school_id = %s
        GROUP BY u.id, u.username, u.full_name, u.email, u.phone, u.is_active
        ORDER BY u.full_name
    """, (school_id,))
    parents_list = fetchall_dict(c)
    conn.close()
    return render_template('parents.html', parents=parents_list)


@app.route('/parents/add', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def add_parent():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("""
        SELECT s.id, s.full_name, s.student_code, c.class_name, c.section
        FROM students s
        LEFT JOIN classes c ON s.class_id = c.id
        WHERE s.school_id = %s
        ORDER BY s.full_name
    """, (school_id,))
    students_list = fetchall_dict(c)
    c.execute("SELECT id, role_name FROM roles WHERE school_id=%s AND base_role='parent' ORDER BY role_name", (school_id,))
    parent_roles = fetchall_dict(c)

    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        child_ids = request.form.getlist('child_ids')
        role_id = request.form.get('role_id', type=int)
        if not full_name or not username or not password:
            flash('Naam, username aur password zaruri hain', 'error')
            conn.close()
            return render_template('parent_form.html', students=students_list, roles=parent_roles)

        if not child_ids:
            flash('Please select at least one child', 'error')
            conn.close()
            return render_template('parent_form.html', students=students_list, roles=parent_roles)

        # ⬇️ NAYA: saare bachay isi school ke hone chahiye
        if not all_belong_to_school(c, 'students', child_ids, school_id):
            conn.close()
            flash('Invalid student selection', 'error')
            return render_template('parent_form.html', students=students_list, roles=parent_roles)
        if not valid_role_for(c, role_id, school_id, 'parent'):
           conn.close()
           flash('Please select a valid Role', 'error')
           return render_template('parent_form.html', students=students_list, roles=parent_roles)        

        try:
            c.execute("""
                INSERT INTO users (school_id, username, password, role, role_id, full_name, email, phone, is_active)
                VALUES (%s, %s, %s, 'parent', %s, %s, %s, %s, TRUE) RETURNING id
            """, (school_id, username, hash_password(password), role_id, full_name, email, phone))
            parent_user_id = c.fetchone()[0]

            for child_id in child_ids:
                c.execute("""
                    INSERT INTO parent_children (parent_user_id, student_id, school_id, created_by)
                    VALUES (%s, %s, %s, %s)
                """, (parent_user_id, child_id, school_id, session['user_id']))

            conn.commit()
            flash(f'Parent login created successfully! Username: {username}', 'success')
            return redirect(url_for('parents'))

        except Exception as e:
            conn.rollback()
            flash(f'Error: {str(e)}', 'error')
        finally:
            conn.close()

    conn.close()
    return render_template('parent_form.html', students=students_list, roles=parent_roles)


@app.route('/select_child', methods=['GET', 'POST'])
@login_required
def select_child():
    if session['role'] != 'parent':
        return redirect(url_for('dashboard'))

    conn = get_db()
    c = conn.cursor()
    c.execute("""
        SELECT s.id, s.full_name, s.student_code, s.profile_pic,
               cl.class_name, cl.section
        FROM parent_children pc
        JOIN students s ON pc.student_id = s.id
        LEFT JOIN classes cl ON s.class_id = cl.id
        WHERE pc.parent_user_id = %s
        ORDER BY s.full_name
    """, (session['user_id'],))
    children = fetchall_dict(c)
    conn.close()

    if len(children) == 1:
        session['active_child_id'] = children[0]['id']
        return redirect(url_for('parent_dashboard'))

    if request.method == 'POST':
        chosen = request.form.get('child_id')
        if chosen:
            session['active_child_id'] = int(chosen)
            return redirect(url_for('parent_dashboard'))

    return render_template('select_child.html', children=children)


@app.route('/parent/dashboard')
@login_required
def parent_dashboard():
    if session['role'] != 'parent':
        return redirect(url_for('dashboard'))

    child_id = session.get('active_child_id')
    if not child_id:
        return redirect(url_for('select_child'))

    conn = get_db()
    c = conn.cursor()

    c.execute("""
        SELECT s.*, cl.class_name, cl.section, sc.name as school_name, sc.logo
        FROM students s
        LEFT JOIN classes cl ON s.class_id = cl.id
        JOIN schools sc ON s.school_id = sc.id
        WHERE s.id = %s
    """, (child_id,))
    child = fetchone_dict(c)

    c.execute("SELECT id FROM parent_children WHERE parent_user_id=%s AND student_id=%s",
              (session['user_id'], child_id))
    if not c.fetchone():
        flash('You cannot view this child\'s data', 'error')
        conn.close()
        return redirect(url_for('select_child'))

    c.execute("""
        SELECT s.id, s.full_name, s.profile_pic
        FROM parent_children pc
        JOIN students s ON pc.student_id = s.id
        WHERE pc.parent_user_id = %s
    """, (session['user_id'],))
    all_children = fetchall_dict(c)

    c.execute("""
        SELECT attendance_date, status
        FROM student_attendance
        WHERE student_id = %s
        ORDER BY attendance_date DESC
        LIMIT 30
    """, (child_id,))
    attendance = fetchall_dict(c)

    c.execute("""
        SELECT month, year, amount, payment_mode, receipt_number, created_date
        FROM fee_collections
        WHERE student_id = %s
        ORDER BY year DESC, month DESC
    """, (child_id,))
    fees = fetchall_dict(c)

    conn.close()
    return render_template('parent_dashboard.html',
                           child=child,
                           all_children=all_children,
                           attendance=attendance,
                           fees=fees)


@app.route('/parent/switch_child/<int:child_id>')
@login_required
def switch_child(child_id):
    if session['role'] != 'parent':
        return redirect(url_for('dashboard'))
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id FROM parent_children WHERE parent_user_id=%s AND student_id=%s",
              (session['user_id'], child_id))
    if c.fetchone():
        session['active_child_id'] = child_id
    conn.close()
    return redirect(url_for('parent_dashboard'))

@app.route('/school_admin/add', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def add_school_admin():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT id, name FROM schools WHERE id=%s", (school_id,))
    school = fetchone_dict(c)
    c.execute("SELECT id, role_name FROM roles WHERE school_id=%s AND base_role='school_admin' ORDER BY role_name", (school_id,))
    admin_roles = fetchall_dict(c)

    if request.method == 'POST':
        full_name = request.form.get('full_name', '').strip()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        email = request.form.get('email', '')
        phone = request.form.get('phone', '')
        role_id = request.form.get('role_id', type=int)
        if session.get('role') == 'admin':
            chosen_school_id = request.form.get('school_id', type=int) or school_id
            # ⬇️ NAYA: school sach mein maujood ho
            c.execute("SELECT 1 FROM schools WHERE id=%s", (chosen_school_id,))
            if not c.fetchone():
                conn.close()
                flash('Invalid school', 'error')
                return render_template('add_school_admin.html', school=school,roles=admin_roles)
        else:
            chosen_school_id = school_id

        if not full_name or not username or not password:
            flash('Naam, username or password must be required', 'error')
            conn.close()
            return render_template('add_school_admin.html', school=school, roles=admin_roles)
        if not valid_role_for(c, role_id, chosen_school_id, 'school_admin'):
            conn.close()
            flash('Please select a valid Role', 'error')
            return render_template('add_school_admin.html', school=school, roles=admin_roles)    

        try:
            c.execute("""
                INSERT INTO users
                  (school_id, username, password, role, role_id, full_name, email, phone, is_active)
                VALUES (%s, %s, %s, 'school_admin', %s, %s, %s, %s, TRUE)
            """, (chosen_school_id, username, hash_password(password), role_id, full_name, email, phone))
            conn.commit()
            flash(f'School Admin "{full_name}" created successfully! Username: {username}', 'success')
            return redirect(url_for('users'))
        except psycopg2.IntegrityError:
            conn.rollback()
            flash('This username is already exist !', 'error')
        except Exception as e:
            conn.rollback()
            flash(f'Error: {str(e)}', 'error')
        finally:
            conn.close()

    conn.close()
    return render_template('add_school_admin.html', school=school, roles=admin_roles)

# CLASSES BULK UPLOAD
@app.route('/bulk/classes', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def bulk_upload_classes():
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename or \
           not file.filename.lower().endswith(('.xlsx', '.xls')):
            flash('Please upload a valid Excel file (.xlsx or .xls)', 'error')
            return redirect(request.url)
        try:
            df = safe_read_excel(file, header_row_index=2)
        except Exception as e:
            flash(f'Error reading file: {str(e)}', 'error')
            return redirect(request.url)
       

        df.columns = [str(col).strip().rstrip('*').strip() for col in df.columns]

        conn = get_db()
        c = conn.cursor()
        school_id = get_active_school_id()

        c.execute("DELETE FROM staging_classes WHERE school_id=%s AND uploaded_by=%s",
                  (school_id, session['user_id']))

        valid_count = 0
        invalid_count = 0

        for idx, row in df.iterrows():
            row_dict = {str(k).strip().rstrip('*').strip(): v for k, v in row.items()}

            if is_row_empty(row_dict):
                continue

            class_name    = get_col(row_dict, 'Class Name', 'class_name', 'ClassName')
            section       = get_col(row_dict, 'Section', 'section')
            academic_year = get_col(row_dict, 'Academic Year', 'academic_year', 'AcademicYear')

            errors    = validate_classes_row(row_dict, school_id)
            status    = 'VALID' if not errors else 'INVALID'
            error_msg = '; '.join(errors) if errors else None

            c.execute("""
                INSERT INTO staging_classes
                (school_id, class_name, section, academic_year,
                 validation_status, error_message, uploaded_by)
                VALUES (%s,%s,%s,%s,%s,%s,%s)
            """, (school_id, class_name, section, academic_year,
                  status, error_msg, session['user_id']))

            if status == 'VALID':
                valid_count += 1
            else:
                invalid_count += 1

        conn.commit()
        conn.close()
        flash(f'✅ {valid_count} valid | ❌ {invalid_count} invalid rows found', 'info')
        return redirect(url_for('review_classes_upload'))

    return render_template('bulk_upload_updated.html', upload_type='classes')

#######################################################################################################
@app.route('/bulk/teachers', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def bulk_upload_teachers():
    school_id = get_active_school_id()

    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename:
            flash('Please select an Excel file.', 'error')
            return redirect(request.url)
        if not file.filename.lower().endswith(('.xlsx', '.xls')):
            flash('Please upload an Excel file (.xlsx or .xls).', 'error')
            return redirect(request.url)

        conn = get_db()
        c = conn.cursor()

        # NEW: role check
        role_id = request.form.get('role_id', type=int)
        if not valid_role_for(c, role_id, school_id, 'teacher'):
            conn.close()
            flash('Please select a valid Teacher Role', 'error')
            return redirect(request.url)

        try:
            df = safe_read_excel(file, header_row_index=2, max_rows=5000)
        except Exception as e:
            conn.close()
            flash(f'Error reading file: {str(e)}', 'error')
            return redirect(request.url)

        df.columns = [str(col).strip().rstrip('*').strip() for col in df.columns]

        c.execute("DELETE FROM staging_teachers WHERE school_id=%s AND uploaded_by=%s",
                  (school_id, session['user_id']))
        valid_count = 0
        invalid_count = 0
        for idx, row in df.iterrows():
            row_dict = {str(k).strip().rstrip('*').strip(): v for k, v in row.items()}
            if is_row_empty(row_dict):
                continue
            full_name     = get_col(row_dict, 'Full Name', 'full_name', 'FullName')
            username      = get_col(row_dict, 'Username', 'username')
            password      = get_col(row_dict, 'Password', 'password')
            email         = get_col(row_dict, 'Email', 'email')
            phone         = get_col(row_dict, 'Phone', 'phone')
            cnic          = get_col(row_dict, 'CNIC', 'cnic')
            address       = get_col(row_dict, 'Address', 'address')
            subject_spec  = get_col(row_dict, 'Subject Specialization', 'subject_specialization')
            qualification = get_col(row_dict, 'Qualification', 'qualification')
            joining_date_raw = (row_dict.get('Joining Date')
                                or row_dict.get('joining_date')
                                or row_dict.get('JoiningDate'))
            joining_date = parse_flexible_date(joining_date_raw)

            errors    = validate_teacher_row(row_dict, conn)
            status    = 'VALID' if not errors else 'INVALID'
            error_msg = '; '.join(errors) if errors else None
            hashed_pwd = hash_password(password) if password else ''

            c.execute("""
                INSERT INTO staging_teachers
                (school_id, full_name, email, phone, subject_specialization,
                 qualification, joining_date, username, password,
                 cnic, address, role_id,
                 validation_status, error_message, uploaded_by)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (
                school_id, full_name, email, phone, subject_spec, qualification,
                joining_date, username, hashed_pwd, cnic, address, role_id,
                status, error_msg, session['user_id']
            ))
            if status == 'VALID':
                valid_count += 1
            else:
                invalid_count += 1
        conn.commit()
        conn.close()
        flash(f'✅ {valid_count} valid | ❌ {invalid_count} invalid rows found', 'info')
        return redirect(url_for('review_teachers_upload'))

    # GET
    conn = get_db()
    c = conn.cursor()
    roles = get_roles_for(c, school_id, 'teacher')
    conn.close()
    return render_template('bulk_upload_updated.html', upload_type='teachers', roles=roles)

@app.route('/bulk/students', methods=['GET', 'POST'])
@login_required
@school_admin_only_required
def bulk_upload_students():
    school_id = get_active_school_id()

    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename or not file.filename.lower().endswith(('.xlsx', '.xls')):
            flash('Please upload a valid Excel file (.xlsx or .xls)', 'error')
            return redirect(request.url)

        conn = get_db()
        c = conn.cursor()

        # NEW: role check
        role_id = request.form.get('role_id', type=int)
        if not valid_role_for(c, role_id, school_id, 'student'):
            conn.close()
            flash('Please select a valid Student Role', 'error')
            return redirect(request.url)

        try:
            df = safe_read_excel(file, header_row_index=2)
        except Exception as e:
            conn.close()
            flash(f'Error reading file: {str(e)}', 'error')
            return redirect(request.url)

        df.columns = [str(col).strip().rstrip('*').strip() for col in df.columns]

        c.execute("DELETE FROM staging_students WHERE school_id=%s AND uploaded_by=%s",
                  (school_id, session['user_id']))

        valid_count = 0
        invalid_count = 0

        for idx, row in df.iterrows():
            row_dict = {str(k).strip().rstrip('*').strip(): v for k, v in row.items()}
            if is_row_empty(row_dict):
                continue

            class_id_str = get_col(row_dict, 'Class ID', 'class_id', 'ClassID')
            full_name    = get_col(row_dict, 'Full Name', 'full_name', 'FullName')
            father_name  = get_col(row_dict, 'Father Name', 'father_name', 'FatherName')
            email        = get_col(row_dict, 'Email', 'email')
            phone        = get_col(row_dict, 'Phone', 'phone')
            gender       = get_col(row_dict, 'Gender', 'gender')
            username     = get_col(row_dict, 'Username', 'username')
            password     = get_col(row_dict, 'Password', 'password')
            address_line1 = get_col(row_dict, 'Address', 'address_line1', 'Address Line 1')
            city          = get_col(row_dict, 'City', 'city')

            dob_raw = (row_dict.get('Date of Birth')
                       or row_dict.get('date_of_birth')
                       or row_dict.get('DOB'))
            dob = parse_flexible_date(dob_raw)
            joining_date_raw = (row_dict.get('Joining Date')
                                or row_dict.get('joining_date')
                                or row_dict.get('JoiningDate'))
            joining_date = parse_flexible_date(joining_date_raw)

            class_id_db = None
            if class_id_str:
                try:
                    class_id_db = int(float(class_id_str))
                except Exception:
                    class_id_db = None

            errors = validate_student_row(row_dict, conn, school_id)
            status = 'VALID' if not errors else 'INVALID'
            error_msg = '; '.join(errors) if errors else None
            hashed_pwd = hash_password(password) if password else ''

            c.execute("""
                INSERT INTO staging_students
                (school_id, class_id, full_name, father_name, email, phone,
                 date_of_birth, gender, username, password,
                 address_line1, city, joining_date, role_id,
                 validation_status, error_message, uploaded_by)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (
                school_id, class_id_db, full_name, father_name, email, phone,
                dob, gender, username, hashed_pwd, address_line1, city, joining_date,
                role_id, status, error_msg, session['user_id']
            ))

            if status == 'VALID':
                valid_count += 1
            else:
                invalid_count += 1

        conn.commit()
        conn.close()
        flash(f'✅ {valid_count} valid | ❌ {invalid_count} invalid rows found', 'info')
        return redirect(url_for('review_students_upload'))

    # GET
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, class_name, section FROM classes WHERE school_id=%s ORDER BY class_name",
              (school_id,))
    classes_list = fetchall_dict(c)
    roles = get_roles_for(c, school_id, 'student')
    conn.close()

    return render_template('bulk_upload_updated.html',
                           upload_type='students',
                           classes=classes_list,
                           roles=roles)






@app.route('/bulk/<upload_type>/download_report')
@login_required
@school_admin_only_required
def download_validation_report(upload_type):
    """Download staging table as Excel validation report."""
    from flask import send_file
    import io
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    table_map = {
        'classes': 'staging_classes',
        'teachers': 'staging_teachers',
        'students': 'staging_students',
    }
    table = table_map.get(upload_type)
    if not table:
        flash('Invalid upload type', 'error')
        return redirect(url_for('dashboard'))

    c.execute(f"SELECT * FROM {table} WHERE school_id=%s AND uploaded_by=%s ORDER BY id",
              (school_id, session['user_id']))
    records = fetchall_dict(c)
    conn.close()

    excel_bytes = generate_excel_report(records, upload_type)
    return send_file(
        io.BytesIO(excel_bytes),
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'{upload_type}_validation_report.xlsx'
    )

# ========== REVIEW AND CONFIRM ROUTES ==========

@app.route('/bulk/classes/review')
@login_required
@school_admin_only_required
def review_classes_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT * FROM staging_classes 
        WHERE school_id=%s AND uploaded_by=%s
        ORDER BY id
    """, (school_id, session['user_id']))
    records = fetchall_dict(c)
    conn.close()

    return render_template('review_upload.html', records=records, upload_type='classes')

@app.route('/bulk/classes/confirm', methods=['POST'])
@login_required
@school_admin_only_required
def confirm_classes_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        INSERT INTO classes (school_id, class_name, section, academic_year)
        SELECT school_id, class_name, section, academic_year
        FROM staging_classes
        WHERE school_id=%s AND validation_status='VALID' AND uploaded_by=%s
    """, (school_id, session['user_id']))

    c.execute("DELETE FROM staging_classes WHERE school_id=%s AND uploaded_by=%s",
              (school_id, session['user_id']))

    conn.commit()
    conn.close()
    flash('Classes uploaded successfully!', 'success')
    return redirect(url_for('classes'))

@app.route('/bulk/teachers/review')
@login_required
@school_admin_only_required
def review_teachers_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT * FROM staging_teachers 
        WHERE school_id=%s AND uploaded_by=%s
        ORDER BY id
    """, (school_id, session['user_id']))
    records = fetchall_dict(c)
    conn.close()

    return render_template('review_upload.html', records=records, upload_type='teachers')



@app.route('/bulk/students/review')
@login_required
@school_admin_only_required
def review_students_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT * FROM staging_students 
        WHERE school_id=%s AND uploaded_by=%s
        ORDER BY id
    """, (school_id, session['user_id']))
    records = fetchall_dict(c)
    conn.close()

    return render_template('review_upload.html', records=records, upload_type='students')
##################################################################################################
@app.route('/bulk/teachers/confirm', methods=['POST'])
@login_required
@school_admin_only_required
def confirm_teachers_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()
    c.execute("""
        SELECT id, username, full_name, email, phone, password,
               subject_specialization, qualification, joining_date,
               cnic, address, role_id
        FROM staging_teachers
        WHERE school_id=%s AND validation_status='VALID' AND uploaded_by=%s
    """, (school_id, session['user_id']))
    staging_records = c.fetchall()

    for record in staging_records:
        (staging_id, username, full_name, email, phone, pwd, subj, qual, joining,
         cnic, address, role_id) = record

        # NEW: role dobara verify
        if not valid_role_for(c, role_id, school_id, 'teacher'):
            conn.rollback()
            conn.close()
            flash('Role is invalid. Please upload the file again.', 'error')
            return redirect(url_for('bulk_upload_teachers'))

        c.execute("""
            INSERT INTO users (school_id, username, password, role, role_id,
                               full_name, email, phone, is_active)
            VALUES (%s,%s,%s,'teacher',%s,%s,%s,%s,TRUE) RETURNING id
        """, (school_id, username, pwd, role_id, full_name, email, phone))
        user_id = c.fetchone()[0]

        teacher_code = f"TCH-{staging_id}"
        c.execute("""
            INSERT INTO teachers (user_id, school_id, teacher_code, full_name, email, phone,
                                  subject_specialization, qualification, joining_date,
                                  cnic, address)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
        """, (user_id, school_id, teacher_code, full_name, email, phone, subj, qual, joining,
              cnic, address))

    c.execute("DELETE FROM staging_teachers WHERE school_id=%s AND uploaded_by=%s",
              (school_id, session['user_id']))
    conn.commit()
    conn.close()
    flash('Teachers uploaded successfully!', 'success')
    return redirect(url_for('teachers'))

#####################################################################################################
@app.route('/bulk/students/confirm', methods=['POST'])
@login_required
@school_admin_only_required
def confirm_students_upload():
    conn = get_db()
    c = conn.cursor()
    school_id = get_active_school_id()

    c.execute("""
        SELECT id, username, full_name, email, phone, password,
               class_id, father_name, date_of_birth, gender,
               address_line1, city, joining_date, role_id
        FROM staging_students
        WHERE school_id=%s AND validation_status='VALID' AND uploaded_by=%s
    """, (school_id, session['user_id']))
    staging_records = c.fetchall()

    for record in staging_records:
        (staging_id, username, full_name, email, phone, pwd, class_id,
         father, dob, gender, address_line1, city, joining_date, role_id) = record

        # NEW: role dobara verify
        if not valid_role_for(c, role_id, school_id, 'student'):
            conn.rollback()
            conn.close()
            flash('Role is invalid. Please upload the file again.', 'error')
            return redirect(url_for('bulk_upload_students'))

        c.execute("""
            INSERT INTO users (school_id, username, password, role, role_id,
                               full_name, email, phone, is_active)
            VALUES (%s,%s,%s,'student',%s,%s,%s,%s,TRUE) RETURNING id
        """, (school_id, username, pwd, role_id, full_name, email, phone))
        user_id = c.fetchone()[0]

        student_code = f"STD-{staging_id}"
        c.execute("""
            INSERT INTO students (user_id, school_id, student_code, full_name, father_name,
                                  email, phone, date_of_birth, gender, class_id,
                                  address_line1, city, joining_date)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
        """, (user_id, school_id, student_code, full_name, father, email, phone,
              dob, gender, class_id, address_line1, city, joining_date))

    c.execute("DELETE FROM staging_students WHERE school_id=%s AND uploaded_by=%s",
              (school_id, session['user_id']))
    conn.commit()
    conn.close()
    flash('Students uploaded successfully!', 'success')
    return redirect(url_for('students'))




# ════════════════════════════════════════════════════════════════
#  Excel template generator helpers (unaffected by DB engine)
# ════════════════════════════════════════════════════════════════

import io
from flask import send_file
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def make_border():
    thin = Side(style='thin', color="000000")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def style_cell(cell, value="", bold=False, fg="000000", bg="FFFFFF",
               center=False, wrap=False, size=10):
    cell.value = value
    cell.font = Font(bold=bold, color=fg, name="Arial", size=size)
    cell.fill = PatternFill("solid", start_color=bg)
    cell.border = make_border()
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=wrap
    )


def add_title_row(ws, text, num_cols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    style_cell(ws.cell(1, 1), text, bold=True, fg="FFFFFF", bg="1F4E79",
               center=True, size=14)
    ws.row_dimensions[1].height = 32


def add_sequence_row(ws, text, num_cols):
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    style_cell(ws.cell(2, 1), text, bold=True, fg="FF0000", bg="FFFF00",
               wrap=True, size=10)
    ws.row_dimensions[2].height = 30


def add_legend_row(ws, num_cols):
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=num_cols)
    style_cell(ws.cell(3, 1),
               "RED header = MANDATORY (required)   |   GREEN header = Optional field   |   Do NOT change column order",
               fg="000000", bg="F2F2F2", size=9, wrap=True)
    ws.row_dimensions[3].height = 18


def add_headers(ws, columns, row=4):
    RED_BG   = "FF0000"
    GREEN_BG = "00B050"
    for col_idx, (label, mandatory) in enumerate(columns, 1):
        cell = ws.cell(row=row, column=col_idx)
        style_cell(cell, label,
                   bold=True, fg="FFFFFF",
                   bg=RED_BG if mandatory else GREEN_BG,
                   center=True)
    ws.row_dimensions[row].height = 22


def add_sample_rows(ws, rows, start_row=5):
    for r_idx, row_data in enumerate(rows):
        bg = "F2F2F2" if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=start_row + r_idx, column=c_idx, value=val)
            cell.font = Font(name="Arial", size=10, color="000000")
            cell.fill = PatternFill("solid", start_color=bg)
            cell.border = make_border()
            cell.alignment = Alignment(horizontal="left", vertical="center")


def add_instructions_sheet(wb, fields):
    ns = wb.create_sheet("Instructions")
    headers = ["Column Name", "Description", "Mandatory", "Example Value"]
    for ci, h in enumerate(headers, 1):
        style_cell(ns.cell(1, ci), h, bold=True, fg="FFFFFF",
                   bg="1F4E79", center=True)

    for ri, (name, desc, mandatory, example) in enumerate(fields, 2):
        ns.cell(ri, 1).value = name
        ns.cell(ri, 2).value = desc
        ns.cell(ri, 3).value = "YES" if mandatory else "No"
        ns.cell(ri, 4).value = example

        mand_color = "FFE0E0" if mandatory else "E0FFE0"
        for ci in range(1, 5):
            cell = ns.cell(ri, ci)
            cell.font = Font(name="Arial", size=10)
            cell.fill = PatternFill("solid", start_color=mand_color)
            cell.border = make_border()
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ns.row_dimensions[ri].height = 28

    ns.column_dimensions['A'].width = 25
    ns.column_dimensions['B'].width = 45
    ns.column_dimensions['C'].width = 12
    ns.column_dimensions['D'].width = 30

@app.route('/template/classes')
@login_required
@school_admin_only_required
def download_classes_template():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT name FROM schools WHERE id=%s", (school_id,))
    row = c.fetchone()
    conn.close()
    school_name = row[0] if row else 'Your School'

    wb = Workbook()
    ws = wb.active
    ws.title = "Classes"

    def bd():
        t = Side(style='thin', color='000000')
        return Border(left=t, right=t, top=t, bottom=t)

    def sc(cell, val='', bold=False, fg='000000', bg='FFFFFF', center=False, sz=10, wrap=False):
        cell.value = val
        cell.font = Font(bold=bold, color=fg, name='Arial', size=sz)
        cell.fill = PatternFill('solid', start_color=bg)
        cell.border = bd()
        cell.alignment = Alignment(horizontal='center' if center else 'left',
                                   vertical='center', wrap_text=wrap)

    ws.merge_cells('A1:D1')
    sc(ws['A1'], f'CLASSES TEMPLATE — {school_name}  (School ID: {school_id})',
       bold=True, fg='FFFFFF', bg='1F4E79', center=True, sz=12)
    ws.row_dimensions[1].height = 28

    ws.merge_cells('A2:D2')
    sc(ws['A2'], '✅  School ID already filled (blue column). Only Class Name, Section are required.',
       bold=True, fg='7B3F00', bg='FFF2CC', center=True)
    ws.row_dimensions[2].height = 20

    hdrs = [('School ID', True), ('Class Name', True), ('Section', True), ('Academic Year', False)]
    for ci, (lbl, req) in enumerate(hdrs, 1):
        sc(ws.cell(3, ci), lbl, bold=True, fg='FFFFFF',
           bg='C00000' if req else '375623', center=True)
    ws.row_dimensions[3].height = 20

    for r in range(4, 24):
        alt = 'F2F2F2' if r % 2 == 0 else 'FFFFFF'
        a = ws.cell(r, 1, value=school_id)
        a.font = Font(name='Arial', size=10, color='1F4E79', bold=True)
        a.fill = PatternFill('solid', start_color='D9E1F2')
        a.border = bd()
        a.alignment = Alignment(horizontal='center', vertical='center')
        for ci in range(2, 5):
            cell = ws.cell(r, ci)
            cell.font = Font(name='Arial', size=10)
            cell.fill = PatternFill('solid', start_color=alt)
            cell.border = bd()

    for i, w in enumerate([14, 22, 14, 16], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'classes_template_{school_id}.xlsx')


@app.route('/template/teachers')
@login_required
@school_admin_only_required
def download_teachers_template():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT name FROM schools WHERE id=%s", (school_id,))
    row = c.fetchone()
    conn.close()
    school_name = row[0] if row else 'Your School'

    wb = Workbook()
    ws = wb.active
    ws.title = 'Teachers'

    def bd():
        t = Side(style='thin', color='000000')
        return Border(left=t, right=t, top=t, bottom=t)

    def sc(cell, val='', bold=False, fg='000000', bg='FFFFFF', center=False, sz=10, wrap=False):
        cell.value = val
        cell.font = Font(bold=bold, color=fg, name='Arial', size=sz)
        cell.fill = PatternFill('solid', start_color=bg)
        cell.border = bd()
        cell.alignment = Alignment(horizontal='center' if center else 'left',
                                   vertical='center', wrap_text=wrap)

    num_cols = 11
    last_col = get_column_letter(num_cols)

    ws.merge_cells(f'A1:{last_col}1')
    sc(ws['A1'], f'TEACHERS TEMPLATE — {school_name}  (School ID: {school_id})',
       bold=True, fg='FFFFFF', bg='1F4E79', center=True, sz=12)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f'A2:{last_col}2')
    sc(ws['A2'], '✅  School ID already filled (blue column). Remaining fields are required.',
       bold=True, fg='7B3F00', bg='FFF2CC', center=True)
    ws.row_dimensions[2].height = 20

    hdrs = [
        ('School ID', True), ('Full Name', True), ('Username', True), ('Password', True),
        ('Email', False), ('Phone', False), ('Subject Specialization', False),
        ('Qualification', False), ('Joining Date', False),
        ('CNIC', False), ('Address', False),
    ]
    for ci, (lbl, req) in enumerate(hdrs, 1):
        sc(ws.cell(3, ci), lbl, bold=True, fg='FFFFFF',
           bg='C00000' if req else '375623', center=True)
    ws.row_dimensions[3].height = 20

    for r in range(4, 24):
        alt = 'F2F2F2' if r % 2 == 0 else 'FFFFFF'
        a = ws.cell(r, 1, value=school_id)
        a.font = Font(name='Arial', size=10, color='1F4E79', bold=True)
        a.fill = PatternFill('solid', start_color='D9E1F2')
        a.border = bd()
        a.alignment = Alignment(horizontal='center', vertical='center')
        for ci in range(2, num_cols + 1):
            cell = ws.cell(r, ci)
            cell.font = Font(name='Arial', size=10)
            cell.fill = PatternFill('solid', start_color=alt)
            cell.border = bd()

    col_widths = [14, 22, 18, 14, 24, 16, 26, 18, 16, 18, 26]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'teachers_template_{school_id}.xlsx')

@app.route('/template/students')
@login_required
@school_admin_only_required
def download_students_template():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    school_id = get_active_school_id()

    selected_class_id = request.args.get('class_id', '').strip()
    selected_class_label = None

    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT name FROM schools WHERE id=%s", (school_id,))
    row = c.fetchone()

    if selected_class_id:
        c.execute("SELECT id, class_name, section FROM classes WHERE id=%s AND school_id=%s",
                  (selected_class_id, school_id))
        crow = c.fetchone()
        if crow:
            selected_class_id = crow[0]
            selected_class_label = f"{crow[1]} - {crow[2]}"
        else:
            selected_class_id = None

    c.execute("SELECT id, class_name, section FROM classes WHERE school_id=%s ORDER BY class_name, section",
              (school_id,))
    classes = c.fetchall()
    conn.close()
    school_name = row[0] if row else 'Your School'

    wb = Workbook()
    ws = wb.active
    ws.title = 'Students'

    def bd():
        t = Side(style='thin', color='000000')
        return Border(left=t, right=t, top=t, bottom=t)

    def sc(cell, val='', bold=False, fg='000000', bg='FFFFFF', center=False, sz=10, wrap=False):
        cell.value = val
        cell.font = Font(bold=bold, color=fg, name='Arial', size=sz)
        cell.fill = PatternFill('solid', start_color=bg)
        cell.border = bd()
        cell.alignment = Alignment(horizontal='center' if center else 'left',
                                   vertical='center', wrap_text=wrap)

    num_cols = 13
    last_col = get_column_letter(num_cols)

    ws.merge_cells(f'A1:{last_col}1')
    sc(ws['A1'], f'STUDENTS TEMPLATE — {school_name}  (School ID: {school_id})',
       bold=True, fg='FFFFFF', bg='1F4E79', center=True, sz=12)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f'A2:{last_col}2')
    if selected_class_id:
        note = f'✅ School ID and Class ID ({selected_class_label}) are already filled in. Please fill in the remaining fields.'
    else:
       note = '✅ School ID is already filled in. To view the Class ID, please check the "Class Reference" sheet.'
    sc(ws['A2'], note, bold=True, fg='7B3F00', bg='FFF2CC', center=True)
    ws.row_dimensions[2].height = 20

    hdrs = [
        ('School ID', True), ('Class ID', True), ('Full Name', True),
        ('Username', True), ('Password', True), ('Father Name', False),
        ('Email', False), ('Phone', False), ('Joining Date', False), ('Date of Birth', False),
        ('Gender', False), ('Address', False), ('City', False),
    ]
    for ci, (lbl, req) in enumerate(hdrs, 1):
        sc(ws.cell(3, ci), lbl, bold=True, fg='FFFFFF',
           bg='C00000' if req else '375623', center=True)
    ws.row_dimensions[3].height = 20

    for r in range(4, 24):
        alt = 'F2F2F2' if r % 2 == 0 else 'FFFFFF'

        a = ws.cell(r, 1, value=school_id)
        a.font = Font(name='Arial', size=10, color='1F4E79', bold=True)
        a.fill = PatternFill('solid', start_color='D9E1F2')
        a.border = bd()
        a.alignment = Alignment(horizontal='center', vertical='center')

        start_col = 2
        if selected_class_id:
            b = ws.cell(r, 2, value=selected_class_id)
            b.font = Font(name='Arial', size=10, color='1F4E79', bold=True)
            b.fill = PatternFill('solid', start_color='D9E1F2')
            b.border = bd()
            b.alignment = Alignment(horizontal='center', vertical='center')
            start_col = 3

        for ci in range(start_col, num_cols + 1):
            cell = ws.cell(r, ci)
            cell.font = Font(name='Arial', size=10)
            cell.fill = PatternFill('solid', start_color=alt)
            cell.border = bd()
    col_widths = [13, 12, 22, 18, 14, 20, 24, 16, 16, 10, 24, 16, 16]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    if not selected_class_id:
        ref = wb.create_sheet('Class Reference')
        ref.merge_cells('A1:C1')
        if classes:
            ref.cell(1, 1).value = f'{school_name} — Yahan se Class ID copy karein'
            ref.cell(1, 1).font = Font(bold=True, color='FFFFFF', name='Arial')
            ref.cell(1, 1).fill = PatternFill('solid', start_color='1F4E79')
            ref.cell(1, 1).alignment = Alignment(horizontal='center', vertical='center')
            ref.row_dimensions[1].height = 25

            for ci, h in enumerate(['Class ID (copy this)', 'Class Name', 'Section'], 1):
                cell = ref.cell(2, ci, value=h)
                cell.font = Font(bold=True, color='FFFFFF', name='Arial')
                cell.fill = PatternFill('solid', start_color='375623')
                cell.border = bd()
                cell.alignment = Alignment(horizontal='center', vertical='center')

            for ri, (cid, cname, sec) in enumerate(classes, 3):
                alt2 = 'F2F2F2' if ri % 2 == 0 else 'FFFFFF'
                for ci, val in enumerate([cid, cname, sec], 1):
                    cell = ref.cell(ri, ci, value=val)
                    cell.font = Font(name='Arial', size=10, bold=(ci == 1))
                    cell.fill = PatternFill('solid', start_color=alt2)
                    cell.border = bd()
                    cell.alignment = Alignment(horizontal='center', vertical='center')
        else:
            ref.cell(1, 1).value = '⚠️ No classes found! Please upload Classes first, then download this template again.'
            ref.cell(1, 1).font = Font(bold=True, color='C00000', name='Arial')
            ref.cell(1, 1).fill = PatternFill('solid', start_color='FFFF00')
            ref.cell(1, 1).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            ref.row_dimensions[1].height = 40

        for i, w in enumerate([22, 22, 15], 1):
            ref.column_dimensions[get_column_letter(i)].width = w

    fname_suffix = f"_class{selected_class_id}" if selected_class_id else ""

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'students_template_{school_id}{fname_suffix}.xlsx')



@app.route('/salary/pay', methods=['GET', 'POST'])
@login_required
@school_admin_or_super_admin_required
def pay_salary():
    school_id = get_active_school_id()
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, full_name, salary FROM teachers WHERE school_id=%s ORDER BY full_name", (school_id,))
    teachers = fetchall_dict(c)

    if request.method == 'POST':
        teacher_id     = request.form.get('teacher_id')
        month          = request.form.get('month')
        year           = request.form.get('year')
        paid_amount    = request.form.get('paid_amount')
        payment_date   = request.form.get('payment_date') or datetime.date.today()
        payment_mode   = request.form.get('payment_mode')  # 'Cash' or 'Bank Transfer'
        bank_ref       = request.form.get('bank_account_reference', '') or None
        bank_detail    = request.form.get('bank_account_detail', '') or None
        remarks        = request.form.get('remarks', '')
        if not belongs_to_school(c, 'teachers', teacher_id, school_id):
            conn.close()
            flash('Invalid teacher', 'error')
            return redirect(url_for('pay_salary'))

        if payment_mode != 'Bank Transfer':
            bank_ref = None
            bank_detail = None

        receipt_number = f"SAL-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"

        try:
            c.execute("""
                INSERT INTO teacher_salary_payments
                (teacher_id, school_id, month, year, paid_amount, payment_date,
                 payment_mode, bank_account_reference, bank_account_detail,
                 remarks, receipt_number, paid_by, created_by)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (teacher_id, school_id, month, year, paid_amount, payment_date,
                  payment_mode, bank_ref, bank_detail,
                  remarks, receipt_number, session['user_id'], session['user_id']))
            conn.commit()
            flash('Salary payment has been saved successfully!', 'success')
        except psycopg2.IntegrityError:
            conn.rollback()
            flash('This teacher’s salary for this month/year has already been recorded!', 'error')
        except Exception as e:
            conn.rollback()
            flash(f'Error: {str(e)}', 'error')
        finally:
            conn.close()

        return redirect(url_for('pay_salary'))

    conn.close()
    return render_template('salary_form.html', teachers=teachers, now=datetime.datetime.now())
init_access(app)
if __name__ == "__main__":
    init_db()
    debug_mode = env('FLASK_DEBUG', 'false').lower() == 'true'
    app.run(debug=debug_mode, host='0.0.0.0', port=int(env('PORT', '5000')))
