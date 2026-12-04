"""
access.py - Page-based role permissions (dynamic menu + shortcut codes)

Flow:
  app_pages  : har form/report/list ek "page" hai (short code + endpoint + group)
  role_pages : kis role ko kaun se pages mile hain
  Login ke baad user ko sirf usi role ke pages left tree menu mein milte hain,
  aur baqi pages ka URL khol bhi len to gate rok deta hai.

Naya form/report add karna:  PAGES list mein ek line (ya app_pages mein ek row) -> bas.
"""
import re
from collections import defaultdict
from flask import (Blueprint, session, request, redirect, url_for, flash,
                   render_template, g, abort)
from werkzeug.routing import BuildError
from functools import wraps

from database import get_db, fetchall_dict, fetchone_dict

access_bp = Blueprint('access', __name__)

# Ye endpoints kabhi gate nahi hote (login / redirect loop se bachne ke liye)
NEVER_GATE = {'static', 'login', 'logout', 'logout_force', 'dashboard',
              'select_school', 'access.go'}

A, SA, T, S, P_ = 'admin', 'school_admin', 'teacher', 'student', 'parent'


def PG(code, name, endpoint, ptype, group, order, roles,
       extras=(), core=False, menu=True):
    return dict(code=code, name=name, endpoint=endpoint, page_type=ptype,
                group_name=group, sort_order=order, allowed_roles=list(roles),
                extra_endpoints=list(extras), is_core=core, show_in_menu=menu)


# ─────────────────────────────────────────────────────────────────────────────
# PAGE REGISTRY  (code = user ko dikhne wala short code)
# allowed_roles = us page ki "ceiling": role ko ye page tab hi mil sakta hai
#                 jab role ka base_role is list mein ho.
# extras        = us page ke saath chalne wale save/ajax/edit endpoints.
# ─────────────────────────────────────────────────────────────────────────────
PAGES = [
    # Students (100s)
    PG('ST-01', 'Add Student', 'add_student', 'form', 'Students', 110, [SA]),
    PG('ST-02', 'Students List', 'students', 'list', 'Students', 120, [A, SA, T],
       ['edit_student']),
    PG('ST-03', 'Bulk Upload Students', 'bulk_upload_students', 'form', 'Students', 130, [SA],
       ['review_students_upload', 'confirm_students_upload',
        'download_students_template', 'download_validation_report']),
    # Teachers (200s)
    PG('TC-01', 'Add Teacher', 'add_teacher', 'form', 'Teachers', 210, [SA]),
    PG('TC-02', 'Teachers List', 'teachers', 'list', 'Teachers', 220, [A, SA, T],
       ['edit_teacher', 'view_teacher', 'download_teacher_document',
        'delete_teacher_document']),
    PG('TC-03', 'Bulk Upload Teachers', 'bulk_upload_teachers', 'form', 'Teachers', 230, [SA],
       ['review_teachers_upload', 'confirm_teachers_upload',
        'download_teachers_template', 'download_validation_report']),
    PG('TC-04', 'Teacher Subjects', 'teacher_subjects', 'form', 'Teachers', 240, [SA],
       ['get_teacher_subjects', 'remove_teacher_subject']),
    PG('TC-05', 'Teacher Class Assignment', 'assignments', 'form', 'Teachers', 250, [SA]),
    # Classes & Exams (300s)
    PG('CL-01', 'Classes List', 'classes', 'list', 'Classes & Exams', 310, [A, SA, T],
       ['class_students']),
    PG('CL-02', 'Add Class', 'add_class', 'form', 'Classes & Exams', 320, [SA]),
    PG('CL-03', 'Bulk Upload Classes', 'bulk_upload_classes', 'form', 'Classes & Exams', 330, [SA],
       ['review_classes_upload', 'confirm_classes_upload',
        'download_classes_template', 'download_validation_report']),
    PG('SB-01', 'Subjects', 'subjects', 'form', 'Classes & Exams', 340, [A, SA, T]),
    PG('MK-01', 'Marks Entry', 'marks', 'form', 'Classes & Exams', 350, [A, SA, T],
       ['get_students', 'get_subjects']),
    # Attendance (400s)
    PG('AT-01', 'Student Attendance', 'student_attendance', 'form', 'Attendance', 410,
       [A, SA, T], ['save_student_attendance', 'get_students']),
    PG('AT-02', 'Teacher Attendance', 'teacher_attendance', 'form', 'Attendance', 420,
       [A, SA], ['save_teacher_attendance']),
    PG('AT-03', 'Teacher Attendance Report', 'teacher_attendance_report', 'report',
       'Attendance', 430, [A, SA]),
    # Finance (500s)
    PG('FE-01', 'Fee Collection', 'fee_collection', 'form', 'Finance', 510, [A, SA],
       ['save_fee']),
    PG('FE-02', 'Pay Teacher Salary', 'pay_salary', 'form', 'Finance', 520, [A, SA]),
    # Reports (600s)  - jab har report ki apni page ho jaye to yahan alag rows add karein
    PG('RP-01', 'Reports Center', 'reports.reports_index', 'report', 'Reports', 610,
       [A, SA, T],
       ['reports.export_students', 'reports.export_teachers',
        'reports.export_fees', 'reports.export_salary']),
    # Notices (700s)
    PG('NT-01', 'Manage Notices', 'manage_notices', 'form', 'Notices', 710, [SA],
       ['delete_notice']),
    PG('NT-02', 'View Notices', 'view_notices', 'list', 'Notices', 720,
       [A, SA, T, S, P_]),
    # Users & Roles (800s)
    PG('US-01', 'Users', 'users', 'list', 'Users & Roles', 810, [A, SA],
       ['toggle_user', 'assign_role']),
    PG('US-02', 'Roles', 'manage_roles', 'form', 'Users & Roles', 820, [A, SA], core=True),
    PG('US-03', 'Role Pages (Functionality)', 'access.role_pages', 'form',
       'Users & Roles', 830, [A, SA], core=True, menu=False),
    PG('US-04', 'Add School Admin', 'add_school_admin', 'form', 'Users & Roles', 840, [A, SA]),
    PG('US-05', 'Parents', 'parents', 'list', 'Users & Roles', 850, [SA]),
    PG('US-06', 'Add Parent', 'add_parent', 'form', 'Users & Roles', 860, [SA]),
    # Schools (900s) - super admin
    PG('SC-01', 'Schools', 'schools', 'list', 'Schools', 910, [A]),
    PG('SC-02', 'Add School', 'add_school', 'form', 'Schools', 920, [A]),
    PG('SC-03', 'Pending School Admins', 'pending_admins', 'list', 'Schools', 930, [A],
       ['approve_admin', 'reject_admin']),
]


def sync_pages(app):
    """PAGES list ko app_pages table mein upsert karta hai (code pehli baar ke baad nahi badalta)."""
    conn = get_db()
    c = conn.cursor()
    try:
        for p in PAGES:
            if p['endpoint'] not in app.view_functions:
                print(f"[access] WARNING: endpoint '{p['endpoint']}' nahi mila ({p['code']}) - skip")
                continue
            extras = []
            for ep in p['extra_endpoints']:
                if ep in app.view_functions:
                    extras.append(ep)
                else:
                    print(f"[access] WARNING: extra endpoint '{ep}' nahi mila ({p['code']})")
            try:
                c.execute("""
                    INSERT INTO app_pages
                      (code, name, endpoint, extra_endpoints, page_type, group_name,
                       sort_order, allowed_roles, is_core, show_in_menu)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON CONFLICT (endpoint) DO UPDATE SET
                       name=EXCLUDED.name, extra_endpoints=EXCLUDED.extra_endpoints,
                       page_type=EXCLUDED.page_type, group_name=EXCLUDED.group_name,
                       sort_order=EXCLUDED.sort_order, allowed_roles=EXCLUDED.allowed_roles,
                       is_core=EXCLUDED.is_core, show_in_menu=EXCLUDED.show_in_menu
                """, (p['code'], p['name'], p['endpoint'], extras, p['page_type'],
                      p['group_name'], p['sort_order'], p['allowed_roles'],
                      p['is_core'], p['show_in_menu']))
                conn.commit()
            except Exception as e:
                conn.rollback()
                print(f"[access] page {p['code']} sync failed: {e}")
    finally:
        conn.close()


def init_access(app):
    """app.py ke bilkul aakhir mein (saare routes ke baad) call karein."""
    app.register_blueprint(access_bp)
    try:
        sync_pages(app)
    except Exception as e:
        print(f"[access] sync_pages skipped (tables bane hain?): {e}")


# ─────────────────────────────────────────────────────────────────────────────
# Per-request access loading (1 query)
# ─────────────────────────────────────────────────────────────────────────────
def _load_access():
    if hasattr(g, 'access'):
        return g.access
    role = session.get('role')
    conn = get_db()
    c = conn.cursor()
    try:
        c.execute("SELECT role_id FROM users WHERE id=%s", (session.get('user_id'),))
        row = c.fetchone()
        role_id = row[0] if row else None
        # Super admin, ya purane users jinka role_id NULL hai: base-role ki puri ceiling
        legacy = (role == 'admin') or role_id is None
        c.execute("""
            SELECT p.id, p.code, p.name, p.endpoint, p.extra_endpoints, p.page_type,
                   p.group_name, p.sort_order, p.show_in_menu,
                   (%s = ANY(p.allowed_roles)
                    AND (%s OR rp.page_id IS NOT NULL)) AS allowed
            FROM app_pages p
            LEFT JOIN role_pages rp ON rp.page_id = p.id AND rp.role_id = %s
            WHERE p.is_active
            ORDER BY p.group_name, p.sort_order, p.code
        """, (role, legacy, role_id))
        pages = fetchall_dict(c)
    finally:
        conn.close()

    emap = defaultdict(list)
    for p in pages:
        emap[p['endpoint']].append(p)
        for ep in (p['extra_endpoints'] or []):
            emap[ep].append(p)
    g.access = {'pages': pages, 'emap': emap}
    return g.access


@access_bp.before_app_request
def enforce_page_access():
    if not session.get('user_id'):
        return
    ep = request.endpoint
    if not ep or ep in NEVER_GATE:
        return
    rows = _load_access()['emap'].get(ep)
    if not rows:
        return                      # registered nahi: purane decorators hi rokenge
    if any(r['allowed'] for r in rows):
        return
    if any(r['endpoint'] == ep for r in rows):
        flash('You do not have access to this page.', 'error')
        return redirect(url_for('dashboard'))
    abort(403)                      # ajax/save endpoint


@access_bp.app_context_processor
def inject_menu():
    """Templates mein menu_tree aur quick_pages automatically milte hain."""
    if not session.get('user_id'):
        return {}
    try:
        pages = _load_access()['pages']
    except Exception as e:
        print(f"[access] menu load failed: {e}")
        return {}
    tree, quick = {}, []
    for p in pages:
        if p['allowed'] and p['show_in_menu']:
            tree.setdefault(p['group_name'], []).append(p)
            quick.append(p)
    ordered = sorted(tree.items(), key=lambda kv: min(x['sort_order'] for x in kv[1]))
    return {'menu_tree': ordered, 'quick_pages': quick}


# ─────────────────────────────────────────────────────────────────────────────
# Quick jump:  /go?code=ST-01
# ─────────────────────────────────────────────────────────────────────────────
def _norm(s):
    return re.sub(r'[\s\-]', '', (s or '').upper())


@access_bp.route('/go')
def go():
    if not session.get('user_id'):
        return redirect(url_for('login'))
    q = (request.args.get('code') or '').strip()
    if not q:
        return redirect(url_for('dashboard'))

    allowed = [p for p in _load_access()['pages'] if p['allowed'] and p['show_in_menu']]
    hit = next((p for p in allowed if _norm(p['code']) == _norm(q)), None)
    if not hit:
        by_name = [p for p in allowed if q.lower() in p['name'].lower()]
        if len(by_name) == 1:
            hit = by_name[0]
    if not hit:
        flash(f'"{q}" not found, or you do not have access to it.', 'error')
        return redirect(url_for('dashboard'))
    try:
        return redirect(url_for(hit['endpoint']))
    except BuildError:
        flash('This page cannot be opened directly.', 'error')
        return redirect(url_for('dashboard'))


# ─────────────────────────────────────────────────────────────────────────────
# Role -> Pages assignment screen
# ─────────────────────────────────────────────────────────────────────────────
def _active_school_id():
    # app.py ke get_active_school_id jaisa hi logic (circular import se bachne ke liye copy)
    if session.get('role') == 'admin':
        return session.get('active_school_id') or session.get('school_id')
    return session.get('school_id')


def _admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        if session.get('role') not in ('admin', 'school_admin'):
            flash('Only the Admin or School Admin can access this.', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated


@access_bp.route('/roles/<int:role_id>/pages', methods=['GET', 'POST'])
@_admin_required
def role_pages(role_id):
    school_id = _active_school_id()
    conn = get_db()
    c = conn.cursor()
    try:
        c.execute("SELECT id, role_name, base_role FROM roles WHERE id=%s AND school_id=%s",
                  (role_id, school_id))
        role = fetchone_dict(c)
        if not role:
            flash('Role not found.', 'error')
            return redirect(url_for('manage_roles'))

        c.execute("""SELECT id, code, name, page_type, group_name, sort_order, is_core
                     FROM app_pages
                     WHERE is_active AND %s = ANY(allowed_roles)
                     ORDER BY group_name, sort_order, code""", (role['base_role'],))
        pages = fetchall_dict(c)
        valid_ids = {p['id'] for p in pages}

        if request.method == 'POST':
            chosen = set()
            for v in request.form.getlist('page_ids'):
                try:
                    chosen.add(int(v))
                except ValueError:
                    pass
            chosen &= valid_ids                      # sirf is role-type ke jaiz pages
            if role['base_role'] == 'school_admin':  # lockout se bachao
                chosen |= {p['id'] for p in pages if p['is_core']}

            c.execute("DELETE FROM role_pages WHERE role_id=%s", (role_id,))
            for pid in chosen:
                c.execute("""INSERT INTO role_pages (role_id, page_id, school_id)
                             VALUES (%s,%s,%s)""", (role_id, pid, school_id))
            conn.commit()
            flash(f'{len(chosen)} page(s) assigned to "{role["role_name"]}".', 'success')
            return redirect(url_for('access.role_pages', role_id=role_id))

        c.execute("SELECT page_id FROM role_pages WHERE role_id=%s", (role_id,))
        assigned = {r[0] for r in c.fetchall()}
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    groups = {}
    for p in pages:
        groups.setdefault(p['group_name'], []).append(p)
    groups = sorted(groups.items(), key=lambda kv: min(x['sort_order'] for x in kv[1]))
    return render_template('role_pages.html', role=role, groups=groups,
                           assigned=assigned, total=len(pages))
