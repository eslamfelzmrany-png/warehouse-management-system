from flask import Flask, render_template, request, redirect, url_for, flash, session, g, send_file, abort
from werkzeug.security import generate_password_hash, check_password_hash
import sqlite3, os, json, re, sys, secrets, hmac
from urllib.parse import urlsplit
from pathlib import Path
from functools import wraps
from datetime import date, datetime
from io import BytesIO
from openpyxl import load_workbook, Workbook

KNOWN_DEFAULT_SECRETS = {'change-this-secret-key', 'changeme', 'secret', 'dev'}
KNOWN_DEFAULT_ADMIN_PASSWORDS = {'ChangeMe123!', 'admin', 'admin123', 'password', '123456', '12345678'}


def required_secret_key():
    key = os.environ.get('SECRET_KEY', '')
    if not key.strip():
        raise RuntimeError('SECRET_KEY غير مضبوط. اضبط متغير البيئة SECRET_KEY بقيمة عشوائية طويلة (32 حرفًا على الأقل) ثم أعد التشغيل.')
    if key in KNOWN_DEFAULT_SECRETS or len(key) < 16:
        raise RuntimeError('SECRET_KEY ضعيف أو معروف. استخدم قيمة عشوائية طويلة (16 حرفًا على الأقل).')
    return key


def bad_admin_password(pw):
    return (not pw) or pw in KNOWN_DEFAULT_ADMIN_PASSWORDS or pw.lower() in {p.lower() for p in KNOWN_DEFAULT_ADMIN_PASSWORDS} or len(pw) < 8


app = Flask(__name__)
app.secret_key = required_secret_key()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
    SESSION_COOKIE_SECURE=os.environ.get('SESSION_COOKIE_SECURE', '1').lower() not in ('0', 'false', 'no'),
    SESSION_COOKIE_NAME='wms_session',
    PERMANENT_SESSION_LIFETIME=12 * 3600,
    MAX_CONTENT_LENGTH=10 * 1024 * 1024,
)
DB = os.environ.get('DATABASE_PATH', 'warehouse.db')
Path(DB).expanduser().resolve().parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------- permissions
PERMS = {
    'add': 'إضافة (شحنات/عملاء/وارد)',
    'issue': 'صرف',
    'stocktake': 'جرد',
    'reports': 'التقارير',
    'audit': 'مراجعة سجل التدقيق',
    'edit': 'تعديل/حذف البيانات (مدير)',
    'users': 'إدارة المستخدمين',
}
ROLES = {'admin': 'مدير', 'keeper': 'أمين مخزن', 'auditor': 'مراقب', 'user': 'مستخدم (قديم = أمين مخزن)'}
ROLE_PERMS = {
    'admin': set(PERMS),
    'keeper': {'add', 'issue', 'stocktake'},
    'user': {'add', 'issue', 'stocktake'},
    'auditor': {'reports', 'audit'},
}


def conn():
    c = sqlite3.connect(DB, timeout=60)
    c.row_factory = sqlite3.Row
    return c


def cols(c, table):
    return [r['name'] for r in c.execute(f'PRAGMA table_info({table})')]


def now():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def next_code(c, table, prefix, width, col='code'):
    mx = 0
    for r in c.execute(f'SELECT {col} FROM {table}'):
        m = re.fullmatch(re.escape(prefix) + r'(\d+)', r[0] or '')
        if m:
            mx = max(mx, int(m.group(1)))
    return f'{prefix}{mx + 1:0{width}d}'


BAL = "COALESCE(SUM(CASE WHEN m.kind='in' THEN m.qty WHEN m.kind='out' THEN -m.qty ELSE 0 END),0)"


class MigrationError(RuntimeError):
    pass


SCHEMA = [
    'CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT)',
    'CREATE TABLE IF NOT EXISTS warehouses(id INTEGER PRIMARY KEY, name TEXT UNIQUE)',
    'CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY, code TEXT UNIQUE, name TEXT, unit TEXT, min_qty REAL DEFAULT 0)',
    'CREATE TABLE IF NOT EXISTS movements(id INTEGER PRIMARY KEY, day TEXT, permit TEXT, kind TEXT, item_id INTEGER, warehouse_id INTEGER, qty REAL, batch TEXT, expiry TEXT, notes TEXT, user TEXT)',
    "CREATE TABLE IF NOT EXISTS customers(id INTEGER PRIMARY KEY, code TEXT UNIQUE, name TEXT NOT NULL, phone TEXT DEFAULT '', notes TEXT DEFAULT '')",
    "CREATE TABLE IF NOT EXISTS batches(id INTEGER PRIMARY KEY, code TEXT UNIQUE NOT NULL, item_id INTEGER NOT NULL, customer_id INTEGER NOT NULL, prod_date TEXT DEFAULT '', expiry TEXT DEFAULT '', notes TEXT DEFAULT '', created_by TEXT, created_at TEXT)",
    "CREATE TABLE IF NOT EXISTS stocktakes(id INTEGER PRIMARY KEY, day TEXT, batch_id INTEGER NOT NULL, book_qty REAL, actual_qty REAL, diff REAL, notes TEXT DEFAULT '', user TEXT)",
    'CREATE TABLE IF NOT EXISTS opening_imports(id INTEGER PRIMARY KEY, file_hash TEXT UNIQUE NOT NULL, customer_id INTEGER, day TEXT, rows INTEGER, pallets REAL, cartons REAL, created_by TEXT, created_at TEXT)',
    'CREATE TABLE IF NOT EXISTS audit_log(id INTEGER PRIMARY KEY, ts TEXT, user TEXT, action TEXT, entity TEXT, entity_id INTEGER, label TEXT, changes TEXT)',
]
LEGACY_CUSTOMER = 'عميل غير محدد (بيانات قديمة)'


def _is_num(v):
    return isinstance(v, (int, float)) and v == v and v not in (float('inf'), float('-inf'))


def find_orphans(c):
    """Movements with no valid batch. Returns (linkable, problems)."""
    rows = c.execute('''SELECT m.*, i.code icode FROM movements m LEFT JOIN items i ON i.id=m.item_id
                        WHERE m.batch_id IS NULL OR m.batch_id NOT IN (SELECT id FROM batches) ORDER BY m.id''').fetchall()
    ok, bad = [], []
    for m in rows:
        why = []
        if m['icode'] is None:
            why.append('الصنف غير موجود')
        if m['kind'] not in ('in', 'out'):
            why.append(f"نوع الحركة غير معروف ({m['kind']!r})")
        if not _is_num(m['qty']) or m['qty'] < 0:
            why.append(f"كمية غير صالحة ({m['qty']!r})")
        if why:
            bad.append({'movement_id': m['id'], 'day': m['day'], 'permit': m['permit'], 'kind': m['kind'], 'item_id': m['item_id'],
                        'qty': m['qty'], 'batch': m['batch'], 'expiry': m['expiry'], 'batch_id': m['batch_id'], 'reasons': why})
        else:
            ok.append(m)
    return ok, bad


def report_path():
    return str(Path(DB).expanduser().resolve()) + '.migration-report.json'


def migrate_orphans(c):
    """Attach orphan movements to batches, grouped by (item, batch code, expiry) so different expiry dates stay separate.
    Never deletes or alters qty/kind. If any orphan cannot be linked safely, nothing is changed and MigrationError is raised."""
    ok, bad = find_orphans(c)
    if not ok and not bad:
        return 0
    if bad:
        rep = {'time': now(), 'database': DB, 'status': 'aborted', 'unlinkable_movements': bad,
               'orphan_total': len(ok) + len(bad),
               'action_required': 'لم يتم تغيير أي بيانات. صحّح الحركات المذكورة يدويًا (أو استعد من نسخة احتياطية) ثم أعد التشغيل.'}
        try:
            Path(report_path()).write_text(json.dumps(rep, ensure_ascii=False, indent=2, default=str), encoding='utf-8')
            where = report_path()
        except OSError:
            where = '(تعذر كتابة ملف التقرير)'
        ids = [b['movement_id'] for b in bad][:20]
        raise MigrationError(f'توقف الترحيل: {len(bad)} حركة قديمة يتيمة لا يمكن ربطها بأمان بشحنة (معرفات: {ids}). '
                             f'لم يتم تغيير أي بيانات. التقرير: {where}')
    before = c.execute(f'SELECT {BAL} b FROM movements m').fetchone()['b']
    expiries = {}
    for m in ok:
        base = (m['batch'] or '').strip() or f"OLD-{m['icode']}"
        expiries.setdefault((m['item_id'], base), set()).add((m['expiry'] or '').strip())
    cid = None
    cache = {}
    for m in ok:
        base = (m['batch'] or '').strip() or f"OLD-{m['icode']}"
        exp = (m['expiry'] or '').strip()
        key = (m['item_id'], base, exp)
        if key not in cache:
            code = base if len(expiries[(m['item_id'], base)]) == 1 else f"{base}-{exp or 'NOEXP'}"
            cands = [code, f"{code}-{m['icode']}"] + [f"{code}-{m['icode']}-{n}" for n in range(2, 1000)]
            bid = None
            for cand in cands:
                row = c.execute('SELECT id,item_id,expiry FROM batches WHERE code=?', (cand,)).fetchone()
                if row is None:
                    if cid is None:
                        r = c.execute('SELECT id FROM customers WHERE name=?', (LEGACY_CUSTOMER,)).fetchone()
                        cid = r['id'] if r else c.execute('INSERT INTO customers(code,name,notes) VALUES(?,?,?)',
                                                          (next_code(c, 'customers', 'C', 4), LEGACY_CUSTOMER, 'أُنشئ تلقائيًا للحركات السابقة')).lastrowid
                    bid = c.execute('INSERT INTO batches(code,item_id,customer_id,expiry,notes,created_by,created_at) VALUES(?,?,?,?,?,?,?)',
                                    (cand, m['item_id'], cid, exp, 'مرحّلة من بيانات قديمة', 'migration', now())).lastrowid
                    break
                if row['item_id'] == m['item_id'] and (row['expiry'] or '') == exp:
                    bid = row['id']
                    break
            if bid is None:
                raise MigrationError(f'توقف الترحيل: تعذر اختيار كود شحنة للحركة {m["id"]}. لم يتم تغيير أي بيانات.')
            cache[key] = bid
        c.execute('UPDATE movements SET batch_id=? WHERE id=?', (cache[key], m['id']))
    left = len(find_orphans(c)[0]) + len(find_orphans(c)[1])
    after = c.execute(f'SELECT {BAL} b FROM movements m JOIN batches b ON b.id=m.batch_id').fetchone()['b']
    if left or abs(after - before) > 1e-9:
        raise MigrationError(f'توقف الترحيل: فشل التحقق من الأرصدة بعد الربط (قبل={before}, بعد={after}, يتيمة={left}). لم يتم تغيير أي بيانات.')
    c.execute('INSERT INTO audit_log(ts,user,action,entity,entity_id,label,changes) VALUES(?,?,?,?,?,?,?)',
              (now(), 'migration', 'update', 'movement', None, f'ربط {len(ok)} حركة قديمة بشحنات', json.dumps({'movements': len(ok), 'batches': len(set(cache.values())), 'balance': before})))
    return len(ok)


def init_db():
    """Idempotent, race-safe migrations. One IMMEDIATE transaction: concurrent workers wait for the lock,
    then re-check state inside it. Nothing is dropped or deleted; on error everything is rolled back."""
    c = sqlite3.connect(DB, timeout=60, isolation_level=None)
    c.row_factory = sqlite3.Row
    try:
        c.execute('BEGIN IMMEDIATE')
        try:
            for stmt in SCHEMA:
                c.execute(stmt)
            if 'perms' not in cols(c, 'users'):
                c.execute('ALTER TABLE users ADD COLUMN perms TEXT')
            if 'batch_id' not in cols(c, 'movements'):
                c.execute('ALTER TABLE movements ADD COLUMN batch_id INTEGER')
            c.execute('CREATE INDEX IF NOT EXISTS ix_mov_batch ON movements(batch_id)')
            migrate_orphans(c)
            admin_pw = os.environ.get('ADMIN_PASSWORD', '')
            if not c.execute('SELECT 1 FROM users').fetchone():
                if bad_admin_password(admin_pw):
                    raise RuntimeError('ADMIN_PASSWORD مفقود أو ضعيف أو هو الافتراضي المعروف. اضبطه بقيمة قوية (8 أحرف على الأقل) لإنشاء المدير الأول.')
                c.execute('INSERT INTO users(username,password,role) VALUES(?,?,?)', ('admin', generate_password_hash(admin_pw), 'admin'))
            else:
                for u in c.execute('SELECT id,username,password FROM users').fetchall():
                    if any(check_password_hash(u['password'], d) for d in ('ChangeMe123!',)):
                        if bad_admin_password(admin_pw):
                            raise RuntimeError(f"المستخدم {u['username']} ما زال يستخدم كلمة المرور الافتراضية المعروفة. اضبط ADMIN_PASSWORD بقيمة قوية جديدة لتدويرها عند التشغيل.")
                        c.execute('UPDATE users SET password=? WHERE id=?', (generate_password_hash(admin_pw), u['id']))
            if not c.execute('SELECT 1 FROM warehouses').fetchone():
                c.execute('INSERT INTO warehouses(name) VALUES(?)', ('المخزن الرئيسي',))
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
    finally:
        c.close()


try:
    init_db()
except (MigrationError, RuntimeError) as _e:
    print(f'FATAL: {_e}', file=sys.stderr, flush=True)
    raise


# ---------------------------------------------------------------- auth
def csrf_token():
    if '_csrf' not in session:
        session['_csrf'] = secrets.token_urlsafe(32)
    return session['_csrf']


app.add_template_global(csrf_token, 'csrf_token')


@app.before_request
def csrf_protect():
    if request.method in ('POST', 'PUT', 'PATCH', 'DELETE'):
        sent = request.form.get('csrf_token') or request.headers.get('X-CSRF-Token') or ''
        want = session.get('_csrf', '')
        if not want or not hmac.compare_digest(str(sent), want):
            abort(400, 'رمز الحماية (CSRF) غير صالح أو منتهي. أعد تحميل الصفحة وحاول مجددًا.')


@app.before_request
def load_user():
    g.user = None
    g.perms = set()
    if 'user' in session:
        with conn() as c:
            u = c.execute('SELECT * FROM users WHERE username=?', (session['user'],)).fetchone()
        if u:
            g.user = u
            if u['role'] == 'admin':
                g.perms = set(PERMS)
            elif u['perms'] is not None:
                g.perms = {p for p in u['perms'].split(',') if p in PERMS}
            else:
                g.perms = set(ROLE_PERMS.get(u['role'], set()))
        else:
            session.clear()


@app.context_processor
def inject():
    return dict(perms=g.get('perms', set()), PERMS=PERMS, ROLES=ROLES, me=g.get('user'), today=date.today().isoformat())


def need(perm=None):
    def deco(f):
        @wraps(f)
        def w(*a, **k):
            if not g.user:
                return redirect(url_for('login'))
            if perm and perm not in g.perms:
                flash('ليست لديك صلاحية لهذه العملية')
                return redirect(url_for('index'))
            return f(*a, **k)
        return w
    return deco


def audit(c, action, entity, eid, label, changes):
    c.execute('INSERT INTO audit_log(ts,user,action,entity,entity_id,label,changes) VALUES(?,?,?,?,?,?,?)',
              (now(), session.get('user'), action, entity, eid, label, json.dumps(changes, ensure_ascii=False, default=str)))


def diff(old, new):
    return {k: [old[k], new[k]] for k in new if str(old[k] if old[k] is not None else '') != str(new[k] if new[k] is not None else '')}


def num(v, name='القيمة'):
    try:
        x = float(str(v).strip())
    except (TypeError, ValueError):
        raise ValueError(f'{name} غير صالحة')
    if x != x or x in (float('inf'), float('-inf')):
        raise ValueError(f'{name} غير صالحة')
    return x




def batch_balance(c, bid):
    return c.execute(f"SELECT {BAL} b FROM movements m WHERE m.batch_id=?", (bid,)).fetchone()['b']


def assert_nonneg(c, bids):
    for bid in set(bids):
        if bid is None:
            continue
        b = batch_balance(c, bid)
        if b < -1e-9:
            code = c.execute('SELECT code FROM batches WHERE id=?', (bid,)).fetchone()['code']
            raise ValueError(f'العملية تجعل رصيد الشحنة {code} سالبًا ({b:g}). مرفوضة')


def safe_local_url(target):
    """Return target only if it is a same-host path; otherwise None (prevents open redirect)."""
    if not target or '\\' in target:
        return None
    p = urlsplit(target)
    if p.scheme not in ('', 'http', 'https') or (p.netloc and p.netloc != request.host):
        return None
    if not p.path.startswith('/') or p.path.startswith('//'):
        return None
    return p.path + ('?' + p.query if p.query else '')


def back(default='index'):
    return redirect(safe_local_url(request.referrer) or url_for(default))


def is_date(v):
    try:
        date.fromisoformat(v)
        return True
    except (TypeError, ValueError):
        return False


def get_int(f, key, label, required=True):
    v = (f.get(key) or '').strip()
    if not v:
        if required:
            raise ValueError(f'{label} مطلوب')
        return None
    try:
        return int(v)
    except ValueError:
        raise ValueError(f'{label} غير صالح')


def get_row(c, table, rid, label):
    r = c.execute(f'SELECT * FROM {table} WHERE id=?', (rid,)).fetchone() if rid is not None else None
    if r is None:
        raise ValueError(f'{label} غير موجود')
    return r


def get_warehouse(c, f):
    wid = get_int(f, 'warehouse_id', 'المخزن', required=False)
    if wid is None:
        r = c.execute('SELECT id FROM warehouses ORDER BY id LIMIT 1').fetchone()
        if r is None:
            raise ValueError('لا يوجد مخزن')
        return r['id']
    return get_row(c, 'warehouses', wid, 'المخزن')['id']


def get_day(f, key='day', required=False):
    d = (f.get(key) or '').strip()
    if not d:
        if required:
            raise ValueError('التاريخ مطلوب')
        return date.today().isoformat()
    if not is_date(d):
        raise ValueError('تاريخ غير صالح (الصيغة YYYY-MM-DD)')
    return d


def safe_cell(v):
    """Neutralize spreadsheet formula injection in exported text cells."""
    if isinstance(v, str) and v and (v[0] in ('=', '+', '-', '@', '\t', '\r', '\n') or v.lstrip()[:1] in ('=', '+', '-', '@')):
        return "'" + v
    return v


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        with conn() as c:
            u = c.execute('SELECT * FROM users WHERE username=?', (request.form.get('username', ''),)).fetchone()
        if u and check_password_hash(u['password'], request.form.get('password', '')):
            session.clear()
            session['user'] = u['username']
            session.permanent = True
            return redirect(url_for('index'))
        flash('اسم المستخدم أو كلمة المرور غير صحيحة')
    return render_template('login.html')


@app.route('/logout', methods=['POST'])
def logout():
    session.clear()
    return redirect(url_for('login'))


# ---------------------------------------------------------------- queries
BATCH_SQL = f'''SELECT b.*,i.code icode,i.name iname,i.unit unit,c.code ccode,c.name cname,
  COALESCE(SUM(CASE WHEN m.kind='in' THEN m.qty END),0) total_in,
  COALESCE(SUM(CASE WHEN m.kind='out' THEN m.qty END),0) total_out,
  {BAL} balance
  FROM batches b JOIN items i ON i.id=b.item_id JOIN customers c ON c.id=b.customer_id
  LEFT JOIN movements m ON m.batch_id=b.id'''


def lists(c):
    return dict(items=c.execute('SELECT * FROM items ORDER BY name').fetchall(),
                customers=c.execute('SELECT * FROM customers ORDER BY name').fetchall(),
                warehouses=c.execute('SELECT * FROM warehouses ORDER BY name').fetchall(),
                batches=c.execute(BATCH_SQL + ' GROUP BY b.id ORDER BY b.code').fetchall())


def create_customer(c, name, code, phone='', notes=''):
    name = (name or '').strip()
    code = (code or '').strip()
    if not code:
        raise ValueError('كود العميل مطلوب')
    if not name:
        raise ValueError('اسم العميل مطلوب')
    if c.execute('SELECT 1 FROM customers WHERE code=?', (code,)).fetchone():
        raise ValueError('كود العميل موجود بالفعل، اختر كودًا آخر')
    cid = c.execute('INSERT INTO customers(code,name,phone,notes) VALUES(?,?,?,?)', (code, name, phone, notes)).lastrowid
    audit(c, 'create', 'customer', cid, f'{code} {name}', {'code': code, 'name': name})
    return cid


# ---------------------------------------------------------------- dashboard
@app.route('/')
@need()
def index():
    with conn() as c:
        d = lists(c)
        moves = c.execute('''SELECT m.*,b.code bcode,i.name item FROM movements m JOIN batches b ON b.id=m.batch_id JOIN items i ON i.id=b.item_id ORDER BY m.id DESC LIMIT 10''').fetchall()
        stats = dict(items=len(d['items']), customers=len(d['customers']), batches=len(d['batches']),
                     total=sum(b['balance'] for b in d['batches']),
                     negative=sum(1 for b in d['batches'] if b['balance'] < 0))
    return render_template('index.html', moves=moves, stats=stats, **d)


# ---------------------------------------------------------------- shipments (batches)
def check_dates(p, e):
    for v in (p, e):
        if v and not is_date(v):
            raise ValueError('تاريخ غير صالح (الصيغة YYYY-MM-DD)')
    if p and e and e < p:
        raise ValueError('تاريخ الانتهاء قبل تاريخ الإنتاج')


@app.route('/batches', methods=['GET', 'POST'])
@need()
def batches():
    with conn() as c:
        if request.method == 'POST':
            if 'add' not in g.perms:
                flash('ليست لديك صلاحية الإضافة')
                return redirect(url_for('batches'))
            try:
                with c:
                    f = request.form
                    code = f.get('code', '').strip()
                    item_id = get_row(c, 'items', get_int(f, 'item_id', 'الصنف'), 'الصنف')['id']
                    prod, exp = f.get('prod_date', '').strip(), f.get('expiry', '').strip()
                    qty = num(f.get('qty'), 'الكمية')
                    if qty <= 0:
                        raise ValueError('الكمية يجب أن تكون أكبر من صفر')
                    if not prod or not exp:
                        raise ValueError('تاريخ الإنتاج والانتهاء مطلوبان')
                    if not f.get('permit', '').strip():
                        raise ValueError('رقم إذن السستم مطلوب')
                    check_dates(prod, exp)
                    day = get_day(f)
                    if f.get('customer_id') == 'new':
                        cust = create_customer(c, f.get('new_customer', ''), f.get('new_code', ''), f.get('new_phone', ''))
                    elif f.get('customer_id'):
                        cust = get_row(c, 'customers', get_int(f, 'customer_id', 'العميل'), 'العميل')['id']
                    else:
                        raise ValueError('اختر العميل أو أنشئ عميلًا جديدًا')
                    if not code:
                        code = next_code(c, 'batches', 'B', 6)
                    if c.execute('SELECT 1 FROM batches WHERE code=?', (code,)).fetchone():
                        raise ValueError('كود الشحنة موجود بالفعل')
                    notes = f.get('notes', '').strip()
                    bid = c.execute('INSERT INTO batches(code,item_id,customer_id,prod_date,expiry,notes,created_by,created_at) VALUES(?,?,?,?,?,?,?,?)',
                                    (code, item_id, cust, prod, exp, notes, session['user'], now())).lastrowid
                    audit(c, 'create', 'batch', bid, code, dict(item_id=item_id, customer_id=cust, prod_date=prod, expiry=exp))
                    wh = get_warehouse(c, f)
                    mid = c.execute('INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,notes,user,batch_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                                    (day, f['permit'].strip(), 'in', item_id, wh, qty, code, exp, 'رصيد افتتاحي للشحنة', session['user'], bid)).lastrowid
                    audit(c, 'create', 'movement', mid, f'إضافة {qty:g} للشحنة {code}', {'qty': qty, 'permit': f['permit']})
                flash(f'تم إنشاء الشحنة {code} وتسجيل رصيدها')
            except (ValueError, KeyError, sqlite3.IntegrityError) as e:
                flash(f'تعذر الحفظ: {e}')
            return redirect(url_for('batches'))
        d = lists(c)
    return render_template('batches.html', **d)


@app.route('/batches/<int:bid>/edit', methods=['GET', 'POST'])
@need('edit')
def batch_edit(bid):
    with conn() as c:
        b = c.execute('SELECT * FROM batches WHERE id=?', (bid,)).fetchone() or abort(404)
        if request.method == 'POST':
            try:
                with c:
                    f = request.form
                    new = dict(code=f.get('code', '').strip(), item_id=get_row(c, 'items', get_int(f, 'item_id', 'الصنف'), 'الصنف')['id'],
                               customer_id=get_row(c, 'customers', get_int(f, 'customer_id', 'العميل'), 'العميل')['id'],
                               prod_date=f.get('prod_date', '').strip(), expiry=f.get('expiry', '').strip(), notes=f.get('notes', '').strip())
                    if not new['code']:
                        raise ValueError('كود الشحنة مطلوب')
                    if not new['prod_date'] or not new['expiry']:
                        raise ValueError('تاريخ الإنتاج والانتهاء مطلوبان')
                    check_dates(new['prod_date'], new['expiry'])
                    if c.execute('SELECT 1 FROM batches WHERE code=? AND id<>?', (new['code'], bid)).fetchone():
                        raise ValueError('كود الشحنة موجود بالفعل')
                    ch = diff(b, new)
                    if ch:
                        c.execute('UPDATE batches SET code=?,item_id=?,customer_id=?,prod_date=?,expiry=?,notes=? WHERE id=?',
                                  (new['code'], new['item_id'], new['customer_id'], new['prod_date'], new['expiry'], new['notes'], bid))
                        c.execute('UPDATE movements SET item_id=?,batch=?,expiry=? WHERE batch_id=?', (new['item_id'], new['code'], new['expiry'], bid))
                        audit(c, 'update', 'batch', bid, new['code'], ch)
                flash('تم تعديل الشحنة وإعادة احتساب الأرصدة')
                return redirect(url_for('batches'))
            except (ValueError, KeyError, sqlite3.IntegrityError) as e:
                flash(f'تعذر الحفظ: {e}')
        d = lists(c)
    return render_template('batch_edit.html', b=b, **d)


@app.route('/batches/<int:bid>/delete', methods=['POST'])
@need('edit')
def batch_delete(bid):
    with conn() as c:
        b = c.execute('SELECT * FROM batches WHERE id=?', (bid,)).fetchone() or abort(404)
        n = c.execute('SELECT COUNT(*) n FROM movements WHERE batch_id=?', (bid,)).fetchone()['n']
        s = c.execute('SELECT COUNT(*) n FROM stocktakes WHERE batch_id=?', (bid,)).fetchone()['n']
        if n or s:
            flash(f'لا يمكن حذف شحنة لها {n} حركة و{s} جرد. احذف الحركات أولًا (مع التدقيق)')
        else:
            with c:
                c.execute('DELETE FROM batches WHERE id=?', (bid,))
                audit(c, 'delete', 'batch', bid, b['code'], dict(b))
            flash('تم حذف الشحنة وسُجل ذلك في سجل التدقيق')
    return redirect(url_for('batches'))


# ---------------------------------------------------------------- movements
def movement_filters(sql, p, q):
    for key, col in (('item_id', 'b.item_id'), ('customer_id', 'b.customer_id'), ('batch_id', 'm.batch_id'), ('kind', 'm.kind')):
        if q.get(key):
            sql += f' AND {col}=?'
            p.append(q[key])
    if q.get('date_from'):
        sql += ' AND m.day>=?'
        p.append(q['date_from'])
    if q.get('date_to'):
        sql += ' AND m.day<=?'
        p.append(q['date_to'])
    if q.get('q'):
        sql += ' AND (m.permit LIKE ? OR b.code LIKE ? OR i.name LIKE ? OR c.name LIKE ? OR m.user LIKE ? OR m.notes LIKE ?)'
        p += [f"%{q['q']}%"] * 6
    return sql, p


@app.route('/movements', methods=['GET', 'POST'])
@need()
def movements():
    if request.method == 'POST':
        kind = request.form.get('kind')
        perm = 'add' if kind == 'in' else 'issue'
        if kind not in ('in', 'out') or perm not in g.perms:
            flash('ليست لديك صلاحية هذه الحركة')
            return back('movements')
        try:
            with conn() as c, c:
                f = request.form
                qty = num(f.get('qty'), 'الكمية')
                if qty <= 0:
                    raise ValueError('الكمية يجب أن تكون أكبر من صفر')
                if not f.get('batch_id'):
                    raise ValueError('كود الشحنة مطلوب')
                bid = get_int(f, 'batch_id', 'الشحنة')
                b = get_row(c, 'batches', bid, 'الشحنة')
                if not f.get('permit', '').strip():
                    raise ValueError('رقم إذن السستم مطلوب')
                wh = get_warehouse(c, f)
                day = get_day(f)
                mid = c.execute('INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,notes,user,batch_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                                (day, f['permit'].strip(), kind, b['item_id'], wh, qty, b['code'], b['expiry'], f.get('notes', ''), session['user'], bid)).lastrowid
                assert_nonneg(c, [bid])
                audit(c, 'create', 'movement', mid, f"{'إضافة' if kind == 'in' else 'صرف'} {qty:g} شحنة {b['code']}", {'permit': f['permit'], 'qty': qty})
            flash('تم تسجيل الحركة')
        except (ValueError, KeyError) as e:
            flash(f'لم تُسجل الحركة: {e}')
        return back('movements')
    q = request.args
    sql = '''SELECT m.*,b.code bcode,i.code icode,i.name iname,c.name cname FROM movements m JOIN batches b ON b.id=m.batch_id
             JOIN items i ON i.id=b.item_id JOIN customers c ON c.id=b.customer_id WHERE 1=1'''
    sql, p = movement_filters(sql, [], q)
    with conn() as c:
        rows = c.execute(sql + ' ORDER BY m.day DESC,m.id DESC LIMIT 500', p).fetchall()
        d = lists(c)
    return render_template('movements.html', rows=rows, q=q, **d)


@app.route('/movements/<int:mid>/edit', methods=['GET', 'POST'])
@need('edit')
def movement_edit(mid):
    with conn() as c:
        m = c.execute('SELECT * FROM movements WHERE id=?', (mid,)).fetchone() or abort(404)
        if request.method == 'POST':
            try:
                with c:
                    f = request.form
                    qty = num(f.get('qty'), 'الكمية')
                    if qty <= 0 or f.get('kind') not in ('in', 'out'):
                        raise ValueError('كمية أو نوع غير صالح')
                    bid = get_int(f, 'batch_id', 'الشحنة')
                    b = get_row(c, 'batches', bid, 'الشحنة')
                    if not f.get('permit', '').strip():
                        raise ValueError('رقم إذن السستم مطلوب')
                    new = dict(day=get_day(f, required=True), permit=f['permit'].strip(), kind=f['kind'], qty=qty, batch_id=bid, notes=f.get('notes', ''))
                    ch = diff(m, new)
                    if ch:
                        c.execute('UPDATE movements SET day=?,permit=?,kind=?,qty=?,batch_id=?,notes=?,item_id=?,batch=?,expiry=? WHERE id=?',
                                  (new['day'], new['permit'], new['kind'], qty, bid, new['notes'], b['item_id'], b['code'], b['expiry'], mid))
                        assert_nonneg(c, [m['batch_id'], bid])
                        audit(c, 'update', 'movement', mid, f'حركة #{mid}', ch)
                flash('تم تعديل الحركة وإعادة احتساب الأرصدة')
                return redirect(url_for('movements'))
            except (ValueError, KeyError, sqlite3.IntegrityError) as e:
                flash(f'تعذر الحفظ: {e}')
        d = lists(c)
    return render_template('movement_edit.html', m=m, **d)


@app.route('/movements/<int:mid>/delete', methods=['POST'])
@need('edit')
def movement_delete(mid):
    try:
        with conn() as c, c:
            m = c.execute('SELECT * FROM movements WHERE id=?', (mid,)).fetchone() or abort(404)
            c.execute('DELETE FROM movements WHERE id=?', (mid,))
            assert_nonneg(c, [m['batch_id']])
            audit(c, 'delete', 'movement', mid, f'حركة #{mid}', dict(m))
        flash('تم حذف الحركة وسُجل ذلك في سجل التدقيق')
    except ValueError as e:
        flash(f'تعذر الحذف: {e}')
    return redirect(url_for('movements'))


# ---------------------------------------------------------------- customers
@app.route('/customers', methods=['GET', 'POST'])
@need()
def customers():
    with conn() as c:
        if request.method == 'POST':
            if 'add' not in g.perms:
                flash('ليست لديك صلاحية الإضافة')
            else:
                try:
                    with c:
                        create_customer(c, request.form.get('name', ''), request.form.get('code', ''), request.form.get('phone', ''), request.form.get('notes', ''))
                    flash('تم إنشاء العميل')
                except ValueError as e:
                    flash(str(e))
            return redirect(url_for('customers'))
        rows = c.execute(f'''SELECT c.*,COUNT(DISTINCT b.id) nb,{BAL} balance FROM customers c LEFT JOIN batches b ON b.customer_id=c.id
                             LEFT JOIN movements m ON m.batch_id=b.id GROUP BY c.id ORDER BY c.code''').fetchall()
    return render_template('customers.html', rows=rows)


@app.route('/customers/<int:cid>/edit', methods=['GET', 'POST'])
@need('edit')
def customer_edit(cid):
    with conn() as c:
        r = c.execute('SELECT * FROM customers WHERE id=?', (cid,)).fetchone() or abort(404)
        if request.method == 'POST':
            new = dict(name=request.form.get('name', '').strip(), phone=request.form.get('phone', '').strip(), notes=request.form.get('notes', '').strip())
            if not new['name']:
                flash('اسم العميل مطلوب')
            else:
                with c:
                    ch = diff(r, new)
                    if ch:
                        c.execute('UPDATE customers SET name=?,phone=?,notes=? WHERE id=?', (new['name'], new['phone'], new['notes'], cid))
                        audit(c, 'update', 'customer', cid, f"{r['code']} {r['name']}", ch)
                flash('تم التعديل')
                return redirect(url_for('customers'))
    return render_template('customer_edit.html', r=r)


@app.route('/customers/<int:cid>/delete', methods=['POST'])
@need('edit')
def customer_delete(cid):
    with conn() as c:
        r = c.execute('SELECT * FROM customers WHERE id=?', (cid,)).fetchone() or abort(404)
        if c.execute('SELECT 1 FROM batches WHERE customer_id=?', (cid,)).fetchone():
            flash('لا يمكن حذف عميل له شحنات. انقل شحناته لعميل آخر أولًا')
        else:
            with c:
                c.execute('DELETE FROM customers WHERE id=?', (cid,))
                audit(c, 'delete', 'customer', cid, f"{r['code']} {r['name']}", dict(r))
            flash('تم حذف العميل وسُجل ذلك في سجل التدقيق')
    return redirect(url_for('customers'))


# ---------------------------------------------------------------- items
@app.route('/items', methods=['GET', 'POST'])
@need()
def items():
    with conn() as c:
        if request.method == 'POST':
            if 'edit' not in g.perms:
                flash('إضافة الأصناف للمدير فقط')
                return redirect(url_for('items'))
            try:
                with c:
                    f = request.form
                    code, name, unit = f.get('code', '').strip(), f.get('name', '').strip(), f.get('unit', '').strip()
                    if not (code and name and unit):
                        raise ValueError('الكود والاسم والوحدة مطلوبة')
                    iid = c.execute('INSERT INTO items(code,name,unit,min_qty) VALUES(?,?,?,?)', (code, name, unit, num(f.get('min_qty') or 0))).lastrowid
                    audit(c, 'create', 'item', iid, f'{code} {name}', dict(code=code, name=name, unit=unit))
                flash('تم إضافة الصنف')
            except sqlite3.IntegrityError:
                flash('كود الصنف موجود بالفعل')
            except ValueError as e:
                flash(str(e))
            return redirect(url_for('items'))
        qs = request.args.get('q', '')
        rows = c.execute(f'''SELECT i.*,COUNT(DISTINCT b.id) nb,{BAL} balance FROM items i LEFT JOIN batches b ON b.item_id=i.id
                             LEFT JOIN movements m ON m.batch_id=b.id WHERE i.code LIKE ? OR i.name LIKE ? GROUP BY i.id ORDER BY i.name''', (f'%{qs}%', f'%{qs}%')).fetchall()
    return render_template('items.html', rows=rows, q=qs)


@app.route('/items/<int:iid>/edit', methods=['GET', 'POST'])
@need('edit')
def item_edit(iid):
    with conn() as c:
        r = c.execute('SELECT * FROM items WHERE id=?', (iid,)).fetchone() or abort(404)
        if request.method == 'POST':
            try:
                with c:
                    f = request.form
                    new = dict(code=f.get('code', '').strip(), name=f.get('name', '').strip(), unit=f.get('unit', '').strip(), min_qty=num(f.get('min_qty') or 0))
                    if not (new['code'] and new['name'] and new['unit']):
                        raise ValueError('بيانات ناقصة')
                    ch = diff(r, new)
                    if ch:
                        c.execute('UPDATE items SET code=?,name=?,unit=?,min_qty=? WHERE id=?', (*new.values(), iid))
                        audit(c, 'update', 'item', iid, f"{r['code']} {r['name']}", ch)
                flash('تم التعديل')
                return redirect(url_for('items'))
            except sqlite3.IntegrityError:
                flash('كود الصنف موجود بالفعل')
            except ValueError as e:
                flash(str(e))
    return render_template('item_edit.html', r=r)


@app.route('/items/<int:iid>/delete', methods=['POST'])
@need('edit')
def item_delete(iid):
    with conn() as c:
        r = c.execute('SELECT * FROM items WHERE id=?', (iid,)).fetchone() or abort(404)
        if c.execute('SELECT 1 FROM batches WHERE item_id=?', (iid,)).fetchone() or c.execute('SELECT 1 FROM movements WHERE item_id=?', (iid,)).fetchone():
            flash('لا يمكن حذف صنف له شحنات أو حركات')
        else:
            with c:
                c.execute('DELETE FROM items WHERE id=?', (iid,))
                audit(c, 'delete', 'item', iid, f"{r['code']} {r['name']}", dict(r))
            flash('تم حذف الصنف وسُجل ذلك في سجل التدقيق')
    return redirect(url_for('items'))


ALIASES = {'code': ('كود الصنف', 'كود', 'الكود', 'رقم الصنف', 'code', 'item code'),
           'name': ('اسم الصنف', 'الصنف', 'الاسم', 'name', 'item name'),
           'unit': ('الوحدة الأساسية', 'الوحدة', 'unit')}


def cell(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r'\s+', ' ', str(v)).strip()


def import_rows(c, rows):
    """Returns (inserted, skipped_existing, invalid_row_numbers). Existing items are never modified."""
    it = iter(rows)
    headers = None
    n = 0
    for r in it:
        n += 1
        hs = [cell(x).lower() for x in r]
        idx = {k: next((hs.index(a.lower()) for a in al if a.lower() in hs), None) for k, al in ALIASES.items()}
        if idx['code'] is not None and idx['name'] is not None:
            headers = idx
            break
        if n >= 10:
            break
    if headers is None:
        raise ValueError('الأعمدة المطلوبة (كود الصنف، اسم الصنف، الوحدة الأساسية) غير موجودة')
    ins = skip = 0
    bad = []
    seen = set()
    for r in it:
        n += 1
        if not r or all(x in (None, '') for x in r):
            continue

        def get(k):
            i = headers[k]
            return cell(r[i]) if i is not None and i < len(r) else ''
        code, name, unit = get('code'), get('name'), get('unit') or 'وحدة'
        if not code or not name:
            bad.append(n)
            continue
        if code in seen or c.execute('SELECT 1 FROM items WHERE code=?', (code,)).fetchone():
            skip += 1
            continue
        seen.add(code)
        iid = c.execute('INSERT INTO items(code,name,unit,min_qty) VALUES(?,?,?,0)', (code, name, unit)).lastrowid
        audit(c, 'create', 'item', iid, f'{code} {name}', {'source': 'excel import'})
        ins += 1
    return ins, skip, bad


@app.route('/items/import', methods=['POST'])
@need('edit')
def import_items():
    up = request.files.get('file')
    if not up or not up.filename.lower().endswith(('.xlsx', '.xlsm')):
        flash('اختر ملف Excel بصيغة .xlsx')
        return redirect(url_for('items'))
    try:
        wb = load_workbook(BytesIO(up.read()), data_only=True)
        ws = wb['الأصناف'] if 'الأصناف' in wb.sheetnames else wb.active
        with conn() as c, c:
            ins, skip, bad = import_rows(c, ws.iter_rows(values_only=True))
        msg = f'تم استيراد {ins} صنف، وتخطي {skip} موجود مسبقًا'
        if bad:
            msg += f'، وصفوف ناقصة غير مستوردة: {bad[:10]}'
        flash(msg)
    except Exception as e:
        flash('تعذر استيراد الملف: ' + str(e)[:200])
    return redirect(url_for('items'))


def xlsx_response(title, head, rows, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = title[:30]
    ws.sheet_view.rightToLeft = True
    ws.append([safe_cell(h) for h in head])
    for r in rows:
        ws.append([safe_cell(x) for x in r])
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f'{filename}-{date.today().isoformat()}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/items/export')
@need()
def export_items():
    with conn() as c:
        rows = c.execute(f'''SELECT i.code,i.name,i.unit,i.min_qty,COUNT(DISTINCT b.id) nb,{BAL} bal FROM items i LEFT JOIN batches b ON b.item_id=i.id
                             LEFT JOIN movements m ON m.batch_id=b.id GROUP BY i.id ORDER BY i.name''').fetchall()
    return xlsx_response('الأصناف', ['كود الصنف', 'اسم الصنف', 'الوحدة الأساسية', 'الحد الأدنى', 'عدد الشحنات', 'الرصيد'], [list(r) for r in rows], 'items')


BATCH_HEAD = ['كود الشحنة', 'كود الصنف', 'الصنف', 'كود العميل', 'العميل', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'العنبر', 'الرصيد']


@app.route('/batches/export')
@need()
def export_batches():
    with conn() as c:
        rows = c.execute(f'''SELECT b.code,i.code,i.name,cu.code,cu.name,b.prod_date,b.expiry,COALESCE(w.name,''),{BAL}
                             FROM batches b JOIN items i ON i.id=b.item_id JOIN customers cu ON cu.id=b.customer_id
                             LEFT JOIN movements m ON m.batch_id=b.id LEFT JOIN warehouses w ON w.id=m.warehouse_id
                             GROUP BY b.id,m.warehouse_id ORDER BY b.code,w.name''').fetchall()
    return xlsx_response('الشحنات', BATCH_HEAD, [list(r) for r in rows], 'batches')


BATCH_ALIASES = {'code': ('كود الشحنة', 'رقم الشحنة', 'shipment code', 'batch code', 'batch'),
                 'icode': ('كود الصنف', 'item code'),
                 'ccode': ('كود العميل', 'customer code'),
                 'prod': ('تاريخ الإنتاج', 'تاريخ الانتاج', 'production date', 'prod date'),
                 'exp': ('تاريخ الانتهاء', 'expiry', 'expiry date'),
                 'barn': ('العنبر', 'المخزن', 'عنبر', 'warehouse', 'barn'),
                 'qty': ('الرصيد', 'الكمية', 'qty', 'quantity', 'balance'),
                 'permit': ('رقم إذن السستم', 'رقم الإذن', 'permit'),
                 'day': ('تاريخ الإضافة', 'day')}


def day_cell(v):
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    return cell(v)


def import_batches(c, rows):
    """All-or-nothing, additive only: new batch codes with an opening 'in' movement per row.
    Existing batch codes are skipped. Items/customers/warehouses must already exist.
    Returns (inserted_batches, skipped_existing, errors)."""
    it = iter(rows)
    idx = None
    n = 0
    for r in it:
        n += 1
        hs = [cell(x).lower() for x in r]
        cand = {k: next((hs.index(a.lower()) for a in al if a.lower() in hs), None) for k, al in BATCH_ALIASES.items()}
        if all(cand[k] is not None for k in ('code', 'icode', 'ccode', 'prod', 'exp', 'barn', 'qty')):
            idx = cand
            break
        if n >= 10:
            break
    if idx is None:
        raise ValueError('الأعمدة المطلوبة: كود الشحنة، كود الصنف، كود العميل، تاريخ الإنتاج، تاريخ الانتهاء، العنبر، الرصيد')
    errs, plan, skipped = [], [], 0
    seen = {}
    for r in it:
        n += 1
        if not r or all(x in (None, '') for x in r):
            continue

        def get(k, date_=False):
            i = idx[k]
            if i is None or i >= len(r):
                return ''
            return day_cell(r[i]) if date_ else cell(r[i])
        code, icode, ccode, barn = get('code'), get('icode'), get('ccode'), get('barn')
        prod, exp = get('prod', True), get('exp', True)
        try:
            if not (code and icode and ccode and barn):
                raise ValueError('بيانات ناقصة')
            item = c.execute('SELECT id FROM items WHERE code=?', (icode,)).fetchone()
            cust = c.execute('SELECT id FROM customers WHERE code=?', (ccode,)).fetchone()
            wh = c.execute('SELECT id FROM warehouses WHERE name=?', (barn,)).fetchone()
            if not item:
                raise ValueError(f'صنف غير موجود {icode}')
            if not cust:
                raise ValueError(f'عميل غير موجود {ccode}')
            if not wh:
                raise ValueError(f'عنبر/مخزن غير موجود {barn}')
            qty = num(get('qty') or 0, 'الرصيد')
            if qty < 0:
                raise ValueError('رصيد سالب')
            if not prod or not exp:
                raise ValueError('تاريخ الإنتاج والانتهاء مطلوبان')
            check_dates(prod, exp)
            day = get('day', True) or date.today().isoformat()
            if not is_date(day):
                raise ValueError('تاريخ الإضافة غير صالح')
        except ValueError as e:
            errs.append(f'صف {n}: {e}')
            continue
        if c.execute('SELECT 1 FROM batches WHERE code=?', (code,)).fetchone():
            skipped += 1
            continue
        key = (code, item['id'], cust['id'], prod, exp)
        if code in seen and seen[code] != key:
            errs.append(f'صف {n}: الشحنة {code} ببيانات مختلفة داخل الملف')
            continue
        seen[code] = key
        if qty > 0:
            plan.append((n, code, key, wh['id'], qty, get('permit') or 'استيراد Excel', day))
        else:
            plan.append((n, code, key, None, 0, '', day))
    if errs:
        return 0, skipped, errs
    created = {}
    for n, code, key, wid, qty, permit, day in plan:
        if code not in created:
            bid = c.execute('INSERT INTO batches(code,item_id,customer_id,prod_date,expiry,notes,created_by,created_at) VALUES(?,?,?,?,?,?,?,?)',
                            (code, key[1], key[2], key[3], key[4], 'استيراد Excel', session['user'], now())).lastrowid
            created[code] = bid
            audit(c, 'create', 'batch', bid, code, {'source': 'excel import'})
        if qty > 0:
            mid = c.execute('INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,notes,user,batch_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                            (day, permit, 'in', key[1], wid, qty, code, key[4], 'رصيد افتتاحي (استيراد Excel)', session['user'], created[code])).lastrowid
            audit(c, 'create', 'movement', mid, f'إضافة {qty:g} للشحنة {code}', {'source': 'excel import'})
    return len(created), skipped, []


@app.route('/batches/import', methods=['POST'])
@need('edit')
def import_batches_route():
    up = request.files.get('file')
    if not up or not up.filename.lower().endswith(('.xlsx', '.xlsm')):
        flash('اختر ملف Excel بصيغة .xlsx')
        return redirect(url_for('batches'))
    try:
        wb = load_workbook(BytesIO(up.read()), data_only=True)
        ws = wb['الشحنات'] if 'الشحنات' in wb.sheetnames else wb.active
        with conn() as c, c:
            ins, skip, errs = import_batches(c, ws.iter_rows(values_only=True))
            if errs:
                c.rollback()
        if errs:
            flash('لم يُستورد شيء بسبب أخطاء: ' + ' | '.join(errs[:10]) + (f' ... (+{len(errs) - 10})' if len(errs) > 10 else ''))
        else:
            flash(f'تم استيراد {ins} شحنة، وتخطي {skip} صف لشحنات موجودة مسبقًا')
    except Exception as e:
        flash('تعذر استيراد الملف: ' + str(e)[:200])
    return redirect(url_for('batches'))


@app.route('/warehouses', methods=['POST'])
@need('edit')
def add_warehouse():
    name = request.form.get('name', '').strip()
    if not name:
        flash('اسم المخزن مطلوب')
        return back()
    try:
        with conn() as c, c:
            wid = c.execute('INSERT INTO warehouses(name) VALUES(?)', (name,)).lastrowid
            audit(c, 'create', 'warehouse', wid, name, {})
        flash('تم إضافة المخزن')
    except sqlite3.IntegrityError:
        flash('اسم المخزن موجود بالفعل')
    return back()


# ---------------------------------------------------------------- stocktake
@app.route('/stocktake', methods=['GET', 'POST'])
@need()
def stocktake():
    with conn() as c:
        if request.method == 'POST':
            if 'stocktake' not in g.perms:
                flash('ليست لديك صلاحية الجرد')
                return redirect(url_for('stocktake'))
            try:
                with c:
                    bid = get_row(c, 'batches', get_int(request.form, 'batch_id', 'الشحنة'), 'الشحنة')['id']
                    day = get_day(request.form)
                    actual = num(request.form.get('actual_qty'), 'الرصيد الفعلي')
                    if actual < 0:
                        raise ValueError('الرصيد الفعلي لا يكون سالبًا')
                    book = batch_balance(c, bid)
                    sid = c.execute('INSERT INTO stocktakes(day,batch_id,book_qty,actual_qty,diff,notes,user) VALUES(?,?,?,?,?,?,?)',
                                    (day, bid, book, actual, actual - book, request.form.get('notes', ''), session['user'])).lastrowid
                    audit(c, 'create', 'stocktake', sid, f'جرد شحنة #{bid}', dict(book=book, actual=actual))
                flash('تم تسجيل الجرد (لا يعدل الرصيد الدفتري تلقائيًا؛ التسوية بحركة رسمية)')
            except (ValueError, KeyError) as e:
                flash(f'تعذر الحفظ: {e}')
            return redirect(url_for('stocktake'))
        rows = c.execute('''SELECT s.*,b.code bcode,i.name iname,cu.name cname FROM stocktakes s JOIN batches b ON b.id=s.batch_id
                            JOIN items i ON i.id=b.item_id JOIN customers cu ON cu.id=b.customer_id ORDER BY s.id DESC LIMIT 300''').fetchall()
        d = lists(c)
    return render_template('stocktake.html', rows=rows, **d)


@app.route('/stocktake/<int:sid>/delete', methods=['POST'])
@need('edit')
def stocktake_delete(sid):
    with conn() as c, c:
        s = c.execute('SELECT * FROM stocktakes WHERE id=?', (sid,)).fetchone() or abort(404)
        c.execute('DELETE FROM stocktakes WHERE id=?', (sid,))
        audit(c, 'delete', 'stocktake', sid, f'جرد #{sid}', dict(s))
    flash('تم حذف الجرد وسُجل ذلك')
    return redirect(url_for('stocktake'))


# ---------------------------------------------------------------- audit & users
@app.route('/audit')
@need('audit')
def audit_view():
    q = request.args
    sql, p = 'SELECT * FROM audit_log WHERE 1=1', []
    for k in ('entity', 'action', 'user'):
        if q.get(k):
            sql += f' AND {k}=?'
            p.append(q[k])
    if q.get('q'):
        sql += ' AND (label LIKE ? OR changes LIKE ?)'
        p += [f"%{q['q']}%"] * 2
    with conn() as c:
        rows = [dict(r, ch=json.loads(r['changes'] or '{}')) for r in c.execute(sql + ' ORDER BY id DESC LIMIT 500', p)]
    return render_template('audit.html', rows=rows, q=q)


@app.route('/users', methods=['GET', 'POST'])
@need('users')
def users():
    with conn() as c:
        if request.method == 'POST':
            try:
                with c:
                    f = request.form
                    role = f.get('role', '')
                    if role not in ROLES:
                        raise ValueError('دور غير صالح')
                    uname = f.get('username', '').strip()
                    if not uname or not f.get('password'):
                        raise ValueError('اسم المستخدم وكلمة المرور مطلوبان')
                    uid = c.execute('INSERT INTO users(username,password,role) VALUES(?,?,?)', (uname, generate_password_hash(f['password']), role)).lastrowid
                    audit(c, 'create', 'user', uid, uname, {'role': role})
                flash('تم إنشاء المستخدم')
            except sqlite3.IntegrityError:
                flash('اسم المستخدم مستخدم بالفعل')
            except ValueError as e:
                flash(str(e))
            return redirect(url_for('users'))
        rows = c.execute('SELECT * FROM users ORDER BY username').fetchall()
    return render_template('users.html', rows=rows, ROLE_PERMS=ROLE_PERMS)


@app.route('/users/<int:uid>', methods=['POST'])
@need('users')
def user_update(uid):
    with conn() as c, c:
        u = c.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone() or abort(404)
        f = request.form
        role = f.get('role') if f.get('role') in ROLES else u['role']
        if u['username'] == session['user'] and role != 'admin':
            flash('لا يمكنك إزالة صلاحية المدير عن نفسك')
            return redirect(url_for('users'))
        sel = [p for p in f.getlist('perm') if p in PERMS]
        perms = None if f.get('use_default') else ','.join(sel)
        ch = {}
        if role != u['role']:
            ch['role'] = [u['role'], role]
        if perms != u['perms']:
            ch['perms'] = [u['perms'], perms]
        if f.get('password'):
            c.execute('UPDATE users SET password=? WHERE id=?', (generate_password_hash(f['password']), uid))
            ch['password'] = ['***', 'تم التغيير']
        c.execute('UPDATE users SET role=?,perms=? WHERE id=?', (role, perms, uid))
        if ch:
            audit(c, 'update', 'user', uid, u['username'], ch)
    flash('تم تحديث المستخدم')
    return redirect(url_for('users'))


# ---------------------------------------------------------------- reports
REPORTS = {'batches': 'تقرير الشحنات', 'items': 'تقرير الأصناف', 'movements': 'تقرير الحركات',
           'warehouses': 'أرصدة العنابر (بالشحنات والأصناف)', 'warehouse_items': 'أرصدة العنابر (ملخص الأصناف)',
           'customers': 'أرصدة العملاء', 'totals': 'إجمالي الأرصدة', 'stocktake': 'تقرير الجرد'}


def build_report(name, q):
    c = conn()
    try:
        if name == 'batches':
            sql, p = BATCH_SQL + ' WHERE 1=1', []
            for k, col in (('item_id', 'b.item_id'), ('customer_id', 'b.customer_id')):
                if q.get(k):
                    sql += f' AND {col}=?'
                    p.append(q[k])
            if q.get('date_from'):
                sql += ' AND b.expiry>=?'
                p.append(q['date_from'])
            if q.get('date_to'):
                sql += ' AND b.expiry<=?'
                p.append(q['date_to'])
            rows = c.execute(sql + ' GROUP BY b.id ORDER BY b.code', p).fetchall()
            wb_ = {}
            for w in c.execute(f'SELECT m.batch_id bid,w.name,{BAL} bal FROM movements m JOIN warehouses w ON w.id=m.warehouse_id GROUP BY m.batch_id,w.id ORDER BY w.name'):
                if w['bal']:
                    wb_.setdefault(w['bid'], []).append(f"{w['name']}: {w['bal']:g}")
            return (['كود الشحنة', 'كود الصنف', 'الصنف', 'العميل', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'وارد', 'منصرف', 'الرصيد', 'العنابر'],
                    [[r['code'], r['icode'], r['iname'], r['cname'], r['prod_date'], r['expiry'], r['total_in'], r['total_out'], r['balance'], ' | '.join(wb_.get(r['id'], []))] for r in rows])
        if name in ('warehouses', 'warehouse_items'):
            sql = f'''SELECT w.name wname,b.code bcode,i.code icode,i.name iname,cu.name cname,b.prod_date,b.expiry,{BAL} bal
                      FROM movements m JOIN warehouses w ON w.id=m.warehouse_id JOIN batches b ON b.id=m.batch_id
                      JOIN items i ON i.id=b.item_id JOIN customers cu ON cu.id=b.customer_id WHERE 1=1'''
            p = []
            for k, col in (('warehouse_id', 'w.id'), ('item_id', 'i.id'), ('customer_id', 'cu.id')):
                if q.get(k):
                    sql += f' AND {col}=?'
                    p.append(q[k])
            if name == 'warehouses':
                rows = c.execute(sql + ' GROUP BY w.id,b.id HAVING ABS(bal)>0.0000001 ORDER BY w.name,i.name,b.code', p).fetchall()
                return (['العنبر', 'كود الشحنة', 'كود الصنف', 'الصنف', 'العميل', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'الرصيد'],
                        [[r['wname'], r['bcode'], r['icode'], r['iname'], r['cname'], r['prod_date'], r['expiry'], r['bal']] for r in rows])
            sql = sql.replace('SELECT w.name wname,b.code bcode,', 'SELECT w.name wname,COUNT(DISTINCT b.id) nb,MIN(b.expiry) first_exp,')
            rows = c.execute(sql + ' GROUP BY w.id,i.id HAVING ABS(bal)>0.0000001 ORDER BY w.name,i.name', p).fetchall()
            return (['العنبر', 'كود الصنف', 'الصنف', 'عدد الشحنات', 'أقرب انتهاء', 'الرصيد'],
                    [[r['wname'], r['icode'], r['iname'], r['nb'], r['first_exp'], r['bal']] for r in rows])
        if name == 'items':
            sql, p = f'''SELECT i.code,i.name,i.unit,COUNT(DISTINCT b.id) nb,{BAL} bal FROM items i LEFT JOIN batches b ON b.item_id=i.id LEFT JOIN movements m ON m.batch_id=b.id WHERE 1=1''', []
            if q.get('item_id'):
                sql += ' AND i.id=?'
                p.append(q['item_id'])
            rows = c.execute(sql + ' GROUP BY i.id ORDER BY i.name', p).fetchall()
            return (['كود الصنف', 'الصنف', 'الوحدة', 'عدد الشحنات', 'الرصيد'], [list(r) for r in rows])
        if name == 'movements':
            sql = '''SELECT m.day,m.permit,CASE m.kind WHEN 'in' THEN 'إضافة' ELSE 'صرف' END k,b.code,i.name,c.name,COALESCE(w.name,''),b.prod_date,b.expiry,m.qty,m.user,m.notes FROM movements m
                     LEFT JOIN warehouses w ON w.id=m.warehouse_id JOIN batches b ON b.id=m.batch_id JOIN items i ON i.id=b.item_id JOIN customers c ON c.id=b.customer_id WHERE 1=1'''
            sql, p = movement_filters(sql, [], q)
            rows = c.execute(sql + ' ORDER BY m.day,m.id', p).fetchall()
            return (['التاريخ', 'رقم إذن السستم', 'النوع', 'كود الشحنة', 'الصنف', 'العميل', 'العنبر', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'الكمية', 'المستخدم', 'ملاحظات'], [list(r) for r in rows])
        if name == 'customers':
            sql, p = f'''SELECT c.code,c.name,COUNT(DISTINCT b.id),{BAL} FROM customers c LEFT JOIN batches b ON b.customer_id=c.id LEFT JOIN movements m ON m.batch_id=b.id WHERE 1=1''', []
            if q.get('customer_id'):
                sql += ' AND c.id=?'
                p.append(q['customer_id'])
            rows = c.execute(sql + ' GROUP BY c.id ORDER BY c.code', p).fetchall()
            return (['كود العميل', 'العميل', 'عدد الشحنات', 'الرصيد'], [list(r) for r in rows])
        if name == 'totals':
            one = lambda s: c.execute(s).fetchone()[0]
            return (['البند', 'القيمة'], [['إجمالي الوارد', one("SELECT COALESCE(SUM(qty),0) FROM movements WHERE kind='in'")],
                                          ['إجمالي المنصرف', one("SELECT COALESCE(SUM(qty),0) FROM movements WHERE kind='out'")],
                                          ['إجمالي الرصيد', one(f'SELECT {BAL} FROM movements m')],
                                          ['عدد الأصناف', one('SELECT COUNT(*) FROM items')],
                                          ['عدد العملاء', one('SELECT COUNT(*) FROM customers')],
                                          ['عدد الشحنات', one('SELECT COUNT(*) FROM batches')]])
        if name == 'stocktake':
            df, dt = q.get('date_from', ''), q.get('date_to', '')
            rows = c.execute('''SELECT s.day,b.code,i.name,cu.name,s.book_qty,s.actual_qty,s.diff,s.user FROM stocktakes s JOIN batches b ON b.id=s.batch_id
                                JOIN items i ON i.id=b.item_id JOIN customers cu ON cu.id=b.customer_id WHERE (?='' OR s.day>=?) AND (?='' OR s.day<=?) ORDER BY s.day,s.id''',
                             (df, df, dt, dt)).fetchall()
            return (['التاريخ', 'كود الشحنة', 'الصنف', 'العميل', 'الرصيد الدفتري', 'الرصيد الفعلي', 'الفارق', 'المسؤول'], [list(r) for r in rows])
        abort(404)
    finally:
        c.close()


@app.route('/reports')
@app.route('/reports/<name>')
@need('reports')
def reports(name=None):
    if not name:
        return render_template('reports.html', REPORTS=REPORTS, name=None)
    if name not in REPORTS:
        abort(404)
    head, rows = build_report(name, request.args)
    term = request.args.get('q', '').strip().lower()
    if term and name != 'movements':
        rows = [r for r in rows if any(term in str(x).lower() for x in r)]
    if request.args.get('export') == 'xlsx':
        return xlsx_response(REPORTS[name], head, rows, name)
    with conn() as c:
        d = lists(c)
    return render_template('reports.html', REPORTS=REPORTS, name=name, head=head, rows=rows, q=request.args, **d)


@app.route('/report')
@need('reports')
def report():
    return redirect(url_for('reports', name='items'))


# ---------------------------------------------------------------- opening balances import (additive only)
import hashlib, tempfile

OB_DAY = '2026-11-28'
OB_CUSTOMER_CODE = '23'
OB_EXPECTED = {  # barn: (rows, pallets, cartons) expected from the Fanar workbook
    '10': (147, 522, 19115), '13': (103, 566, 22853), '14': (126, 521, 19685), '3': (102, 523, 17549),
    '5': (12, 37, 1390), '7': (172, 678, 28397), '8': (117, 520, 23361)}
OB_ALIASES = {
    'barn': ('barn', 'العنبر', 'عنبر', 'رقم العنبر', 'المخزن', 'warehouse'),
    'ship': ('shipment code', 'shipment', 'shipment no', 'كود الشحنة', 'رقم الشحنة', 'الشحنة', 'batch', 'batch code'),
    'item': ('item name', 'item', 'اسم الصنف', 'الصنف', 'الاسم'),
    'icode': ('item code', 'كود الصنف'),
    'pallets': ('pallets', 'pallet', 'باليت', 'الباليت', 'عدد الباليت', 'بالتات', 'pallets balance'),
    'cartons': ('cartons', 'carton', 'cartons balance', 'balance', 'الرصيد', 'رصيد', 'كراتين', 'الكراتين', 'عدد الكراتين', 'رصيد الكراتين'),
}


def ob_norm(v):
    return re.sub(r'\s+', ' ', cell(v)).strip().casefold()


def ob_barn(v):
    s = cell(v)
    m = re.search(r'\d+', s)
    return str(int(m.group())) if m else ''


def ob_parse(data, expected=True):
    """Parse workbook bytes into rows + header/format errors. Does not touch the DB."""
    wb = load_workbook(BytesIO(data), data_only=True, read_only=True)
    best = None
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for n, r in enumerate(rows[:10]):
            hs = [ob_norm(x) for x in r]
            idx = {k: next((hs.index(a.casefold()) for a in al if a.casefold() in hs), None) for k, al in OB_ALIASES.items()}
            if all(idx[k] is not None for k in ('barn', 'ship', 'item', 'cartons')):
                if best is None or len(rows) > len(best[2]):
                    best = (ws.title, idx, rows[n + 1:], n + 2)
                break
    if best is None:
        raise ValueError('لم أجد الأعمدة المطلوبة (العنبر، كود الشحنة، اسم الصنف، الكراتين، [الباليت]) في أي ورقة')
    sheet, idx, rows, first = best
    out, errs = [], []
    for k, r in enumerate(rows):
        rn = first + k
        if not r or all(x in (None, '') for x in r):
            continue

        def g_(key):
            i = idx[key]
            return r[i] if i is not None and i < len(r) else None
        barn, ship, item = ob_barn(g_('barn')), cell(g_('ship')), cell(g_('item'))
        try:
            cartons = num(g_('cartons'), 'الكراتين') if cell(g_('cartons')) != '' else 0.0
            pallets = num(g_('pallets'), 'الباليت') if cell(g_('pallets')) != '' else 0.0
        except ValueError as e:
            errs.append((rn, str(e)))
            continue
        if cartons == 0 and pallets == 0:
            continue  # zero rows are not opening balances
        if not barn:
            errs.append((rn, 'العنبر مفقود'))
        elif expected and barn not in OB_EXPECTED:
            errs.append((rn, f'عنبر غير متوقع: {barn}'))
        if not ship:
            errs.append((rn, 'كود الشحنة مفقود'))
        if not item:
            errs.append((rn, 'اسم الصنف مفقود'))
        if cartons <= 0 or pallets < 0:
            errs.append((rn, f'قيمة غير صالحة (كراتين={cartons:g}، باليت={pallets:g}) - يجب أن تكون الكراتين موجبة'))
        out.append(dict(rn=rn, barn=barn, ship=ship, item=item, icode=cell(g_('icode')), pallets=pallets, cartons=cartons))
    return sheet, out, errs


def ob_analyze(c, data, cust_code, expected=True):
    """Full validation against the DB (read-only). Returns a report dict; report['ok'] says whether commit is allowed."""
    h = hashlib.sha256(data).hexdigest()
    rep = dict(hash=h, errors=[], warnings=[], rows=[], barns={}, ok=False, customer=None, sheet='', total=[0, 0.0, 0.0], recon=[], new_batches=0, reused_batches=0)
    try:
        sheet, rows, perr = ob_parse(data, expected)
    except Exception as e:
        rep['errors'].append(f'تعذر قراءة الملف: {str(e)[:200]}')
        return rep
    rep['sheet'] = sheet
    rep['errors'] += [f'صف {rn}: {m}' for rn, m in perr]
    cust = None
    for code in dict.fromkeys([cust_code, f'C{int(cust_code):04d}' if cust_code.isdigit() else None]):
        if code:
            cust = c.execute('SELECT * FROM customers WHERE code=?', (code,)).fetchone()
            if cust:
                break
    if cust is None:
        rep['errors'].append(f'العميل بكود {cust_code} غير موجود. لن يتم إنشاؤه تلقائيًا')
    rep['customer'] = cust
    if c.execute('SELECT 1 FROM opening_imports WHERE file_hash=?', (h,)).fetchone():
        rep['errors'].append('هذا الملف استُورد من قبل بالفعل (حماية من التكرار)')
    items = {}
    for it in c.execute('SELECT * FROM items'):
        items.setdefault(ob_norm(it['name']), []).append(it)
    by_code = {it['code']: it for v in items.values() for it in v}
    seen = {}
    for r in rows:
        it = None
        if r['icode']:
            it = by_code.get(r['icode'])
            if it is None:
                rep['errors'].append(f"صف {r['rn']}: كود الصنف {r['icode']} غير موجود")
            elif ob_norm(it['name']) != ob_norm(r['item']):
                rep['errors'].append(f"صف {r['rn']}: كود الصنف {r['icode']} لا يطابق الاسم '{r['item']}'")
        else:
            cands = items.get(ob_norm(r['item']), [])
            if not cands:
                rep['errors'].append(f"صف {r['rn']}: الصنف '{r['item']}' غير موجود (لن يتم إنشاء أصناف)")
            elif len(cands) > 1:
                rep['errors'].append(f"صف {r['rn']}: اسم الصنف '{r['item']}' يطابق أكثر من صنف")
            else:
                it = cands[0]
        r['item_row'] = it
        k = (r['ship'], it['id'] if it else r['item'], r['barn'])
        if k in seen:
            rep['warnings'].append(f"صف {r['rn']} يكرر الصف {seen[k]} (نفس الشحنة والصنف والعنبر) - يُسجَّل كحركة مستقلة")
        seen.setdefault(k, r['rn'])
        b = rep['barns'].setdefault(r['barn'], [0, 0.0, 0.0])
        b[0] += 1; b[1] += r['pallets']; b[2] += r['cartons']
    rep['rows'] = rows
    rep['total'] = [len(rows), sum(r['pallets'] for r in rows), sum(r['cartons'] for r in rows)]
    rep['recon'] = []
    if expected:
        for barn in sorted(set(OB_EXPECTED) | set(rep['barns']), key=lambda x: int(x) if x.isdigit() else 0):
            e = OB_EXPECTED.get(barn, (0, 0, 0))
            a = rep['barns'].get(barn, [0, 0.0, 0.0])
            good = (a[0], a[1], a[2]) == tuple(e)
            rep['recon'].append(dict(barn=barn, exp=e, act=tuple(a), ok=good))
            if not good:
                rep['errors'].append(f'عدم تطابق الإجماليات للعنبر {barn}: المتوقع {e}، الفعلي {tuple(a)}')
        te = (sum(v[0] for v in OB_EXPECTED.values()), sum(v[1] for v in OB_EXPECTED.values()), sum(v[2] for v in OB_EXPECTED.values()))
        if tuple(rep['total']) != te:
            rep['errors'].append(f'عدم تطابق الإجمالي العام: المتوقع {te}، الفعلي {tuple(rep["total"])}')
        rep['expected_total'] = te
    if not rows:
        rep['errors'].append('لا توجد صفوف أرصدة غير صفرية')
    # batch-code planning (read-only): one batch per (shipment code, item); code reused only for the same customer+item
    ship_items = {}
    for r in rows:
        if r['item_row']:
            ship_items.setdefault(r['ship'], set()).add(r['item_row']['id'])
    plan = {}
    for r in rows:
        it = r['item_row']
        if not it or not cust:
            continue
        key = (r['ship'], it['id'])
        if key not in plan:
            code = r['ship'] if len(ship_items[r['ship']]) == 1 else f"{r['ship']}-{it['code']}"
            ex = c.execute('SELECT * FROM batches WHERE code=?', (code,)).fetchone()
            if ex and not (ex['item_id'] == it['id'] and ex['customer_id'] == cust['id']):
                code = f"{code}-{cust['code']}"
                ex = c.execute('SELECT * FROM batches WHERE code=?', (code,)).fetchone()
                if ex and not (ex['item_id'] == it['id'] and ex['customer_id'] == cust['id']):
                    rep['errors'].append(f"صف {r['rn']}: تعذر اختيار كود شحنة فريد للشحنة {r['ship']}")
                    continue
            plan[key] = (code, ex['id'] if ex else None)
        r['bcode'] = plan[key][0]
    rep['plan'] = plan
    rep['new_batches'] = sum(1 for v in plan.values() if v[1] is None)
    rep['reused_batches'] = sum(1 for v in plan.values() if v[1] is not None)
    # duplicate protection at row level: same permit already booked for the same batch+barn
    permit = f'OB-{cust_code}-{OB_DAY}'
    rep['permit'] = permit
    if cust and c.execute('SELECT 1 FROM movements WHERE permit=? LIMIT 1', (permit,)).fetchone():
        rep['errors'].append(f'توجد حركات سابقة بنفس رقم الإذن {permit}. تم إيقاف الاستيراد لمنع التكرار')
    rep['ok'] = not rep['errors']
    return rep


def ob_commit(c, rep, user):
    """Insert batches (new codes only) and 'in' movements inside the caller's transaction. Never touches items."""
    cust = rep['customer']
    items_before = c.execute('SELECT COUNT(*), COALESCE(SUM(id),0), group_concat(code||name) FROM items ORDER BY 1').fetchone()
    wh = {}
    for r in rep['rows']:
        if r['barn'] not in wh:
            name = f"عنبر {r['barn']}"
            row = c.execute('SELECT id FROM warehouses WHERE name IN (?,?,?,?)', (name, f"Barn {r['barn']}", r['barn'], f"عنبر{r['barn']}")).fetchone()
            wh[r['barn']] = row['id'] if row else c.execute('INSERT INTO warehouses(name) VALUES(?)', (name,)).lastrowid
    bids = {}
    nb = 0
    for key, (code, bid) in rep['plan'].items():
        if bid is None:
            it = next(r['item_row'] for r in rep['rows'] if (r['ship'], r['item_row']['id']) == key)
            bid = c.execute('INSERT INTO batches(code,item_id,customer_id,notes,created_by,created_at) VALUES(?,?,?,?,?,?)',
                            (code, it['id'], cust['id'], 'رصيد افتتاحي - استيراد Excel', user, now())).lastrowid
            nb += 1
        bids[key] = bid
    mv = 0
    for r in rep['rows']:
        it = r['item_row']
        bid = bids[(r['ship'], it['id'])]
        c.execute('INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,notes,user,batch_id) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
                  (OB_DAY, rep['permit'], 'in', it['id'], wh[r['barn']], r['cartons'], r['bcode'], '',
                   f"رصيد افتتاحي - عنبر {r['barn']} - باليت {r['pallets']:g} - كراتين {r['cartons']:g}", user, bid))
        mv += 1
    # verify inside the transaction; any mismatch raises and the caller rolls back
    got = c.execute('SELECT COUNT(*), COALESCE(SUM(qty),0) FROM movements WHERE permit=?', (rep['permit'],)).fetchone()
    if got[0] != len(rep['rows']) or abs(got[1] - rep['total'][2]) > 1e-6:
        raise ValueError(f'فشل التحقق بعد الإدخال: {tuple(got)} مقابل {rep["total"]}')
    if tuple(c.execute('SELECT COUNT(*), COALESCE(SUM(id),0), group_concat(code||name) FROM items ORDER BY 1').fetchone()) != tuple(items_before):
        raise ValueError('تم اكتشاف تغيير في الأصناف - أُلغي الاستيراد')
    c.execute('INSERT INTO opening_imports(file_hash,customer_id,day,rows,pallets,cartons,created_by,created_at) VALUES(?,?,?,?,?,?,?,?)',
              (rep['hash'], cust['id'], OB_DAY, mv, rep['total'][1], rep['total'][2], user, now()))
    audit(c, 'create', 'movement', None, f"استيراد أرصدة افتتاحية للعميل {cust['code']} ({mv} صف)",
          {'file_sha256': rep['hash'], 'day': OB_DAY, 'rows': mv, 'pallets': rep['total'][1], 'cartons': rep['total'][2], 'new_batches': nb, 'permit': rep['permit']})
    return mv, nb


def ob_tmp(h):
    return os.path.join(tempfile.gettempdir(), f'wms-ob-{h}.xlsx')


@app.route('/opening-import', methods=['GET', 'POST'])
@need('edit')
def opening_import():
    if request.method == 'GET':
        return render_template('opening_import.html', rep=None, cust_code=OB_CUSTOMER_CODE, day=OB_DAY, expected=OB_EXPECTED, commit=False, done=None)
    f = request.form
    cust_code = (f.get('customer_code') or OB_CUSTOMER_CODE).strip()
    expected = f.get('enforce_totals', '1') == '1'
    act = f.get('action', 'preview')
    if act == 'commit':
        h = re.sub(r'[^0-9a-f]', '', f.get('file_hash', ''))
        try:
            data = Path(ob_tmp(h)).read_bytes()
        except OSError:
            flash('انتهت صلاحية المعاينة. ارفع الملف وعاين من جديد')
            return redirect(url_for('opening_import'))
    else:
        up = request.files.get('file')
        if not up or not up.filename.lower().endswith(('.xlsx', '.xlsm')):
            flash('اختر ملف Excel بصيغة .xlsx')
            return redirect(url_for('opening_import'))
        data = up.read()
    c = conn()
    c.isolation_level = None
    try:
        if act != 'commit':
            rep = ob_analyze(c, data, cust_code, expected)
            if rep['ok']:
                Path(ob_tmp(rep['hash'])).write_bytes(data)
            return render_template('opening_import.html', rep=rep, cust_code=cust_code, day=OB_DAY, expected=OB_EXPECTED, commit=rep['ok'], done=None, enforce=expected)
        c.execute('BEGIN IMMEDIATE')  # re-validate under the write lock so concurrent submits cannot double-import
        try:
            rep = ob_analyze(c, data, cust_code, expected)
            if not rep['ok']:
                c.execute('ROLLBACK')
                return render_template('opening_import.html', rep=rep, cust_code=cust_code, day=OB_DAY, expected=OB_EXPECTED, commit=False, done=None, enforce=expected)
            mv, nb = ob_commit(c, rep, session['user'])
            c.execute('COMMIT')
        except BaseException as e:
            if c.in_transaction:
                c.execute('ROLLBACK')
            if isinstance(e, ValueError):
                flash(f'تم التراجع عن الاستيراد بالكامل: {e}')
                return redirect(url_for('opening_import'))
            raise
        try:
            os.unlink(ob_tmp(rep['hash']))
        except OSError:
            pass
        return render_template('opening_import.html', rep=rep, cust_code=cust_code, day=OB_DAY, expected=OB_EXPECTED, commit=False, done=(mv, nb), enforce=expected)
    finally:
        c.close()


# ---------------------------------------------------------------- reset stock data (admin only)
RESET_WORD = 'تفريغ'
RESET_TABLES = (('items', 'الأصناف'), ('batches', 'الشحنات والأرصدة'), ('movements', 'الحركات'),
                ('stocktakes', 'سجلات الجرد'), ('opening_imports', 'استيرادات الأرصدة الافتتاحية'))


def backup_db():
    path = f"{Path(DB).expanduser().resolve()}.backup-{datetime.now():%Y%m%d-%H%M%S-%f}"
    src, dst = conn(), sqlite3.connect(path)
    try:
        src.backup(dst)
    finally:
        dst.close()
        src.close()
    return path


@app.route('/reset', methods=['GET', 'POST'])
@need()
def reset_data():
    if g.user['role'] != 'admin':
        flash('ليست لديك صلاحية لهذه العملية')
        return redirect(url_for('index'))
    if request.method == 'POST':
        if request.form.get('confirm', '').strip() != RESET_WORD:
            flash(f'لم يتم الحذف: اكتب كلمة «{RESET_WORD}» للتأكيد')
        elif not check_password_hash(g.user['password'], request.form.get('password', '')):
            flash('لم يتم الحذف: كلمة المرور غير صحيحة')
        else:
            path = backup_db()  # if the backup fails, nothing is deleted
            c = conn()
            try:
                with c:
                    counts = {t: c.execute(f'DELETE FROM {t}').rowcount for t, _ in RESET_TABLES}
                    audit(c, 'delete', 'reset', None, 'تفريغ الأصناف والأرصدة والحركات',
                          dict(counts, backup=os.path.basename(path)))
            finally:
                c.close()
            flash('تم تفريغ الأصناف والأرصدة والحركات. حُفظت نسخة احتياطية على الخادم قبل الحذف')
        return redirect(url_for('reset_data'))
    with conn() as c:
        counts = [(label, c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]) for t, label in RESET_TABLES]
    return render_template('reset.html', counts=counts, word=RESET_WORD)


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))
