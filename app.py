from flask import Flask, render_template, request, redirect, url_for, flash, session
from werkzeug.security import generate_password_hash, check_password_hash
import sqlite3, os
from pathlib import Path
from functools import wraps
from datetime import date
from io import BytesIO
from openpyxl import load_workbook

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'change-this-secret-key')
DB = os.environ.get('DATABASE_PATH', 'warehouse.db')
_db_parent = Path(DB).expanduser().resolve().parent
_db_parent.mkdir(parents=True, exist_ok=True)

def conn():
    c=sqlite3.connect(DB); c.row_factory=sqlite3.Row; return c

def init_db():
    with conn() as c:
        c.executescript('''CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT);
        CREATE TABLE IF NOT EXISTS warehouses(id INTEGER PRIMARY KEY, name TEXT UNIQUE);
        CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY, code TEXT UNIQUE, name TEXT, unit TEXT, min_qty REAL DEFAULT 0);
        CREATE TABLE IF NOT EXISTS movements(id INTEGER PRIMARY KEY, day TEXT, permit TEXT, kind TEXT, item_id INTEGER, warehouse_id INTEGER, qty REAL, batch TEXT, expiry TEXT, notes TEXT, user TEXT);
        ''')
        if not c.execute('SELECT 1 FROM users').fetchone(): c.execute('INSERT INTO users(username,password,role) VALUES(?,?,?)',('admin',generate_password_hash(os.environ.get('ADMIN_PASSWORD','ChangeMe123!')),'admin'))
        if not c.execute('SELECT 1 FROM warehouses').fetchone(): c.execute('INSERT INTO warehouses(name) VALUES(?)',('المخزن الرئيسي',))
init_db()

def login_required(f):
    @wraps(f)
    def w(*a,**k):
        if 'user' not in session: return redirect(url_for('login'))
        return f(*a,**k)
    return w

def admin_required(f):
    @wraps(f)
    def w(*a,**k):
        if session.get('role')!='admin': flash('هذه الصلاحية للمدير فقط'); return redirect(url_for('index'))
        return f(*a,**k)
    return w

@app.route('/login', methods=['GET','POST'])
def login():
    if request.method=='POST':
        with conn() as c: u=c.execute('SELECT * FROM users WHERE username=?',(request.form['username'],)).fetchone()
        if u and check_password_hash(u['password'],request.form['password']): session.update(user=u['username'],role=u['role']); return redirect(url_for('index'))
        flash('اسم المستخدم أو كلمة المرور غير صحيحة')
    return render_template('login.html')
@app.route('/logout')
def logout(): session.clear(); return redirect(url_for('login'))
@app.route('/')
@login_required
def index():
    with conn() as c:
        items=c.execute('SELECT * FROM items ORDER BY name').fetchall(); wh=c.execute('SELECT * FROM warehouses ORDER BY name').fetchall()
        rows=c.execute('''SELECT i.id,i.code,i.name,i.unit,COALESCE(SUM(CASE WHEN m.kind='in' THEN m.qty WHEN m.kind='out' THEN -m.qty ELSE 0 END),0) balance FROM items i LEFT JOIN movements m ON m.item_id=i.id GROUP BY i.id ORDER BY i.name''').fetchall()
        moves=c.execute('''SELECT m.*,i.name item,w.name warehouse FROM movements m JOIN items i ON i.id=m.item_id JOIN warehouses w ON w.id=m.warehouse_id ORDER BY m.id DESC LIMIT 15''').fetchall()
    return render_template('index.html',items=items,warehouses=wh,balances=rows,moves=moves,today=date.today().isoformat())
@app.route('/items',methods=['POST'])
@login_required
@admin_required
def add_item():
    try:
        with conn() as c: c.execute('INSERT INTO items(code,name,unit,min_qty) VALUES(?,?,?,?)',(request.form['code'],request.form['name'],request.form['unit'],float(request.form.get('min_qty') or 0)))
        flash('تم إضافة الصنف')
    except sqlite3.IntegrityError: flash('كود الصنف موجود بالفعل')
    return redirect(url_for('index'))
@app.route('/items/import', methods=['POST'])
@login_required
@admin_required
def import_items():
    uploaded = request.files.get('file')
    if not uploaded or not uploaded.filename.lower().endswith(('.xlsx', '.xlsm')):
        flash('اختر ملف Excel بصيغة .xlsx')
        return redirect(url_for('index'))
    try:
        wb = load_workbook(BytesIO(uploaded.read()), read_only=True, data_only=True)
        ws = wb['الأصناف'] if 'الأصناف' in wb.sheetnames else wb.active
        headers = [str(c or '').strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        required = ['كود الصنف', 'اسم الصنف', 'الوحدة الأساسية']
        if not all(h in headers for h in required):
            flash('تنسيق الملف غير صحيح: الأعمدة المطلوبة غير موجودة')
            return redirect(url_for('index'))
        indexes = {h: headers.index(h) for h in required}
        inserted = skipped = 0
        with conn() as c:
            for row in ws.iter_rows(min_row=2, values_only=True):
                code = str(row[indexes['كود الصنف']] or '').strip()
                name = str(row[indexes['اسم الصنف']] or '').strip()
                unit = str(row[indexes['الوحدة الأساسية']] or '').strip()
                if not code or not name or not unit:
                    continue
                exists = c.execute('SELECT 1 FROM items WHERE code=? OR name=?', (code, name)).fetchone()
                if exists:
                    skipped += 1
                    continue
                c.execute('INSERT INTO items(code,name,unit,min_qty) VALUES(?,?,?,0)', (code, name, unit))
                inserted += 1
        flash(f'تم استيراد {inserted} صنف، وتم تخطي {skipped} صنف موجود مسبقًا')
    except Exception as e:
        flash('تعذر استيراد الملف. تأكد من سلامة ملف Excel: ' + str(e)[:180])
    return redirect(url_for('index'))

@app.route('/warehouses',methods=['POST'])
@login_required
@admin_required
def add_warehouse():
    try:
        with conn() as c: c.execute('INSERT INTO warehouses(name) VALUES(?)',(request.form['name'],))
        flash('تم إضافة المخزن')
    except sqlite3.IntegrityError: flash('اسم المخزن موجود بالفعل')
    return redirect(url_for('index'))
@app.route('/movement',methods=['POST'])
@login_required
def movement():
    kind=request.form['kind']; qty=float(request.form['qty'])
    if qty<=0: flash('الكمية يجب أن تكون أكبر من صفر'); return redirect(url_for('index'))
    with conn() as c:
        if kind=='out':
            bal=c.execute("SELECT COALESCE(SUM(CASE WHEN kind='in' THEN qty WHEN kind='out' THEN -qty ELSE 0 END),0) b FROM movements WHERE item_id=? AND warehouse_id=?",(request.form['item_id'],request.form['warehouse_id'])).fetchone()['b']
            if qty>bal: flash(f'الرصيد غير كافٍ. المتاح: {bal:g}'); return redirect(url_for('index'))
        c.execute('INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,notes,user) VALUES(?,?,?,?,?,?,?,?,?,?)',(request.form['day'],request.form.get('permit',''),kind,request.form['item_id'],request.form['warehouse_id'],qty,request.form.get('batch',''),request.form.get('expiry',''),request.form.get('notes',''),session['user']))
    flash('تم تسجيل الحركة بنجاح'); return redirect(url_for('index'))
@app.route('/users',methods=['POST'])
@login_required
@admin_required
def add_user():
    try:
        with conn() as c: c.execute('INSERT INTO users(username,password,role) VALUES(?,?,?)',(request.form['username'],generate_password_hash(request.form['password']),request.form['role']))
        flash('تم إنشاء المستخدم')
    except sqlite3.IntegrityError: flash('اسم المستخدم مستخدم بالفعل')
    return redirect(url_for('index'))
@app.route('/report')
@login_required
def report():
    with conn() as c:
        rows=c.execute('''SELECT i.code,i.name,i.unit,w.name warehouse,COALESCE(SUM(CASE WHEN m.kind='in' THEN m.qty WHEN m.kind='out' THEN -m.qty ELSE 0 END),0) balance FROM items i CROSS JOIN warehouses w LEFT JOIN movements m ON m.item_id=i.id AND m.warehouse_id=w.id GROUP BY i.id,w.id ORDER BY i.name,w.name''').fetchall()
    return render_template('report.html',rows=rows)
if __name__=='__main__': app.run(host='0.0.0.0',port=int(os.environ.get('PORT',5000)))
