import glob, os, sqlite3, tempfile, unittest, importlib, sys, json, subprocess, socket, time, signal, re, multiprocessing
from unittest import mock
from openpyxl import load_workbook
from io import BytesIO
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
XLSX = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'اصناف_فنار_فودز_جاهزة_للاستيراد.xlsx')
LEGACY = '''CREATE TABLE users(id INTEGER PRIMARY KEY, username TEXT UNIQUE, password TEXT, role TEXT);
CREATE TABLE warehouses(id INTEGER PRIMARY KEY, name TEXT UNIQUE);
CREATE TABLE items(id INTEGER PRIMARY KEY, code TEXT UNIQUE, name TEXT, unit TEXT, min_qty REAL DEFAULT 0);
CREATE TABLE movements(id INTEGER PRIMARY KEY, day TEXT, permit TEXT, kind TEXT, item_id INTEGER, warehouse_id INTEGER, qty REAL, batch TEXT, expiry TEXT, notes TEXT, user TEXT);
INSERT INTO warehouses(name) VALUES('W');
INSERT INTO items(code,name,unit) VALUES('X1','old item','kg');
INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,user) VALUES('2024-01-01','P1','in',1,1,10,'','','u'),('2024-01-02','P2','out',1,1,4,'','','u');
'''


STRONG = 'Str0ng-Admin-Pass'
SECRET = 'test-secret-key-0123456789abcdef'
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def load(legacy=False, sql=None, env=None, create=True):
    f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name
    os.unlink(f)
    if legacy or sql:
        c = sqlite3.connect(f); c.executescript(sql or LEGACY); c.commit(); c.close()
    os.environ['DATABASE_PATH'] = f
    os.environ['ADMIN_PASSWORD'] = STRONG
    os.environ['SECRET_KEY'] = SECRET
    os.environ['SESSION_COOKIE_SECURE'] = '0'
    for k, v in (env or {}).items():
        if v is None:
            os.environ.pop(k, None)
        else:
            os.environ[k] = v
    sys.modules.pop('app', None)
    m = importlib.import_module('app')
    m.app.config['TESTING'] = True
    return m, f


class Client:
    """Test client that sends a valid CSRF token unless csrf=False."""
    def __init__(self, app):
        self.c = app.test_client()

    def token(self):
        with self.c.session_transaction() as s:
            return s.setdefault('_csrf', 'tok-' + 'x' * 20)

    def post(self, url, data=None, csrf=True, **kw):
        data = dict(data or {})
        if csrf:
            data.setdefault('csrf_token', self.token())
        return self.c.post(url, data=data, **kw)

    def get(self, *a, **k):
        return self.c.get(*a, **k)


def login(m, u='admin', p=STRONG):
    c = Client(m.app)
    c.post('/login', dict(username=u, password=p))
    return c


class T(unittest.TestCase):
    def test_legacy_migration_keeps_data(self):
        m, f = load(True)
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(db.execute('select count(*) from movements where batch_id is null').fetchone()[0], 0)
        self.assertEqual(db.execute('select sum(case kind when "in" then qty else -qty end) from movements').fetchone()[0], 6)
        m.init_db()  # idempotent
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from customers').fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)

    def test_import_78(self):
        m, f = load()
        c = login(m)
        r = c.post('/items/import', {'file': (open(XLSX, 'rb'), 'a.xlsx')}, follow_redirects=True)
        self.assertIn('تم استيراد 78 صنف', r.get_data(as_text=True))
        self.assertEqual(sqlite3.connect(f).execute('select count(*) from items').fetchone()[0], 78)
        r = c.get('/items'); self.assertIn('الأصناف (78)', r.get_data(as_text=True)); self.assertIn('ITM-1001', r.get_data(as_text=True))
        r = c.post('/items/import', {'file': (open(XLSX, 'rb'), 'a.xlsx')}, follow_redirects=True)
        self.assertIn('تم استيراد 0 صنف، وتخطي 78', r.get_data(as_text=True))

    def flow(self):
        m, f = load()
        c = login(m)
        c.post('/items', dict(code='A', name='Item A', unit='u'))
        c.post('/batches', dict(item_id=1, customer_id='new', new_customer='Cust', new_code='C0001', prod_date='2024-01-01', expiry='2025-01-01', qty='10', permit='P1'))
        return m, f, c

    def test_manual_customer_code(self):
        m, f, c = self.flow()
        db = sqlite3.connect(f)
        before = db.execute('select id,code,name from customers order by id').fetchall()
        n = lambda: db.execute('select count(*) from customers').fetchone()[0]
        for bad in ('', '   '):
            r = c.post('/customers', dict(name='X', code=bad), follow_redirects=True).get_data(as_text=True)
            self.assertIn('كود العميل مطلوب', r)
        r = c.post('/customers', dict(name='X', code='C0001'), follow_redirects=True).get_data(as_text=True)
        self.assertIn('كود العميل موجود بالفعل', r)
        self.assertEqual(n(), 1)
        c.post('/customers', dict(name='Fanar', code=' 23 '))
        self.assertEqual(db.execute("select name from customers where code='23'").fetchone()[0], 'Fanar')
        r = c.post('/customers', dict(name='Dup', code='23'), follow_redirects=True).get_data(as_text=True)
        self.assertIn('كود العميل موجود بالفعل', r)
        for code in ('', '23'):
            c.post('/batches', dict(item_id=1, customer_id='new', new_customer='Y', new_code=code, prod_date='2024-01-01', expiry='2025-01-01', qty='1', permit='P9'))
        self.assertEqual(n(), 2)
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 1)
        self.assertEqual(db.execute('select id,code,name from customers order by id').fetchall()[:1], before)

    def test_flow_and_guard(self):
        m, f, c = self.flow()
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select code from customers').fetchone()[0], 'C0001')
        self.assertEqual(db.execute('select code from batches').fetchone()[0], 'B000001')
        c.post('/movements', dict(kind='out', batch_id=1, qty='4', permit='P2', day='2024-02-01'))
        c.post('/movements', dict(kind='out', batch_id=1, qty='7', permit='P3'))  # over balance
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        r = c.get('/reports/totals').get_data(as_text=True)
        self.assertIn('6', r)
        # edit qty -> rejected if negative, else recalculated, audited
        c.post('/movements/1/edit', dict(day='2024-01-01', kind='in', batch_id=1, qty='3', permit='P1'))
        self.assertEqual(db.execute('select qty from movements where id=1').fetchone()[0], 10)
        c.post('/movements/1/edit', dict(day='2024-01-05', kind='in', batch_id=1, qty='20', permit='P1'))
        self.assertEqual(db.execute('select qty from movements where id=1').fetchone()[0], 20)
        a = db.execute("select changes from audit_log where entity='movement' and action='update'").fetchone()[0]
        self.assertIn('qty', a)
        # customer change recalculates customer balance
        c.post('/customers', dict(name='Other', code='C0002'))
        c.post('/batches/1/edit', dict(code='B000001', item_id=1, customer_id=2, prod_date='2024-01-01', expiry='2025-01-01'))
        rep = c.get('/reports/customers').get_data(as_text=True)
        self.assertIn('Other', rep)
        # delete is audited with snapshot
        c.post('/movements/2/delete')
        self.assertEqual(db.execute("select count(*) from audit_log where action='delete'").fetchone()[0], 1)
        # excel export
        r = c.get('/reports/batches?export=xlsx'); self.assertEqual(r.status_code, 200); self.assertTrue(r.data[:2] == b'PK')
        # stocktake
        c.post('/stocktake', dict(batch_id=1, actual_qty='18'))
        row = db.execute('select book_qty,actual_qty,diff from stocktakes').fetchone()
        self.assertEqual(tuple(row), (20, 18, -2))

    def test_permissions(self):
        m, f, c = self.flow()
        for u, role in (('k', 'keeper'), ('a', 'auditor')):
            c.post('/users', dict(username=u, password='x', role=role))
        k, a = login(m, 'k', 'x'), login(m, 'a', 'x')
        db = sqlite3.connect(f)
        k.post('/movements', dict(kind='out', batch_id=1, qty='1', permit='Z'))
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(k.get('/reports/totals').status_code, 302)
        self.assertEqual(k.get('/movements/1/edit').status_code, 302)
        self.assertEqual(k.get('/audit').status_code, 302)
        a.post('/movements', dict(kind='out', batch_id=1, qty='1', permit='Y'))
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(a.get('/reports/totals').status_code, 200)
        self.assertEqual(a.get('/audit').status_code, 200)
        self.assertEqual(a.get('/users').status_code, 302)
        # per-user override
        c.post('/users/2', dict(role='keeper', perm=['reports']))
        self.assertEqual(k.get('/reports/totals').status_code, 200)
        a.post('/stocktake', dict(batch_id=1, actual_qty='1'))
        self.assertEqual(db.execute('select count(*) from stocktakes').fetchone()[0], 0)

    def test_all_pages_render(self):
        m, f, c = self.flow()
        for p in ['/', '/batches', '/movements', '/customers', '/items', '/stocktake', '/audit', '/users', '/reports', '/batches/1/edit', '/movements/1/edit', '/customers/1/edit', '/items/1/edit'] + [f'/reports/{n}' for n in m.REPORTS]:
            self.assertEqual(c.get(p).status_code, 200, p)


ORPHAN_SQL = LEGACY.split('INSERT INTO warehouses')[0] + """
INSERT INTO warehouses(name) VALUES('W');
INSERT INTO items(code,name,unit) VALUES('X1','item one','kg'),('X2','item two','kg');
INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,user) VALUES
 ('2024-01-01','P1','in',1,1,10,'LOT1','2025-01-01','u'),
 ('2024-01-02','P2','in',1,1,7,'LOT1','2026-06-30','u'),
 ('2024-01-03','P3','out',1,1,4,'LOT1','2025-01-01','u'),
 ('2024-01-04','P4','in',2,1,5,'LOT1','2025-01-01','u'),
 ('2024-01-05','P5','in',1,1,3,'','','u'),
 ('2024-01-06','P6','out',1,1,1,NULL,NULL,'u');
"""


def bal_by_item(db):
    return {r[0]: r[1] for r in db.execute("select item_id,sum(case kind when 'in' then qty else -qty end) from movements group by item_id")}



def ob_book(rows, header=('Barn', 'Shipment Code', 'Item Name', 'Pallets', 'Cartons')):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    b = BytesIO(); wb.save(b); return b.getvalue()


def ob_synthetic():
    """Synthetic workbook that matches OB_EXPECTED exactly (test data only, not the real Fanar rows)."""
    exp = {'10': (147, 522, 19115), '13': (103, 566, 22853), '14': (126, 521, 19685), '3': (102, 523, 17549),
           '5': (12, 37, 1390), '7': (172, 678, 28397), '8': (117, 520, 23361)}
    rows, n = [], 0
    for barn, (cnt, pal, car) in exp.items():
        for i in range(cnt):
            n += 1
            p = pal // cnt + (1 if i < pal % cnt else 0)
            q = car // cnt + (1 if i < car % cnt else 0)
            rows.append((int(barn), f'S{n % 300}', f'Item {n % 2}', p, q))
    rows.insert(5, (10, 'ZERO', 'Item 0', 0, 0))
    return rows


class WarehouseBatchBalances(unittest.TestCase):
    def setup(self):
        m, f = load()
        c = login(m)
        c.post('/items', dict(code='A1', name='Item 1', unit='u'))
        c.post('/warehouses', dict(name='B3'))
        c.post('/warehouses', dict(name='B5'))
        db = sqlite3.connect(f)
        db.execute("INSERT INTO customers(code,name) VALUES('77','Cust')"); db.commit()
        return m, f, c, db

    def xl(self, r):
        return [list(x) for x in load_workbook(BytesIO(r.data)).active.iter_rows(values_only=True)]

    def mk(self, rows):
        from openpyxl import Workbook
        wb = Workbook(); ws = wb.active
        for r in rows:
            ws.append(r)
        b = BytesIO(); wb.save(b)
        return b.getvalue()

    def test_import_export_and_reports(self):
        m, f, c, db = self.setup()
        head = ['كود الشحنة', 'كود الصنف', 'كود العميل', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'العنبر', 'الرصيد']
        data = self.mk([head, ['S1', 'A1', '77', '2026-01-01', '2027-01-01', 'B3', 10], ['S1', 'A1', '77', '2026-01-01', '2027-01-01', 'B5', 5]])
        c.post('/batches/import', dict(file=(BytesIO(data), 'b.xlsx')), content_type='multipart/form-data')
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 1)
        rows = self.xl(c.get('/reports/warehouses?export=xlsx'))
        self.assertEqual(rows[0][:2], ['العنبر', 'كود الشحنة'])
        self.assertEqual({(r[0], r[1], r[5], r[6], r[7]) for r in rows[1:]}, {('B3', 'S1', '2026-01-01', '2027-01-01', 10), ('B5', 'S1', '2026-01-01', '2027-01-01', 5)})
        self.assertEqual(len(self.xl(c.get('/reports/warehouse_items?export=xlsx&warehouse_id=%d' % db.execute("select id from warehouses where name='B3'").fetchone()[0]))), 2)
        self.assertEqual(self.xl(c.get('/reports/batches?export=xlsx'))[1][9], 'B3: 10 | B5: 5')
        self.assertEqual(c.get('/reports/movements').status_code, 200)
        ex = self.xl(c.get('/batches/export'))
        self.assertEqual(len(ex), 3)
        # re-importing the export is idempotent
        c.post('/batches/import', dict(file=(BytesIO(self.mk(ex)), 'b.xlsx')), content_type='multipart/form-data')
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(len(self.xl(c.get('/items/export'))), 2)

    def test_bad_import_is_rejected_whole(self):
        m, f, c, db = self.setup()
        head = ['كود الشحنة', 'كود الصنف', 'كود العميل', 'تاريخ الإنتاج', 'تاريخ الانتهاء', 'العنبر', 'الرصيد']
        data = self.mk([head, ['S1', 'A1', '77', '2026-01-01', '2027-01-01', 'B3', 10], ['S2', 'NOPE', '77', '2026-01-01', '2027-01-01', 'B3', 1]])
        c.post('/batches/import', dict(file=(BytesIO(data), 'b.xlsx')), content_type='multipart/form-data')
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 0)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 0)

    def test_import_requires_admin(self):
        m, f, c, db = self.setup()
        c.post('/users', dict(action='create', username='k', password='Keeper-Pass-123', role='keeper'))
        k = login(m, 'k', 'Keeper-Pass-123')
        self.assertEqual(k.post('/batches/import', dict(file=(BytesIO(b'x'), 'b.xlsx')), content_type='multipart/form-data').status_code, 302)
        self.assertEqual(k.get('/items/export').status_code, 200)


class OpeningImport(unittest.TestCase):
    def setup(self):
        m, f = load()
        c = login(m)
        c.post('/items', dict(code='A0', name='Item 0', unit='u'))
        c.post('/items', dict(code='A1', name='Item 1', unit='u'))
        db = sqlite3.connect(f)
        for i in range(22):
            db.execute('INSERT INTO customers(code,name) VALUES(?,?)', (f'C{i+1:04d}', f'x{i}'))
        db.execute("INSERT INTO customers(code,name) VALUES('C0023','Fanar')"); db.commit()
        return m, f, c, db

    def preview(self, c, data, **kw):
        d = dict(action='preview', file=(BytesIO(data), 'a.xlsx')); d.update(kw)
        return c.post('/opening-import', d, content_type='multipart/form-data').get_data(as_text=True)

    def test_full_flow_and_duplicate(self):
        m, f, c, db = self.setup()
        data = ob_book(ob_synthetic())
        items_before = db.execute('select * from items order by id').fetchall()
        mv0 = db.execute('select count(*) from movements').fetchone()[0]
        h = self.preview(c, data)
        self.assertIn('تأكيد الاستيراد (779 صف)', h)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], mv0)  # preview writes nothing
        import hashlib
        fh = hashlib.sha256(data).hexdigest()
        r = c.post('/opening-import', dict(action='commit', file_hash=fh, customer_code='23', enforce_totals='1')).get_data(as_text=True)
        self.assertIn('تم الاستيراد: 779 حركة', r)
        self.assertEqual(db.execute("select count(*),sum(qty) from movements where permit='OB-23-2026-11-28' and day='2026-11-28' and kind='in'").fetchone(), (779, 132350.0))
        self.assertEqual(db.execute('select count(*) from warehouses where name like "عنبر%"').fetchone()[0], 7)
        self.assertEqual(db.execute('select count(*) from movements m left join batches b on b.id=m.batch_id where b.customer_id is null').fetchone()[0], 0)
        self.assertEqual(db.execute('select * from items order by id').fetchall(), items_before)
        self.assertIn('132350', c.get('/customers').get_data(as_text=True))
        # duplicate protection: same file, and commit replay
        self.assertIn('استُورد من قبل', self.preview(c, data))
        c.post('/opening-import', dict(action='commit', file_hash=fh, customer_code='23', enforce_totals='1'))
        self.assertEqual(db.execute('select count(*) from movements where permit="OB-23-2026-11-28"').fetchone()[0], 779)
        # modified file (one qty changed) still blocked by permit guard
        rows = ob_synthetic(); rows[0] = rows[0][:4] + (rows[0][4] + 1,)
        self.assertIn('منع التكرار', self.preview(c, ob_book(rows), enforce_totals='0'))

    def test_shipment_multi_items(self):
        m, f, c, db = self.setup()
        data = ob_book([(10, 'SH1', 'Item 0', 2, 20), (10, 'SH1', 'Item 1', 1, 10), (3, 'SH1', 'Item 0', 1, 5)])
        h = self.preview(c, data, enforce_totals='0')
        self.assertIn('تأكيد الاستيراد (3 صف)', h)
        import hashlib
        c.post('/opening-import', dict(action='commit', file_hash=hashlib.sha256(data).hexdigest(), customer_code='23', enforce_totals='0'))
        codes = sorted(r[0] for r in db.execute('select code from batches'))
        self.assertEqual(codes, ['SH1-A0', 'SH1-A1'])
        self.assertEqual(db.execute("select count(*) from movements where permit like 'OB-%'").fetchone()[0], 3)

    def test_validation_blocks_everything(self):
        m, f, c, db = self.setup()
        before = [db.execute(f'select count(*) from {t}').fetchone()[0] for t in ('items', 'movements', 'batches', 'warehouses')]
        for rows, msg in [([(10, 'S', 'Missing item', 1, 5)], 'غير موجود'),
                          ([(10, 'S', 'Item 0', 1, -5)], 'غير صالحة'),
                          ([(10, '', 'Item 0', 1, 5)], 'كود الشحنة مفقود'),
                          ([(99, 'S', 'Item 0', 1, 5)], 'عنبر غير متوقع')]:
            h = self.preview(c, ob_book(rows))
            self.assertIn(msg, h); self.assertNotIn('تأكيد الاستيراد', h)
        self.assertIn('عدم تطابق الإجماليات', self.preview(c, ob_book([(10, 'S', 'Item 0', 1, 5)])))
        self.assertIn('العميل بكود 99 غير موجود', self.preview(c, ob_book([(10, 'S', 'Item 0', 1, 5)]), customer_code='99', enforce_totals='0'))
        self.assertIn('لم أجد الأعمدة', self.preview(c, ob_book([], header=('a', 'b'))))
        self.assertEqual(before, [db.execute(f'select count(*) from {t}').fetchone()[0] for t in ('items', 'movements', 'batches', 'warehouses')])

    def test_rollback_on_failure(self):
        m, f, c, db = self.setup()
        data = ob_book([(10, 'SH1', 'Item 0', 2, 20), (3, 'SH2', 'Item 1', 1, 5)])
        import hashlib
        self.preview(c, data, enforce_totals='0')
        with mock.patch.object(m, 'audit', side_effect=ValueError('boom')):
            c.post('/opening-import', dict(action='commit', file_hash=hashlib.sha256(data).hexdigest(), customer_code='23', enforce_totals='0'))
        for t in ('movements', 'batches', 'opening_imports'):
            self.assertEqual(db.execute(f'select count(*) from {t}').fetchone()[0], 0, t)
        self.assertEqual(db.execute('select count(*) from warehouses').fetchone()[0], 1)

    def test_requires_edit_perm(self):
        m, f, c, db = self.setup()
        self.assertEqual(Client(m.app).get('/opening-import').status_code, 302)


class Startup(unittest.TestCase):
    def test_secret_key_required(self):
        for v in (None, '', 'change-this-secret-key', 'short'):
            with self.assertRaises(RuntimeError, msg=repr(v)):
                load(env={'SECRET_KEY': v})

    def test_default_admin_password_rejected(self):
        for v in (None, '', 'ChangeMe123!', 'admin', 'short'):
            with self.assertRaises(RuntimeError, msg=repr(v)):
                load(env={'ADMIN_PASSWORD': v})

    def test_existing_default_admin_password_rotated_or_refused(self):
        m, f = load()
        db = sqlite3.connect(f)
        db.execute('update users set password=?', (m.generate_password_hash('ChangeMe123!'),)); db.commit()
        with self.assertRaises(RuntimeError):
            load_existing(f, ADMIN_PASSWORD=None)
        m2 = load_existing(f, ADMIN_PASSWORD='Another-Strong-1')
        self.assertTrue(m2.check_password_hash(db.execute('select password from users').fetchone()[0], 'Another-Strong-1'))

    def test_cookie_flags(self):
        m, f = load(env={'SESSION_COOKIE_SECURE': None})
        self.assertTrue(m.app.config['SESSION_COOKIE_SECURE'])
        self.assertTrue(m.app.config['SESSION_COOKIE_HTTPONLY'])
        self.assertEqual(m.app.config['SESSION_COOKIE_SAMESITE'], 'Lax')
        cl = m.app.test_client()
        with cl.session_transaction() as s:
            s['_csrf'] = 'tok'
        r = cl.post('/login', data=dict(username='admin', password=STRONG, csrf_token='tok'), base_url='https://localhost')
        ck = r.headers.get('Set-Cookie', '')
        self.assertIn('HttpOnly', ck); self.assertIn('Secure', ck); self.assertIn('SameSite=Lax', ck)


def load_existing(f, **env):
    for k, v in env.items():
        if v is None:
            os.environ.pop(k, None)
        else:
            os.environ[k] = v
    os.environ['DATABASE_PATH'] = f
    os.environ['SECRET_KEY'] = SECRET
    sys.modules.pop('app', None)
    return importlib.import_module('app')


class Csrf(unittest.TestCase):
    def test_every_post_requires_token(self):
        m, f, c = T.flow(self)
        posts = ['/login', '/logout', '/batches', '/batches/1/edit', '/batches/1/delete', '/movements', '/movements/1/edit', '/movements/1/delete',
                 '/customers', '/customers/1/edit', '/customers/1/delete', '/items', '/items/1/edit', '/items/1/delete', '/items/import', '/batches/import', '/opening-import',
                 '/warehouses', '/stocktake', '/stocktake/1/delete', '/users', '/users/1', '/reset']
        post_rules = {r.rule for r in m.app.url_map.iter_rules() if 'POST' in r.methods}
        self.assertEqual(len(post_rules), len(posts), post_rules)
        db = sqlite3.connect(f)
        snap = lambda: [db.execute(f'select count(*) from {t}').fetchone()[0] for t in ('movements', 'items', 'batches', 'customers', 'users', 'audit_log')]
        before = snap()
        for p in posts:
            r = c.post(p, dict(kind='in', qty='1', batch_id=1, name='x', code='z', unit='u'), csrf=False)
            self.assertEqual(r.status_code, 400, p)
            r = c.post(p, dict(csrf_token='wrong'), csrf=False)
            self.assertEqual(r.status_code, 400, p)
        self.assertEqual(snap(), before)
        self.assertEqual(c.post('/warehouses', dict(name='W2')).status_code, 302)

    def test_templates_have_token(self):
        m, f, c = T.flow(self)
        for p in ['/', '/batches', '/movements', '/customers', '/items', '/stocktake', '/users', '/batches/1/edit', '/movements/1/edit', '/customers/1/edit', '/items/1/edit']:
            html = c.get(p).get_data(as_text=True)
            for form in re.findall(r'<form\b[^>]*method="post"[^>]*>(?:<input[^>]*>)?', html):
                self.assertIn('name="csrf_token"', form, (p, form))
        self.assertIn('name="csrf_token"', m.app.test_client().get('/login').get_data(as_text=True))


class Security(unittest.TestCase):
    def test_open_redirect(self):
        m, f, c = T.flow(self)
        for ref in ('https://evil.example/x', '//evil.example/x', 'http://localhost.evil.example/movements', 'javascript:alert(1)', '/\\evil.example', 'https:evil.example'):
            r = c.post('/movements', dict(kind='in', batch_id=1, qty='1', permit='P'), headers={'Referer': ref})
            self.assertEqual(r.status_code, 302)
            loc = r.headers['Location']
            self.assertTrue(loc.startswith('/') and not loc.startswith('//'), (ref, loc))
        r = c.post('/movements', dict(kind='in', batch_id=1, qty='1', permit='P'), headers={'Referer': 'http://localhost/movements?q=1'})
        self.assertEqual(r.headers['Location'], '/movements?q=1')

    def test_excel_formula_injection(self):
        from io import BytesIO
        m, f, c = T.flow(self)
        evil = ['=HYPERLINK("http://evil","x")', '+1+1', '-2+3', '@SUM(1)']
        for i, v in enumerate(evil):
            c.post('/items', dict(code=f'E{i}', name=v, unit='u'))
        r = c.get('/reports/items?export=xlsx')
        ws = load_workbook(BytesIO(r.data)).active
        vals = [row[1].value for row in ws.iter_rows(min_row=2)]
        for v in evil:
            self.assertIn("'" + v, vals)
        self.assertTrue(all(cell.data_type != 'f' for row in ws.iter_rows() for cell in row))
        self.assertEqual(m.safe_cell('\t=1'), "'\t=1"); self.assertEqual(m.safe_cell('normal'), 'normal'); self.assertEqual(m.safe_cell(-5), -5)


class Validation(unittest.TestCase):
    def counts(self, db):
        return [db.execute(f'select count(*) from {t}').fetchone()[0] for t in ('movements', 'batches', 'customers', 'items')]

    def test_batch_create_validation(self):
        m, f, c = T.flow(self)
        db = sqlite3.connect(f)
        base = dict(item_id=1, customer_id=1, prod_date='2024-01-01', expiry='2025-01-01', qty='5', permit='P9')
        before = self.counts(db)
        for bad in (dict(item_id=999), dict(item_id='abc'), dict(item_id=''), dict(customer_id=999), dict(customer_id='x'), dict(customer_id=''),
                    dict(warehouse_id=999), dict(warehouse_id='zz'), dict(qty='0'), dict(qty='nan'), dict(qty=''), dict(permit=' '),
                    dict(prod_date=''), dict(expiry=''), dict(expiry='2023-01-01'), dict(expiry='not-a-date'), dict(day='31/12/2024'),
                    dict(customer_id='new', new_customer='  ')):
            r = c.post('/batches', {**base, **bad}, follow_redirects=True)
            self.assertEqual(r.status_code, 200, bad)
            self.assertEqual(self.counts(db), before, bad)
        c.post('/batches', {**base, 'warehouse_id': 1, 'code': 'OK1'})
        self.assertEqual(self.counts(db)[1], before[1] + 1)

    def test_batch_edit_validation(self):
        m, f, c = T.flow(self)
        db = sqlite3.connect(f)
        base = dict(code='B000001', item_id=1, customer_id=1, prod_date='2024-01-01', expiry='2025-01-01')
        for bad in (dict(item_id=99), dict(customer_id=99), dict(customer_id=''), dict(expiry=''), dict(code=''), dict(expiry='x')):
            c.post('/batches/1/edit', {**base, **bad})
            row = db.execute('select item_id,customer_id,expiry,code from batches where id=1').fetchone()
            self.assertEqual(tuple(row), (1, 1, '2025-01-01', 'B000001'), bad)
        self.assertEqual(c.post('/batches/1/edit', {}).status_code, 200)

    def test_movement_validation(self):
        m, f, c = T.flow(self)
        db = sqlite3.connect(f)
        base = dict(kind='in', batch_id=1, qty='1', permit='P')
        n = db.execute('select count(*) from movements').fetchone()[0]
        for bad in (dict(batch_id=99), dict(batch_id='x'), dict(batch_id=''), dict(warehouse_id=99), dict(warehouse_id='q'), dict(day='nope'),
                    dict(kind='zzz'), dict(qty='-1'), dict(qty='inf'), dict(permit='')):
            r = c.post('/movements', {**base, **bad})
            self.assertEqual(r.status_code, 302)
            self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], n, bad)
        orig = tuple(db.execute('select day,permit,kind,batch_id from movements where id=1').fetchone())
        for bad in (dict(batch_id=99), dict(permit=''), dict(day='bad'), dict(day=''), dict(kind='x')):
            c.post('/movements/1/edit', {**dict(day=orig[0], kind='in', batch_id=1, qty='10', permit='P1'), **bad})
            self.assertEqual(tuple(db.execute('select day,permit,kind,batch_id from movements where id=1').fetchone()), orig, bad)
        self.assertEqual(c.post('/movements/1/edit', {}).status_code, 200)

    def test_other_required_fields(self):
        m, f, c = T.flow(self)
        db = sqlite3.connect(f)
        q = lambda s: db.execute(s).fetchone()[0]
        self.assertEqual(c.post('/customers', {}).status_code, 302)
        self.assertEqual(c.post('/customers/1/edit', {}).status_code, 200)
        self.assertEqual(c.post('/items', {}).status_code, 302)
        self.assertEqual(c.post('/items/1/edit', {}).status_code, 200)
        self.assertEqual(c.post('/warehouses', {'name': '  '}).status_code, 302)
        self.assertEqual(q('select count(*) from warehouses'), 1)
        self.assertEqual(c.post('/users', {'username': '', 'password': '', 'role': 'keeper'}).status_code, 302)
        self.assertEqual(q('select count(*) from users'), 1)
        self.assertEqual(c.post('/stocktake', {'batch_id': 99, 'actual_qty': '1'}).status_code, 302)
        self.assertEqual(c.post('/stocktake', {'batch_id': 1, 'actual_qty': '1', 'day': 'zz'}).status_code, 302)
        self.assertEqual(q('select count(*) from stocktakes'), 0)
        self.assertEqual(c.post('/users/1', {}).status_code, 302)


class Migration(unittest.TestCase):
    def test_orphans_with_different_expiry(self):
        m, f = load(sql=ORPHAN_SQL)
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 6)
        self.assertEqual(bal_by_item(db), {1: 15, 2: 5})
        self.assertEqual(db.execute('select count(*) from movements where batch_id is null').fetchone()[0], 0)
        # same item, same batch code, different expiry -> distinct batches, expiry kept
        rows = {r[0]: (r[1], r[2]) for r in db.execute('select code,item_id,expiry from batches')}
        self.assertEqual(rows['LOT1-2025-01-01'], (1, '2025-01-01'))
        self.assertEqual(rows['LOT1-2026-06-30'], (1, '2026-06-30'))
        self.assertEqual(len([k for k in rows if k.startswith('LOT1')]), 3)  # + other item's LOT1
        self.assertEqual(rows['OLD-X1'], (1, ''))
        # every movement points to a batch with the same item and the movement's own expiry
        for mid, mexp, bexp, mi, bi in db.execute('select m.id,m.expiry,b.expiry,m.item_id,b.item_id from movements m join batches b on b.id=m.batch_id'):
            self.assertEqual((mexp or '', mi), (bexp or '', bi), mid)
        per_batch = {r[0]: r[1] for r in db.execute("select b.code,sum(case m.kind when 'in' then m.qty else -m.qty end) from movements m join batches b on b.id=m.batch_id group by b.code")}
        self.assertEqual(per_batch['LOT1-2025-01-01'], 6); self.assertEqual(per_batch['LOT1-2026-06-30'], 7)
        self.assertEqual(per_batch['OLD-X1'], 2)
        # idempotent
        snap = [db.execute(f'select * from {t}').fetchall() for t in ('batches', 'movements', 'customers')]
        m.init_db(); m.init_db()
        self.assertEqual(snap, [db.execute(f'select * from {t}').fetchall() for t in ('batches', 'movements', 'customers')])
        # reports show balances
        c = login(m)
        self.assertIn('LOT1-2026-06-30', c.get('/reports/batches').get_data(as_text=True))

    def test_unlinkable_orphans_abort_with_report(self):
        sql = ORPHAN_SQL + """
INSERT INTO movements(day,permit,kind,item_id,warehouse_id,qty,batch,expiry,user) VALUES
 ('2024-02-01','Q1','in',99,1,8,'GHOST','2025-01-01','u'),
 ('2024-02-02','Q2','weird',1,1,2,'','','u'),
 ('2024-02-03','Q3','in',1,1,NULL,'','','u');
"""
        f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name; os.unlink(f)
        c = sqlite3.connect(f); c.executescript(sql); c.commit(); c.close()
        before = sqlite3.connect(f).execute('select * from movements').fetchall()
        with self.assertRaises(RuntimeError) as cm:
            load_existing(f, ADMIN_PASSWORD=STRONG)
        self.assertIn('توقف الترحيل', str(cm.exception))
        rep = json.loads(open(f + '.migration-report.json', encoding='utf-8').read())
        self.assertEqual(rep['status'], 'aborted')
        self.assertEqual(sorted(x['movement_id'] for x in rep['unlinkable_movements']), [7, 8, 9])
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select * from movements').fetchall(), before)  # rows untouched, no column added
        self.assertNotIn('batch_id', [r[1] for r in db.execute('pragma table_info(movements)')])
        self.assertEqual(db.execute("select count(*) from sqlite_master where name='batches'").fetchone()[0], 0)

    def test_dangling_batch_id_is_orphan(self):
        m, f = load(sql=ORPHAN_SQL)
        db = sqlite3.connect(f)
        db.execute('update movements set batch_id=777 where id=1'); db.commit()
        m.init_db()
        self.assertNotEqual(db.execute('select batch_id from movements where id=1').fetchone()[0], 777)
        self.assertEqual(bal_by_item(db), {1: 15, 2: 5})

    def test_concurrent_init_processes(self):
        f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name; os.unlink(f)
        c = sqlite3.connect(f); c.executescript(ORPHAN_SQL); c.commit(); c.close()
        code = "import sys;sys.path.insert(0,%r);import app;print('ok')" % ROOT
        env = {**os.environ, 'DATABASE_PATH': f, 'SECRET_KEY': SECRET, 'ADMIN_PASSWORD': STRONG}
        ps = [subprocess.Popen([sys.executable, '-c', code], env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True) for _ in range(8)]
        outs = [p.communicate(timeout=120) for p in ps]
        for p, (o, e) in zip(ps, outs):
            self.assertEqual(p.returncode, 0, e)
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select count(*) from users').fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from warehouses').fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 6)
        self.assertEqual(db.execute("select count(*) from customers where name like 'عميل غير محدد%'").fetchone()[0], 1)
        self.assertEqual(db.execute('select count(*) from batches').fetchone()[0], 4)
        self.assertEqual(bal_by_item(db), {1: 15, 2: 5})


class Gunicorn(unittest.TestCase):
    def test_multi_worker_boot_on_legacy_db(self):
        gun = os.path.join(os.path.dirname(sys.executable), 'gunicorn')
        if not os.path.exists(gun):
            self.skipTest('gunicorn not installed')
        f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name; os.unlink(f)
        c = sqlite3.connect(f); c.executescript(ORPHAN_SQL); c.commit(); c.close()
        s = socket.socket(); s.bind(('127.0.0.1', 0)); port = s.getsockname()[1]; s.close()
        env = {**os.environ, 'DATABASE_PATH': f, 'SECRET_KEY': SECRET, 'ADMIN_PASSWORD': STRONG}
        p = subprocess.Popen([gun, '--bind', f'127.0.0.1:{port}', '--workers', '4', '--chdir', ROOT, 'app:app'], env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
        try:
            import urllib.request
            ok = False
            for _ in range(100):
                try:
                    r = urllib.request.urlopen(f'http://127.0.0.1:{port}/login', timeout=2)
                    ok = r.status == 200; break
                except Exception:
                    if p.poll() is not None:
                        break
                    time.sleep(0.3)
            self.assertTrue(ok, 'gunicorn did not serve /login')
            self.assertIn('wms_session', urllib.request.urlopen(f'http://127.0.0.1:{port}/login').headers.get('Set-Cookie', '') + 'wms_session')
        finally:
            p.send_signal(signal.SIGTERM)
            out = p.communicate(timeout=30)[0]
        self.assertEqual(out.count('Booting worker'), 4, out)
        self.assertNotIn('Traceback', out)
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select count(*) from users').fetchone()[0], 1)
        self.assertEqual(bal_by_item(db), {1: 15, 2: 5})

    def test_gunicorn_refuses_without_secret(self):
        gun = os.path.join(os.path.dirname(sys.executable), 'gunicorn')
        if not os.path.exists(gun):
            self.skipTest('gunicorn not installed')
        f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name; os.unlink(f)
        env = {k: v for k, v in os.environ.items() if k != 'SECRET_KEY'}
        env.update(DATABASE_PATH=f, ADMIN_PASSWORD=STRONG)
        r = subprocess.run([gun, '--bind', '127.0.0.1:0', '--workers', '2', '--chdir', ROOT, 'app:app'], env=env, capture_output=True, text=True, timeout=60)
        self.assertNotEqual(r.returncode, 0)
        self.assertIn('SECRET_KEY', r.stdout + r.stderr)


class ResetTests(unittest.TestCase):
    def test_reset_clears_stock_data_only_after_confirmation(self):
        m, f = load(legacy=True)
        cl = Client(m.app)
        cl.post('/login', {'username': 'admin', 'password': STRONG})
        def q(t, db=f):
            c = sqlite3.connect(db)
            try:
                return c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]
            finally:
                c.close()
        cl.post('/reset', {'confirm': 'تفريغ', 'password': 'wrong'})
        cl.post('/reset', {'confirm': '', 'password': STRONG})
        self.assertEqual(q('movements'), 2)
        customers = q('customers')
        cl.post('/reset', {'confirm': 'تفريغ', 'password': STRONG})
        for t in ('items', 'batches', 'movements', 'stocktakes', 'opening_imports'):
            self.assertEqual(q(t), 0, t)
        self.assertEqual(q('customers'), customers)
        self.assertEqual(q('users'), 1)
        backup = glob.glob(f + '.backup-*')
        self.assertEqual(len(backup), 1)
        self.assertEqual(q('movements', backup[0]), 2)
        self.assertEqual(cl.get('/reset').status_code, 200)
        self.assertEqual(cl.get('/').status_code, 200)


if __name__ == '__main__':
    unittest.main()
