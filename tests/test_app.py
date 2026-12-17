import os, sqlite3, tempfile, unittest, importlib, sys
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


def load(legacy=False):
    f = tempfile.NamedTemporaryFile(suffix='.db', delete=False).name
    os.unlink(f)
    if legacy:
        c = sqlite3.connect(f); c.executescript(LEGACY); c.commit(); c.close()
    os.environ['DATABASE_PATH'] = f
    os.environ['ADMIN_PASSWORD'] = 'pw'
    sys.modules.pop('app', None)
    m = importlib.import_module('app')
    m.app.config['TESTING'] = True
    return m, f


def login(m, u='admin', p='pw'):
    c = m.app.test_client()
    c.post('/login', data=dict(username=u, password=p))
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

    def test_import_78(self):
        m, f = load()
        c = login(m)
        r = c.post('/items/import', data={'file': (open(XLSX, 'rb'), 'a.xlsx')}, follow_redirects=True)
        self.assertIn('تم استيراد 78 صنف', r.get_data(as_text=True))
        self.assertEqual(sqlite3.connect(f).execute('select count(*) from items').fetchone()[0], 78)
        r = c.get('/items'); self.assertIn('الأصناف (78)', r.get_data(as_text=True)); self.assertIn('ITM-1001', r.get_data(as_text=True))
        r = c.post('/items/import', data={'file': (open(XLSX, 'rb'), 'a.xlsx')}, follow_redirects=True)
        self.assertIn('تم استيراد 0 صنف، وتخطي 78', r.get_data(as_text=True))

    def flow(self):
        m, f = load()
        c = login(m)
        c.post('/items', data=dict(code='A', name='Item A', unit='u'))
        c.post('/batches', data=dict(item_id=1, customer_id='new', new_customer='Cust', prod_date='2024-01-01', expiry='2025-01-01', qty='10', permit='P1'))
        return m, f, c

    def test_flow_and_guard(self):
        m, f, c = self.flow()
        db = sqlite3.connect(f)
        self.assertEqual(db.execute('select code from customers').fetchone()[0], 'C0001')
        self.assertEqual(db.execute('select code from batches').fetchone()[0], 'B000001')
        c.post('/movements', data=dict(kind='out', batch_id=1, qty='4', permit='P2', day='2024-02-01'))
        c.post('/movements', data=dict(kind='out', batch_id=1, qty='7', permit='P3'))  # over balance
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        r = c.get('/reports/totals').get_data(as_text=True)
        self.assertIn('6', r)
        # edit qty -> rejected if negative, else recalculated, audited
        c.post('/movements/1/edit', data=dict(day='2024-01-01', kind='in', batch_id=1, qty='3', permit='P1'))
        self.assertEqual(db.execute('select qty from movements where id=1').fetchone()[0], 10)
        c.post('/movements/1/edit', data=dict(day='2024-01-05', kind='in', batch_id=1, qty='20', permit='P1'))
        self.assertEqual(db.execute('select qty from movements where id=1').fetchone()[0], 20)
        a = db.execute("select changes from audit_log where entity='movement' and action='update'").fetchone()[0]
        self.assertIn('qty', a)
        # customer change recalculates customer balance
        c.post('/customers', data=dict(name='Other'))
        c.post('/batches/1/edit', data=dict(code='B000001', item_id=1, customer_id=2, prod_date='2024-01-01', expiry='2025-01-01'))
        rep = c.get('/reports/customers').get_data(as_text=True)
        self.assertIn('Other', rep)
        # delete is audited with snapshot
        c.post('/movements/2/delete')
        self.assertEqual(db.execute("select count(*) from audit_log where action='delete'").fetchone()[0], 1)
        # excel export
        r = c.get('/reports/batches?export=xlsx'); self.assertEqual(r.status_code, 200); self.assertTrue(r.data[:2] == b'PK')
        # stocktake
        c.post('/stocktake', data=dict(batch_id=1, actual_qty='18'))
        row = db.execute('select book_qty,actual_qty,diff from stocktakes').fetchone()
        self.assertEqual(tuple(row), (20, 18, -2))

    def test_permissions(self):
        m, f, c = self.flow()
        for u, role in (('k', 'keeper'), ('a', 'auditor')):
            c.post('/users', data=dict(username=u, password='x', role=role))
        k, a = login(m, 'k', 'x'), login(m, 'a', 'x')
        db = sqlite3.connect(f)
        k.post('/movements', data=dict(kind='out', batch_id=1, qty='1', permit='Z'))
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(k.get('/reports/totals').status_code, 302)
        self.assertEqual(k.get('/movements/1/edit').status_code, 302)
        self.assertEqual(k.get('/audit').status_code, 302)
        a.post('/movements', data=dict(kind='out', batch_id=1, qty='1', permit='Y'))
        self.assertEqual(db.execute('select count(*) from movements').fetchone()[0], 2)
        self.assertEqual(a.get('/reports/totals').status_code, 200)
        self.assertEqual(a.get('/audit').status_code, 200)
        self.assertEqual(a.get('/users').status_code, 302)
        # per-user override
        c.post('/users/2', data=dict(role='keeper', perm=['reports']))
        self.assertEqual(k.get('/reports/totals').status_code, 200)
        a.post('/stocktake', data=dict(batch_id=1, actual_qty='1'))
        self.assertEqual(db.execute('select count(*) from stocktakes').fetchone()[0], 0)

    def test_all_pages_render(self):
        m, f, c = self.flow()
        for p in ['/', '/batches', '/movements', '/customers', '/items', '/stocktake', '/audit', '/users', '/reports', '/batches/1/edit', '/movements/1/edit', '/customers/1/edit', '/items/1/edit'] + [f'/reports/{n}' for n in m.REPORTS]:
            self.assertEqual(c.get(p).status_code, 200, p)


if __name__ == '__main__':
    unittest.main()
