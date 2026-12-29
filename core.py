"""MN Production Database - core (database, Excel scanning, local web server). No Windows-only code here."""
import os, sys, re, json, math, time, base64, io, shutil, sqlite3, logging, tempfile, threading, datetime
from logging.handlers import RotatingFileHandler
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
import openpyxl, warnings
warnings.filterwarnings("ignore")

APP = 'MN Production Database'
VERSION = 'v7'
FIELDS = ['DATE','MACHINE','CAP','BUYER','ORDER','BATCH NO','COLOR','FABRICATION','QTY(KG)',
          'LOAD TIME','UNLOAD TIME','DURATION','RFT','CATEGORY','SHADE','REMARKS','SOURCE']
NF = 16                      # columns that come from the production files (SOURCE is the 17th)
MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
DEFAULTS = {'watch_folders': [], 'recursive': False, 'scan_seconds': 60, 'port': 8765, 'lan_access': False,
            'autostart': True, 'notifications': True, 'update_changed': True,
            'recipe_folders': [], 'recipe_recursive': True, 'recipe_scan_seconds': 120,
            'role': 'both', 'cloud_pin': '', 'cloud_sync_seconds': 300,
            'cloud_url': 'https://script.google.com/macros/s/AKfycbzg_DaClr2v9jS-JuBHiVpEIa21J8jgp7g3O9YF7wFgJ7mhyqQkSD--l-rY5kXveVMg1w/exec', 'cloud_key': ''}

def base_dir():  return getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
def data_dir():
    d = os.environ.get('MNPROD_HOME') or os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'MNProduction')
    os.makedirs(d, exist_ok=True); return d

log = logging.getLogger('mnprod')
def setup_log():
    if log.handlers: return
    log.setLevel(logging.INFO)
    h = RotatingFileHandler(os.path.join(data_dir(), 'log.txt'), maxBytes=500_000, backupCount=2, encoding='utf-8')
    h.setFormatter(logging.Formatter('%(asctime)s  %(message)s', '%Y-%m-%d %H:%M:%S')); log.addHandler(h)

# ---------------------------------------------------------------- config
def cfg_path(): return os.path.join(data_dir(), 'config.json')
def load_cfg():
    c = dict(DEFAULTS)
    try: c.update(json.load(open(cfg_path(), encoding='utf-8')))
    except Exception: pass
    if not c['watch_folders']:
        d = os.path.join(os.path.expanduser('~'), 'Documents', 'MN Production Files'); os.makedirs(d, exist_ok=True); c['watch_folders'] = [d]
    return c
def save_cfg(c): json.dump(c, open(cfg_path(), 'w', encoding='utf-8'), indent=2)

# ---------------------------------------------------------------- normalising (same rules as the web page)
ERR = re.compile(r'^#(VALUE!|DIV/0!|REF!|N/A|NAME\?|NUM!|NULL!)$')
def rnd(x): return int(math.floor(x + 0.5))
def fnum(v):
    if abs(v) >= 1e15: return ''
    if float(v).is_integer(): return str(int(v))
    return ('%.3f' % v).rstrip('0').rstrip('.')
def serial(v):
    if isinstance(v, datetime.datetime): return (v - datetime.datetime(1899, 12, 30)).total_seconds() / 86400
    if isinstance(v, datetime.date): return (datetime.datetime(v.year, v.month, v.day) - datetime.datetime(1899, 12, 30)).days
    if isinstance(v, datetime.time): return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    return v
def txt(s):
    s = s.strip(); return '' if ERR.match(s) else s
def fdate(v):
    v = serial(v) if not isinstance(v, (str, type(None))) else v
    if v is None: return ''
    if isinstance(v, str):
        s = txt(v); m = re.fullmatch(r'(\d{1,2})[./-](\d{1,2})[./-](\d{2}|\d{4})', s)
        if m:
            d, mo, y = int(m[1]), int(m[2]), int(m[3]); y += 2000 if y < 100 else 0
            if 1 <= mo <= 12 and 1 <= d <= 31: return '%02d-%s-%d' % (d, MON[mo - 1], y)
        return s
    if 30000 < v < 60000:
        d = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(v)); return '%02d-%s-%d' % (d.day, MON[d.month - 1], d.year)
    return ''
def ftime(v):
    v = serial(v) if not isinstance(v, (str, type(None))) else v
    if v is None: return ''
    if isinstance(v, str): return txt(v)
    mins = rnd((v % 1) * 1440) % 1440; h = mins // 60
    return '%d:%02d %s' % (h % 12 or 12, mins % 60, 'AM' if h < 12 else 'PM')
def fdur(v):
    v = serial(v) if not isinstance(v, (str, type(None))) else v
    if v is None: return ''
    if isinstance(v, str): return txt(v)
    if v == 0: return ''
    m = rnd(v * 60); return '%d hr %d min' % (m // 60, m % 60)
def gen(v):
    if v is None: return ''
    if isinstance(v, str): return txt(v)
    if isinstance(v, (datetime.datetime, datetime.date)): return fdate(v)
    if isinstance(v, datetime.time): return ftime(v)
    return fnum(v)
FN = [fdate, gen, gen, gen, gen, gen, gen, gen, gen, ftime, ftime, fdur, gen, gen, gen, gen]
def norm(r):
    r = list(r[:16]) + [None] * (16 - len(r[:16])); return [f(v) for f, v in zip(FN, r)]
def unshift(r):
    """Some Reprocess rows hold only a day number, then BUYER, BATCH, COLOR, FABRICATION, QTY, LOAD, UNLOAD, DURATION, RFT."""
    r = list(r) + [None] * (16 - len(r))
    if isinstance(r[0], (int, float)) and 1 <= r[0] <= 31 and isinstance(r[1], str) and not re.fullmatch(r'\d+', r[1].strip()) and isinstance(r[2], str):
        return [None, None, None, r[1], None] + r[2:12] + ['Reprocess sheet: day %d only (month not given)' % r[0]]
    return r
def sig(r): return '|'.join(str(r[i]).strip().lower() for i in (0, 1, 5, 9))
def normb(s): return re.sub(r'[()\s]', '', str(s or '').upper())

# ---------------------------------------------------------------- database
class DB:
    def __init__(self, path):
        self.path = path; self.lock = threading.RLock()
        self.c = sqlite3.connect(path, check_same_thread=False)
        self.c.execute('PRAGMA journal_mode=WAL')
        cols = ','.join('c%d TEXT NOT NULL DEFAULT ""' % i for i in range(17))
        self.c.execute('CREATE TABLE IF NOT EXISTS prod(id INTEGER PRIMARY KEY AUTOINCREMENT,%s,sig TEXT)' % cols)
        self.c.execute('CREATE INDEX IF NOT EXISTS ix_sig ON prod(sig)')
        self.c.execute('CREATE TABLE IF NOT EXISTS files(path TEXT PRIMARY KEY,mtime REAL,size INTEGER,rows INTEGER,scanned TEXT)')
        self.c.commit()
    def count(self):
        with self.lock: return self.c.execute('SELECT COUNT(*) FROM prod').fetchone()[0]
    def all_rows(self):
        with self.lock: return [list(r) for r in self.c.execute('SELECT %s FROM prod ORDER BY id' % ','.join('c%d' % i for i in range(17)))]
    def last_date(self):
        with self.lock:
            r = self.c.execute('SELECT c0 FROM prod ORDER BY id DESC LIMIT 1').fetchone(); return r[0] if r else ''
    def _insert(self, rows, source):
        q = 'INSERT INTO prod(%s,sig) VALUES(%s)' % (','.join('c%d' % i for i in range(17)), ','.join('?' * 18))
        self.c.executemany(q, [tuple(list(r[:16]) + [source, sig(r)]) for r in rows])
    def add_rows(self, rows, source):
        with self.lock: self._insert(rows, source); self.c.commit()
        return len(rows)
    def upsert(self, rows, source, update=True):
        """Match by DATE+MACHINE+BATCH+LOAD. New -> added. One match -> non-empty changed cells updated. Several -> skipped."""
        with self.lock:
            smap = {}
            for i, sg in self.c.execute('SELECT id,sig FROM prod'): smap.setdefault(sg, []).append(i)
            adds, ups, same, amb = [], [], 0, 0
            for r in rows:
                m = smap.get(sig(r))
                if m is None: adds.append(r)
                elif len(m) > 1: amb += 1
                else: ups.append((m[0], r))
            updated = 0
            if update:
                for id_, r in ups:
                    cur = list(self.c.execute('SELECT %s FROM prod WHERE id=?' % ','.join('c%d' % i for i in range(16)), (id_,)).fetchone())
                    ch = {i: r[i] for i in range(16) if r[i] != '' and r[i] != cur[i]}
                    if ch:
                        self.c.execute('UPDATE prod SET %s,sig=? WHERE id=?' % ','.join('c%d=?' % i for i in ch), list(ch.values()) + [sig([ch.get(i, cur[i]) for i in range(16)]), id_]); updated += 1
                    else: same += 1
            else: same = len(ups)
            self._insert(adds, source); self.c.commit()
            return {'added': len(adds), 'updated': updated, 'same': same, 'ambiguous': amb}
    def file_rec(self, p):
        with self.lock: return self.c.execute('SELECT mtime,size FROM files WHERE path=?', (p,)).fetchone()
    def set_file(self, p, mt, sz, n):
        with self.lock:
            self.c.execute('INSERT OR REPLACE INTO files VALUES(?,?,?,?,?)', (p, mt, sz, n, datetime.datetime.now().isoformat(timespec='seconds'))); self.c.commit()
    def backup(self, dest):
        with self.lock:
            d = sqlite3.connect(dest); self.c.backup(d); d.close()

def seed_if_empty(db):
    """First start: load the bundled database (built from the Jan-Aug and September production files)."""
    if db.count(): return 0
    p = os.path.join(base_dir(), 'seed', 'Production_Database_for_Google_Sheet.xlsx')
    if not os.path.exists(p): return 0
    ws = openpyxl.load_workbook(p, read_only=True).active; rows = []
    for r in ws.iter_rows(min_row=2, max_col=17, values_only=True):
        r = ['' if v is None else str(v) for v in r]; r += [''] * (17 - len(r))
        if r[5].strip(): rows.append(r)
    with db.lock:
        db.c.executemany('INSERT INTO prod(%s,sig) VALUES(%s)' % (','.join('c%d' % i for i in range(17)), ','.join('?' * 18)), [tuple(r[:17] + [sig(r)]) for r in rows]); db.c.commit()
    log.info('seeded %d rows', len(rows)); return len(rows)

# ---------------------------------------------------------------- Excel scanning
def parse_workbook(path):
    """All rows of every sheet that has a BATCH NO header. Columns are taken relative to that header, like the web page."""
    tmp = None
    try:
        try: wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except PermissionError:
            fd, tmp = tempfile.mkstemp(suffix=os.path.splitext(path)[1]); os.close(fd); shutil.copy2(path, tmp)
            wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
        out = []
        for ws in wb.worksheets:
            hdr = None
            for i, r in enumerate(ws.iter_rows(min_row=1, max_col=60, values_only=True)):
                if hdr is None:
                    if i >= 30: break
                    for j, v in enumerate(r):
                        if isinstance(v, str) and v.strip().upper() in ('BATCH NO', 'BATCH NO.', 'BATCH'): hdr = j; break
                    continue
                c0 = max(hdr - 5, 0); raw = list(r[c0:c0 + 16])
                if all(v in (None, '') for v in raw): continue
                n = norm(unshift(raw)); b = n[5]
                if not b or b.upper() == 'BATCH NO' or b.startswith('#'): continue
                out.append(n)
        wb.close(); return out
    finally:
        if tmp:
            try: os.remove(tmp)
            except OSError: pass

def list_files(cfg):
    out = []
    for f in cfg['watch_folders']:
        if not os.path.isdir(f): continue
        if cfg['recursive']:
            for root, _, fs in os.walk(f): out += [os.path.join(root, x) for x in fs]
        else: out += [os.path.join(f, x) for x in os.listdir(f)]
    return sorted(p for p in out if p.lower().endswith(('.xlsx', '.xlsm')) and not os.path.basename(p).startswith('~$') and os.path.isfile(p))

def scan_once(db, cfg, force=False):
    tot = {'files': 0, 'added': 0, 'updated': 0, 'errors': 0, 'checked': 0}
    for p in list_files(cfg):
        tot['checked'] += 1
        try:
            st = os.stat(p)
            if time.time() - st.st_mtime < 3: continue                      # still being saved
            rec = db.file_rec(p)
            if not force and rec and abs(rec[0] - st.st_mtime) < 0.01 and rec[1] == st.st_size: continue
            rows = parse_workbook(p)
            r = db.upsert(rows, 'FILE ' + os.path.basename(p), update=cfg['update_changed'])
            db.set_file(p, st.st_mtime, st.st_size, len(rows))
            tot['files'] += 1; tot['added'] += r['added']; tot['updated'] += r['updated']
            log.info('scanned %s: %d rows, +%d new, %d updated', os.path.basename(p), len(rows), r['added'], r['updated'])
        except Exception as e:
            tot['errors'] += 1; log.info('scan problem %s: %s', p, e)
    return tot

class Scanner(threading.Thread):
    """Background scanner. status['state'] = idle | scanning | paused | error."""
    def __init__(self, db, cfg, on_change=None, on_new=None):
        super().__init__(daemon=True); self.db, self.cfg, self.on_change, self.on_new = db, cfg, on_change, on_new
        self.wake = threading.Event(); self.stop_flag = False; self.paused = False; self.force = False
        self.status = {'state': 'idle', 'last_scan': '', 'message': 'Starting', 'rows': db.count()}
    def _set(self, state, msg=None):
        self.status['state'] = state; self.status['rows'] = self.db.count()
        if msg is not None: self.status['message'] = msg
        if self.on_change:
            try: self.on_change(self.status)
            except Exception: pass
    def trigger(self, force=False): self.force = force; self.wake.set()
    def pause(self, p): self.paused = p; self._set('paused' if p else 'idle', 'Paused' if p else 'Resumed'); self.wake.set()
    def run(self):
        while not self.stop_flag:
            if not self.paused:
                self._set('scanning', 'Scanning Excel files…')
                try:
                    t = scan_once(self.db, self.cfg, self.force); self.force = False
                    self.status['last_scan'] = datetime.datetime.now().strftime('%H:%M:%S')
                    if t['errors']: self._set('error', 'Last scan: %d file(s) could not be read (retrying)' % t['errors'])
                    elif t['added'] or t['updated']:
                        m = 'Last scan %s: +%d new rows, %d updated' % (self.status['last_scan'], t['added'], t['updated']); self._set('idle', m)
                        if self.on_new: self.on_new(m)
                    else: self._set('idle', 'Last scan %s: up to date (%d files)' % (self.status['last_scan'], t['checked']))
                except Exception as e:
                    log.info('scan crashed: %s', e); self._set('error', 'Scan error: %s' % e)
            self.wake.wait(self.cfg['scan_seconds']); self.wake.clear()

# ---------------------------------------------------------------- page API (same functions the web page already calls)
def encode(rows):
    n = len(rows); cols = []
    for c in range(len(FIELDS)):
        seen, dic, idx = {}, [], []
        for r in rows:
            v = r[c]; k = seen.get(v)
            if k is None: k = len(dic); seen[v] = k; dic.append(v)
            idx.append(k)
        if len(dic) > n * 0.4: cols.append({'v': [dic[k] for k in idx]}); continue
        rle, i = [], 0
        while i < n:
            j = i
            while j < n and idx[j] == idx[i]: j += 1
            rle += [idx[i], j - i]; i = j
        cols.append({'d': dic, 'r': 1, 'x': rle} if len(rle) < len(idx) else {'d': dic, 'x': idx})
    return json.dumps({'n': n, 'c': cols}, ensure_ascii=False, separators=(',', ':'))

class Api:
    def __init__(self, db, cfg): self.db, self.cfg = db, cfg
    def getConfig(self): return {'fields': FIELDS, 'needsPin': False, 'total': self.db.count(), 'lastEntry': self.db.last_date()}
    def getAllData(self, force=False): return encode(self.db.all_rows())
    def getRecipes(self):
        import recipes
        return recipes.get_recipes(self.db)
    def addRecord(self, rec, pin='', force=False):
        b = str(rec.get('BATCH NO', '')).strip()
        if not b: return {'ok': False, 'msg': 'BATCH NO is required'}
        if not force:
            n = sum(1 for r in self.db.all_rows() if normb(r[5]) == normb(b))
            if n: return {'ok': False, 'dup': True, 'msg': 'Batch %s already has %d entr%s' % (b, n, 'ies' if n > 1 else 'y')}
        row = [str(rec.get(f, '') or '').strip() for f in FIELDS[:NF]]
        self.db.add_rows([row], 'ADDED ' + datetime.datetime.now().strftime('%d-%b-%Y %H:%M'))
        return {'ok': True, 'msg': 'Saved batch %s' % b}
    def backupSheet(self, pin=''):
        n = 'backup_' + datetime.datetime.now().strftime('%Y%m%d_%H%M') + '.db'
        os.makedirs(os.path.join(data_dir(), 'backups'), exist_ok=True); self.db.backup(os.path.join(data_dir(), 'backups', n)); return n
    def backupAuto(self, pin=''):
        os.makedirs(os.path.join(data_dir(), 'backups'), exist_ok=True); self.db.backup(os.path.join(data_dir(), 'backups', 'backup_auto.db')); return 'backup_auto.db'
    def importAdd(self, rows, pin=''): return {'added': self.db.add_rows([[str(x or '').strip() for x in r[:16]] for r in rows], 'IMPORT ' + datetime.datetime.now().strftime('%d-%b-%Y %H:%M'))}
    def importUpdate(self, rows, pin=''):
        r = self.db.upsert([[str(x or '').strip() for x in r[:16]] for r in rows], 'IMPORT', update=True)
        return {'updated': r['updated'], 'unchanged': r['same'], 'ambiguous': r['ambiguous'], 'missing': 0}
    def exportXlsx(self, month=''):
        data = [r[:NF] for r in self.db.all_rows()]
        if month: data = [r for r in data if r[0].lower().endswith('-' + month.lower())]
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Sheet1'; ws.append(FIELDS[:NF])
        for r in data:
            row = []
            for c, v in enumerate(r):
                m = re.fullmatch(r'(\d{2})-([A-Za-z]{3})-(\d{4})', v) if c == 0 else None
                if m and m[2].title() in MON: row.append(datetime.datetime(int(m[3]), MON.index(m[2].title()) + 1, int(m[1])))
                elif c in (1, 2, 8) and re.fullmatch(r'\d+(\.\d+)?', v): row.append(float(v) if '.' in v else int(v))
                elif c == 5 and re.fullmatch(r'[1-9]\d*', v): row.append(int(v))
                else: row.append(v)
            ws.append(row)
        for row in ws.iter_rows(min_row=2, max_col=1):
            row[0].number_format = 'd-mmm-yy'
        ws.freeze_panes = 'A2'; bio = io.BytesIO(); wb.save(bio)
        return {'name': 'PRODUCTION_%s_%s.xlsx' % (month or 'ALL', datetime.date.today().isoformat()), 'b64': base64.b64encode(bio.getvalue()).decode(), 'rows': len(data)}

def find_ui():
    """The page file. The folder build keeps it as ui/index.html; the flat build packs it as ui/ui_index.html - accept both."""
    b = base_dir()
    for p in (os.path.join(b, 'ui', 'index.html'), os.path.join(b, 'ui', 'ui_index.html'), os.path.join(b, 'ui_index.html'), os.path.join(b, 'index.html')):
        if os.path.exists(p): return p
    return None

def make_server(db, cfg, scanner=None, rscanner=None):
    api = Api(db, cfg)
    class H(BaseHTTPRequestHandler):
        def log_message(self, *a): pass
        def _send(self, code, body, ctype):
            self.send_response(code); self.send_header('Content-Type', ctype); self.send_header('Content-Length', str(len(body))); self.send_header('Cache-Control', 'no-store'); self.end_headers(); self.wfile.write(body)
        def do_GET(self):
            try: self._get()
            except Exception as e:
                log.info('GET %s failed: %s', self.path, e)
                try: self._send(500, ('Error: %s' % e).encode('utf-8', 'ignore'), 'text/plain')
                except Exception: pass
        def _get(self):
            p = self.path.split('?')[0]
            if p in ('/', '/index.html'):
                ui = find_ui()
                if not ui:
                    log.info('page file not found under %s', base_dir()); return self._send(500, b'The page file is missing from the program (see log.txt).', 'text/plain')
                self._send(200, open(ui, 'rb').read(), 'text/html; charset=utf-8')
            elif p == '/status':
                s = dict(scanner.status) if scanner else {}
                if rscanner: s['recipes'] = rscanner.status
                self._send(200, json.dumps(s).encode(), 'application/json')
            elif p.startswith('/recipe/') and p.endswith('.jpg'):
                try:
                    import recipes
                    b = open(recipes.image_path(int(p[8:-4])), 'rb').read()
                    self.send_response(200); self.send_header('Content-Type', 'image/jpeg'); self.send_header('Content-Length', str(len(b)))
                    self.send_header('Cache-Control', 'public, max-age=86400'); self.end_headers(); self.wfile.write(b)
                except (ValueError, OSError): self._send(404, b'no image', 'text/plain')
            else: self._send(404, b'not found', 'text/plain')
        def do_POST(self):
            if self.path != '/api': return self._send(404, b'not found', 'text/plain')
            try:
                q = json.loads(self.rfile.read(int(self.headers.get('Content-Length', 0) or 0)) or b'{}')
                if q.get('fn') not in ('getConfig', 'getAllData', 'addRecord', 'backupSheet', 'backupAuto', 'importAdd', 'importUpdate', 'exportXlsx', 'getRecipes'): raise ValueError('Unknown function')
                out = {'ok': True, 'result': getattr(api, q['fn'])(*q.get('args', []))}
            except Exception as e:
                log.info('api error: %s', e); out = {'ok': False, 'error': str(e)}
            self._send(200, json.dumps(out).encode(), 'application/json')
    host = '0.0.0.0' if cfg['lan_access'] else '127.0.0.1'
    return ThreadingHTTPServer((host, int(cfg['port'])), H)


# ---------------------------------------------------------------- cloud: send this PC's production rows to the Google Sheet the phones read
def cloud_post(cfg, fn, args, timeout=180):
    import urllib.request
    req = urllib.request.Request(cfg['cloud_url'], data=json.dumps({'fn': fn, 'args': args}).encode('utf-8'), headers={'Content-Type': 'text/plain;charset=utf-8'})
    with urllib.request.urlopen(req, timeout=timeout) as r: j = json.loads(r.read().decode('utf-8'))
    if not j.get('ok'): raise RuntimeError(j.get('error') or 'cloud error')
    return j.get('result')

def decode(text):
    o = json.loads(text); n = o['n']; cols = []
    for c in o['c']:
        if 'v' in c: cols.append(c['v']); continue
        d, x = c['d'], c['x']
        if c.get('r'):
            a = []
            for i in range(0, len(x), 2): a += [d[x[i]]] * x[i + 1]
        else: a = [d[k] for k in x]
        cols.append(a)
    return [[cols[j][i] for j in range(len(cols))] for i in range(n)]

class CloudSync(threading.Thread):
    """Compares this PC's production database with the Google Sheet and sends what is new or changed (same matching as the Import tab)."""
    def __init__(self, db, cfg, on_change=None):
        super().__init__(daemon=True); self.db, self.cfg, self.on_change = db, cfg, on_change
        self.wake = threading.Event(); self.stop_flag = False; self.paused = False; self.dirty = True; self.last_full = 0
        self.status = {'state': 'off', 'message': 'Production sync to the cloud is not set up', 'last': ''}
    def _set(self, **kw):
        self.status.update(kw)
        if self.on_change:
            try: self.on_change(self.status)
            except Exception: pass
    def trigger(self): self.dirty = True; self.wake.set()
    def pause(self, p): self.paused = p; self._set(state='paused' if p else 'idle', message='Cloud sync paused' if p else 'Cloud sync resumed'); self.wake.set()
    def _pass(self):
        pin = self.cfg.get('cloud_pin', '')
        cloud = decode(cloud_post(self.cfg, 'getAllData', [True])); cmap = {}
        for r in cloud: cmap.setdefault(sig(r), []).append(r)
        adds, ups = [], []
        for r in self.db.all_rows():
            m = cmap.get(sig(r))
            if m is None: adds.append(r[:16])
            elif len(m) == 1 and any(r[i] != '' and r[i] != m[0][i] for i in range(16)): ups.append(r[:16])
        for i in range(0, len(adds), 500):
            self._set(state='syncing', message='Cloud sync: sending new rows %d of %d' % (min(i + 500, len(adds)), len(adds)))
            cloud_post(self.cfg, 'importAdd', [adds[i:i + 500], pin])
        for i in range(0, len(ups), 1000): cloud_post(self.cfg, 'importUpdate', [ups[i:i + 1000], pin])
        return len(adds), len(ups)
    def run(self):
        self.wake.wait(15); self.wake.clear()                              # let the first file scan finish
        while not self.stop_flag:
            delay = int(self.cfg.get('cloud_sync_seconds', 300))
            if self.paused: pass
            elif not self.cfg.get('cloud_url'): self._set(state='off', message='Production sync to the cloud is not set up')
            elif self.dirty or time.time() - self.last_full > 3600:
                try:
                    a, u = self._pass(); self.dirty = False; self.last_full = time.time(); t = datetime.datetime.now().strftime('%H:%M:%S')
                    self._set(state='idle', last=t, message='Cloud sync %s: %s' % (t, ('+%d new rows, %d updated' % (a, u)) if a or u else 'Google Sheet is up to date'))
                    if a or u: log.info('cloud sync: +%d rows, %d updated', a, u)
                except Exception as e:
                    log.info('cloud sync problem: %s', e); self._set(state='error', message='Cloud sync problem: %s (retrying)' % str(e)[:70]); delay = 120
            self.wake.wait(delay); self.wake.clear()
