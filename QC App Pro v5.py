# -*- coding: utf-8 -*-
"""
EXCELLAWY QC APP - FINAL VERSION
QC Abdelruhman Sayed - Strawberry Freezing Station
Single file, Python + Kivy only, for Pydroid 3 (Android), offline.
Libraries used: kivy, openpyxl, fpdf2, PIL, os, datetime, re, glob, collections
Install once in Pydroid 3 (Pip): kivy, openpyxl, fpdf2, pillow
"""
import os
import re
import glob
import datetime
import collections

from kivy.app import App
from kivy.clock import Clock
from kivy.core.window import Window
from kivy.core.clipboard import Clipboard
from kivy.metrics import dp, sp
from kivy.resources import resource_find
from kivy.vector import Vector
from kivy.graphics import Color, RoundedRectangle, Rectangle, Line
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.spinner import Spinner
from kivy.uix.popup import Popup
from kivy.uix.widget import Widget
from kivy.uix.image import Image as KImage
from kivy.uix.filechooser import FileChooserListView
from kivy.uix.screenmanager import ScreenManager, Screen, NoTransition

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from fpdf import FPDF
from PIL import Image, ImageDraw, ImageFont, ImageOps

# ============================================================ CONSTANTS
DEFECTS = ['Leaf', 'Insect', 'Decay', 'Over Ripe', 'Dry Bumps', 'Colour Out',
           'Size Variety', 'Plastic Bites', 'Mold', 'Foreign Bodies']
LABELS = dict((d, d) for d in DEFECTS)
LABELS['Size Variety'] = 'Size Variety<20mm'
FARMS = ['F%d' % i for i in range(1, 17)]
MINP, MAXP = 3, 7
SIGN = 'Signature:- QC Abdelruhman Sayed'
SIGN_NAME = 'QC Abdelruhman Sayed'

AREAS = {
    'R': dict(name='Receiving', db='Raw Material Database', xl='Raw_Material_Database.xlsx',
              ph='Receiving_Photos', daily=u'التقرير اليومي للإستلامات',
              dfile='Daily_Receiving', title='Daily Receiving Report',
              first='Car no', second='Car num'),
    'P': dict(name='Packing', db='Final Product Database', xl='Final_Product_Database.xlsx',
              ph='Final_Product_Photos', daily='Daily Final Product',
              dfile='Daily_Final_Product', title='Daily Final Product',
              first='Sample no', second='Product'),
    'H': dict(name='Holding', db='Holding Database', xl='Hold_Release_Database.xlsx',
              ph='Holding_Photos', daily='Daily Holding Report',
              dfile='Daily_Holding', title='Daily Holding Report',
              first='Pallet', second='Farm'),
}

PCOL = [(67, 160, 71), (121, 85, 72), (198, 40, 40), (244, 81, 30), (255, 179, 0),
        (142, 36, 170), (0, 137, 167), (96, 125, 139), (0, 105, 92), (63, 81, 181)]


def hexc(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)) + (1,)


C_BG = hexc('F5F7FA')
DARK = hexc('212121')
GREY = hexc('616161')
GREEN = hexc('2E7D32')
BLUE = hexc('1565C0')
RED = hexc('C62828')
TEAL = hexc('00695C')
ORANGE = hexc('EF6C00')
LGREY = hexc('BDBDBD')
SLATE = hexc('546E7A')
WHITE = (1, 1, 1, 1)
BOLD = resource_find('data/fonts/Roboto-Bold.ttf') or 'Roboto'


def _base():
    for b in ('/storage/emulated/0', '/sdcard'):
        if os.path.isdir(b):
            p = os.path.join(b, 'Excellawy')
            try:
                os.makedirs(p, exist_ok=True)
                return p
            except Exception:
                pass
    p = os.path.join(os.getcwd(), 'Excellawy')
    os.makedirs(p, exist_ok=True)
    return p


BASE = _base()
TMP = os.path.join(BASE, '_tmp')


def ensure(p):
    os.makedirs(p, exist_ok=True)
    return p


def sub(*parts):
    return ensure(os.path.join(BASE, *parts))


def xl_path(a):
    return os.path.join(BASE, AREAS[a]['db'], AREAS[a]['xl'])


# ============================================================ HELPERS
def today():
    return datetime.date.today().strftime('%d/%m/%Y')


def norm_date(s):
    s = (s or '').strip()
    m = (re.match(r'^(\d{1,2})[\s\-/_.](\d{1,2})[\s\-/_.](\d{4})$', s) or
         re.match(r'^(\d{2})(\d{2})(\d{4})$', s))
    if not m:
        return None
    try:
        d = datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None
    return d.strftime('%d/%m/%Y')


def dcode(ds):
    return ds.replace('/', '')


def dsort(ds):
    return ds[6:] + ds[3:5] + ds[:2]


def num(t):
    try:
        return float(str(t).strip().replace(',', '.'))
    except Exception:
        return 0.0


def txt_id(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def fg(v):
    s = ('%.2f' % v).rstrip('0').rstrip('.')
    return s or '0'


def pc(v):
    return '%.1f%%' % v


def safe(s):
    return str(s).encode('latin-1', 'replace').decode('latin-1')


# ============================================================ CALCULATIONS
def dist_round(vals, T=None):
    """Round to 1 decimal so the parts ALWAYS add up to the total (T in tenths if forced)."""
    n = len(vals)
    if T is None:
        T = int(sum(vals) * 10 + 0.5 + 1e-9)
    base = [int(v * 10 + 1e-9) for v in vals]
    rem = T - sum(base)
    order = sorted(range(n), key=lambda i: -(vals[i] * 10 - base[i]))
    for i in order[:max(rem, 0)]:
        base[i] += 1
    return [b / 10.0 for b in base], T / 10.0


def calc_pack(rec):
    """Packing: Sample (g) + Total Defect (g) typed; defect pieces typed per defect.
    Total % is cut (not rounded up) to 1 decimal: 295 / 10000 = 2.9 %."""
    ts = rec['samples'][0]
    tdg = rec.get('tdg', 0.0)
    pcs = rec.get('pcs', {})
    tp = sum(pcs.get(d, 0.0) for d in DEFECTS)
    tex = tdg / ts * 100.0 if ts > 0 else 0.0
    T10 = int(tex * 10 + 1e-9)
    if tp > 0:
        ex = [tex * pcs.get(d, 0.0) / tp for d in DEFECTS]
        rd, _ = dist_round(ex, T10)
    else:
        ex, rd = [0.0] * 10, [0.0] * 10
    aw = tdg / tp if tp > 0 else 0.0
    dt = dict((d, (tdg * pcs.get(d, 0.0) / tp) if tp > 0 else 0.0) for d in DEFECTS)
    return {'ts': ts, 'dt': dt, 'pp': [tdg], 'tdg': tdg, 'ex': ex, 'tex': tex,
            'pct': dict(zip(DEFECTS, rd)), 'tot': T10 / 10.0, 'acc': round(100.0 - T10 / 10.0, 1),
            'tp': tp, 'aw': aw, 'p1k': 1000.0 / aw if aw > 0 else 0.0}


def calc(area, rec):
    if area == 'P':
        return calc_pack(rec)
    n = rec['n']
    ts = sum(rec['samples'][:n])
    dt = dict((d, sum(rec['def'][d][:n])) for d in DEFECTS)
    pp = [sum(rec['def'][d][i] for d in DEFECTS) for i in range(n)]
    tdg = sum(pp)
    ex = [dt[d] / ts * 100.0 for d in DEFECTS] if ts > 0 else [0.0] * 10
    rd, T = dist_round(ex)
    c = {'ts': ts, 'dt': dt, 'pp': pp, 'tdg': tdg, 'ex': ex,
         'pct': dict(zip(DEFECTS, rd)), 'tot': T, 'acc': round(100.0 - T, 1)}
    if area == 'P':
        tp = sum(rec.get('pcs', {}).get(d, 0.0) for d in DEFECTS)
        aw = tdg / tp if tp > 0 else 0.0
        c['tp'] = tp
        c['aw'] = aw
        c['p1k'] = 1000.0 / aw if aw > 0 else 0.0
    return c


def agg(recs, trunc=False):
    if not recs:
        return None
    n = len(recs)
    if trunc:
        tex = sum(r['c']['tex'] for r in recs) / n
        T10 = int(tex * 10 + 1e-9)
        ex = [sum(r['c']['ex'][i] for r in recs) / n for i in range(10)]
        rd, _ = dist_round(ex, T10) if sum(ex) > 0 else ([0.0] * 10, 0)
        T = T10 / 10.0
        return {'pct': dict(zip(DEFECTS, rd)), 'tot': T, 'acc': round(100.0 - T, 1), 'n': n, 'ex': ex}
    ex = [sum(r['c']['ex'][i] for r in recs) / n for i in range(10)]
    rd, T = dist_round(ex)
    return {'pct': dict(zip(DEFECTS, rd)), 'tot': T, 'acc': round(100.0 - T, 1),
            'n': n, 'ex': ex}


# ============================================================ EXCEL LAYOUT
def det_headers(a):
    if a == 'P':
        return (['Date', 'Sample no', 'Product', 'Notes', 'Sample (g)', 'Total Defect (g)', 'Total Defects %'] +
                [d + ' %' for d in DEFECTS] + ['Pcs ' + d for d in DEFECTS] +
                ['Total Pcs', 'Avg wt per piece g', 'Pcs in 1000g'])
    h = ['Date', 'Car no.', 'Car num'] if a == 'R' else ['Date', 'Sample no', 'Product', 'Notes']
    h += ['Sample %d' % i for i in range(1, 8)] + ['Total Sample']
    for d in DEFECTS:
        h += ['%s %d' % (d, i) for i in range(1, 8)] + ['Total ' + d]
    h += ['Total Defect g %d' % i for i in range(1, 8)] + ['Total Defects g', 'Total Defects %']
    h += [d + ' %' for d in DEFECTS]
    if a == 'P':
        h += ['Pcs ' + d for d in DEFECTS] + ['Total Pcs', 'Avg wt per piece g', 'Pcs in 1000g']
    return h


def sum_headers(a):
    first = ['Date', 'Car no', 'Car num'] if a == 'R' else ['Date', 'Sample no', 'Product']
    return first + ['Total Defects %'] + [d + ' %' for d in DEFECTS]


def avg_headers():
    return ['Date', 'Total Defects %'] + [d + ' %' for d in DEFECTS]


HOLD_HEAD = ['Date', 'Pallet Number', 'Farm no', 'Batch no', 'Product no', 'Quantity ctn',
             'Status', 'Reason', 'QC Signature']


def det_row(a, rec):
    c = rec['c']
    if a == 'P':
        return ([rec['date'], rec['no'], rec.get('product', ''), rec.get('notes', ''), c['ts'], c['tdg'], c['tot']] +
                [c['pct'][d] for d in DEFECTS] + [rec['pcs'][d] for d in DEFECTS] +
                [c['tp'], round(c['aw'], 2), round(c['p1k'], 1)])
    n = rec['n']
    r = [rec['date'], rec['no']]
    r += [rec.get('num', '')] if a == 'R' else [rec.get('product', ''), rec.get('notes', '')]

    def pad(L):
        return [(L[i] if i < n else None) for i in range(7)]
    r += pad(rec['samples']) + [c['ts']]
    for d in DEFECTS:
        r += pad(rec['def'][d]) + [c['dt'][d]]
    r += pad(c['pp']) + [c['tdg'], c['tot']] + [c['pct'][d] for d in DEFECTS]
    if a == 'P':
        r += [rec['pcs'][d] for d in DEFECTS] + [c['tp'], round(c['aw'], 2), round(c['p1k'], 1)]
    return r


def rec_from_row(a, h, row):
    def g(k):
        i = h.get(k)
        return row[i] if i is not None and i < len(row) else None
    ds = g('Date')
    if isinstance(ds, (datetime.datetime, datetime.date)):
        ds = ds.strftime('%d/%m/%Y')
    ds = norm_date(str(ds)) if ds else None
    if not ds:
        return None
    try:
        no = int(g('Car no.') if a == 'R' else g('Sample no'))
    except Exception:
        return None
    if a == 'P':
        if 'Sample (g)' in h:
            sg, tg = num(g('Sample (g)')), num(g('Total Defect (g)'))
        else:       # old layout
            sg = sum(num(g('Sample %d' % i)) for i in range(1, 8))
            tg = num(g('Total Defects g'))
        return {'date': ds, 'no': no, 'n': 1, 'samples': [sg], 'def': dict((d, [0.0]) for d in DEFECTS),
                'tdg': tg, 'product': str(g('Product') or 'Strawberry'), 'notes': str(g('Notes') or ''),
                'pcs': dict((d, num(g('Pcs ' + d))) for d in DEFECTS)}
    S_ = []
    for i in range(1, 8):
        v = g('Sample %d' % i)
        if v in (None, ''):
            break
        S_.append(num(v))
    n = min(MAXP, max(MINP, len(S_)))
    S_ += [0.0] * (n - len(S_))
    rec = {'date': ds, 'no': no, 'n': n, 'samples': S_[:n], 'def': {}}
    for d in DEFECTS:
        vals = [num(g('%s %d' % (d, i))) for i in range(1, n + 1)]
        rec['def'][d] = vals
    if a == 'R':
        rec['num'] = txt_id(g('Car num'))
    else:
        rec['product'] = str(g('Product') or 'Strawberry')
        rec['notes'] = str(g('Notes') or '')
        rec['pcs'] = dict((d, num(g('Pcs ' + d))) for d in DEFECTS)
    return rec


# ============================================================ PHOTO NAME PARSING
CODES = {
    'l': 'Leaf', 'leaf': 'Leaf',
    'i': 'Insect', 'insect': 'Insect',
    'd': 'Decay', 'decay': 'Decay',
    'o': 'Over Ripe', 'overripe': 'Over Ripe', 'ripe': 'Over Ripe',
    'dr': 'Dry Bumps', 'drybumps': 'Dry Bumps', 'drybump': 'Dry Bumps',
    'c': 'Colour Out', 'colour': 'Colour Out', 'colourout': 'Colour Out',
    'color': 'Colour Out', 'colorout': 'Colour Out',
    's': 'Size Variety', 'sizevariety': 'Size Variety', 'size': 'Size Variety',
    'sizevarietymm': 'Size Variety',
    'p': 'Plastic Bites', 'plasticbites': 'Plastic Bites', 'plastic': 'Plastic Bites',
    'm': 'Mold', 'mold': 'Mold', 'mould': 'Mold',
    'f': 'Foreign Bodies', 'foreignbodies': 'Foreign Bodies', 'foreign': 'Foreign Bodies',
}


def parse_photo(fn, path, area):
    """Return key: (Defect, 'F1', 'DD/MM/YYYY') or for Holding ('Pallet', pallet, date)."""
    stem = os.path.splitext(fn)[0]
    m = (re.search(r'(?<!\d)(\d{1,2})[\s\-/_.](\d{1,2})[\s\-/_.](\d{4})(?!\d)', stem) or
         re.search(r'(?<!\d)(\d{2})(\d{2})(\d{4})(?!\d)', stem) or
         re.search(r'(?<!\d)(\d{1,2})[\s\-/_.](\d{1,2})[\s\-/_.](\d{2})(?!\d)', stem) or
         re.search(r'(?<!\d)(\d{2})(\d{2})(\d{2})(?!\d)', stem))
    ds = None
    rest = stem
    if m:
        dd, mo, yy = m.groups()
        if len(yy) == 2:
            yy = '20' + yy
        ds = norm_date('%s/%s/%s' % (dd, mo, yy))
        if ds:
            rest = stem[:m.start()] + ' ' + stem[m.end():]
    if not ds:
        try:
            ds = datetime.date.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y')
        except Exception:
            return None
    toks = [t for t in re.split(r'[\s_\-/.]+', rest.lower()) if t]
    if area == 'H':
        toks = [t for t in toks if t != 'pallet']
        pal = re.sub(r'[^a-z0-9]', '', ''.join(toks))
        return ('Pallet', pal, ds) if pal else None
    farm = None
    for i in range(len(toks) - 1, -1, -1):
        mm = re.match(r'^f(\d{1,2})$', toks[i])
        if mm and 1 <= int(mm.group(1)) <= 16:
            farm = 'F%d' % int(mm.group(1))
            toks.pop(i)
            break
    joined = ''.join(toks)
    if farm is None:
        mm = re.search(r'f(\d{1,2})', joined)
        if mm and 1 <= int(mm.group(1)) <= 16:
            farm = 'F%d' % int(mm.group(1))
            joined = joined[:mm.start()] + joined[mm.end():]
    key = re.sub(r'[^a-z]', '', joined)
    dname = CODES.get(key)
    if not dname or not farm:
        return None
    return (dname, farm, ds)


SRC_NAMES = {'R': 'farmsphotos', 'P': 'finalproductphotos', 'H': 'holdingphotos'}
SETF = os.path.join(BASE, 'folders.txt')
CUSTOM = {}


def load_custom():
    try:
        with open(SETF, encoding='utf-8') as f:
            for ln in f:
                if '|' in ln:
                    k, v = ln.rstrip('\n').split('|', 1)
                    CUSTOM[k] = v
    except Exception:
        pass


def save_custom():
    try:
        with open(SETF, 'w', encoding='utf-8') as f:
            for k, v in CUSTOM.items():
                f.write('%s|%s\n' % (k, v))
    except Exception:
        pass


def photo_dirs(a):
    """All folders photos are pulled from: app folder + 'Farms_Photos' / 'Final product Photos'
    (found by name in phone storage, DCIM, Pictures, Download, Documents) + folder chosen by user."""
    out = [os.path.join(BASE, AREAS[a]['ph'])]
    if CUSTOM.get(a) and os.path.isdir(CUSTOM[a]):
        out.append(CUSTOM[a])
    want = SRC_NAMES[a]
    for r in (BASE, '/storage/emulated/0', '/sdcard', '/storage/emulated/0/DCIM',
              '/storage/emulated/0/Pictures', '/storage/emulated/0/Download',
              '/storage/emulated/0/Documents'):
        try:
            names = os.listdir(r)
        except Exception:
            continue
        for n in names:
            p = os.path.join(r, n)
            if re.sub(r'[^a-z]', '', n.lower()) == want and os.path.isdir(p) and p not in out:
                out.append(p)
    return out


def clean_pallet(p):
    return re.sub(r'[^a-z0-9]', '', p.lower())


# ============================================================ STORE (memory + Excel)
class Store(object):
    def __init__(self):
        self.d = dict((a, dict((f, {}) for f in FARMS)) for a in 'RP')  # d[a][farm][date][no]=rec
        self.hold = {}   # (date, pallet_lower) -> row dict
        self.wb = {'R': None, 'P': None, 'H': None}
        self.block = {'R': False, 'P': False, 'H': False}
        self.ph = {'R': {}, 'P': {}, 'H': {}}
        self.skipped = {'R': [], 'P': [], 'H': []}
        self.dirs = {'R': [], 'P': [], 'H': []}
        self.dirty = {'R': set(), 'P': set(), 'H': False}
        self.ev = None

    # ---- data access
    def cars(self, a, f, ds):
        return [r for _, r in sorted(self.d[a][f].get(ds, {}).items())]

    def next_no(self, a, f, ds):
        m = self.d[a][f].get(ds)
        return (max(m) + 1) if m else 1

    def put(self, a, f, rec):
        self.d[a][f].setdefault(rec['date'], {})[rec['no']] = rec
        self.mark(a, f)

    def delete(self, a, f, ds, no):
        m = self.d[a][f].get(ds)
        if m and no in m:
            del m[no]
            if not m:
                del self.d[a][f][ds]
            self.mark(a, f)
            return True
        return False

    def mark(self, a, f=None):
        if a == 'H':
            self.dirty['H'] = True
        else:
            self.dirty[a].add(f)
        if self.ev:
            self.ev.cancel()
        self.ev = Clock.schedule_once(self.flush, 0.5)

    # ---- loading (ONCE at startup)
    def load_all(self):
        errs = []
        for a in 'RP':
            p = xl_path(a)
            if not os.path.isfile(p):
                continue
            try:
                wb = load_workbook(p)
                self.wb[a] = wb
                for f in FARMS:
                    if f not in wb.sheetnames:
                        continue
                    it = wb[f].iter_rows(values_only=True)
                    hd = next(it, None)
                    if not hd:
                        continue
                    h = dict((str(n), i) for i, n in enumerate(hd) if n is not None)
                    for row in it:
                        rec = rec_from_row(a, h, row)
                        if rec:
                            rec['c'] = calc(a, rec)
                            self.d[a][f].setdefault(rec['date'], {})[rec['no']] = rec
            except Exception as e:
                self.block[a] = True
                errs.append('%s Excel could not be read: %s' % (AREAS[a]['name'], e))
        p = xl_path('H')
        if os.path.isfile(p):
            try:
                wb = load_workbook(p)
                self.wb['H'] = wb
                if 'Hold_Release' in wb.sheetnames:
                    it = wb['Hold_Release'].iter_rows(values_only=True)
                    next(it, None)
                    for row in it:
                        if not row or not row[0] or not row[1]:
                            continue
                        ds = row[0]
                        if isinstance(ds, (datetime.datetime, datetime.date)):
                            ds = ds.strftime('%d/%m/%Y')
                        ds = norm_date(str(ds))
                        if not ds:
                            continue
                        r = list(row) + [None] * 9
                        pal = txt_id(r[1])
                        self.hold[(ds, pal.lower())] = {
                            'date': ds, 'pallet': pal, 'farm': str(r[2] or 'F1'),
                            'batch': str(r[3] or ''), 'product': str(r[4] or ''),
                            'qty': num(r[5]), 'status': 'Release' if str(r[6]).lower().startswith('rel') else 'Hold',
                            'reason': str(r[7] or ''), 'sig': str(r[8] or '')}
            except Exception as e:
                self.block['H'] = True
                errs.append('Holding Excel could not be read: %s' % e)
        for a in 'RPH':
            self.scan(a)
        return errs

    # ---- photos
    def scan(self, a):
        idx = {}
        self.skipped[a] = []
        self.dirs[a] = photo_dirs(a)
        for folder in self.dirs[a]:
            for p in glob.glob(os.path.join(folder, '*')):
                if not p.lower().endswith(('.jpg', '.jpeg', '.png', '.webp')):
                    continue
                k = parse_photo(os.path.basename(p), p, a)
                if not k:
                    self.skipped[a].append(os.path.basename(p))
                    continue
                try:
                    mt = os.path.getmtime(p)
                except Exception:
                    mt = 0
                if k not in idx or mt > idx[k][1]:
                    idx[k] = (p, mt)
        self.ph[a] = dict((k, v[0]) for k, v in idx.items())

    # ---- saving
    def _new_wb(self, a):
        wb = Workbook()
        wb.remove(wb.active)
        if a == 'H':
            ws = wb.create_sheet('Hold_Release')
            ws.append(HOLD_HEAD)
            for c in ws[1]:
                c.font = Font(bold=True)
            return wb
        for f in FARMS:
            for name, head in ((f, det_headers(a)), (f + '_Summary', sum_headers(a)),
                               (f + '_AVG', avg_headers())):
                ws = wb.create_sheet(name)
                ws.append(head)
                for c in ws[1]:
                    c.font = Font(bold=True)
        return wb

    def _clear(self, ws):
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)

    def _write_farm(self, a, f):
        wb = self.wb[a]
        recs = []
        for ds in sorted(self.d[a][f], key=dsort):
            for no in sorted(self.d[a][f][ds]):
                recs.append(self.d[a][f][ds][no])
        ws = wb[f]
        hd = det_headers(a)
        cur = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        if cur != hd:
            ws.delete_rows(1, ws.max_row)
            ws.append(hd)
            for c in ws[1]:
                c.font = Font(bold=True)
        self._clear(ws)
        for r in recs:
            ws.append(det_row(a, r))
        ws = wb[f + '_Summary']
        self._clear(ws)
        for r in recs:
            c = r['c']
            second = [r.get('num', '')] if a == 'R' else [r.get('product', '')]
            ws.append([r['date'], r['no']] + second + [c['tot']] + [c['pct'][d] for d in DEFECTS])
        ws = wb[f + '_AVG']
        self._clear(ws)
        for ds in sorted(self.d[a][f], key=dsort):
            ag = agg(self.cars(a, f, ds), a == 'P')
            ws.append([ds, ag['tot']] + [ag['pct'][d] for d in DEFECTS])

    def _write_hold(self):
        wb = self.wb['H']
        ws = wb['Hold_Release']
        self._clear(ws)
        for k in sorted(self.hold, key=lambda k: (dsort(k[0]), k[1])):
            r = self.hold[k]
            ws.append([r['date'], r['pallet'], r['farm'], r['batch'], r['product'], r['qty'],
                       r['status'], r['reason'], r['sig']])

    def flush(self, *a):
        self.ev = None
        try:
            for ar in 'RP':
                if self.dirty[ar]:
                    if self.block[ar]:
                        raise RuntimeError('Excel is locked (could not be read at startup). Restart app.')
                    if self.wb[ar] is None:
                        sub(AREAS[ar]['db'])
                        self.wb[ar] = self._new_wb(ar)
                    for f in sorted(self.dirty[ar]):
                        self._write_farm(ar, f)
                    self.wb[ar].save(xl_path(ar))
                    self.dirty[ar] = set()
            if self.dirty['H']:
                if self.block['H']:
                    raise RuntimeError('Holding Excel is locked. Restart app.')
                if self.wb['H'] is None:
                    sub(AREAS['H']['db'])
                    self.wb['H'] = self._new_wb('H')
                self._write_hold()
                self.wb['H'].save(xl_path('H'))
                self.dirty['H'] = False
        except Exception as e:
            msgbox('Excel Error', 'Could not save Excel:\n%s\nClose the file if it is open elsewhere, then save again.' % e)


S = Store()
APP = None


# ============================================================ UI WIDGETS
class RB(Button):
    """Rounded button, text always inside the button."""

    def __init__(self, text='', bg=TEAL, fs=16, h=55, fg=WHITE, **kw):
        kw.setdefault('size_hint_y', None)
        kw.setdefault('height', dp(h))
        super(RB, self).__init__(text=text, background_normal='', background_down='',
                                 background_color=(0, 0, 0, 0), color=fg, bold=True,
                                 font_size=sp(fs), halign='center', valign='middle',
                                 shorten=False, **kw)
        self._bg = bg
        with self.canvas.before:
            self._col = Color(*bg)
            self._rr = RoundedRectangle(pos=self.pos, size=self.size, radius=[dp(12)])
        self.bind(pos=self._upd, size=self._upd)
        self.text_size = (max(self.width - dp(20), 10), max(self.height - dp(8), 10))

    def _upd(self, *a):
        self._rr.pos = self.pos
        self._rr.size = self.size
        self.text_size = (max(self.width - dp(20), 10), max(self.height - dp(8), 10))

    def set_bg(self, c, fg=None):
        self._bg = c
        self._col.rgba = c
        if fg:
            self.color = fg

    def on_state(self, w, v):
        if hasattr(self, '_col'):
            self._col.rgba = (tuple(x * 0.75 for x in self._bg[:3]) + (1,)) if v == 'down' else self._bg


class AL(Label):
    """Auto-height wrapped bold label."""

    def __init__(self, text='', fs=16, color=DARK, halign='left', **kw):
        super(AL, self).__init__(text=text, font_size=sp(fs), bold=True, color=color,
                                 halign=halign, valign='middle', size_hint_y=None, **kw)
        self.bind(width=lambda i, w: setattr(i, 'text_size', (w, None)))
        self.bind(texture_size=lambda i, ts: setattr(i, 'height', ts[1] + dp(10)))


class CL(Label):
    """Fixed-size bold label (text wraps inside its box)."""

    def __init__(self, text='', fs=15, color=DARK, halign='left', **kw):
        super(CL, self).__init__(text=text, font_size=sp(fs), bold=True, color=color,
                                 halign=halign, valign='middle', **kw)
        self.bind(size=lambda i, v: setattr(i, 'text_size', v))


class TI(TextInput):
    def __init__(self, kind='num', text='', **kw):
        extra = {}
        if kind == 'num':
            extra = dict(input_filter='float', input_type='number')
        elif kind == 'int':
            extra = dict(input_filter='int', input_type='number')
        elif kind == 'date':
            extra = dict(input_type='datetime')
        kw.setdefault('size_hint_y', None)
        kw.setdefault('height', dp(50))
        super(TI, self).__init__(text=text, multiline=False, font_size=sp(16), font_name=BOLD,
                                 background_normal='', background_active='',
                                 background_color=WHITE, foreground_color=DARK,
                                 cursor_color=TEAL, halign='center',
                                 padding=[dp(4), dp(13), dp(4), dp(10)], write_tab=False,
                                 **dict(extra, **kw))
        with self.canvas.after:
            Color(0.7, 0.7, 0.7, 1)
            self._ln = Line(rectangle=(self.x, self.y, self.width, self.height), width=1)
        self.bind(pos=self._upd, size=self._upd)

    def _upd(self, *a):
        self._ln.rectangle = (self.x, self.y, self.width, self.height)


class Card(BoxLayout):
    def __init__(self, **kw):
        kw.setdefault('orientation', 'vertical')
        kw.setdefault('size_hint_y', None)
        kw.setdefault('padding', dp(8))
        kw.setdefault('spacing', dp(6))
        super(Card, self).__init__(**kw)
        with self.canvas.before:
            Color(1, 1, 1, 1)
            self._r = RoundedRectangle(pos=self.pos, size=self.size, radius=[dp(10)])
        self.bind(pos=self._upd, size=self._upd)
        self.bind(minimum_height=self.setter('height'))

    def _upd(self, *a):
        self._r.pos = self.pos
        self._r.size = self.size


def spacer(w=1):
    return Widget(size_hint_y=w)


def mk_spinner(text, values, bg=TEAL, **kw):
    kw.setdefault('size_hint_y', None)
    kw.setdefault('height', dp(50))
    return Spinner(text=text, values=values, font_size=sp(16), bold=True,
                   background_normal='', background_color=bg, color=WHITE, **kw)


def field_row(label, widget, ratio=0.38):
    r = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(6))
    r.add_widget(CL(label, size_hint_x=ratio))
    r.add_widget(widget)
    return r


def scroll_col(pad=10):
    sv = ScrollView(do_scroll_x=False, bar_width=dp(4))
    box = BoxLayout(orientation='vertical', size_hint_y=None, spacing=dp(8),
                    padding=[dp(pad), dp(6), dp(pad), dp(12)])
    box.bind(minimum_height=box.setter('height'))
    sv.add_widget(box)
    return sv, box


def top_bar(title_widget_holder, back=True):
    bar = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
    if back:
        bar.add_widget(RB('Back', bg=SLATE, size_hint_x=None, width=dp(90),
                          on_release=lambda *a: APP.back()))
    t = AL('', fs=18, pos_hint={'center_y': .5})
    bar.add_widget(t)
    return bar, t


# ---- popups
def popup(title, content, h=None, w=0.92):
    kw = dict(title=title, content=content, auto_dismiss=False)
    if h:
        kw.update(size_hint=(w, None), height=dp(h))
    else:
        kw.update(size_hint=(w, 0.85))
    p = Popup(**kw)
    p.open()
    return p


def toast(msg, t=1.4):
    p = Popup(title='', separator_height=0, auto_dismiss=True, size_hint=(0.85, None),
              height=dp(110), content=AL(msg, fs=16, halign='center', color=WHITE))
    p.open()
    Clock.schedule_once(lambda dt: p.dismiss(), t)


def disp(s):
    """Arabic folder names show as empty squares in the default font - show them as (Arabic)."""
    return re.sub(r'[^\x00-\x7f]+', '(Arabic)', str(s))


def msgbox(title, msg):
    box = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(8))
    box.add_widget(AL(disp(msg), fs=16, color=WHITE))
    box.add_widget(Widget())
    p = popup(title, box, h=300)
    box.add_widget(RB('OK', bg=TEAL, on_release=lambda *a: p.dismiss()))


def confirm(msg, yes_cb):
    box = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(8))
    box.add_widget(AL(msg, fs=16, halign='center', color=WHITE))
    row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(10))
    box.add_widget(row)
    p = popup('Confirm', box, h=250)

    def y(*a):
        p.dismiss()
        yes_cb()
    row.add_widget(RB('Yes', bg=RED, on_release=y))
    row.add_widget(RB('No', bg=SLATE, on_release=lambda *a: p.dismiss()))


def pop_list(title, items):
    """items: list of (text, callback)."""
    box = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(6))
    sv = ScrollView(do_scroll_x=False)
    g = GridLayout(cols=1, size_hint_y=None, spacing=dp(8))
    g.bind(minimum_height=g.setter('height'))
    sv.add_widget(g)
    box.add_widget(sv)
    p = popup(title, box)

    def mk(cb):
        def f(*a):
            p.dismiss()
            cb()
        return f
    for t, cb in items:
        g.add_widget(RB(t, bg=TEAL, h=60, on_release=mk(cb)))
    box.add_widget(RB('Close', bg=SLATE, on_release=lambda *a: p.dismiss()))
    return p


def ask_date(cb):
    box = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(8))
    box.add_widget(AL('Enter date (DD/MM/YYYY)', fs=16, color=WHITE))
    ti = TI('date', text=today())
    box.add_widget(ti)
    p = popup('Date', box, h=260)
    row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(10))
    box.add_widget(row)

    def ok(*a):
        d = norm_date(ti.text)
        if not d:
            toast('Wrong date')
            return
        p.dismiss()
        cb(d)
    row.add_widget(RB('OK', bg=GREEN, on_release=ok))
    row.add_widget(RB('Cancel', bg=SLATE, on_release=lambda *a: p.dismiss()))


def chunk_fill(box, items, builder, holder, n=5, done=None):
    """Build widgets a few at a time (keeps UI smooth)."""
    tok = object()
    holder.tok = tok
    items = list(items)

    def step(dt):
        if holder.tok is not tok:
            return
        for it in items[:n]:
            box.add_widget(builder(it))
        del items[:n]
        if items:
            Clock.schedule_once(step, 0)
        elif done:
            done()
    step(0)


class Holder(object):
    tok = None


_tc = [0]


def make_thumb(p, px=800):
    try:
        im = ImageOps.exif_transpose(Image.open(p)).convert('RGB')
        im.thumbnail((px, px))
        ensure(TMP)
        _tc[0] += 1
        t = os.path.join(TMP, 'v%d.jpg' % _tc[0])
        im.save(t, 'JPEG', quality=82)
        return t
    except Exception:
        return ''


def clean_thumbs():
    for t in glob.glob(os.path.join(TMP, 'v*.jpg')):
        try:
            os.remove(t)
        except Exception:
            pass


def rotate_file(p):
    """Rotate the photo file EXACTLY 90 deg clockwise (file date is kept)."""
    try:
        st = os.stat(p)
        im = ImageOps.exif_transpose(Image.open(p)).convert('RGB')
        im = im.rotate(-90, expand=True)
        im.save(p, quality=90)
        os.utime(p, (st.st_atime, st.st_mtime))
        return True
    except Exception as e:
        msgbox('Photo Error', str(e))
        return False


class PullPop(object):
    """Pull Photos: finds photos by name code (+ date), previews them, rotate 90."""

    def __init__(self, area, date, farm=None):
        self.area, self.date, self.farm = area, date, farm
        S.scan(area)
        order = dict((d, i) for i, d in enumerate(DEFECTS))
        keys = [k for k in S.ph[area] if k[2] == date and (farm is None or k[1] == farm)]
        keys.sort(key=lambda k: (int(k[1][1:]), order[k[0]]))
        box = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(6))
        box.add_widget(AL('%s | %s | %s : %d photos' % (AREAS[area]['name'], farm or 'All farms', date, len(keys)), fs=16, color=WHITE))
        info = 'Folders: ' + ' , '.join(os.path.basename(d) for d in S.dirs[area])
        if S.skipped[area]:
            info += '\nName not recognized: %d file(s), e.g. %s' % (len(S.skipped[area]), S.skipped[area][0])
        box.add_widget(AL(info, fs=13, color=(0.85, 0.85, 0.85, 1)))
        sv, self.grid = scroll_col(0)
        box.add_widget(sv)
        row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        row.add_widget(RB('Choose Folder', bg=BLUE, on_release=self.choose))
        row.add_widget(RB('Close', bg=SLATE, on_release=self.close))
        box.add_widget(row)
        self.pop = popup('Pull Photos', box, w=0.98)
        self.holder = Holder()
        if not keys:
            self.grid.add_widget(AL('No photos found for this date.\nName: code + space + farm + space + date, e.g.  L F1 13122026', fs=15, color=WHITE))
        else:
            chunk_fill(self.grid, keys, self.row_card, self.holder, 3)

    def row_card(self, k):
        p = S.ph[self.area][k]
        c = Card()
        c.add_widget(AL('%s  -  %s' % (k[0], k[1]), fs=16))
        im = KImage(size_hint_y=None, height=dp(220), source=make_thumb(p))
        try:
            im.allow_stretch = True
            im.keep_ratio = True
            im.fit_mode = 'contain'
        except Exception:
            pass
        c.add_widget(im)

        def rot(*a):
            if rotate_file(p):
                im.source = make_thumb(p)
                try:
                    im.reload()
                except Exception:
                    pass
        c.add_widget(RB('Rotate 90\u00b0', bg=BLUE, on_release=rot))
        return c

    def close(self, *a):
        self.holder.tok = None
        self.pop.dismiss()
        clean_thumbs()

    def choose(self, *a):
        start = '/storage/emulated/0' if os.path.isdir('/storage/emulated/0') else os.getcwd()
        fc = FileChooserListView(path=start, dirselect=True)
        box = BoxLayout(orientation='vertical', spacing=dp(6))
        box.add_widget(fc)
        row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        box.add_widget(row)
        p = popup('Choose photos folder', box, w=0.98)

        def sel(*x):
            path = fc.selection[0] if fc.selection else fc.path
            if os.path.isfile(path):
                path = os.path.dirname(path)
            CUSTOM[self.area] = path
            save_custom()
            p.dismiss()
            self.close()
            PullPop(self.area, self.date, self.farm)
        row.add_widget(RB('Use this folder', bg=GREEN, on_release=sel))
        row.add_widget(RB('Cancel', bg=SLATE, on_release=lambda *x: p.dismiss()))


# ============================================================ PHOTO MANAGER
class PhotoMgr(object):
    """Add / Rotate 90 / Remove photo. area R, P (key by defect+farm+date) or H (pallet+date)."""

    def __init__(self, area, date, farm=None, pallet=None):
        self.area, self.date, self.farm, self.pallet = area, date, farm, pallet
        S.scan(area)
        box = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(6))
        self.sp = None
        if area != 'H':
            self.sp = mk_spinner(DEFECTS[0], DEFECTS)
            self.sp.bind(text=self.refresh)
            box.add_widget(self.sp)
        else:
            box.add_widget(AL('Pallet %s - %s' % (pallet, date), fs=16, color=WHITE))
        self.img = KImage()
        try:
            self.img.allow_stretch = True
            self.img.keep_ratio = True
            self.img.fit_mode = 'contain'
        except Exception:
            pass
        box.add_widget(self.img)
        self.info = AL('', fs=15, color=WHITE)
        box.add_widget(self.info)
        r1 = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r1.add_widget(RB('Add Photo', bg=GREEN, on_release=self.add))
        r1.add_widget(RB('Rotate 90\u00b0', bg=BLUE, on_release=self.rotate))
        box.add_widget(r1)
        r2 = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r2.add_widget(RB('Remove Photo', bg=RED, on_release=self.remove))
        r2.add_widget(RB('Close', bg=SLATE, on_release=lambda *a: self.pop.dismiss()))
        box.add_widget(r2)
        self.pop = popup('Photos', box)
        self.refresh()

    def key(self):
        if self.area == 'H':
            return ('Pallet', clean_pallet(self.pallet), self.date)
        return (self.sp.text, self.farm, self.date)

    def path(self):
        p = S.ph[self.area].get(self.key())
        return p if p and os.path.isfile(p) else None

    def refresh(self, *a):
        p = self.path()
        if p:
            self.img.source = make_thumb(p)
            try:
                self.img.reload()
            except Exception:
                pass
            self.info.text = 'Photo found for %s' % self.date
        else:
            self.img.source = ''
            self.info.text = 'No photo for this date'

    def add(self, *a):
        start = '/storage/emulated/0/DCIM'
        if not os.path.isdir(start):
            start = '/storage/emulated/0' if os.path.isdir('/storage/emulated/0') else os.getcwd()
        fc = FileChooserListView(path=start, filters=['*.jpg', '*.jpeg', '*.png', '*.JPG', '*.JPEG', '*.PNG'])
        box = BoxLayout(orientation='vertical', spacing=dp(6))
        box.add_widget(fc)
        row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        box.add_widget(row)
        p = popup('Choose photo', box, w=0.98)

        def sel(*x):
            if fc.selection:
                p.dismiss()
                self.store(fc.selection[0])
            else:
                toast('Select a photo first')
        row.add_widget(RB('Select', bg=GREEN, on_release=sel))
        row.add_widget(RB('Cancel', bg=SLATE, on_release=lambda *x: p.dismiss()))

    def store(self, src):
        try:
            im = Image.open(src)
            im = ImageOps.exif_transpose(im).convert('RGB')
            im.thumbnail((1600, 1600))
            folder = sub(AREAS[self.area]['ph'])
            k = self.key()
            if self.area == 'H':
                name = 'Pallet %s %s.jpg' % (re.sub(r'[^A-Za-z0-9]', '', self.pallet), dcode(self.date))
            else:
                name = '%s %s %s.jpg' % (k[0], k[1], dcode(k[2]))
            old = S.ph[self.area].get(k)
            dest = os.path.join(folder, name)
            if old and old != dest and os.path.isfile(old) and os.path.dirname(old) == folder:
                os.remove(old)
            im.save(dest, 'JPEG', quality=88)
            S.ph[self.area][k] = dest
            self.refresh()
            toast('Photo saved')
        except Exception as e:
            msgbox('Photo Error', str(e))

    def rotate(self, *a):
        p = self.path()
        if not p:
            toast('No photo to rotate')
            return
        if rotate_file(p):
            self.refresh()

    def remove(self, *a):
        p = self.path()
        if not p:
            toast('No photo to remove')
            return

        def do():
            try:
                os.remove(p)
            except Exception:
                pass
            S.ph[self.area].pop(self.key(), None)
            self.refresh()
            toast('Photo removed')
        confirm('Delete this photo file from the phone?', do)


# ============================================================ PIE CHARTS (PIL only)
def get_font(sz):
    for p in (resource_find('data/fonts/Roboto-Bold.ttf'), '/system/fonts/Roboto-Bold.ttf',
              '/system/fonts/DroidSans-Bold.ttf', '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'):
        if p and os.path.isfile(p):
            try:
                return ImageFont.truetype(p, sz)
            except Exception:
                pass
    return ImageFont.load_default()


def tlen(dr, txt, font):
    try:
        return dr.textlength(txt, font=font)
    except Exception:
        return font.getsize(txt)[0]


def make_pie(title, items, path):
    """items: list of (label, value, (r,g,b), text). BIG pie, labels outside with arrows, legend outside."""
    W, H = 2200, 2750
    im = Image.new('RGB', (W, H), 'white')
    dr = ImageDraw.Draw(im)
    FT, FL = get_font(130), get_font(104)
    FH = 118
    tw = tlen(dr, title, FT)
    dr.text(((W - tw) / 2, 40), title, font=FT, fill=(33, 33, 33))
    cx, cy, r = 1100, 1150, 560
    tot = float(sum(v for _, v, _, _ in items))
    box = [cx - r, cy - r, cx + r, cy + r]
    ang = 0.0
    labs = []
    for lab, v, col, txt in items:
        a2 = ang + v / tot * 360.0
        if len(items) == 1:
            dr.ellipse(box, fill=col, outline='white', width=6)
        else:
            dr.pieslice(box, ang - 90, a2 - 90, fill=col, outline='white', width=6)
        u = Vector(1, 0).rotate((ang + a2) / 2.0 - 90)
        p0 = (cx + u.x * (r - 10), cy + u.y * (r - 10))
        p1 = (cx + u.x * (r + 70), cy + u.y * (r + 70))
        lines = (lab.split(' ') if (len(lab) > 8 and ' ' in lab) else [lab]) + [txt]
        labs.append({'lines': lines, 'h': len(lines) * FH + 30, 'p0': p0, 'x': p1[0], 'y': p1[1],
                     'side': 1 if u.x >= 0 else -1})
        ang = a2
    for side in (1, -1):
        grp = sorted([l for l in labs if l['side'] == side], key=lambda l: l['y'])
        for i in range(1, len(grp)):
            gap = (grp[i - 1]['h'] + grp[i]['h']) / 2.0
            if grp[i]['y'] < grp[i - 1]['y'] + gap:
                grp[i]['y'] = grp[i - 1]['y'] + gap
        if grp:
            ex = grp[-1]['y'] + grp[-1]['h'] / 2.0 - (cy + r + 330)
            if ex > 0:
                for l in grp:
                    l['y'] = max(l['y'] - ex, 330)
    for l in labs:                      # keep every label outside the circle after spacing
        dy = l['y'] - cy
        R = r + 90
        if abs(dy) < R:
            ox = (R * R - dy * dy) ** 0.5
            l['x'] = max(l['x'], cx + ox) if l['side'] > 0 else min(l['x'], cx - ox)
    for l in labs:
        tip = Vector(l['x'], l['y'])
        st = Vector(*l['p0'])
        d = tip - st
        if d.length() > 1:
            dn = d.normalize()
            dr.line([tuple(st), tuple(tip)], fill=(60, 60, 60), width=8)
            base = tip - dn * 54
            pr = dn.rotate(90)
            dr.polygon([tuple(tip), tuple(base + pr * 24), tuple(base - pr * 24)], fill=(60, 60, 60))
        top = l['y'] - len(l['lines']) * FH / 2.0
        for i, t in enumerate(l['lines']):
            w = tlen(dr, t, FL)
            x = l['x'] + 18 if l['side'] > 0 else l['x'] - 18 - w
            x = max(10, min(x, W - 10 - w))
            dr.text((x, top + i * FH), t, font=FL, fill=(33, 33, 33))
    ly = 2100
    for i, (lab, v, col, txt) in enumerate(items):
        col_x = 140 if i % 2 == 0 else 1160
        y = ly + (i // 2) * 125
        dr.rectangle([col_x, y, col_x + 80, y + 80], fill=col)
        dr.text((col_x + 110, y - 8), lab, font=FL, fill=(33, 33, 33))
    im.save(path, 'PNG')
    return path


# ============================================================ PDF ENGINE (fpdf2)
PB = 198.0     # page bottom limit (mm), landscape A4 height 210
GREEN_BG = (165, 214, 167)


def need(pdf, h):
    if pdf.get_y() + h > PB:
        pdf.add_page()


def fit_cell(pdf, x, y, w, h, txt, size, style='B', align='C', fill=None, minsize=8, color=None):
    txt = safe(txt)
    s = size
    pdf.set_font('Helvetica', style, s)
    while s > minsize and pdf.get_string_width(txt) > w - 2:
        s -= 1
        pdf.set_font('Helvetica', style, s)
    if fill:
        pdf.set_fill_color(*fill)
    if color:
        pdf.set_text_color(*color)
    pdf.set_xy(x, y)
    pdf.cell(w, h, txt, border=1, align=align, fill=bool(fill))
    pdf.set_text_color(0, 0, 0)


def hdr_cell(pdf, x, y, w, h, txt, size=9, fill=(224, 224, 224)):
    txt = safe(txt)
    pdf.set_font('Helvetica', 'B', size)
    pdf.set_fill_color(*fill)
    pdf.rect(x, y, w, h, 'DF')
    lines = [txt]
    words = txt.split()
    if pdf.get_string_width(txt) > w - 2 and len(words) > 1:
        lines = None
        for k in range(1, len(words)):
            a, b = ' '.join(words[:k]), ' '.join(words[k:])
            if pdf.get_string_width(a) <= w - 1 and pdf.get_string_width(b) <= w - 1:
                lines = [a, b]
                break
        if lines is None:
            k = max(1, len(words) // 2)
            lines = [' '.join(words[:k]), ' '.join(words[k:])]
    lh = size * 0.3528 * 1.25
    top = y + (h - lh * len(lines)) / 2.0
    for i, l in enumerate(lines):
        pdf.set_xy(x, top + i * lh)
        pdf.cell(w, lh, l, align='C')


def pdf_title(pdf, txt):
    need(pdf, 18)
    y = pdf.get_y()
    pdf.set_font('Helvetica', 'B', 24)
    pdf.set_xy(8, y)
    pdf.cell(281, 12, safe(txt), align='C')
    pdf.set_y(y + 17)


def pdf_table(pdf, heads, widths, rows, green=None, size=18, rowh=10.0, hsize=9, hh=14.0):
    x0 = 8.0

    def head():
        need(pdf, hh + rowh)
        y = pdf.get_y()
        x = x0
        for t, w in zip(heads, widths):
            hdr_cell(pdf, x, y, w, hh, t, hsize)
            x += w
        pdf.set_y(y + hh)
    head()
    allrows = list(rows) + ([green] if green else [])
    for r in allrows:
        if pdf.get_y() + rowh > PB:
            pdf.add_page()
            head()
        y = pdf.get_y()
        x = x0
        for t, w in zip(r, widths):
            fit_cell(pdf, x, y, w, rowh, t, size, fill=GREEN_BG if (green and r is green) else None, minsize=9)
            x += w
        pdf.set_y(y + rowh)
    pdf.set_y(pdf.get_y() + 6)


def prep_img(path, tmps, maxpx=900):
    try:
        im = Image.open(path)
        im = ImageOps.exif_transpose(im).convert('RGB')
        im.thumbnail((maxpx, maxpx))
        ensure(TMP)
        t = os.path.join(TMP, 't%d.jpg' % len(tmps))
        im.save(t, 'JPEG', quality=85)
        tmps.append(t)
        return t, im.size
    except Exception:
        return None, None


def defects_table(pdf, farm, date, ag, idx, tmps):
    x0 = 8.0
    W = [50.0, 35.0, 196.0]

    def head():
        need(pdf, 24)
        y = pdf.get_y()
        for t, w, xx in (('Defect name', W[0], x0), ('AVG %', W[1], x0 + W[0]), ('Photo', W[2], x0 + W[0] + W[1])):
            hdr_cell(pdf, xx, y, w, 10, t, 12)
        pdf.set_y(y + 10)
    head()
    for d in DEFECTS:
        v = ag['pct'][d]
        p = idx.get((d, farm, date))
        if v <= 0 and not p:
            continue
        t, sz = prep_img(p, tmps) if p else (None, None)
        if t:
            sc = min(80.0 / sz[0], 72.0 / sz[1])
            pw, ph = sz[0] * sc, sz[1] * sc
            h = max(ph + 6, 28.0)
        else:
            h = 14.0
        if pdf.get_y() + h + 8 > PB:
            pdf.add_page()
            head()
        y = pdf.get_y()
        fit_cell(pdf, x0, y, W[0], h, d, 16, minsize=10)
        fit_cell(pdf, x0 + W[0], y, W[1], h, pc(v), 18)
        px = x0 + W[0] + W[1]
        pdf.rect(px, y, W[2], h)
        if t:
            pdf.image(t, px + 3, y + 3, pw, ph)
            pdf.set_font('Helvetica', 'B', 30)
            pdf.set_xy(px + 3 + pw + 6, y + max((h - 26.0) / 2.0, 1))
            pdf.multi_cell(W[2] - pw - 12, 13, safe(d + '\n' + pc(v)), border=0, align='L')
        pdf.set_y(y + h + 8)          # empty line between defects


def farm_section(pdf, area, farm, date, detailed, idx, tmps, first):
    cfg = AREAS[area]
    recs = S.cars(area, farm, date)
    ag = agg(recs, area == 'P')
    if not first:
        pdf.add_page()
    pdf_title(pdf, 'Farm %s  -  %s' % (farm, date))
    rows = []
    for r in recs:
        c = r['c']
        second = (r.get('num') or '-') if area == 'R' else (r.get('product') or '-')
        rows.append([str(r['no']), second, pc(c['tot'])] + [pc(c['pct'][d]) for d in DEFECTS])
    green = ['AVG', '', pc(ag['tot'])] + [pc(ag['pct'][d]) for d in DEFECTS]
    heads = [cfg['first'], cfg['second'], 'Total Defects %'] + [d + ' %' for d in DEFECTS]
    pdf_table(pdf, heads, [18, 24, 24] + [21.5] * 10, rows, green)
    if area == 'P':
        prow = []
        for r in recs:
            c = r['c']
            prow.append([str(r['no']), r.get('product', ''), fg(c['tp']), '%.2f' % c['aw'],
                         '%.1f' % c['p1k'], r.get('notes', '')])
        pdf_table(pdf, ['Sample no', 'Product', 'Total Pcs', 'Avg wt per piece (g)', 'Pcs in 1000g', 'Notes'],
                  [25, 50, 35, 55, 45, 71], prow, size=16)
    if detailed:
        drow = []
        for r in recs:
            c = r['c']
            second = (r.get('num') or '-') if area == 'R' else (r.get('product') or '-')
            drow.append([str(r['no']), second, fg(c['ts']), fg(c['tdg']), pc(c['tot']), pc(c['acc'])])
        pdf_table(pdf, [cfg['first'], cfg['second'], 'Total Sample g', 'Total Defects g',
                        'Total Defects %', 'Accepted %'], [30, 40, 55, 55, 55, 46], drow)
    defects_table(pdf, farm, date, ag, idx, tmps)
    # pie charts
    it1 = [(d, ag['ex'][i], PCOL[i], pc(ag['pct'][d])) for i, d in enumerate(DEFECTS) if ag['ex'][i] > 0.0001]
    it2 = [x for x in (('Accepted', ag['acc'], (46, 125, 50), pc(ag['acc'])),
                       ('Defects', ag['tot'], (198, 40, 40), pc(ag['tot']))) if x[1] > 0]
    imgs = []
    ensure(TMP)
    if it1:
        imgs.append(make_pie('Defects - %s' % farm, it1, os.path.join(TMP, 'p1_%d.png' % len(tmps))))
        tmps.append(imgs[-1])
    if it2:
        imgs.append(make_pie('Accepted vs Defects - %s' % farm, it2, os.path.join(TMP, 'p2_%d.png' % len(tmps))))
        tmps.append(imgs[-1])
    if imgs:
        pdf.add_page()                      # both charts together on ONE page, as big as possible
        y = pdf.get_y()
        for k, im in enumerate(imgs):
            pdf.image(im, 8 + k * 143, y, 138)
        pdf.set_y(y + 174)


def build_report(area, date, farms, detailed, out, title):
    S.scan(area)
    cfg = AREAS[area]
    pdf = FPDF(orientation='L', unit='mm', format='A4')
    pdf.set_auto_page_break(False)
    pdf.add_page()
    tmps = []
    try:
        pdf_title(pdf, title)
        idx = S.ph[area]
        for i, f in enumerate(farms):
            farm_section(pdf, area, f, date, detailed, idx, tmps, i == 0)
        if not detailed:
            allr, rows = [], []
            for f in farms:
                recs = S.cars(area, f, date)
                ag = agg(recs, area == 'P')
                allr += recs
                rows.append([f, str(len(recs)), pc(ag['tot'])] + [pc(ag['pct'][d]) for d in DEFECTS])
            go = agg(allr, area == 'P')
            pdf.add_page()
            pdf_title(pdf, 'OVERALL AVG - All Farms')
            green = ['OVERALL', str(len(allr)), pc(go['tot'])] + [pc(go['pct'][d]) for d in DEFECTS]
            pdf_table(pdf, ['Farm', 'Cars', 'Total Defects %'] + [d + ' %' for d in DEFECTS],
                      [18, 24, 24] + [21.5] * 10, rows, green)
        need(pdf, 18)
        pdf.set_font('Helvetica', 'B', 18)
        pdf.set_xy(8, pdf.get_y() + 6)
        pdf.cell(281, 10, SIGN, align='L')
        ensure(os.path.dirname(out))
        pdf.output(out)
    finally:
        for t in tmps:
            try:
                os.remove(t)
            except Exception:
                pass
    return out


def hold_stats(rows):
    h = [r for r in rows if r['status'] == 'Hold']
    r_ = [r for r in rows if r['status'] != 'Hold']
    return {'total': len(rows), 'hn': len(h), 'hq': sum(x['qty'] for x in h),
            'rn': len(r_), 'rq': sum(x['qty'] for x in r_)}


def hold_line(st):
    return 'Total Pallets %d | Hold %d (%s ctn) | Release %d (%s ctn)' % (
        st['total'], st['hn'], fg(st['hq']), st['rn'], fg(st['rq']))


def build_hold_pdf(date, out):
    S.scan('H')
    rows = sorted([r for r in S.hold.values() if r['date'] == date], key=lambda r: r['pallet'])
    pdf = FPDF(orientation='L', unit='mm', format='A4')
    pdf.set_auto_page_break(False)
    pdf.add_page()
    tmps = []
    try:
        pdf_title(pdf, 'Daily Holding Report - %s' % date)
        heads = ['Pallet', 'Farm', 'Batch', 'Product', 'Qty ctn', 'Status', 'Reason']
        widths = [30.0, 20.0, 40.0, 40.0, 28.0, 28.0, 95.0]

        def head():
            need(pdf, 22)
            y = pdf.get_y()
            x = 8.0
            for t, w in zip(heads, widths):
                hdr_cell(pdf, x, y, w, 10, t, 11)
                x += w
            pdf.set_y(y + 10)
        head()
        for r in rows:
            if pdf.get_y() + 10 > PB:
                pdf.add_page()
                head()
            y = pdf.get_y()
            x = 8.0
            vals = [r['pallet'], r['farm'], r['batch'], r['product'], fg(r['qty']), r['status'], r['reason']]
            for k, (t, w) in enumerate(zip(vals, widths)):
                if k == 5:
                    hold = r['status'] == 'Hold'
                    fit_cell(pdf, x, y, w, 10, t, 16, fill=(198, 40, 40) if hold else (46, 125, 50),
                             color=(255, 255, 255))
                else:
                    fit_cell(pdf, x, y, w, 10, t, 16, minsize=8)
                x += w
            pdf.set_y(y + 10)
        pdf.set_y(pdf.get_y() + 6)
        need(pdf, 14)
        pdf.set_font('Helvetica', 'B', 18)
        pdf.set_xy(8, pdf.get_y())
        pdf.cell(281, 10, safe(hold_line(hold_stats(rows))), align='L')
        pdf.set_y(pdf.get_y() + 14)
        for r in rows:
            p = S.ph['H'].get(('Pallet', clean_pallet(r['pallet']), date))
            if not p:
                continue
            t, sz = prep_img(p, tmps)
            if not t:
                continue
            sc = min(80.0 / sz[0], 72.0 / sz[1])
            pw, ph = sz[0] * sc, sz[1] * sc
            need(pdf, ph + 12)
            y = pdf.get_y()
            pdf.image(t, 8, y, pw, ph)
            pdf.set_font('Helvetica', 'B', 30)
            pdf.set_xy(8 + pw + 6, y + max((ph - 26.0) / 2.0, 0))
            pdf.multi_cell(180, 13, safe('Pallet %s\n%s' % (r['pallet'], r['status'])), border=0, align='L')
            pdf.set_y(y + ph + 8)
        need(pdf, 18)
        pdf.set_font('Helvetica', 'B', 18)
        pdf.set_xy(8, pdf.get_y() + 6)
        pdf.cell(281, 10, SIGN, align='L')
        ensure(os.path.dirname(out))
        pdf.output(out)
    finally:
        for t in tmps:
            try:
                os.remove(t)
            except Exception:
                pass
    return out


# ============================================================ SCREENS
class Welcome(Screen):
    def __init__(self, **kw):
        super(Welcome, self).__init__(name='welcome', **kw)
        root = BoxLayout(orientation='vertical', padding=[dp(15), dp(10)], spacing=dp(12))
        root.add_widget(spacer(0.7))
        root.add_widget(AL('Welcome Back QC Abdelruhman Sayed', fs=20, halign='center'))
        root.add_widget(AL('Where are you going Today?!', fs=18, color=GREY, halign='center'))
        root.add_widget(spacer(0.4))
        root.add_widget(RB('Receiving', bg=GREEN, fs=18, h=70, on_release=lambda *a: APP.open_pick('R')))
        root.add_widget(RB('Packing', bg=BLUE, fs=18, h=70, on_release=lambda *a: APP.open_pick('P')))
        root.add_widget(RB('Holding', bg=RED, fs=18, h=70, on_release=lambda *a: APP.open_hold()))
        root.add_widget(spacer(0.3))
        row = BoxLayout(size_hint_y=None, height=dp(60), spacing=dp(8))
        row.add_widget(RB('Farms Summary', bg=TEAL, fs=15, h=60, on_release=lambda *a: APP.open_pick('sum')))
        row.add_widget(RB('Farms Reports', bg=TEAL, fs=15, h=60, on_release=lambda *a: APP.open_pick('rep')))
        row.add_widget(RB('Add Cars Num', bg=TEAL, fs=15, h=60, on_release=lambda *a: APP.open_pick('car')))
        root.add_widget(row)
        root.add_widget(spacer(1.0))
        self.add_widget(root)


class Pick(Screen):
    """Farm picker used for Receiving, Packing, Farms Summary, Farms Reports, Add Cars Num."""

    def __init__(self, **kw):
        super(Pick, self).__init__(name='pick', **kw)
        self.purpose = 'R'
        root = BoxLayout(orientation='vertical', padding=dp(10), spacing=dp(8))
        bar, self.title = top_bar(None)
        root.add_widget(bar)
        self.sp = mk_spinner('Receiving', ['Receiving', 'Packing'])
        self.sp.bind(text=lambda *a: self.refresh())
        self.sp_row = BoxLayout(size_hint_y=None, height=dp(50))
        self.sp_row.add_widget(self.sp)
        root.add_widget(self.sp_row)
        self.ti = TI('date', text=today())
        self.ti.bind(text=self.on_date)
        root.add_widget(field_row('Date', self.ti, 0.25))
        grid = GridLayout(cols=4, spacing=dp(8))
        self.btns = {}
        for f in FARMS:
            b = RB(f, bg=LGREY, fs=16, h=60, fg=DARK, size_hint_y=1, on_release=lambda w, f=f: self.choose(f))
            self.btns[f] = b
            grid.add_widget(b)
        root.add_widget(grid)
        self.info = AL('', fs=15)
        root.add_widget(self.info)
        self.bottom = BoxLayout(orientation='vertical', size_hint_y=None, height=0, spacing=dp(6))
        root.add_widget(self.bottom)
        self.add_widget(root)

    def cur_area(self):
        if self.purpose in ('R', 'P'):
            return self.purpose
        if self.purpose == 'car':
            return 'R'
        return 'R' if self.sp.text == 'Receiving' else 'P'

    def set_purpose(self, p):
        self.purpose = p
        names = {'R': 'Receiving - Select Farm', 'P': 'Packing - Select Farm', 'sum': 'Farms Summary',
                 'rep': 'Farms Reports', 'car': 'Add Cars Num'}
        self.title.text = names[p]
        show_sp = p in ('sum', 'rep')
        self.sp_row.height = dp(50) if show_sp else 0
        self.sp_row.opacity = 1 if show_sp else 0
        self.sp.disabled = not show_sp
        self.bottom.clear_widgets()
        self.bottom.height = 0
        if p in ('R', 'P'):
            self.bottom.height = dp(55)
            br = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
            br.add_widget(RB('Pull Photos', bg=ORANGE, on_release=lambda *a: PullPop(
                self.cur_area(), norm_date(self.ti.text) or today(), None)))
            br.add_widget(RB('Daily PDF', bg=BLUE, on_release=lambda *a: APP.make_daily(
                self.cur_area(), norm_date(self.ti.text) or today())))
            self.bottom.add_widget(br)
        self.refresh()

    def on_date(self, w, t):
        if norm_date(t):
            self.refresh()

    def on_pre_enter(self, *a):
        self.refresh()

    def refresh(self):
        ds = norm_date(self.ti.text) or today()
        a = self.cur_area()
        total = 0
        word = 'smp' if a == 'P' else 'cars'
        for f, b in self.btns.items():
            n = len(S.cars(a, f, ds))
            total += n
            if self.purpose in ('R', 'P') and f == APP.active.get(self.purpose):
                b.set_bg(GREEN, WHITE)
            elif n:
                b.set_bg(ORANGE, WHITE)
            else:
                b.set_bg(LGREY, DARK)
            b.text = f if not n else '%s\n%d %s' % (f, n, word)
        if self.purpose == 'car':
            self.info.text = 'Cars on %s: %d' % (ds, total)
        elif self.purpose in ('R', 'P'):
            self.info.text = 'Files: %s' % os.path.join(BASE, AREAS[a]['db'])
        else:
            self.info.text = 'Total on %s: %d' % (ds, total)

    def choose(self, f):
        if not APP.ready:
            toast('Loading data...')
            return
        ds = norm_date(self.ti.text) or today()
        a = self.cur_area()
        p = self.purpose
        if p in ('R', 'P'):
            APP.active[p] = f
            APP.open_entry(p, f, ds)
        elif p == 'sum':
            APP.open_sum(a, f, ds)
        elif p == 'rep':
            APP.make_farm_report(a, f, ds)
        elif p == 'car':
            APP.open_car(f, ds)


class Entry(Screen):
    """Data entry for Receiving (R) and Packing (P)."""

    def __init__(self, area, **kw):
        super(Entry, self).__init__(name='entry_' + area, **kw)
        self.area = area
        self.built = False
        self.farm = 'F1'
        self.npcs = MINP
        self.no = 1
        self.orig = None
        self._ev = None

    # ---------- build once (lazy)
    def build(self):
        self.built = True
        a = self.area
        root = BoxLayout(orientation='vertical')
        bar, self.title = top_bar(None)
        bar.padding = [dp(8), dp(4)]
        root.add_widget(bar)
        sv, box = scroll_col()
        self.box = box
        root.add_widget(sv)
        # head fields
        self.ti_date = TI('date', text=today())
        self.ti_date.bind(text=self.on_date)
        box.add_widget(field_row('Date', self.ti_date))
        self.l_no = CL('', fs=16)
        box.add_widget(field_row(AREAS[a]['first'], self.l_no))
        if a == 'R':
            self.ti_num = TI('int')
            box.add_widget(field_row('Car num', self.ti_num))
        else:
            self.ti_prod = TI('text', text='Strawberry')
            box.add_widget(field_row('Product', self.ti_prod))
            self.ti_notes = TI('text')
            box.add_widget(field_row('Notes', self.ti_notes))
        self.rows = {}
        if a == 'R':
            self._block('S', 'Samples (g)')
            for d in DEFECTS:
                self._block(d, LABELS[d])
        else:
            lr = BoxLayout(size_hint_y=None, height=dp(30), spacing=dp(6))
            lr.add_widget(CL('Sample (g)', fs=16, halign='center'))
            lr.add_widget(CL('Total Defect (g)', fs=16, halign='center'))
            box.add_widget(lr)
            rr = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(6))
            self.ti_samp = TI('num', text='10000')
            self.ti_tdg = TI('num')
            self.ti_samp.bind(text=self.sched)
            self.ti_tdg.bind(text=self.sched)
            rr.add_widget(self.ti_samp)
            rr.add_widget(self.ti_tdg)
            box.add_widget(rr)
        if a == 'P':
            box.add_widget(AL('Pcs count per defect (pieces, not grams)', fs=16))
            g = GridLayout(cols=4, size_hint_y=None, spacing=dp(4), row_default_height=dp(50),
                           row_force_default=True)
            g.bind(minimum_height=g.setter('height'))
            self.pcs_in = {}
            for d in DEFECTS:
                g.add_widget(CL('Pcs ' + d, fs=14))
                t = TI('num')
                t.bind(text=self.sched)
                self.pcs_in[d] = t
                g.add_widget(t)
            box.add_widget(g)
            self.t_pcs = AL('', fs=16)
            box.add_widget(self.t_pcs)
        box.add_widget(AL('Total Defect g per PCS' if a == 'R' else 'Defect % (from Pcs count)', fs=16))
        self.t_pp = AL('', fs=16)
        box.add_widget(self.t_pp)
        # buttons
        if a == 'R':
            r = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
            r.add_widget(RB('Add PCS', bg=BLUE, on_release=self.add_pcs))
            r.add_widget(RB('Delete PCS', bg=SLATE, on_release=self.del_pcs))
            box.add_widget(r)
        r = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r.add_widget(RB('New Car' if a == 'R' else 'New Sample', bg=GREEN, on_release=lambda *x: self.new_car()))
        r.add_widget(RB('Photos', bg=TEAL, on_release=self.photos))
        box.add_widget(r)
        box.add_widget(RB('Pull Photos (auto)', bg=ORANGE, on_release=self.pull))
        r = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r.add_widget(RB('Load Car' if a == 'R' else 'Load Sample', bg=BLUE, on_release=self.load_car))
        r.add_widget(RB('Delete Car' if a == 'R' else 'Delete Sample', bg=RED, on_release=self.del_car))
        box.add_widget(r)
        # fixed live calculator + save
        bot = BoxLayout(orientation='vertical', size_hint_y=None, height=dp(150),
                        padding=[dp(10), dp(4)], spacing=dp(2))
        self.l_live = AL('', fs=15, halign='center')
        self.l_tot = AL('', fs=20, halign='center', color=RED)
        bot.add_widget(self.l_live)
        bot.add_widget(self.l_tot)
        bot.add_widget(RB('Save Car' if a == 'R' else 'Save Sample', bg=GREEN, h=58, on_release=self.save))
        root.add_widget(bot)
        self.add_widget(root)

    def _block(self, key, label):
        t = AL(label, fs=15 if key != 'S' else 16)
        self.box.add_widget(t)
        row = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(3))
        ins = []
        for i in range(MAXP):
            ti = TI('num')
            ti.bind(text=self.sched)
            ins.append(ti)
            row.add_widget(ti)
        self.box.add_widget(row)
        self.rows[key] = (t, ins)

    # ---------- helpers
    @staticmethod
    def _show(t, on):
        if on:
            t.size_hint_x = 1
            t.opacity = 1
            t.disabled = False
        else:
            t.size_hint_x = None
            t.width = 0
            t.opacity = 0
            t.disabled = True

    def apply_pcs(self):
        for key in self.rows:
            for i, t in enumerate(self.rows[key][1]):
                self._show(t, i < self.npcs)

    def sched(self, *a):
        if self._ev:
            self._ev.cancel()
        self._ev = Clock.schedule_once(self.recalc, 0.12)

    def date(self):
        return norm_date(self.ti_date.text) or today()

    def on_date(self, w, t):
        if self.built and self.orig is None and norm_date(t):
            self.no = S.next_no(self.area, self.farm, norm_date(t))
            self.refresh_head()

    def refresh_head(self):
        self.title.text = '%s - %s' % (AREAS[self.area]['name'], self.farm)
        self.l_no.text = '%s %d' % (AREAS[self.area]['first'], self.no)

    def collect(self):
        if self.area == 'P':
            return {'date': self.date(), 'no': self.no, 'n': 1, 'samples': [num(self.ti_samp.text)],
                    'def': dict((d, [0.0]) for d in DEFECTS), 'tdg': num(self.ti_tdg.text),
                    'product': self.ti_prod.text.strip() or 'Strawberry', 'notes': self.ti_notes.text.strip(),
                    'pcs': dict((d, num(self.pcs_in[d].text)) for d in DEFECTS)}
        n = self.npcs
        rec = {'date': self.date(), 'no': self.no, 'n': n,
               'samples': [num(t.text) for t in self.rows['S'][1][:n]],
               'def': dict((d, [num(t.text) for t in self.rows[d][1][:n]]) for d in DEFECTS)}
        if self.area == 'R':
            rec['num'] = self.ti_num.text.strip()
        else:
            rec['product'] = self.ti_prod.text.strip() or 'Strawberry'
            rec['notes'] = self.ti_notes.text.strip()
            rec['pcs'] = dict((d, num(self.pcs_in[d].text)) for d in DEFECTS)
        return rec

    def recalc(self, *a):
        rec = self.collect()
        c = calc(self.area, rec)
        if self.area == 'R':
            self.rows['S'][0].text = 'Samples (g)  |  Total %s g' % fg(c['ts'])
            for d in DEFECTS:
                self.rows[d][0].text = '%s  |  %s g  |  %.1f %%' % (LABELS[d], fg(c['dt'][d]), c['pct'][d])
            self.t_pp.text = '\n'.join('PCS %d :  %s g' % (i + 1, fg(v)) for i, v in enumerate(c['pp']))
            self.t_pp.text += '\nTotal Defects g :  %s g' % fg(c['tdg'])
        else:
            lines = ['%s :  %s pcs  =  %.1f %%' % (d, fg(rec['pcs'][d]), c['pct'][d])
                     for d in DEFECTS if rec['pcs'][d] > 0]
            self.t_pp.text = '\n'.join(lines) if lines else '-'
            self.t_pcs.text = ('Total Pcs: %s\nAvg weight per piece: %.2f g\nPcs in 1000g: %.1f' %
                               (fg(c['tp']), c['aw'], c['p1k']))
        self.l_live.text = 'Sample %s g | Defects %s g | Accepted %.1f %%' % (fg(c['ts']), fg(c['tdg']), c['acc'])
        self.l_tot.text = 'Total Defects %% = %.1f %%' % c['tot']

    # ---------- actions
    def start(self, farm, date):
        if not self.built:
            self.build()
        self.farm = farm
        self.ti_date.text = date
        self.new_car()

    def new_car(self):
        ds = self.date()
        self.ti_date.text = ds
        self.orig = None
        self.no = S.next_no(self.area, self.farm, ds)
        for key in self.rows:
            for t in self.rows[key][1]:
                t.text = ''
        self.npcs = MINP
        self.apply_pcs()
        if self.area == 'R':
            self.ti_num.text = ''
        else:
            self.ti_samp.text = '10000'
            self.ti_tdg.text = ''
            self.ti_prod.text = 'Strawberry'
            self.ti_notes.text = ''
            for d in DEFECTS:
                self.pcs_in[d].text = ''
        self.refresh_head()
        self.recalc()

    def add_pcs(self, *a):
        if self.npcs >= MAXP:
            toast('Maximum 7 PCS')
            return
        self.npcs += 1
        self.apply_pcs()
        self.recalc()

    def del_pcs(self, *a):
        if self.npcs <= MINP:
            toast('Minimum 3 PCS')
            return
        for key in self.rows:
            self.rows[key][1][self.npcs - 1].text = ''
        self.npcs -= 1
        self.apply_pcs()
        self.recalc()

    def load_rec(self, rec):
        if not self.built:
            self.build()
        self.orig = (rec['date'], rec['no'])
        self.farm = self.farm
        self.no = rec['no']
        self.ti_date.text = rec['date']
        self.npcs = rec['n']
        self.apply_pcs()

        def fv(v):
            return '' if not v else fg(v)
        if self.area == 'R':
            for i in range(MAXP):
                self.rows['S'][1][i].text = fv(rec['samples'][i]) if i < rec['n'] else ''
                for d in DEFECTS:
                    self.rows[d][1][i].text = fv(rec['def'][d][i]) if i < rec['n'] else ''
            self.ti_num.text = rec.get('num', '')
        else:
            self.ti_samp.text = fv(rec['samples'][0])
            self.ti_tdg.text = fv(rec.get('tdg', 0))
            self.ti_prod.text = rec.get('product', 'Strawberry')
            self.ti_notes.text = rec.get('notes', '')
            for d in DEFECTS:
                self.pcs_in[d].text = fv(rec['pcs'].get(d, 0))
        self.refresh_head()
        self.recalc()

    def load_car(self, *a):
        recs = S.cars(self.area, self.farm, self.date())
        if not recs:
            toast('Nothing saved on this date')
            return
        items = []
        for r in recs:
            second = r.get('num') or '-' if self.area == 'R' else r.get('product', '')
            items.append(('%s %d  |  %s  |  %.1f %%' % (AREAS[self.area]['first'], r['no'], second, r['c']['tot']),
                          lambda r=r: self.load_rec(r)))
        pop_list('Load', items)

    def del_car(self, *a):
        ds = self.date()
        if self.no not in S.d[self.area][self.farm].get(ds, {}):
            toast('Not saved yet')
            return

        def do():
            S.delete(self.area, self.farm, ds, self.no)
            toast('Deleted')
            self.new_car()
        confirm('Delete this ENTIRE %s?' % ('car' if self.area == 'R' else 'sample'), do)

    def save(self, *a):
        rec = self.collect()
        if norm_date(self.ti_date.text) is None:
            toast('Wrong date')
            return
        rec['c'] = calc(self.area, rec)
        if rec['c']['ts'] <= 0:
            toast('Enter Sample (g) first')
            return
        if self.orig and self.orig != (rec['date'], rec['no']):
            S.delete(self.area, self.farm, self.orig[0], self.orig[1])
        S.put(self.area, self.farm, rec)
        msg = 'Saved %s %d  |  %.1f %%' % (AREAS[self.area]['first'], rec['no'], rec['c']['tot'])
        self.new_car()          # empty the whole form: ready for the next car / sample
        toast(msg)

    def photos(self, *a):
        PhotoMgr(self.area, self.date(), farm=self.farm)

    def pull(self, *a):
        PullPop(self.area, self.date(), self.farm)


class CarNum(Screen):
    def __init__(self, **kw):
        super(CarNum, self).__init__(name='carnum', **kw)
        self.farm, self.rows_ = 'F1', []
        root = BoxLayout(orientation='vertical', padding=dp(10), spacing=dp(8))
        bar, self.title = top_bar(None)
        root.add_widget(bar)
        self.ti = TI('date', text=today())
        self.ti.bind(text=lambda w, t: self.refresh() if norm_date(t) else None)
        root.add_widget(field_row('Date', self.ti, 0.25))
        self.cnt = AL('', fs=18)
        root.add_widget(self.cnt)
        sv, self.box = scroll_col(0)
        root.add_widget(sv)
        self.add_widget(root)

    def start(self, farm, date):
        self.farm = farm
        self.ti.text = date
        self.refresh()

    def on_pre_enter(self, *a):
        self.refresh()

    def refresh(self):
        ds = norm_date(self.ti.text) or today()
        recs = S.cars('R', self.farm, ds)
        self.title.text = 'Car Num - %s' % self.farm
        self.cnt.text = 'Cars today: %d' % len(recs)
        self.box.clear_widgets()
        for r in recs:
            card = Card()
            row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
            row.add_widget(CL('Car %d' % r['no'], fs=16, size_hint_x=0.3))
            ti = TI('int', text=str(r.get('num', '')), hint_text='Car num')
            row.add_widget(ti)
            card.add_widget(row)
            row2 = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(8))
            row2.add_widget(RB('Save', bg=GREEN, h=50, on_release=lambda w, r=r, ti=ti: self.save(r, ti)))
            row2.add_widget(RB('Delete Car', bg=RED, h=50, on_release=lambda w, r=r: self.delete(r)))
            card.add_widget(row2)
            self.box.add_widget(card)
        if not recs:
            self.box.add_widget(AL('No cars on this date', fs=16))

    def delete(self, rec):
        ds = rec['date']

        def do():
            S.delete('R', self.farm, ds, rec['no'])   # removed from Excel, summaries and PDF
            toast('Car %d deleted' % rec['no'])
            self.refresh()
        confirm('Delete Car %d (%s) completely?\nIt will be removed from Excel, summaries and reports.' % (
            rec['no'], rec.get('num') or '-'), do)

    def save(self, rec, ti):
        rec['num'] = ti.text.strip()
        S.mark('R', self.farm)
        toast('Saved Car %d = %s' % (rec['no'], rec['num'] or '-'))


class SumScr(Screen):
    def __init__(self, **kw):
        super(SumScr, self).__init__(name='sum', **kw)
        self.area, self.farm, self.txt = 'R', 'F1', ''
        self.holder = Holder()
        root = BoxLayout(orientation='vertical', padding=dp(10), spacing=dp(8))
        bar, self.title = top_bar(None)
        root.add_widget(bar)
        self.ti = TI('date', text=today())
        self.ti.bind(text=lambda w, t: self.refresh() if norm_date(t) else None)
        root.add_widget(field_row('Date', self.ti, 0.25))
        sv, self.box = scroll_col(0)
        root.add_widget(sv)
        root.add_widget(RB('Copy for WhatsApp', bg=GREEN, on_release=self.copy))
        self.add_widget(root)

    def start(self, area, farm, date):
        self.area, self.farm = area, farm
        self.ti.text = date
        self.refresh()

    def on_pre_enter(self, *a):
        self.refresh()

    def copy(self, *a):
        Clipboard.copy(self.txt)
        toast('Copied')

    def card(self, r):
        c = r['c']
        k = Card()
        first = AREAS[self.area]['first']
        second = (r.get('num') or '-') if self.area == 'R' else r.get('product', '')
        k.add_widget(AL('%s %d  |  %s' % (first, r['no'], second), fs=16))
        k.add_widget(AL('Total Defect %% = %.1f %%' % c['tot'], fs=20, color=RED))
        defs = ['%s=%.1f%%' % (d, c['pct'][d]) for d in DEFECTS if c['pct'][d] > 0]
        k.add_widget(AL(' | '.join(defs) if defs else 'No defects', fs=15))
        row = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(8))
        row.add_widget(RB('Edit', bg=BLUE, h=50, fs=15, on_release=lambda *a: APP.edit_car(self.area, self.farm, r)))
        row.add_widget(RB('Delete', bg=RED, h=50, fs=15, on_release=lambda *a: self.delete(r)))
        k.add_widget(row)
        return k

    def delete(self, r):
        def do():
            S.delete(self.area, self.farm, r['date'], r['no'])
            self.refresh()
        confirm('Delete %s %d completely?' % (AREAS[self.area]['first'], r['no']), do)

    def refresh(self):
        ds = norm_date(self.ti.text) or today()
        a = self.area
        recs = S.cars(a, self.farm, ds)
        self.title.text = 'Farm %s - %s' % (self.farm, AREAS[a]['name'])
        self.box.clear_widgets()
        self.holder.tok = object()
        lines = ['*Farm %s - %s - %s*' % (self.farm, AREAS[a]['name'], ds)]
        if not recs:
            self.box.add_widget(AL('No data for this date', fs=16))
            self.txt = '\n'.join(lines + ['No data'])
            return
        for r in recs:
            c = r['c']
            second = (r.get('num') or '-') if a == 'R' else r.get('product', '')
            lines.append('%s %d | %s' % (AREAS[a]['first'], r['no'], second))
            lines.append('Total Defect %% = %.1f%%' % c['tot'])
            lines += ['%s = %.1f%%' % (d, c['pct'][d]) for d in DEFECTS if c['pct'][d] > 0]
            lines.append('------')
        ag = agg(recs, a == 'P')
        lines.append('*AVERAGE (%d)*' % ag['n'])
        lines.append('Total Defect %% = %.1f%%' % ag['tot'])
        lines += ['%s = %.1f%%' % (d, ag['pct'][d]) for d in DEFECTS if ag['pct'][d] > 0]
        lines.append('Accepted %% = %.1f%%' % ag['acc'])
        self.txt = '\n'.join(lines)

        def add_avg():
            k = Card()
            k.add_widget(AL('AVERAGE (%d)' % ag['n'], fs=16))
            k.add_widget(AL('Total Defect %% = %.1f %%' % ag['tot'], fs=20, color=RED))
            defs = ['%s=%.1f%%' % (d, ag['pct'][d]) for d in DEFECTS if ag['pct'][d] > 0]
            k.add_widget(AL(' | '.join(defs) if defs else 'No defects', fs=15))
            k.add_widget(AL('Accepted %% = %.1f %%' % ag['acc'], fs=16, color=GREEN))
            self.box.add_widget(k)
        chunk_fill(self.box, recs, self.card, self.holder, 4, done=add_avg)


class HoldScr(Screen):
    def __init__(self, **kw):
        super(HoldScr, self).__init__(name='hold', **kw)
        self.edit_key = None
        root = BoxLayout(orientation='vertical')
        bar, self.title = top_bar(None)
        bar.padding = [dp(8), dp(4)]
        self.title.text = 'Holding'
        root.add_widget(bar)
        sv, box = scroll_col()
        root.add_widget(sv)
        self.ti_date = TI('date', text=today())
        box.add_widget(field_row('Date', self.ti_date))
        self.ti_pal = TI('text')
        box.add_widget(field_row('Pallet Number', self.ti_pal))
        self.sp_farm = mk_spinner('F1', FARMS)
        box.add_widget(field_row('Farm no', self.sp_farm))
        self.ti_batch = TI('text')
        box.add_widget(field_row('Batch no', self.ti_batch))
        self.ti_prod = TI('text')
        box.add_widget(field_row('Product no', self.ti_prod))
        self.ti_qty = TI('num')
        box.add_widget(field_row('Quantity ctn', self.ti_qty))
        self.sp_stat = mk_spinner('Hold', ['Hold', 'Release'], bg=RED)
        self.sp_stat.bind(text=self.on_status)
        box.add_widget(field_row('Status', self.sp_stat))
        self.l_stat = AL('HOLD - Do Not Ship', fs=18, color=RED, halign='center')
        box.add_widget(self.l_stat)
        self.ti_reason = TI('text')
        box.add_widget(field_row('Reason', self.ti_reason))
        self.ti_sig = TI('text', text=SIGN_NAME)
        box.add_widget(field_row('QC Signature', self.ti_sig))
        r = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r.add_widget(RB('Photos', bg=TEAL, on_release=self.photos))
        r.add_widget(RB('New Pallet', bg=GREEN, on_release=lambda *a: self.clear()))
        box.add_widget(r)
        r = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(8))
        r.add_widget(RB('Summaries', bg=BLUE, on_release=lambda *a: APP.open_hold_sum()))
        r.add_widget(RB('Holding PDF', bg=SLATE, on_release=self.pdf))
        box.add_widget(r)
        bot = BoxLayout(orientation='vertical', size_hint_y=None, height=dp(72), padding=[dp(10), dp(6)])
        bot.add_widget(RB('Save Pallet', bg=GREEN, h=58, on_release=self.save))
        root.add_widget(bot)
        self.add_widget(root)

    def on_status(self, w, t):
        if t == 'Hold':
            self.sp_stat.background_color = RED
            self.l_stat.text = 'HOLD - Do Not Ship'
            self.l_stat.color = RED
        else:
            self.sp_stat.background_color = GREEN
            self.l_stat.text = 'RELEASE - Can Ship'
            self.l_stat.color = GREEN

    def clear(self):
        self.edit_key = None
        self.ti_pal.text = ''
        self.ti_batch.text = ''
        self.ti_prod.text = ''
        self.ti_qty.text = ''
        self.ti_reason.text = ''
        self.sp_stat.text = 'Hold'

    def load_row(self, r):
        self.edit_key = (r['date'], r['pallet'].lower())
        self.ti_date.text = r['date']
        self.ti_pal.text = r['pallet']
        self.sp_farm.text = r['farm']
        self.ti_batch.text = r['batch']
        self.ti_prod.text = r['product']
        self.ti_qty.text = fg(r['qty'])
        self.sp_stat.text = r['status']
        self.ti_reason.text = r['reason']
        self.ti_sig.text = r['sig']

    def save(self, *a):
        ds = norm_date(self.ti_date.text)
        pal = self.ti_pal.text.strip()
        if not ds:
            toast('Wrong date')
            return
        if not pal:
            toast('Enter pallet number')
            return
        row = {'date': ds, 'pallet': pal, 'farm': self.sp_farm.text, 'batch': self.ti_batch.text.strip(),
               'product': self.ti_prod.text.strip(), 'qty': num(self.ti_qty.text),
               'status': self.sp_stat.text, 'reason': self.ti_reason.text.strip(),
               'sig': self.ti_sig.text.strip() or SIGN_NAME}
        key = (ds, pal.lower())
        if self.edit_key and self.edit_key != key:
            S.hold.pop(self.edit_key, None)
        existed = key in S.hold
        S.hold[key] = row       # same pallet + same date = UPDATE
        self.edit_key = key
        S.mark('H')
        toast(('Updated' if existed else 'Saved') + ' pallet %s - %s' % (pal, row['status']))

    def photos(self, *a):
        pal = self.ti_pal.text.strip()
        if not pal:
            toast('Enter pallet number first')
            return
        PhotoMgr('H', norm_date(self.ti_date.text) or today(), pallet=pal)

    def pdf(self, *a):
        ds = norm_date(self.ti_date.text) or today()
        if not [r for r in S.hold.values() if r['date'] == ds]:
            toast('No pallets on this date')
            return
        toast('Creating PDF...', 1.0)

        def go(dt):
            try:
                out = os.path.join(sub(AREAS['H']['daily']), 'Daily_Holding_%s.pdf' % dcode(ds))
                build_hold_pdf(ds, out)
                msgbox('PDF Ready', out)
            except Exception as e:
                msgbox('PDF Error', str(e))
        Clock.schedule_once(go, 0.3)


class HoldSum(Screen):
    def __init__(self, **kw):
        super(HoldSum, self).__init__(name='holdsum', **kw)
        self.holder = Holder()
        self.txt = ''
        self.mode = ('day', None)
        root = BoxLayout(orientation='vertical', padding=dp(10), spacing=dp(8))
        bar, self.title = top_bar(None)
        self.title.text = 'Holding Summaries'
        root.add_widget(bar)
        row = BoxLayout(size_hint_y=None, height=dp(55), spacing=dp(6))
        row.add_widget(RB('By Day', bg=TEAL, fs=15, on_release=lambda *a: self.show(('day', None))))
        row.add_widget(RB('By Farm', bg=TEAL, fs=15, on_release=lambda *a: self.show(('farm', None))))
        row.add_widget(RB('By Date', bg=TEAL, fs=15, on_release=lambda *a: ask_date(lambda d: self.show(('date', d)))))
        root.add_widget(row)
        sv, self.box = scroll_col(0)
        root.add_widget(sv)
        root.add_widget(RB('Copy for WhatsApp', bg=GREEN, on_release=self.copy))
        self.add_widget(root)

    def on_pre_enter(self, *a):
        self.show(self.mode)

    def copy(self, *a):
        Clipboard.copy(self.txt)
        toast('Copied')

    def row_card(self, r):
        k = Card()
        hold = r['status'] == 'Hold'
        k.add_widget(AL('Pallet %s | %s | Batch %s | Product %s | %s ctn | %s\nDate %s\nReason: %s' % (
            r['pallet'], r['farm'], r['batch'], r['product'], fg(r['qty']), r['status'].upper(),
            r['date'], r['reason'] or '-'), fs=15, color=RED if hold else GREEN))
        row = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(8))
        nm = r['status']
        row.add_widget(RB('Edit ' + nm, bg=BLUE, h=50, fs=15, on_release=lambda *a: APP.edit_hold(r)))
        row.add_widget(RB('Delete ' + nm, bg=RED, h=50, fs=15, on_release=lambda *a: self.delete(r)))
        k.add_widget(row)
        return k

    def delete(self, r):
        def do():
            S.hold.pop((r['date'], r['pallet'].lower()), None)
            S.mark('H')
            self.show(self.mode)
        confirm('Are you sure you want to delete this %s?' % r['status'], do)

    def show(self, mode):
        self.mode = mode
        self.box.clear_widgets()
        kind, arg = mode
        allrows = list(S.hold.values())
        groups = collections.OrderedDict()
        if kind == 'day':
            days = sorted(set(r['date'] for r in allrows), key=dsort, reverse=True)[:7]
            for d in days:
                groups['Day ' + d] = [r for r in allrows if r['date'] == d]
        elif kind == 'farm':
            for f in FARMS:
                rows = [r for r in allrows if r['farm'] == f]
                if rows:
                    groups['Farm ' + f] = rows
        else:
            groups['Date ' + arg] = [r for r in allrows if r['date'] == arg]
        lines = []
        items = []
        for g, rows in groups.items():
            rows.sort(key=lambda r: (dsort(r['date']), r['pallet']))
            st = hold_stats(rows)
            lines.append('*%s*' % g)
            lines.append(hold_line(st))
            items.append(('head', g, st))
            for r in rows:
                lines.append('Pallet %s | %s | Batch %s | Product %s | %s ctn | %s%s' % (
                    r['pallet'], r['farm'], r['batch'], r['product'], fg(r['qty']), r['status'].upper(),
                    (' | ' + r['reason']) if r['reason'] else ''))
                items.append(('row', r))
            lines.append('------')
        if not items:
            self.box.add_widget(AL('No holding data', fs=16))
            self.txt = 'No holding data'
            return
        self.txt = '\n'.join(lines)

        def build(it):
            if it[0] == 'head':
                k = Card()
                k.add_widget(AL(it[1], fs=18))
                k.add_widget(AL(hold_line(it[2]), fs=15))
                return k
            return self.row_card(it[1])
        chunk_fill(self.box, items, build, self.holder, 5)


# ============================================================ APP
class ExcellawyApp(App):
    title = 'Excellawy QC'

    def build(self):
        global APP
        APP = self
        self.ready = False
        self.stack = []
        self.active = {'R': None, 'P': None}
        Window.clearcolor = C_BG
        try:
            Window.softinput_mode = 'below_target'
        except Exception:
            pass
        self.sm = ScreenManager(transition=NoTransition())
        for s in (Welcome(), Pick(), Entry('R'), Entry('P'), CarNum(), SumScr(), HoldScr(), HoldSum()):
            self.sm.add_widget(s)
        Window.bind(on_keyboard=self.on_key)
        Clock.schedule_once(self.boot, 0.3)
        return self.sm

    def boot(self, dt):
        load_custom()
        clean_thumbs()
        errs = S.load_all()
        self.ready = True
        if errs:
            msgbox('Warning', '\n'.join(errs))

    def on_stop(self):
        try:
            S.flush()
        except Exception:
            pass

    def on_key(self, win, key, *a):
        if key == 27:
            if self.sm.current == 'welcome':
                return False
            self.back()
            return True
        return False

    # ---- navigation
    def go(self, name):
        cur = self.sm.current
        if cur != name:
            self.stack.append(cur)
            self.sm.current = name

    def back(self):
        if self.stack:
            self.sm.current = self.stack.pop()
        else:
            self.sm.current = 'welcome'

    def need_ready(self):
        if not self.ready:
            toast('Loading data...')
            return False
        return True

    def open_pick(self, p):
        if not self.need_ready():
            return
        self.sm.get_screen('pick').set_purpose(p)
        self.go('pick')

    def open_entry(self, area, farm, date):
        e = self.sm.get_screen('entry_' + area)
        e.start(farm, date)
        self.go('entry_' + area)

    def edit_car(self, area, farm, rec):
        e = self.sm.get_screen('entry_' + area)
        e.farm = farm
        e.load_rec(rec)
        self.go('entry_' + area)

    def open_sum(self, area, farm, date):
        self.sm.get_screen('sum').start(area, farm, date)
        self.go('sum')

    def open_car(self, farm, date):
        self.sm.get_screen('carnum').start(farm, date)
        self.go('carnum')

    def open_hold(self):
        if self.need_ready():
            self.go('hold')

    def open_hold_sum(self):
        self.go('holdsum')

    def edit_hold(self, row):
        self.sm.get_screen('hold').load_row(row)
        self.go('hold')

    # ---- reports
    def _gen(self, fn):
        toast('Creating PDF...', 1.0)

        def go(dt):
            try:
                out = fn()
                msgbox('PDF Ready', out)
            except Exception as e:
                msgbox('PDF Error', str(e))
        Clock.schedule_once(go, 0.3)

    def make_daily(self, area, date):
        farms = [f for f in FARMS if S.cars(area, f, date)]
        if not farms:
            toast('No cars on this date')
            return
        cfg = AREAS[area]

        def fn():
            out = os.path.join(sub(cfg['daily']), '%s_%s.pdf' % (cfg['dfile'], dcode(date)))
            return build_report(area, date, farms, False, out, '%s - %s' % (cfg['title'], date))
        self._gen(fn)

    def make_farm_report(self, area, farm, date):
        if not S.cars(area, farm, date):
            toast('No data for %s on this date' % farm)
            return
        cfg = AREAS[area]

        def fn():
            out = os.path.join(sub('Farms Reports', farm), '%s_%s_%s.pdf' % (farm, cfg['name'], dcode(date)))
            return build_report(area, date, [farm], True, out,
                                'Farm %s - %s Detailed Report - %s' % (farm, cfg['name'], date))
        self._gen(fn)


if __name__ == '__main__':
    ExcellawyApp().run()
