# -*- coding: utf-8 -*-
"""อ่านข้อมูลจากไฟล์ Excel (.xlsx / .xls) -> โครงสร้างข้อมูลสำหรับสร้างรายงาน"""
import os, re, glob, datetime as dt
from collections import Counter, OrderedDict

import openpyxl
try:
    import xlrd
except ImportError:  # .xls ต้องใช้ xlrd
    xlrd = None

from config import TH_ABBR, TH_MONTHS, CM_SYSTEMS


# ---------------------------------------------------------------- grid ----
class Grid:
    """ตารางค่าของ 1 ชีต (ไม่ขึ้นกับชนิดไฟล์)"""

    def __init__(self, values, fonts, merges, name):
        self.v = values            # list[list]
        self.font = fonts          # list[list[str]]
        self.merges = merges       # [(r0,c0,r1,c1)] zero-based, inclusive
        self.name = name
        self.nrows = len(values)
        self.ncols = max((len(r) for r in values), default=0)

    def get(self, r, c):
        if 0 <= r < self.nrows and 0 <= c < len(self.v[r]):
            return self.v[r][c]
        return None


def _clean(v):
    if isinstance(v, str):
        v = v.replace('\r', '')
        return v if v.strip() != '' else None
    return v


def open_workbook(path):
    """คืน (sheetnames, loader(name)->Grid)"""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.xlsm'):
        wb = openpyxl.load_workbook(path, data_only=True)

        def load(name):
            ws = wb[name]
            vals, fonts = [], []
            for row in ws.iter_rows():
                vals.append([_clean(c.value) for c in row])
                fonts.append([(c.font.name or '') if c.value is not None else '' for c in row])
            merges = [(m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1) for m in ws.merged_cells.ranges]
            return Grid(vals, fonts, merges, name)
        return wb.sheetnames, load
    if ext == '.xls':
        if xlrd is None:
            raise RuntimeError('ต้องติดตั้ง xlrd เพื่ออ่านไฟล์ .xls:  pip install xlrd')
        wb = xlrd.open_workbook(path, formatting_info=True)

        def load(name):
            sh = wb.sheet_by_name(name)
            vals, fonts = [], []
            for r in range(sh.nrows):
                rv, rf = [], []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    v = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate.xldate_as_datetime(v, wb.datemode)
                        except Exception:
                            pass
                    elif cell.ctype == xlrd.XL_CELL_EMPTY:
                        v = None
                    elif cell.ctype == xlrd.XL_CELL_NUMBER and float(v).is_integer():
                        v = int(v)
                    rv.append(_clean(v))
                    try:
                        xf = wb.xf_list[sh.cell_xf_index(r, c)]
                        rf.append(wb.font_list[xf.font_index].name if v not in (None, '') else '')
                    except Exception:
                        rf.append('')
                vals.append(rv)
                fonts.append(rf)
            merges = [(r0, c0, r1 - 1, c1 - 1) for (r0, r1, c0, c1) in sh.merged_cells]
            return Grid(vals, fonts, merges, name)
        return wb.sheet_names(), load
    raise ValueError('ไม่รู้จักชนิดไฟล์: ' + path)


def period_text_line(month, be_year):
    import calendar
    mn = TH_MONTHS[month - 1]
    return 'ระหว่างวันที่ 1 %s %d ถึง %d %s %d' % (mn, be_year, calendar.monthrange(be_year - 543, month)[1], mn, be_year)


def apply_template_period(info, month, be_year):
    """ตารางที่มาจากแม่แบบ: แก้บรรทัดหัวตาราง "ครั้งที่ N ระหว่างวันที่ ... ถึง ..." เป็นเดือนที่ทำรายงาน"""
    g = info['grid']
    for r in range(min(info['first'], 4)):
        for c in range(len(g.v[r])):
            v = g.v[r][c]
            if isinstance(v, str) and 'ระหว่างวันที่' in v:
                no = (be_year - 2568) * 12 + month          # ครั้งที่ 1 = ม.ค. 2568
                g.v[r][c] = re.sub(r'ระหว่างวันที่.*', period_text_line(month, be_year),
                                   re.sub(r'ครั้งที่\s*\d+', 'ครั้งที่ %d' % no, v), flags=re.S)


def fill_dates_from_photos(info, found):
    """ตารางจากแม่แบบ: ใส่วันที่จากคำบรรยายรูป (found[code] = (หน้า, (d, m, ปี พ.ศ.))) -> จำนวนสถานีที่ไม่มีวันที่"""
    g = info['grid']
    miss = 0
    for r in info['rows']:
        hit = found.get(r['code'])
        d = None
        if hit and hit[1]:
            dd, mm, yy = hit[1]
            try:
                d = dt.datetime(yy - 543 if yy > 2400 else yy, mm, dd)
            except ValueError:
                d = None
        r['date'] = d
        g.v[r['row']][3] = d
        if d is None:
            miss += 1
    return miss


def sheet_name_for(month, be_year):
    return '%s%02d' % (TH_ABBR[month - 1], be_year % 100)


def find_file(folder, stem, exts=('.xlsx', '.xls', '.xlsm')):
    """หาไฟล์ที่ชื่อ stem (ไม่สนตัวพิมพ์) ในโฟลเดอร์ (ไม่เอา ~$ temp file)"""
    if not folder or not os.path.isdir(folder):
        return None
    for f in sorted(os.listdir(folder)):
        base, ext = os.path.splitext(f)
        if f.startswith('~$'):
            continue
        if base.strip().lower() == stem.lower() and ext.lower() in exts:
            return os.path.join(folder, f)
    return None


# ------------------------------------------------------ ตารางระบบงาน PM ----
def fmt_date(d):
    if isinstance(d, (dt.datetime, dt.date)):
        return '%d/%d/%d' % (d.day, d.month, d.year)
    return str(d) if d not in (None, '') else '-'


def _num_row(g, r):
    v = g.get(r, 0)
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def parse_pm_sheet(g):
    """คืน dict: rows[{no,code,name,date,who,note,closed}], first_data_row, last_data_row"""
    first = None
    for r in range(g.nrows):
        if _num_row(g, r) and g.get(r, 1):
            first = r
            break
    if first is None:
        raise ValueError('ไม่พบแถวข้อมูลในชีต ' + g.name)
    # หา column หมายเหตุ (จากแถวหัวตาราง)
    note_col = None
    for r in range(first):
        for c in range(g.ncols):
            t = g.get(r, c)
            if isinstance(t, str) and 'หมายเหตุ' in t:
                note_col = c
    rows = []
    last = first
    for r in range(first, g.nrows):
        if not _num_row(g, r) or not g.get(r, 1):
            continue
        d = g.get(r, 3)
        note = ''
        if note_col is not None:
            note = ' '.join(str(g.get(r, c)) for c in range(note_col, g.ncols) if g.get(r, c))
        # ข้อความหมายเหตุอาจอยู่ในเซลล์ที่ merge ข้ามคอลัมน์
        rows.append(dict(
            no=int(g.get(r, 0)), code=str(g.get(r, 1)).strip(), name=str(g.get(r, 2) or '').strip(),
            date=d if isinstance(d, (dt.datetime, dt.date)) else None,
            who=(str(g.get(r, 4)).strip() if g.get(r, 4) else '-'),
            note=note.strip(), closed=('ปิดระบบ' in note), row=r, hint=g.get(r, 5)))
        last = r
    return dict(rows=rows, first=first, last=last, note_col=note_col)


def load_system_tables(folder, systems, month, be_year, warn, template_dir=None):
    """อ่านตารางของทุกระบบ -> OrderedDict key -> {grid, rows,...}
    ถ้าไม่มีไฟล์ Excel ของระบบนั้น (หรือไม่มีชีตของเดือนนี้) และมี template_dir -> ใช้ตารางเดือนล่าสุดที่ฝังในโปรแกรม
    (info['template']=True ; วันที่จะถูกเติมจากคำบรรยายรูปทีหลัง)"""
    sheet = sheet_name_for(month, be_year)
    out = OrderedDict()
    for s in systems:
        path = find_file(folder, s['xlsx'])
        tmpl = False
        sheet_use = None
        names = load = None
        if path:
            names, load = open_workbook(path)
            if sheet in names:
                sheet_use = sheet
            else:
                alt = [n for n in names if n.replace(' ', '') == sheet]      # ผ่อนผันช่องว่าง/จุด
                if alt:
                    sheet_use = alt[0]
                else:
                    warn('ไฟล์ %s ไม่มีชีต "%s" (มี: %s ...)' % (os.path.basename(path), sheet, ', '.join(names[-3:])))
        if sheet_use is None:
            tp = find_file(template_dir, s['xlsx']) if template_dir and os.path.isdir(template_dir) else None
            if not tp:
                if not path:
                    warn('ไม่พบไฟล์ %s.xlsx/.xls ใน %s -> ข้ามระบบนี้' % (s['xlsx'], folder))
                continue
            path = tp
            names, load = open_workbook(path)
            sheet_use = names[-1]
            tmpl = True
            warn('ระบบ %s: ไม่มีไฟล์ Excel/ชีต %s -> ใช้ตารางเดิมที่ฝังในโปรแกรม (รายชื่อสถานี ผู้ตรวจสอบ ผลตรวจ หมายเหตุ เป็นของเดือนก่อน) '
                 'วันที่ตามคำบรรยายรูป ถ้ามีการเปลี่ยนแปลงให้แนบ Excel เดือนนี้' % (s['key'], sheet))
        g = load(sheet_use)
        info = parse_pm_sheet(g)
        nos = [r['no'] for r in info['rows']]
        if nos != list(range(1, len(nos) + 1)):
            bad = [(r['no'], r.get('code')) for i, r in enumerate(info['rows']) if r['no'] != i + 1]
            if sorted(nos) == list(range(1, len(nos) + 1)):
                info['rows'].sort(key=lambda r: r['no'])
                warn('%s: แถวสลับที่ใน Excel (เช่น ลำดับ %s %s) -> จัดเรียงตามเลขลำดับ 1-%d'
                     % (os.path.basename(path), bad[0][0], bad[0][1], len(nos)))
            else:
                warn('%s: ลำดับใน Excel ไม่ต่อเนื่อง (เช่น ลำดับ %s %s) -> เรียงเลขใหม่ 1-%d ตามแถวในไฟล์'
                     % (os.path.basename(path), bad[0][0], bad[0][1], len(nos)))
                for i, r in enumerate(info['rows']):
                    r['no'] = i + 1
        info.update(grid=g, path=path, key=s['key'], template=tmpl)
        out[s['key']] = info
    return out


def load_network(folder, month, be_year, warn):
    """Network.xlsx : ลำดับ, รหัส, ชื่อสถานี, วันที่, ผู้ปฏิบัติงาน (ชีตตามเดือน)"""
    path = find_file(folder, 'Network')
    if not path:
        warn('ไม่พบ Network.xlsx (ตารางที่ 7: Radar/Generator/ศูนย์) -> ตารางที่ 7 จะว่าง')
        return []
    names, load = open_workbook(path)
    sheet = sheet_name_for(month, be_year)
    if sheet not in names:
        warn('Network.xlsx ไม่มีชีต %s' % sheet)
        return []
    g = load(sheet)
    return parse_pm_sheet(g)['rows']


# ------------------------------------------------------------------ CM ----
CM_HEAD = ['ลำดับ', 'วันที่แจ้ง', 'ใบสั่งงาน', 'เครื่องจักรอุปกรณ์', 'ลักษณะ', 'รายละเอียดการแจ้งซ่อม',
           'สาเหตุ', 'การแก้ไขปัญหา', 'สถานะ', 'Type', 'ประเภทปัญหา', 'วันที่ปฏิบัติงานเสร็จสิ้น', 'พนักงาน']

_TYPE_MAP = {'water': 'water', 'rain': 'rain', 'flood': 'flood', 'flow': 'flow',
             'tunnel': 'tunnel', 'pump': 'pump', 'center': 'center', 'web': 'center'}
_CAT_MAP = [('control', 'Controll'), ('sensor', 'Sensor'), ('comm', 'Comm'), ('network', 'Network'),
            ('power', 'Power'), ('struct', 'Structur'), ('software', 'Software'), ('cctv', 'CCTV'),
            ('air', 'Air'), ('server', 'Server'), ('generator', 'Generator'), ('lighting', 'Lighting'),
            ('printer', 'Printer'), ('telephon', 'Telephon'), ('other', 'Other')]


def norm_type(t, warn=None):
    t = (t or '').strip().lower()
    if t.startswith('tunn'):
        return 'tunnel'
    if t in _TYPE_MAP:
        return _TYPE_MAP[t]
    if warn:
        warn('CM: Type "%s" ไม่รู้จัก -> นับเป็น Center' % t)
    return 'center'


def norm_cat(c, allowed, warn=None, ctx=''):
    s = (c or '').strip().lower()
    for pref, name in _CAT_MAP:
        if s.startswith(pref):
            if name in allowed:
                return name
            break
    if s.startswith('web') or s == '':
        return 'Other'
    if warn:
        warn('CM: ประเภทปัญหา "%s" ไม่มีในกราฟ %s -> นับเป็น Other' % (c, ctx))
    return 'Other'


def load_cm(folder, month, warn):
    pats = glob.glob(os.path.join(folder, 'CM_*.xls*')) + glob.glob(os.path.join(folder, 'cm_*.xls*'))
    pats = [p for p in pats if not os.path.basename(p).startswith('~$')]
    if not pats:
        warn('ไม่พบไฟล์ CM_*.xls ใน %s' % folder)
        return None
    path = sorted(set(pats))[-1]
    names, load = open_workbook(path)
    g = load(names[0])
    # หาแถวหัวตาราง
    hdr = None
    for r in range(min(g.nrows, 10)):
        if g.get(r, 0) == 'ลำดับ':
            hdr = r
            break
    if hdr is None:
        raise ValueError('CM: ไม่พบแถวหัวตาราง "ลำดับ"')
    col = {}
    for c in range(g.ncols):
        t = g.get(hdr, c)
        if isinstance(t, str):
            col[t.strip().rstrip('.')] = c
    need = ['วันที่แจ้ง', 'ใบสั่งงาน', 'เครื่องจักรอุปกรณ์', 'ลักษณะ', 'รายละเอียดการแจ้งซ่อม', 'สาเหตุ',
            'การแก้ไขปัญหา', 'สถานะ', 'Type', 'ประเภทปัญหา', 'วันที่ปฏิบัติงานเสร็จสิ้น', 'พนักงาน']
    miss = [n for n in need if n not in col]
    if miss:
        raise ValueError('CM: ไม่พบคอลัมน์ ' + ', '.join(miss))
    rows = []
    for r in range(hdr + 1, g.nrows):
        n = g.get(r, 0)
        try:
            n = int(float(n))
        except (TypeError, ValueError):
            continue
        rec = {k: g.get(r, col[k]) for k in need}
        rec['no'] = n
        rows.append(rec)
    return dict(path=path, rows=rows)


def parse_cm_date(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v
    if isinstance(v, str):
        for f in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y %H:%M', '%d/%m/%Y'):
            try:
                return dt.datetime.strptime(v.strip(), f)
            except ValueError:
                pass
    return None


def cm_counts(rows, warn):
    """-> {system_key: Counter(category)}, และจำนวนรวม"""
    out = {k: Counter() for k, *_ in CM_SYSTEMS}
    allowed = {k: cats for k, _, _, cats in CM_SYSTEMS}
    for r in rows:
        sk = norm_type(r['Type'], warn)
        cat = norm_cat(r['ประเภทปัญหา'], allowed[sk], warn, sk)
        out[sk][cat] += 1
    return out


# -------------------------------------------------------- ลงชื่อปฏิบัติงาน ----
def load_signin(folder, month, be_year, warn):
    pats = [p for p in glob.glob(os.path.join(folder, '*ลงชื่อ*.xls*')) if not os.path.basename(p).startswith('~$')]
    if not pats:
        warn('ไม่พบไฟล์ "ลงชื่อปฏิบัติงาน ...xls" ใน %s' % folder)
        return None
    # ถ้ามีหลายไฟล์ เลือกที่ชื่อมีเดือนที่ต้องการ (เช่น พ.ย. 69) ถ้าไม่มีเลือกไฟล์ล่าสุด
    tag = '%s %02d' % (TH_ABBR[month - 1], be_year % 100)
    pick = [p for p in pats if tag in os.path.basename(p)] or sorted(pats, key=os.path.getmtime)
    path = pick[-1] if pick else pats[-1]
    names, load = open_workbook(path)
    g = None
    for n in names:
        gg = load(n)
        if any(isinstance(gg.get(r, 0), str) and 'วันที่ปฏิบัติงาน' in gg.get(r, 0) for r in range(min(gg.nrows, 10))):
            g = gg
            break
    if g is None:
        raise ValueError('ลงชื่อปฏิบัติงาน: ไม่พบหัวตาราง "วันที่ปฏิบัติงาน"')
    title = [str(g.get(r, 0)) for r in range(0, 3) if g.get(r, 0)]
    month_ok = TH_MONTHS[month - 1] in ' '.join(title)
    if not month_ok:
        warn('ลงชื่อปฏิบัติงาน: ข้อความในไฟล์ไม่ตรงเดือนที่ต้องการ (%s) : %s' % (TH_MONTHS[month - 1], ' / '.join(title)))
    hdr = [r for r in range(g.nrows) if isinstance(g.get(r, 0), str) and 'วันที่ปฏิบัติงาน' in g.get(r, 0)][0]
    days = []
    for r in range(hdr + 1, g.nrows):
        d = g.get(r, 0)
        nm = g.get(r, 1)
        if not nm and not d:
            continue
        if d:
            days.append(dict(label=str(d).strip(), people=[]))
        if days and nm:
            days[-1]['people'].append((str(nm).strip(), str(g.get(r, 3) or ''), str(g.get(r, 5) or ''), str(g.get(r, 6) or '')))
    # ตัดวันที่เกินจำนวนวันของเดือน (เช่น แม่แบบมี "31" แต่เดือนมี 30 วัน)
    import calendar
    nd = calendar.monthrange(be_year - 543, month)[1]
    keep = []
    for d in days:
        m = re.match(r'\s*(\d+)', d['label'])
        if m and int(m.group(1)) <= nd:
            keep.append(d)
        else:
            warn('ลงชื่อปฏิบัติงาน: ตัดแถว "%s" ออก (เกินจำนวนวันของเดือน)' % d['label'])
    return dict(path=path, title=title, days=keep)


# ------------------------------------------------- ตรวจสอบเครื่องแม่ข่าย/แอร์ ----
SERVERCHECK_SHEETS = ('เครื่องปรับอากาศ', 'ห้อง Server')      # ลำดับหน้าในรายงาน: แอร์ก่อน แล้วห้อง Server


def is_servercheck(path):
    """ไฟล์ Excel ที่มีชีต "ห้อง Server" และ "เครื่องปรับอากาศ" """
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            wbx = z.read('xl/workbook.xml').decode('utf-8', 'ignore')
        return all(('name="%s"' % n) in wbx for n in SERVERCHECK_SHEETS)
    except Exception:
        return False


def find_servercheck(*folders):
    for folder in folders:
        if not folder or not os.path.isdir(folder):
            continue
        for f in sorted(os.listdir(folder)):
            if f.startswith('~$') or os.path.splitext(f)[1].lower() not in ('.xlsx', '.xlsm'):
                continue
            p = os.path.join(folder, f)
            if is_servercheck(p):
                return p
    return None


def load_servercheck(path):
    """-> [dict(name, widths(ตัวอักษร), header(จำนวนแถวหัวตาราง), rows=[[cell,...]])] ตามลำดับ SERVERCHECK_SHEETS
    cell = dict(t, b, fill, al, span, skip, vcont, vstart)"""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for name in SERVERCHECK_SHEETS:
        ws = wb[name]
        nrow = ws.max_row
        ncol = max(c.column for row in ws.iter_rows() for c in row if c.value is not None)
        hspan, vcont, vstart = {}, set(), set()
        for m in ws.merged_cells.ranges:
            if m.max_col > ncol:
                continue
            if m.max_col > m.min_col:
                hspan[(m.min_row, m.min_col)] = m.max_col - m.min_col + 1
            if m.max_row > m.min_row:
                vstart.add((m.min_row, m.min_col))
                for r in range(m.min_row + 1, m.max_row + 1):
                    vcont.add((r, m.min_col))
        hdr = 1
        for r in range(1, nrow + 1):
            v = ws.cell(r, 1).value
            if isinstance(v, (int, float)):
                hdr = r - 1
                break
        rows = []
        for r in range(1, nrow + 1):
            cells, skip_until = [], 0
            for c in range(1, ncol + 1):
                cl = ws.cell(r, c)
                v = cl.value
                if isinstance(v, float) and '%' in (cl.number_format or ''):
                    t = '%d%%' % round(v * 100)
                elif isinstance(v, (int, float)) and '%' in (cl.number_format or ''):
                    t = '%d%%' % round(v * 100)
                elif isinstance(v, float) and v == int(v):
                    t = str(int(v))
                elif v is None:
                    t = ''
                else:
                    t = str(v)
                if t.startswith("'"):
                    t = t[1:]
                if (cl.font.name or '').lower() in ('wingdings', 'wingdings 2') and t in ('ü', 'þ', 'a'):
                    t = '✓'
                al = cl.alignment.horizontal if cl.alignment.horizontal in ('center', 'left', 'right') else 'left'
                skip = c <= skip_until
                span = hspan.get((r, c), 1)
                if span > 1:
                    skip_until = c + span - 1
                cells.append(dict(t=t.rstrip(), b=bool(cl.font.b), fill=(cl.fill.fill_type == 'solid'), al=al,
                                  span=span, skip=skip, vcont=(r, c) in vcont, vstart=(r, c) in vstart))
            if any(c['t'] for c in cells):
                rows.append(cells)
        widths = []
        for c in range(1, ncol + 1):
            w = ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width or 9.0
            used = any(row[c - 1]['t'] for row in rows[hdr:] if not row[c - 1]['skip'])
            widths.append(w if used else min(w, 8.0))
        out.append(dict(name=name, widths=widths, header=hdr, rows=rows))
    return out
