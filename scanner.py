# -*- coding: utf-8 -*-
"""ตรวจและจัดไฟล์ของเดือน: รับโฟลเดอร์ (หรือรายการไฟล์) แล้วดูจากชื่อไฟล์ว่าเป็นไฟล์อะไร
แล้วจัดเข้าโครงสร้างที่ build_report ต้องการ (ตาราง Excel/, CM_*, ลงชื่อ*, รูปภาพ/)"""
import os, re, shutil

SYSTEM_KEYS = ['water', 'rain', 'flood', 'flow', 'tunnel', 'pump']
PHOTO_KEYS = ['water', 'rain', 'flood', 'flow', 'tunnel', 'pump', 'network']
EXCEL_EXT = ('.xlsx', '.xls', '.xlsm')
SKIP_DIRS = {'ผลลัพธ์', '_work', '_in', '_stage', '__pycache__', '.git'}
MONTHS_EN = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']


def natural(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]


def photo_key(filename):
    low = filename.lower()
    for k, words in (('website', ('website', 'web')), ('network', ('network', 'radar', 'server')),
                     ('water', ('water',)), ('rain', ('rain',)), ('flood', ('flood',)),
                     ('flow', ('flow',)), ('tunnel', ('tunnel',)), ('pump', ('pump',))):
        if any(w in low for w in words):
            return k
    return None


def has_images(path, minimum=2):
    """ไฟล์ Excel ที่มีรูปฝังอยู่ (xl/media) = ไฟล์รูปถ่าย ไม่ใช่ตารางข้อมูล"""
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            return sum(1 for n in z.namelist() if n.startswith('xl/media/')) >= minimum
    except Exception:
        return False


def classify(name, path=None):
    """-> (kind, key) หรือ None ; kind: excel / cm / signin / photo"""
    if name.startswith('~$') or name.startswith('.'):
        return None
    stem, ext = os.path.splitext(name)
    ext = ext.lower()
    if ext in EXCEL_EXT:
        s = stem.strip().lower()
        if path and ext in ('.xlsx', '.xlsm'):
            try:
                import datasrc
                if datasrc.is_servercheck(path):
                    return ('excel', 'servercheck')
            except Exception:
                pass
        if path and photo_key(name) and not name.startswith('รายงาน') and has_images(path):
            return ('photo', photo_key(name))
        if s in SYSTEM_KEYS or s == 'network':
            return ('excel', s)
        if s.startswith('cm_') or s.startswith('cm '):
            return ('cm', 'cm')
        if 'ลงชื่อ' in name:
            return ('signin', 'signin')
    elif ext in ('.pdf', '.docx'):
        k = photo_key(name)
        if k and not name.startswith('รายงาน'):
            return ('photo', k)
    return None


def walk_files(root):
    for d, dirs, files in os.walk(root):
        dirs[:] = [x for x in dirs if x not in SKIP_DIRS and not x.startswith('.')]
        for f in files:
            yield os.path.join(d, f)


LABELS = {'water': 'ระดับน้ำ', 'rain': 'ปริมาณน้ำฝน', 'flood': 'น้ำท่วมถนน', 'flow': 'อัตราการไหล',
          'tunnel': 'อุโมงค์', 'pump': 'สูบน้ำ', 'network': 'เครือข่าย', 'cm': 'งานซ่อม CM',
          'signin': 'ลงชื่อ SCADA', 'servercheck': 'ตรวจเครื่องแม่ข่าย/แอร์', 'website': 'เว็บไซต์'}


def scan(paths, exclude=()):
    """paths: โฟลเดอร์หนึ่งอัน หรือหลายไฟล์/โฟลเดอร์ -> dict ผลการตรวจ"""
    files = []
    for p in paths:
        if os.path.isdir(p):
            files += list(walk_files(p))
        elif os.path.isfile(p):
            files.append(p)
    exclude = set(os.path.normpath(x) for x in exclude)
    found = {}      # (kind,key) -> [paths]
    for f in files:
        if os.path.normpath(f) in exclude:
            continue
        c = classify(os.path.basename(f), f)
        if c:
            found.setdefault(c, []).append(f)
    newest = lambda lst: max(lst, key=os.path.getmtime)
    chosen = {}
    for c, lst in found.items():
        if c[0] == 'photo':
            chosen[c] = sorted(set(lst), key=lambda x: natural(os.path.basename(x)))
        elif c[0] == 'signin':
            chosen[c] = sorted(set(lst), key=os.path.getmtime)
        else:
            chosen[c] = [newest(lst)]
    has = lambda kind, key: (kind, key) in chosen
    photos_found = [k for k in PHOTO_KEYS if has('photo', k)]
    month = year = None
    cm = chosen.get(('cm', 'cm'))
    if cm:
        m = re.search(r'cm[_ ]([A-Za-z]{3})[A-Za-z]*[_ ](\d{2,4})', os.path.basename(cm[0]), re.I)
        if m and m.group(1).lower() in MONTHS_EN:
            month = MONTHS_EN.index(m.group(1).lower()) + 1
            y = int(m.group(2))
            year = 2000 + y + 543 if y < 100 else (y + 543 if y < 2400 else y)
    flist = []
    for (kind, key), lst in chosen.items():
        for f in lst:
            lab = LABELS.get(key, key)
            if kind == 'photo' and key != 'website':
                lab = 'รูปถ่าย ' + lab
            flist.append(dict(path=f, name=os.path.basename(f), label=lab, key=key, photo=(kind == 'photo' and key != 'website'), order=(0 if kind != 'photo' else 1, key)))
    flist.sort(key=lambda x: x['order'])
    for x in flist:
        del x['order']
    return dict(
        files=flist,
        systems={k: has('excel', k) for k in SYSTEM_KEYS},
        network=has('excel', 'network') or has('photo', 'network'),   # ไม่มี Network.xlsx ก็ได้ : สร้างตารางที่ 7 จากไฟล์รูปเครือข่าย
        cm=has('cm', 'cm'),
        signin=has('signin', 'signin'),
        website=has('photo', 'website'),
        photos=dict(found=len(photos_found), total=len(PHOTO_KEYS), keys=photos_found),
        month=month, year=year,
        ok=any(has('excel', k) for k in SYSTEM_KEYS) or len(photos_found) > 0,
        _chosen=chosen,
    )


def _place(src, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    if os.path.exists(dst):
        os.remove(dst)
    try:
        os.link(src, dst)           # ไม่คัดลอกจริง (เร็ว) ถ้าอยู่ไดรฟ์เดียวกัน
    except OSError:
        shutil.copy2(src, dst)


def stage(result, dest):
    """จัดไฟล์ที่ตรวจพบเข้า dest ตามโครงสร้างที่ build_report ต้องการ -> dest"""
    shutil.rmtree(dest, ignore_errors=True)
    os.makedirs(dest, exist_ok=True)
    used = set()
    def target(folder, name):
        n, i = name, 1
        while (folder, n) in used:
            stem, ext = os.path.splitext(name)
            n = '%s_%d%s' % (stem, i, ext)
            i += 1
        used.add((folder, n))
        return os.path.join(dest, folder, n) if folder else os.path.join(dest, n)
    for (kind, key), lst in result['_chosen'].items():
        for src in lst:
            name = os.path.basename(src)
            if kind == 'excel':
                _place(src, target('ตาราง Excel', name))
            elif kind in ('cm', 'signin'):
                _place(src, target('', name))
            elif kind == 'photo':
                _place(src, target('รูปภาพ', name))
    return dest
