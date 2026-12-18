# -*- coding: utf-8 -*-
"""
สร้างรายงานสรุปผลการปฏิบัติงานบำรุงรักษาศูนย์ควบคุมระบบป้องกันน้ำท่วม กทม. ประจำเดือน
  python build_report.py --input "D:\\งานเดือน\\พ.ย.69" --month 11 --year 2569

อ่านข้อมูลจาก: ตาราง Excel (Water/Rain/Flood/Flow/Tunnel/Pump/Network), CM_*.xls, ลงชื่อปฏิบัติงาน*.xls
และไฟล์ PDF รูปภาพที่ทำเองไว้ (โฟลเดอร์ รูปภาพ) แล้วออกเป็น Word + PDF ฉบับสมบูรณ์ พร้อมสารบัญและเลขหน้าอัตโนมัติ
"""
import json
import argparse, os, re, sys, glob, shutil, subprocess, time, datetime as dt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import pypdf
import config
from config import CONFIG, SYSTEMS, NETWORK, CM_SYSTEMS, TH_MONTHS, TH_ABBR
import datasrc, charts, pdfops, photoplan
from docgen import Builder, PH_TAG, MARGIN_WIDE

PH_RE = re.compile(r'\[\[PHOTO:(\w+):(\d+)/(\d+)\]\]')
PACK_KEYS = ('water', 'rain', 'flood', 'flow', 'tunnel', 'pump')
PHOTO_KEYS = ['water', 'rain', 'flood', 'flow', 'tunnel', 'pump', 'network']
KEY_WORDS = {'water': ['water'], 'rain': ['rain'], 'flood': ['flood'], 'flow': ['flow'], 'tunnel': ['tunnel'],
             'pump': ['pump'], 'network': ['network', 'radar', 'server'], 'website': ['website', 'web']}


def natural(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]


def discover_photos(folder, warn):
    found = {k: [] for k in KEY_WORDS}
    if not os.path.isdir(folder):
        return found
    for f in sorted(os.listdir(folder), key=natural):
        p = os.path.join(folder, f)
        ext = os.path.splitext(f)[1].lower()
        if not os.path.isfile(p) or f.startswith('~$') or ext not in ('.pdf', '.docx', '.xlsx', '.xlsm', '.xls'):
            continue
        if ext in ('.xlsx', '.xlsm', '.xls') and not __import__('scanner').has_images(p):
            continue            # ตาราง Excel ธรรมดา ไม่ใช่ไฟล์รูป
        low = f.lower()
        hit = None
        for k in ('website', 'network', 'water', 'rain', 'flood', 'flow', 'tunnel', 'pump', 'web'):
            kk = 'website' if k == 'web' else k
            for w in KEY_WORDS[kk]:
                if w in low:
                    hit = kk
                    break
            if hit:
                break
        if hit is None:
            warn('ไฟล์ "%s" ในโฟลเดอร์รูปภาพ ไม่มีคำบอกระบบ (water/rain/flood/flow/tunnel/pump/network/website) -> ไม่ถูกนำมาใช้' % f)
            continue
        found[hit].append(p)
    return found


def anchor_find(T, start, pred):
    for i in range(start, len(T)):
        if pred(T[i]):
            return i
    return None


def analyze_layout(pdf, ctx):
    """อ่าน PDF ที่ Word/LO สร้าง -> ตำแหน่งหน้าสำรอง, หัวข้อสำคัญ (เลขหน้าแบบรายงาน)"""
    T = pdfops.texts_fast(pdf)
    AN = {}
    ph = {}
    for i, t in enumerate(T):
        for m in re.finditer(r'\[\[A:(\w+)\]\]', t):
            AN.setdefault(m.group(1), i)
        for m in PH_RE.finditer(t):
            ph.setdefault(m.group(1), []).append(i)
    toc_pages = AN.get('body')
    if toc_pages is None:
        raise RuntimeError('ไม่พบหน้าแรกของเนื้อหารายงานใน PDF ที่แปลงมา')
    g = lambda i: None if i is None else i - toc_pages + 1
    A = {k: g(v) for k, v in AN.items() if k != 'body'}
    return dict(toc_pages=toc_pages, ph=ph, A=A, total=len(T), texts=T)


def network_anchors(net_texts, start):
    """หาหน้าสำคัญในไฟล์ network.pdf (สำหรับสารบัญ)"""
    norm = lambda s: re.sub(r'\s+', '', s)
    out = {'cover': start}
    i = anchor_find(net_texts, 0, lambda t: 'CEN.02' in t)
    out['thon'] = start + (i if i is not None else 4)
    out['center'] = out['thon'] + 1
    j = anchor_find(net_texts, (i + 2) if i is not None else 0, lambda t: 'ตรวจสอบเครื่องแม' in norm(t))
    out['server'] = start + (j if j is not None else (i + 2 if i is not None else 6))
    return out


def count_cm(cm, warn):
    counts = datasrc.cm_counts(cm['rows'], warn)
    return counts, sum(sum(v.values()) for v in counts.values())


def make_charts(ctx, workdir):
    os.makedirs(workdir, exist_ok=True)
    cats, plan, act, closed = [], [], [], []
    for s in SYSTEMS:
        t = ctx['tabs'].get(s['key'])
        rows = t['rows'] if t else []
        cats.append(s['chart'])
        plan.append(len(rows))
        act.append(sum(1 for r in rows if r['date']))
        closed.append(sum(1 for r in rows if r['closed']))
    net = ctx['network']
    gen = [r for r in net if r['code'].lower().startswith('generator')]
    oth = [r for r in net if not r['code'].lower().startswith('generator')]
    for nm, rows in (('Network', oth), ('Generator', gen)):
        cats.append(nm)
        plan.append(len(rows))
        act.append(sum(1 for r in rows if r['date']))
        closed.append(sum(1 for r in rows if r['closed']))
    ctx['pm_stats'] = dict(cats=cats, plan=plan, actual=act, closed=closed)
    p = os.path.join(workdir, 'chart1.png')
    charts.chart_pm(p, 'การสรุปจำนวนการปฏิบัติงานบำรุงรักษาเชิงป้องกัน\nประจำเดือน %s %d' % (ctx['month_name'], ctx['be_year']),
                    cats, plan, act, closed)
    ctx['chart_pm'] = p
    cmc = {}
    if ctx['cm_counts'] is not None:
        tot = [sum(ctx['cm_counts'][k].values()) for k, *_ in CM_SYSTEMS]
        p = os.path.join(workdir, 'cm_total.png')
        charts.chart_single(p, 'การสรุปจำนวนงานบำรุงรักษาเชิงแก้ไขปรับปรุง\nประจำเดือน %s %d' % (ctx['month_name'], ctx['be_year']),
                            [n for _, n, _, _ in CM_SYSTEMS], tot, 'CM')
        cmc['_total'] = p
        for key, _, title, cats_ in CM_SYSTEMS:
            p = os.path.join(workdir, 'cm_%s.png' % key)
            charts.chart_single(p, title, cats_, [ctx['cm_counts'][key].get(c, 0) for c in cats_], key if key != 'pump' else 'Pump')
            cmc[key] = p
    ctx['cm_charts'] = cmc


def render_embed(final_pdf, lay, workdir, cancel=None, dpi=120, quality=72, photo_pages=None, names=None, plans=None):
    """หน้ารูปถ่ายสำหรับใส่ใน Word -> {(key, k): dict(native=..)|dict(path, landscape)}
    หน้าสถานีแยกเป็น หัวข้อ(ข้อความ)+รูป(แยกรูป) ถ้าทำได้ ที่เหลือเรนเดอร์เป็นภาพเต็มหน้า"""
    import pypdfium2 as pdfium
    os.makedirs(workdir, exist_ok=True)
    doc = pdfium.PdfDocument(final_pdf)
    srcs = {}
    out = {}
    stats = {}
    for key, idxs in lay['ph'].items():
        for k, i in enumerate(idxs):
            if cancel and cancel():
                raise Cancelled()
            pl = plans.get(key) if plans else None
            if pl is not None and k < len(pl):
                st = stats.setdefault(key, dict(native=0, image=0, why={}))
                if pl[k]['kind'] == 'native':
                    st['native'] += 1
                    out[(key, k)] = dict(native=dict(blocks=pl[k]['blocks'], shrink=pl[k].get('shrink')), landscape=False)
                    continue
                st['image'] += 1
                st['why']['ไม่แยกเป็นข้อความได้'] = st['why'].get('ไม่แยกเป็นข้อความได้', 0) + 1
            elif photo_pages and key in photo_pages and k < len(photo_pages[key]):
                f, pi = photo_pages[key][k]
                try:
                    if f not in srcs:
                        srcs[f] = pdfium.PdfDocument(f)
                    nat = pdfops.extract_native(srcs[f], pi, os.path.join(workdir, 'n_' + key), '%s_%03d' % (key, k),
                                                names=names)
                    reason = pdfops.LAST_SKIP[0]
                except Exception as e:
                    nat = None
                    reason = 'เกิดข้อผิดพลาด %s: %s' % (type(e).__name__, str(e)[:80])
                st = stats.setdefault(key, dict(native=0, image=0, why={}))
                if nat:
                    st['native'] += 1
                    out[(key, k)] = dict(native=nat, landscape=False)
                    continue
                st['image'] += 1
                st['why'][reason] = st['why'].get(reason, 0) + 1
            pg = doc[i]
            w, h = pg.get_size()
            im = pg.render(scale=dpi / 72.0).to_pil().convert('RGB')
            path = os.path.join(workdir, '%s_%03d.jpg' % (key, k))
            im.save(path, 'JPEG', quality=quality, optimize=True)
            out[(key, k)] = dict(path=path, landscape=w > h)
    render_embed.stats = stats
    return out


def export_charts(ctx, out):
    """คัดลอกรูปกราฟทั้งหมดไว้ในโฟลเดอร์ "กราฟ" (PNG ความละเอียดสูง) เผื่อนำไปแทรกในรายงานเอง"""
    d = os.path.join(out, 'กราฟ')
    os.makedirs(d, exist_ok=True)
    n = 1
    items = [('กราฟที่ 1 สรุปงานบำรุงรักษาเชิงป้องกัน', ctx.get('chart_pm'))]
    cmc = ctx.get('cm_charts') or {}
    if cmc.get('_total'):
        items.append(('กราฟที่ 2 สรุปงานเชิงแก้ไขปรับปรุง', cmc['_total']))
    for i, (key, *_r) in enumerate(CM_SYSTEMS):
        if cmc.get(key):
            items.append(('กราฟที่ %d CM %s' % (3 + i, key), cmc[key]))
    for name, src in items:
        if src and os.path.exists(src):
            shutil.copyfile(src, os.path.join(d, name + '.png'))


def toc_entries(ctx, A, pages):
    pg = lambda k: pages.get(k)
    E = [(CONFIG['toc_main_title'], 1, 'h'),
         ('1.การปฏิบัติงานซ่อมบำรุงเชิงป้องกัน (Preventive Maintenance)', 1, 'h'),
         ('2.งานซ่อมบำรุงเชิงแก้ไขและปรับปรุง (Corrective Maintenance)', pg('cm'), 'h'),
         ('ภาคผนวก', None, 'n'),
         ('ผนวก ก.เอกสารการซ่อมบำรุงเชิงป้องกัน', pg('appx_a'), 'h')]
    for s in SYSTEMS:
        if ('cover_' + s['key']) in pages or ctx['tabs'].get(s['key']):
            E.append((s['toc'], pg('cover_' + s['key']), 'i'))
    if ctx['photo_n'].get('network'):
        E += [('ระบบเชื่อมโยงเครือข่ายสถานีเรดาร์ อุปกรณ์ศูนย์ปฏิบัติการป้องกันน้ำท่วม กทม.2', pg('net_cover'), 'i'),
              ('ศูนย์ควบคุมระบบป้องกันน้ำท่วมฝั่งธนบุรี', pg('net_thon'), 'i'),
              ('รายงานบำรุงรักษาศูนย์ควบคุมระบบป้องกันน้ำท่วม สำนักการระบายน้ำ', pg('net_center'), 'i'),
              ('รายงานตรวจสอบเครื่องแม่ข่ายและอุปกรณ์ ภายในศูนย์ป้องกันน้ำท่วม', pg('net_server'), 'i')]
    E.append(('ผนวก ข เอกสารประกอบการปฏิบัติงานซ่อมบำรุงเชิงแก้ไขและปรับปรุง', pg('appx_b'), 'h'))
    if ctx['cm']:
        E.append(('สรุปผลการดำเนินงานซ่อมบำรุงเชิงแก้ไขและปรับปรุง', pg('cm_cover'), 'i'))
    E.append(('สรุปผลการดำเนินงานปรับปรุง Website', pg('web_cover'), 'i'))
    if ctx['signin']:
        E.append(('เวลาเข้าปฏิบัติงานของพนักงาน ประจำศูนย์ป้องกันน้ำท่วม กรุงเทพมหานคร', pg('time_cover'), 'h'))
    E.append(('รับรองการชำระค่าบริการฯ ตามขอบเขตงาน ข้อ 5.17', pg('cert'), 'h'))
    return E


def build_docx(ctx, path):
    b = Builder(ctx)
    b.toc(ctx['toc'])
    b.new_section(False, start_number=1)
    b.body_pm()
    if ctx['cm']:
        b.body_cm()
    b.cover(['ผนวก ก.', 'เอกสารการงานบำรุงรักษาเชิงป้องกัน', '(Preventive Maintenance)'], anchor='appx_a')
    for s in SYSTEMS:
        info = ctx['tabs'].get(s['key'])
        if not info:
            continue
        b.cover(['สรุปผลการดำเนินงานบำรุงรักษา', 'Preventive Maintenance', s['cover']], anchor='cover_' + s['key'])
        b.new_section(True)
        b.sheet_table(info, s['key'])
        b.new_section(False)
        n = ctx['photo_n'].get(s['key'], 0)
        if n:
            b.placeholder(s['key'], n, s['cover'])
    if ctx['photo_n'].get('network'):
        b.placeholder('network', ctx['photo_n']['network'], 'ระบบเชื่อมโยงเครือข่าย / ศูนย์ควบคุม / เครื่องแม่ข่าย')
    b.cover(['ผนวก ข.', 'เอกสารการซ่อมบำรุงรักษาเชิงแก้ไขปรับปรุง'], anchor='appx_b')
    if ctx['cm']:
        b.cover(['สรุปผลการดำเนินงานบำรุงรักษา', 'Corrective Maintenance'], anchor='cm_cover')
        b.new_section(False, margins=MARGIN_WIDE)
        b.cm_table(ctx['cm']['rows'])
        b.new_section(False)
    b.cover(['สรุปผลการดำเนินงานปรับปรุง Website'], anchor='web_cover')
    if ctx['photo_n'].get('website'):
        b.placeholder('website', ctx['photo_n']['website'], 'สรุปการปรับปรุง Website')
    if ctx['signin']:
        b.cover(['เวลาเข้าปฏิบัติงานของพนักงาน', 'ประจำศูนย์ป้องกันน้ำท่วม กรุงเทพมหานคร'], anchor='time_cover')
        b.signin(ctx['signin'])
    b.certificate()
    b.save(path)


def _item_key(it):
    """ข้อความต้นหน้าของหน้ารูป (รหัสสถานี) ไว้หาว่าหน้าไหนใน PDF เป็นจุดเริ่มของแต่ละหน้า"""
    for b in it['blocks']:
        if b['t'] == 'text' and b['paras']:
            t = pdfops._strip_marks(pdfops.fix_thai(b['paras'][0]['text']))
            m = re.search(r'[A-Za-z]{2,4}\.[A-Za-z0-9]{2,5}\.\d{1,3}', t)
            return re.sub(r'\s+', '', m.group(0) if m else t)[:10]
    return ''


def _overflow_items(texts, keys):
    """จาก PDF ที่จำนวนหน้าเกิน -> ดัชนีของหน้า (item) ที่ล้นไปหลายหน้า ([] ถ้าระบุไม่ได้)"""
    norm = [re.sub(r'\s+', '', pdfops._strip_marks(pdfops.fix_thai(t or ''))) for t in texts]
    starts, ptr = [], 0
    for p, t in enumerate(norm):
        if ptr < len(keys) and keys[ptr] and keys[ptr] in t:
            starts.append(p)
            ptr += 1
    if ptr != len(keys):
        return []
    starts.append(len(norm))
    return [i for i in range(len(keys)) if starts[i + 1] - starts[i] > 1]


def convert_plans(plans, photo_pages, ctx, work, converter, P, chunk=24, secs=420, budget=1800):
    """สร้างหน้ารูปที่จัดใหม่เป็น PDF ทีละชุดเล็ก ๆ ด้วย Word (มีเวลาจำกัดต่อชุด) -> (photo_final, stamp_txt)
    ชุดไหนจำนวนหน้าไม่ตรง (รูปล้น) จะย่อรูปแล้วลองใหม่ ถ้ายังไม่ได้หรือเกินเวลารวม จะโยนข้อผิดพลาด"""
    import time
    order = [(key, k) for key, pl in plans.items() for k, it in enumerate(pl) if it['kind'] == 'native']
    out = {key: [photo_pages[key][it['src']] if it['kind'] == 'src' else None for it in pl] for key, pl in plans.items()}
    stamp = {}
    pdir = os.path.join(work, 'photo_doc')
    os.makedirs(pdir, exist_ok=True)
    t0 = time.time()
    nch = max(1, -(-len(order) // chunk))
    for ci in range(0, len(order), chunk):
        part = order[ci:ci + chunk]
        P(14 + int(17 * ci / max(1, len(order))), stage='photos %d/%d' % (ci // chunk + 1, nch))
        ok = False
        keys = [_item_key(plans[key][k]) for key, k in part]
        shr = [1.0] * len(part)
        for attempt in range(8):
            pages = [dict(blocks=plans[key][k]['blocks'], shrink=shr[j]) for j, (key, k) in enumerate(part)]
            path = os.path.join(pdir, 'c%03d_%d.docx' % (ci // chunk, attempt))
            build_photo_docx(ctx, [(1, pages)], path)
            if time.time() - t0 > budget:
                raise TimeoutError('ใช้เวลาแปลงหน้ารูปเกิน %d นาที' % (budget // 60))
            pdf = pdfops.docx_to_pdf_timeout(path, pdir, converter, secs)
            if pdfops.page_count(pdf) == len(part):
                ok = True
                break
            off = _overflow_items(pdfops.texts_fast(pdf), keys)       # ย่อเฉพาะหน้าที่ล้น ไม่ย่อทั้งชุด
            for j in (off or range(len(part))):
                shr[j] *= (0.8 if off else 0.85)
            if min(shr) < 0.3:
                break
        if not ok:
            raise RuntimeError('หน้ารูปชุดที่ %d ได้จำนวนหน้าไม่ตรง (รูปล้นหน้า)' % (ci // chunk + 1))
        T = pdfops.texts_fast(pdf)
        for j, (key, k) in enumerate(part):
            out[key][k] = (pdf, j)
            stamp[(key, k)] = T[j] if j < len(T) else ''
            plans[key][k]['shrink'] = shr[j]
    return out, stamp


def build_photo_docx(ctx, runs, path):
    b = Builder(ctx)
    b.photo_runs(runs)
    b.save(path)


class Cancelled(Exception):
    pass


class _Seed(dict):
    """เลขหน้าสมมติ (3 หลัก) สำหรับรอบแรก เพื่อให้การจัดหน้าใกล้ของจริง -> สรุปได้ในสองรอบ"""
    def get(self, k, d=None):
        return 999

    def __contains__(self, k):
        return True

    def __getitem__(self, k):
        return 999


def app_dirs():
    """(โฟลเดอร์ที่เก็บ assets, โฟลเดอร์ที่เก็บ config.json)"""
    here = os.path.dirname(os.path.abspath(__file__))
    if getattr(sys, 'frozen', False):
        return getattr(sys, '_MEIPASS', here), os.path.dirname(sys.executable)
    return here, here


def main():
    ap = argparse.ArgumentParser(description='สร้างรายงานประจำเดือน (Word + PDF)')
    ap.add_argument('--input', required=True, help='โฟลเดอร์ข้อมูลของเดือน (มี ตาราง Excel, CM_*.xls, ลงชื่อปฏิบัติงาน*.xls, รูปภาพ)')
    ap.add_argument('--month', type=int, required=True, help='เดือน 1-12')
    ap.add_argument('--year', type=int, required=True, help='ปี พ.ศ. เช่น 2569')
    ap.add_argument('--output', default=None, help='โฟลเดอร์ผลลัพธ์ (ค่าเริ่มต้น <input>/ผลลัพธ์)')
    ap.add_argument('--photos', default=None, help='โฟลเดอร์ PDF รูปภาพ (ค่าเริ่มต้น <input>/รูปภาพ)')
    ap.add_argument('--converter', default='auto', choices=['auto', 'word', 'libreoffice'])
    ap.add_argument('--docx-only', action='store_true', help='สร้างเฉพาะ Word (ไม่ทำ PDF)')
    ap.add_argument('--font', default=None, help='ชื่อฟอนต์ในรายงาน (ค่าเริ่มต้น TH Sarabun New)')
    args = ap.parse_args()
    run(args.input, args.month, args.year, output=args.output, photos=args.photos, converter=args.converter,
        docx_only=args.docx_only, font=args.font)


def _seed_key(month, be, photo_n, tabs):
    import hashlib
    parts = [month, be, CONFIG['font'], sorted(photo_n.items()),
             sorted((k, [r['code'] for r in t['rows']]) for k, t in tabs.items())]
    return hashlib.md5(repr(parts).encode('utf-8')).hexdigest()[:16]


def _seed_file(key):
    import tempfile
    return os.path.join(tempfile.gettempdir(), 'amr_report_app', 'seed_%s.json' % key)


def _seed_load(key):
    try:
        with open(_seed_file(key), encoding='utf-8') as f:
            d = json.load(f)
        return dict(pages=d['pages'], sp=d['sp'])
    except Exception:
        return None


def _seed_save(key, pages, sp):
    try:
        f = _seed_file(key)
        os.makedirs(os.path.dirname(f), exist_ok=True)
        with open(f, 'w', encoding='utf-8') as fh:
            json.dump(dict(pages=dict(pages), sp=dict(sp)), fh)
    except Exception:
        pass


NETWORK_WHO = 'กิตติศักดิ์'


def network_from_text(T, month, be, warn):
    """สร้างแถวตารางที่ 7 จากข้อความในไฟล์รูปเครือข่าย (กรณีไม่มี Network.xlsx)
    วันที่มาจากหัวข้อ เช่น "RADAR.NC เรดาร์หนองจอก (7/11/2569)" ; ผู้ปฏิบัติงานใช้ค่าคงที่"""
    dre = re.compile(r'\(?\s*(\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})\s*\)?')
    def mk(d, m_, y):
        try:
            return dt.datetime((y - 543) if y > 2400 else y, m_, d)
        except ValueError:
            return None
    flat = [(i, ln) for i, t in enumerate(T) for ln in t.splitlines()]
    def find_date(code, span=3):
        for n, (i, ln) in enumerate(flat):
            if code in ln:
                for _, l2 in flat[n:n + span]:
                    m = dre.search(l2)
                    if m:
                        return mk(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                return None
        return None
    rows = []
    def add(code, name, date, hint=None):
        rows.append(dict(no=len(rows) + 1, code=code, name=name, date=date, who=NETWORK_WHO, note='', closed=False,
                         row=len(rows), hint=hint))
    nc, nk = find_date('RADAR.NC'), find_date('RADAR.NK')
    if nc:
        add('RADAR.NC', 'สถานีเรดาร์หนองจอก', nc)
    if nk:
        add('RADAR.NK', 'สถานีเรดาร์หนองแขม', nk)
    cen = find_date('CEN.02', 4)
    if cen and cen.month != month:
        # วันที่ในหัวข้อไม่ใช่เดือนที่ทำรายงาน (อาจพิมพ์ผิด) -> หาวันที่ถัดไปของเดือนนั้น
        alt = None
        n0 = next(n for n, (_, ln) in enumerate(flat) if 'CEN.02' in ln)
        for _, ln in flat[n0 + 1:]:
            for m in dre.finditer(ln):
                d_ = mk(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                if d_ and d_.month == month and (alt is None):
                    alt = d_
        warn('CEN.02: วันที่ในไฟล์รูปเครือข่ายคือ %s (ไม่ใช่เดือนที่ทำรายงาน)%s' % (
            cen.strftime('%d/%m/%Y'), (' -> ใช้ %s' % alt.strftime('%d/%m/%Y')) if alt else ''))
        cen = alt or cen
    if any('CEN.02' in ln for _, ln in flat):
        add('DDS.02', 'ศูนย์ปฏิบัติการป้องกันน้ำท่วมธนบุรี', cen, 'CEN.02')
    gdate = nk or nc
    # Generator 1 = เครื่องสีน้ำเงิน, Generator 2 = อีกเครื่อง (สีขาว) ทั้งสองเครื่องอยู่หน้าเดียวกันในไฟล์รูป
    gpg = next((i for i, t in enumerate(T)
                if any(k in t.replace(' ', '') for k in ('เครื่องกำเนิดไฟฟ้า', 'เครื่องสีน้ำเงิน', 'เครื่องสีขาว'))), None)
    if gpg is not None:
        for code in ('Generator 1', 'Generator 2'):
            add(code, 'ศูนย์ปฏิบัติการป้องกันน้ำท่วม กทม 2', gdate, gpg + 1)
    if any(r['code'].startswith('Generator') for r in rows):
        warn('Generator: ไฟล์รูปไม่ระบุวันที่ -> ใช้วันที่เดียวกับ RADAR.NK (%s) ตรวจสอบอีกครั้ง' % (gdate.strftime('%d/%m/%Y') if gdate else '-'))
    return rows


def font_installed(name):
    """ตรวจว่าฟอนต์ (เช่น TH Sarabun New) ติดตั้งในเครื่องหรือไม่ -> True / False / None (ตรวจไม่ได้)"""
    key = ''.join(ch for ch in name.lower() if ch.isalnum())
    try:
        if sys.platform == 'win32':
            dirs = [os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts'),
                    os.path.join(os.environ.get('LOCALAPPDATA', ''), 'Microsoft', 'Windows', 'Fonts')]
            names = []
            for d in dirs:
                if os.path.isdir(d):
                    names += os.listdir(d)
            flat = [''.join(ch for ch in n.lower() if ch.isalnum()) for n in names]
            alt = key.replace('new', '') if key.endswith('new') else key
            return any(key in n or alt in n for n in flat)
        out = subprocess.run(['fc-list'], capture_output=True, text=True, timeout=20).stdout.lower()
        return key in ''.join(ch for ch in out if ch.isalnum())
    except Exception:
        return None



def run(input_dir, month, be, output=None, photos=None, converter='auto', docx_only=False, font=None,
        want_docx=True, want_pdf=True, word_photos=None, progress=None, log=print, cancel=None):
    """สร้างรายงาน คืน dict(docx, pdf, qa, out, issues) ; progress(pct, total_pages=None) ; cancel() -> bool"""
    def P(pct, **kw):
        if cancel and cancel():
            raise Cancelled()
        if progress:
            try:
                progress(pct, **kw)
            except TypeError:
                progress(pct, **{k: v for k, v in kw.items() if k != 'stage'})
    class _A:  # ให้โค้ดเดิมที่อ้าง args.xxx ใช้ต่อได้
        pass
    args = _A()
    args.input, args.month, args.year, args.output, args.photos = input_dir, month, be, output, photos
    args.converter, args.docx_only = converter, docx_only
    print = log
    base, cfg_dir = app_dirs()
    config.load_config(cfg_dir)
    if font:
        CONFIG['font'] = font
    extra = []
    for d in (os.path.join(cfg_dir, 'fonts'), os.path.join(base, 'fonts')):
        extra += sorted(glob.glob(os.path.join(d, '*.ttf')) + glob.glob(os.path.join(d, '*.otf')))
    CONFIG['font_files'] = extra + list(CONFIG['font_files'])
    P(1)
    warns = []
    def warn(m):
        warns.append(m)
        print('  ! ' + m)
    t0 = time.time()
    inp = os.path.abspath(args.input)
    out = os.path.abspath(args.output or os.path.join(inp, 'ผลลัพธ์'))
    work = os.path.join(out, '_work')
    os.makedirs(work, exist_ok=True)
    tdir = os.path.join(inp, 'ตาราง Excel')
    if not os.path.isdir(tdir):
        tdir = inp
    pdir = args.photos or os.path.join(inp, 'รูปภาพ')
    month_name = TH_MONTHS[month - 1]
    print('== รายงานประจำเดือน %s %d ==' % (month_name, be))

    # ---------- 1) ข้อมูล
    print('[1/6] อ่านข้อมูล Excel')
    tabs = datasrc.load_system_tables(tdir, SYSTEMS, month, be, warn, os.path.join(base, 'assets', 'pm_templates'))
    for t_ in tabs.values():
        if t_.get('template'):
            datasrc.apply_template_period(t_, month, be)
    net_warns = []
    network = datasrc.load_network(tdir, month, be, net_warns.append)
    cm = datasrc.load_cm(inp, month, warn)
    signin = datasrc.load_signin(inp, month, be, warn)
    for k, t in tabs.items():
        print('   %-7s %4d สถานี  (%s)' % (k, len(t['rows']), os.path.basename(t['path'])))
    cm_c, cm_total = (count_cm(cm, warn) if cm else (None, 0))
    if cm:
        print('   CM     %4d งาน   (%s)' % (cm_total, os.path.basename(cm['path'])))

    P(9)
    # ---------- 2) PDF รูปภาพ
    print('[2/6] ตรวจไฟล์ PDF รูปภาพ  (%s)' % pdir)
    photos = discover_photos(pdir, warn)
    web_pdf = None
    if photos['website']:
        w = photos['website'][0]
        if w.lower().endswith(('.xlsx', '.xlsm', '.xls')):
            web_pdf = pdfops.xlsx_to_pdf(w, os.path.join(work, 'web'), args.converter)
        elif w.lower().endswith('.docx'):
            try:
                wf = os.path.join(work, 'fu_web')
                os.makedirs(wf, exist_ok=True)
                w2 = os.path.join(wf, os.path.basename(w))
                pdfops.unify_docx_fonts(w, w2, CONFIG['font'], os.path.join(base, 'assets', 'logo.jpeg'))
                w = w2
            except Exception:
                pass
            web_pdf = pdfops.docx_to_pdf(w, os.path.join(work, 'web'), args.converter)
        else:
            web_pdf = w
    # รูปถ่ายที่เป็น Word (.docx) -> แปลงเป็น PDF ก่อนใช้
    for k in PHOTO_KEYS:
        conv = []
        for f in photos[k]:
            if f.lower().endswith('.docx'):
                print('   แปลง %s เป็น PDF' % os.path.basename(f))
                fu = os.path.join(work, 'fu_' + k)
                os.makedirs(fu, exist_ok=True)
                f2 = os.path.join(fu, os.path.basename(f))
                try:
                    nfix = pdfops.unify_docx_fonts(f, f2, CONFIG['font'], os.path.join(base, 'assets', 'logo.jpeg'))
                    print('   %s: ปรับฟอนต์เป็น "%s" %d จุด' % (os.path.basename(f), CONFIG['font'], nfix))
                    f = f2
                except Exception as e:
                    print('   ปรับฟอนต์ไม่สำเร็จ (%s) ใช้ไฟล์เดิม' % e)
                conv.append(pdfops.docx_to_pdf(f, os.path.join(work, 'photo_' + k), args.converter))
            elif f.lower().endswith(('.xlsx', '.xlsm', '.xls')):
                print('   แปลง %s เป็น PDF' % os.path.basename(f))
                conv.append(pdfops.xlsx_to_pdf(f, os.path.join(work, 'photo_' + k), args.converter))
            else:
                conv.append(f)
        photos[k] = conv
    # ส่วน "รายงานการตรวจสอบเครื่องแม่ข่ายและอุปกรณ์" เหมือนกันทุกเดือน -> ฝังไว้ในโปรแกรม ใช้เมื่อไฟล์รูปเครือข่ายไม่มีส่วนนี้
    srv_asset = os.path.join(base, 'assets', 'server_section.pdf')
    srv_first = None
    if CONFIG.get('server_section', True) and os.path.exists(srv_asset):
        T0 = []
        for f in photos['network']:
            T0 += pdfops.texts_fast(f)
        if not any('BladeSystem' in re.sub(r'\s+', '', t or '') for t in T0):
            print('   ใช้ส่วนตรวจสอบเครื่องแม่ข่ายและอุปกรณ์ที่ฝังในโปรแกรม')
            srv_first = sum(pdfops.page_count(f) for f in photos['network'])
            photos['network'] = photos['network'] + [srv_asset]
    photo_pages = {}     # key -> list of (file, page_idx)
    photo_n = {}
    for k in PHOTO_KEYS:
        lst = []
        for f in photos[k]:
            lst += [(f, i) for i in range(pdfops.page_count(f))]
        photo_pages[k] = lst
        photo_n[k] = len(lst)
        if lst:
            print('   %-8s %4d หน้า  (%d ไฟล์)' % (k, len(lst), len(photos[k])))
    if web_pdf:
        photo_pages['website'] = [(web_pdf, i) for i in range(pdfops.page_count(web_pdf))]
        photo_n['website'] = len(photo_pages['website'])
        print('   website  %4d หน้า' % photo_n['website'])
    else:
        photo_n['website'] = 0
        warn('ไม่พบไฟล์ website (PDF/DOCX) -> ข้ามส่วนสรุปการปรับปรุง Website')
    for s in SYSTEMS:
        if s['key'] in tabs and not photo_n.get(s['key']):
            warn('ไม่พบ PDF รูปภาพของระบบ %s -> ไม่มีหน้ารูปภาพ และคอลัมน์ "หน้า" ว่าง' % s['key'])

    paper = (21.0, 29.7)
    print('   ขนาดกระดาษ: A4 ทั้งฉบับ')

    # ข้อความของ PDF รูปภาพ -> หาหน้าของแต่ละสถานี
    P(14)
    print('[3/6] หาหน้าของแต่ละสถานีใน PDF รูปภาพ')
    ph_texts = {}
    found = {}
    qa_date = []
    qa_missing = []
    srv_sheets = None
    _sp = datasrc.find_servercheck(tdir, inp) or os.path.join(base, 'assets', 'server_tables.xlsx')
    if _sp:
        try:
            srv_sheets = datasrc.load_servercheck(_sp)
            print('   ตารางตรวจสอบเครื่องแม่ข่าย/แอร์: ' + os.path.basename(_sp))
        except Exception as e:
            warn('อ่านไฟล์ตรวจสอบเครื่องแม่ข่าย/แอร์ไม่สำเร็จ (%s) -> ใช้ตารางเดิมในไฟล์รูปเครือข่าย' % e)
    plans = {}            # key -> หน้ารูปที่จัดใหม่ (รวมสถานีให้อยู่หน้าเดียวกัน)
    orig_T = {}
    nm = {}
    for tt in tabs.values():
        for r in (tt['rows'] if tt else []):
            nm[r['code']] = r['name']
    for r in network or []:
        nm[r['code']] = r['name']
    for k in PHOTO_KEYS:
        if not photo_pages[k]:
            continue
        T = []
        for f in photos[k]:
            T += pdfops.texts_fast(f)
        ph_texts[k] = T
        orig_T[k] = T
        if (k in PACK_KEYS and CONFIG.get('pack_photos', True)) or (k == 'network' and srv_sheets):
            try:
                pl = photoplan.plan_key(photo_pages[k], nm, os.path.join(work, 'plan_' + k), k, cancel,
                                        pack=(k in PACK_KEYS), sheets=(srv_sheets if k == 'network' else None), page_texts=T,
                                        force_src_from=(srv_first if k == 'network' else None))
                if k == 'network' and srv_sheets:
                    if photoplan.plan_key.replaced > 0:
                        print('   network  แทนหน้าตารางตรวจสอบเครื่องแม่ข่าย/แอร์เดิม %d หน้า ด้วยตารางจาก Excel' % photoplan.plan_key.replaced)
                    elif photoplan.plan_key.replaced < 0:
                        print('   network  ใส่ตารางตรวจสอบเครื่องแม่ข่าย/แอร์จาก Excel ต่อจากหน้าคั่น')
                    else:
                        warn('ไม่พบหน้าตารางตรวจสอบเครื่องแม่ข่าย/แอร์ในไฟล์รูปเครือข่าย -> ไม่ได้ใส่ตารางจาก Excel')
            except InterruptedError:
                raise Cancelled()
            except Exception as e:
                warn('จัดหน้ารูป %s ใหม่ไม่สำเร็จ (%s: %s) -> ใช้หน้าเดิมของไฟล์รูป' % (k, type(e).__name__, str(e)[:80]))
                continue
            nat_n = sum(1 for it in pl if it['kind'] == 'native')
            print('   %-8s จัดหน้ารูปใหม่ %d -> %d หน้า (แยกเป็นข้อความได้ %d หน้า)' % (k, len(photo_pages[k]), len(pl), nat_n))
            plans[k] = pl
            ph_texts[k] = [(T[it['orig']] if 'orig' in it else it['text']) if it['kind'] == 'native' else T[it['src']] for it in pl]
            photo_n[k] = len(pl)
    photo_final, stamp_txt = dict(photo_pages), {}
    if plans:
        print('   สร้างหน้ารูปที่จัดใหม่ (ทีละชุดเล็ก ๆ)')
        try:
            _out, stamp_txt = convert_plans(plans, photo_pages, dict(month=month, be_year=be, paper_cm=paper, logo=os.path.join(base, 'assets', 'logo.jpeg')),
                                            work, args.converter, P)
            photo_final.update(_out)
        except Cancelled:
            raise
        except Exception as e:
            _ok = False
            if 'network' in plans and len(plans) > 1:
                try:
                    _keep = {'network': plans['network']}
                    _out, stamp_txt = convert_plans(_keep, photo_pages, dict(month=month, be_year=be, paper_cm=paper, logo=os.path.join(base, 'assets', 'logo.jpeg')),
                                                    work, args.converter, P)
                    photo_final.update(_out)
                    for k_ in [x for x in plans if x != 'network']:
                        ph_texts[k_] = orig_T[k_]
                        photo_n[k_] = len(photo_pages[k_])
                        del plans[k_]
                    warn('จัดหน้ารูประบบอื่นใหม่ไม่สำเร็จ (%s) -> ใช้หน้าเดิม แต่ตารางตรวจสอบเครื่องแม่ข่าย/แอร์ยังใช้ได้' % str(e)[:80])
                    _ok = True
                except Cancelled:
                    raise
                except Exception:
                    _ok = False
            if _ok:
                pass
            else:
              warn('สร้างหน้ารูปที่จัดใหม่ไม่สำเร็จ (%s: %s) -> ใช้การจัดหน้ารูปแบบเดิม (ตารางจาก Excel/รูปขนาดใหญ่ใช้ไม่ได้ในรอบนี้)' % (type(e).__name__, str(e)[:100]))
            for k_ in ([] if _ok else list(plans)):
                ph_texts[k_] = orig_T[k_]
                photo_n[k_] = len(photo_pages[k_])
            if not _ok:
                plans.clear()
                photo_final, stamp_txt = dict(photo_pages), {}
    if photo_pages.get('website'):
        ph_texts['website'] = pdfops.texts_fast(photo_pages['website'][0][0])
    for s in SYSTEMS:
        k = s['key']
        if k not in tabs or k not in ph_texts:
            continue
        codes = [r['code'] for r in tabs[k]['rows']]
        f, dups = pdfops.locate_codes(ph_texts[k], codes)
        found[k] = f
        for c, a, b in dups:
            warn('%s: รหัส %s พบซ้ำในหน้า %d และ %d ของ PDF (ใช้หน้าแรก)' % (k, c, a + 1, b + 1))
        if tabs[k].get('template'):
            nod = datasrc.fill_dates_from_photos(tabs[k], f)
            odd = [r['code'] for r in tabs[k]['rows'] if r['date'] and (r['date'].year, r['date'].month) != (be - 543, month)]
            if nod:
                warn('%s: %d สถานีไม่มีวันที่ในคำบรรยายรูป (ช่องวันที่ว่าง)' % (k, nod))
            if odd:
                warn('%s: วันที่ในคำบรรยายรูปไม่ใช่เดือนที่ทำรายงาน %d สถานี (เช่น %s) ใช้ตามรูป' % (k, len(odd), ', '.join(odd[:3])))
        for r in tabs[k]['rows']:
            if r['code'] not in f:
                qa_missing.append((k, r['code'], r['name']))
            elif tabs[k].get('template'):
                continue
            elif r['date'] and f[r['code']][1]:
                d, m_, y = f[r['code']][1]
                if (d, m_) != (r['date'].day, r['date'].month):
                    qa_date.append((k, r['code'], datasrc.fmt_date(r['date']), '%d/%d/%d' % (d, m_, y)))
    if not network and 'network' in ph_texts:
        network = network_from_text(ph_texts['network'], month, be, warn)
        if network:
            warn('ไม่มี Network.xlsx -> สร้างตารางที่ 7 จากไฟล์รูปเครือข่าย (วันที่ตามไฟล์ ผู้ปฏิบัติงาน "%s")' % NETWORK_WHO)
    if not network:
        for w in net_warns:
            warn(w)
    net_hint = {}
    if 'network' in ph_texts and network:
        T = ph_texts['network']
        for r in network:
            idx = None
            h = r.get('hint')
            if isinstance(h, (int, float)):
                idx = int(h) - 1
            else:
                key = (h if isinstance(h, str) and h else r['code'])
                idx = anchor_find(T, 0, lambda t, key=key: key in t)
            if idx is not None:
                net_hint[r['code']] = idx
            else:
                qa_missing.append(('network', r['code'], r['name']))

    P(32)
    # ---------- 3) กราฟ + ctx
    print('[4/6] สร้างกราฟ')
    logo = os.path.join(base, 'assets', 'logo.jpeg')
    ctx = dict(month=month, be_year=be, month_name=month_name, tabs=tabs, network=network, cm=cm, cm_counts=cm_c,
               cm_total=cm_total, signin=signin, photo_n=photo_n, logo=logo, paper_cm=paper,
               station_pages={}, toc=[], period_text='')
    last_day = __import__('calendar').monthrange(be - 543, month)[1]
    ctx['period_text'] = '1 %s %d – %d %s %d' % (month_name, be, last_day, month_name, be)
    if font_installed(CONFIG['font']) is False:
        warn('ไม่พบฟอนต์ "%s" ในเครื่อง -> ตัวอักษรในไฟล์ Word/PDF จะเพี้ยน และตารางที่วางมาเป็นรูป (หน้ารายงานตรวจเครื่องแม่ข่าย) '
             'อาจมีตัวอักษรซ้อนกัน ติดตั้งฟอนต์แล้วสร้างรายงานใหม่' % CONFIG['font'])
    _cf = charts.setup_font(CONFIG['font_files'], CONFIG['font'])
    print('   ฟอนต์กราฟ: %s' % (_cf or 'ไม่พบฟอนต์ไทย!'))
    if not _cf:
        warn('ไม่พบฟอนต์ภาษาไทยสำหรับกราฟ -> ตัวอักษรไทยในกราฟจะเป็นกล่อง ให้ติดตั้งฟอนต์ TH Sarabun New')
    make_charts(ctx, os.path.join(work, 'charts'))

    P(38)

    # ---------- 4) docx 2 รอบ: รอบแรกวัดตำแหน่งหน้า รอบสองใส่เลขหน้าจริง
    stem = 'รายงานประจำเดือน %s %02d' % (TH_ABBR[month - 1], be % 100)
    docx_path = os.path.join(out, stem + '.docx')
    pages = _Seed()
    ctx['station_pages'] = _Seed()
    prev_sig = None
    lay = None
    # เคยทำรายงานโครงสร้างเดียวกันแล้ว (เช่น แก้ข้อมูลแล้วสั่งใหม่) -> ใช้เลขหน้าเดิมเป็นค่าเริ่มต้น ได้ผลถูกตั้งแต่รอบแรก (ข้ามอีกรอบหนึ่ง)
    seed_key = _seed_key(month, be, photo_n, tabs)
    cached = _seed_load(seed_key)
    used_seed = None
    if cached and not args.docx_only:
        pages, ctx['station_pages'] = dict(cached['pages']), dict(cached['sp'])
        used_seed = (dict(pages), dict(ctx['station_pages']))
        print('   ใช้เลขหน้าจากการสร้างครั้งก่อน (ทำรอบเดียว ถ้าตรงกัน)')
    for rnd in (1, 2, 3):
        P(38 + (rnd - 1) * 14, total_pages=(lay or {}).get('total'))
        print('[5/6] สร้าง Word รอบที่ %d' % rnd)
        ctx['toc'] = toc_entries(ctx, {}, pages)
        build_docx(ctx, docx_path)
        if args.docx_only and rnd == 1:
            print('  (docx-only) ไม่คำนวณเลขหน้า')
            break
        pdf_base = pdfops.docx_to_pdf(docx_path, os.path.join(work, 'base'), args.converter)
        P(38 + (rnd - 1) * 14 + 9)
        lay = analyze_layout(pdf_base, ctx)
        A, ph, tp = lay['A'], lay['ph'], lay['toc_pages']
        g = lambda i: i - tp + 1
        for k in PHOTO_KEYS + ['website']:
            if photo_n.get(k) and len(ph.get(k, [])) != photo_n[k]:
                raise RuntimeError('หน้าสำรองของ %s ไม่ครบ (%d/%d)' % (k, len(ph.get(k, [])), photo_n[k]))
        # เลขหน้าของสถานี
        sp = {}
        for s in SYSTEMS:
            k = s['key']
            if k in found and ph.get(k):
                for code, (i, _) in found[k].items():
                    sp[code] = g(ph[k][i])
        if 'network' in ph:
            for code, i in net_hint.items():
                sp[code] = g(ph['network'][i])
        ctx['station_pages'] = sp
        pages = {k: v for k, v in A.items() if v}
        if 'network' in ph:
            na = network_anchors(ph_texts.get('network', ['']), g(ph['network'][0]))
            pages.update(net_cover=na['cover'], net_thon=na['thon'], net_center=na['center'], net_server=na['server'])
        sig = (tuple(sorted(pages.items())), tuple((k, v[0]) for k, v in sorted(ph.items())), lay['total'])
        print('   จำนวนหน้ารวม %d หน้า (สารบัญ %d หน้า + เนื้อหา %d หน้า)' % (lay['total'], tp, lay['total'] - tp))
        P(38 + (rnd - 1) * 14 + 13, total_pages=lay['total'])
        if used_seed and rnd == 1 and used_seed == (pages, sp):
            break            # เลขหน้าที่ใส่ไว้ตรงกับผลจริงแล้ว
        if sig == prev_sig:
            break
        prev_sig = sig
    if args.docx_only:
        print('เสร็จ (เฉพาะ Word): ' + docx_path)
        return dict(docx=docx_path, pdf=None, qa=None, out=out, issues=len(warns))

    _seed_save(seed_key, pages, ctx['station_pages'])
    # ---------- 5) ประกอบ PDF สุดท้าย
    P(80, total_pages=lay['total'])
    print('[6/6] ประกอบ PDF ฉบับสมบูรณ์')
    final_pdf = os.path.join(out, stem + '.pdf')
    restamped = assemble(pdf_base, final_pdf, lay, photo_final, ph_texts, stamp_txt)
    # ---------- Word ฉบับสมบูรณ์: ใส่หน้ารูปถ่ายเป็นรูปภาพเต็มหน้าแทนหน้าว่าง
    if word_photos is None:
        word_photos = CONFIG.get('word_photos', True)
    if want_docx and word_photos and photo_n and any(photo_n.get(k) for k in list(PHOTO_KEYS) + ['website']):
        P(90, total_pages=lay['total'])
        print('   ใส่รูปถ่ายลงในไฟล์ Word (อาจใช้เวลาสักครู่)')
        try:
            for r in ctx.get('network') or []:
                nm[r['code']] = r['name']
            ctx['embed'] = render_embed(final_pdf, lay, os.path.join(work, 'embed'), cancel,
                                        photo_pages=photo_pages, names=nm, plans=plans)
            for k_, st in sorted(getattr(render_embed, 'stats', {}).items()):
                if st['image']:
                    warn('Word หน้ารูป %s: แยกเป็นข้อความ+รูปได้ %d หน้า เป็นภาพทั้งหน้า %d หน้า (%s)'
                         % (k_, st['native'], st['image'], ', '.join('%s x%d' % (w, n) for w, n in st['why'].items())))
            build_docx(ctx, docx_path)
            print('   ไฟล์ Word %.0f MB' % (os.path.getsize(docx_path) / 1048576.0))
        except Cancelled:
            raise
        except Exception as e:
            ctx['embed'] = None
            warn('ใส่รูปลงใน Word ไม่สำเร็จ (%s) -> Word จะมีหน้าว่างแทนรูปถ่าย' % e)
            build_docx(ctx, docx_path)
    # ---------- รายงานตรวจสอบ
    write_qa(os.path.join(out, 'รายงานตรวจสอบ.txt'), ctx, tabs, lay, pages, qa_missing, qa_date, restamped, warns, photo_n)
    export_charts(ctx, out)
    shutil.rmtree(work, ignore_errors=True)
    P(99)
    if not want_docx:
        try:
            os.remove(docx_path)
        except OSError:
            pass
    if not want_pdf:
        try:
            os.remove(final_pdf)
        except OSError:
            pass
    issues = len(warns) + (1 if qa_missing else 0) + (1 if qa_date else 0)
    print('\nเสร็จใน %.0f วินาที' % (time.time() - t0))
    print('  Word : ' + docx_path)
    print('  PDF  : ' + final_pdf)
    print('  ตรวจสอบ: ' + os.path.join(out, 'รายงานตรวจสอบ.txt'))
    P(100)
    return dict(docx=docx_path if want_docx else None, pdf=final_pdf if want_pdf else None,
                qa=os.path.join(out, 'รายงานตรวจสอบ.txt'), out=out, issues=issues, pages=lay['total'])


def assemble(pdf_base, final_pdf, lay, photo_pages, ph_texts, stamp_txt=None):
    ph, tp = lay['ph'], lay['toc_pages']
    slot = {}   # base page idx -> (key, k)
    for key, idxs in ph.items():
        for k, i in enumerate(idxs):
            slot[i] = (key, k)
    readers = {}
    def R(path):
        if path not in readers:
            readers[path] = pypdf.PdfReader(path)
        return readers[path]
    import pypdfium2 as pdfium
    pdocs = {}
    def D(path):
        if path not in pdocs:
            pdocs[path] = pdfium.PdfDocument(path)
        return pdocs[path]
    base = R(pdf_base)
    w = pypdf.PdfWriter()
    restamped = []
    stamp_cache = {}
    for i in range(len(base.pages)):
        if i not in slot:
            w.add_page(base.pages[i])
            continue
        key, k = slot[i]
        f, pi = photo_pages[key][k]
        pg = R(f).pages[pi]
        expect = i - tp + 1
        if stamp_txt and (key, k) in stamp_txt:
            printed = pdfops.stamped_number(stamp_txt[(key, k)])
        else:
            printed = pdfops.stamped_number(ph_texts[key][k]) if key in ph_texts and k < len(ph_texts[key]) else None
        bundled = os.path.basename(f) == 'server_section.pdf'      # หน้าที่ฝังมีเลขหน้าเดิมที่ปั๊มทับไว้แล้ว -> ปั๊มใหม่ทุกหน้า
        if bundled:
            printed = -1
        old_bb = pdfops.find_stamp_bbox(D(f), pi) if printed is not None else None
        ov = None
        if printed is not None and printed != expect and old_bb is not None:
            pw, ph_ = float(pg.mediabox.width), float(pg.mediabox.height)
            if expect not in stamp_cache:
                bb_base = pdfops.find_stamp_bbox(D(pdf_base), i)
                stamp_cache[expect] = None if bb_base is None else pdfops.render_stamp(D(pdf_base), i, bb_base)
            st = stamp_cache[expect]
            if st is not None:
                ov = pdfops.make_overlay(pw, ph_, old_bb, st[0], st[1], pad=(11.0 if bundled else 3.0))
                if not bundled:
                    restamped.append((key, printed, expect))
        wp = w.add_page(pg)              # pypdf 7: ต้องใส่หน้าเข้า writer ก่อนจึงจะ merge ได้
        if ov is not None:
            wp.merge_page(ov)
        pdfops.fit_a4(wp)                # ทุกหน้าของรายงานเป็น A4
    w.add_metadata({'/Title': os.path.splitext(os.path.basename(final_pdf))[0]})
    with open(final_pdf, 'wb') as fh:
        w.write(fh)
    return restamped


def write_qa(path, ctx, tabs, lay, pages, missing, datemis, restamped, warns, photo_n):
    L = []
    L.append('รายงานตรวจสอบการสร้างรายงานประจำเดือน %s %d   (สร้างเมื่อ %s)' % (ctx['month_name'], ctx['be_year'], dt.datetime.now().strftime('%d/%m/%Y %H:%M')))
    L.append('จำนวนหน้ารวมของรายงาน (ไม่นับสารบัญ): %d หน้า' % (lay['total'] - lay['toc_pages']))
    L.append('\n== ตำแหน่งหน้าในสารบัญ ==')
    for k, v in sorted(pages.items(), key=lambda kv: kv[1]):
        L.append('  %-14s หน้า %d' % (k, v))
    L.append('\n== สรุปงานป้องกัน (กราฟที่ 1) ==')
    st = ctx['pm_stats']
    for c, p, a, cl in zip(st['cats'], st['plan'], st['actual'], st['closed']):
        L.append('  %-14s Plan %4d  Actual %4d  ปิดระบบ %3d' % (c, p, a, cl))
    L.append('\n== สถานีที่ไม่พบรหัสในไฟล์ PDF รูปภาพ (%d) ==' % len(missing))
    for k, c, n in missing:
        L.append('  [%s] %s  %s' % (k, c, n))
    L.append('\n== วันที่ใน Excel ไม่ตรงกับวันที่ในคำบรรยายรูป (%d) ==' % len(datemis))
    for k, c, a, b in datemis:
        L.append('  [%s] %s  Excel=%s  รูป=%s' % (k, c, a, b))
    L.append('\n== หน้าของ PDF รูปภาพที่เลขหน้าไม่ตรงและถูกประทับเลขใหม่ (%d) ==' % len(restamped))
    cnt = {}
    for key, old, new in restamped:
        cnt.setdefault(key, []).append((old, new))
    for key, lst in cnt.items():
        L.append('  %s: %d หน้า (เช่น %s -> %s)' % (key, len(lst), lst[0][0], lst[0][1]))
    L.append('\n== คำเตือนระหว่างประมวลผล (%d) ==' % len(warns))
    for w in warns:
        L.append('  ' + w)
    with open(path, 'w', encoding='utf-8-sig') as f:
        f.write('\n'.join(L) + '\n')


if __name__ == '__main__':
    main()
