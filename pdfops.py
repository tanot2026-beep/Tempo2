# -*- coding: utf-8 -*-
"""งาน PDF: แปลง docx->pdf, อ่านข้อความ, หาเลขหน้าสถานี, ต่อไฟล์ และประทับเลขหน้าใหม่เมื่อไม่ตรง"""
import os, re, sys, shutil, subprocess, io, tempfile
import pypdf


def find_soffice():
    for n in ('soffice', 'libreoffice'):
        p = shutil.which(n)
        if p:
            return p
    for p in (r'C:\Program Files\LibreOffice\program\soffice.exe', r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if os.path.exists(p):
            return p
    return None


_NOWIN = 0x08000000 if sys.platform == 'win32' else 0   # ไม่เปิดหน้าต่างดำ


_PS = r"""
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($env:AMR_IN, $false, $true)
  $d.ExportAsFixedFormat($env:AMR_OUT, 17)
  $d.Close(0)
} finally { $w.Quit() }
"""


_PS_XL = r"""
$ErrorActionPreference = 'Stop'
$x = New-Object -ComObject Excel.Application
try {
  $x.Visible = $false; $x.DisplayAlerts = $false
  $x.AutomationSecurity = 3          # ไม่รันแมโครในไฟล์
  $wb = $x.Workbooks.Open($env:AMR_IN, 0, $true)
  $wb.ExportAsFixedFormat(0, $env:AMR_OUT)
  $wb.Close($false)
} finally { $x.Quit() }
"""


def _office_via_powershell(src, out, script):
    fd, ps = tempfile.mkstemp(suffix='.ps1')
    with os.fdopen(fd, 'w', encoding='utf-8-sig') as f:
        f.write(script)
    env = dict(os.environ, AMR_IN=os.path.abspath(src), AMR_OUT=os.path.abspath(out))
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps],
                           env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=1500, creationflags=_NOWIN)
    finally:
        try:
            os.remove(ps)
        except OSError:
            pass
    if r.returncode != 0 or not os.path.exists(out):
        msg = (r.stderr or r.stdout or b'').decode('utf-8', 'replace').strip().splitlines()
        raise RuntimeError(msg[0][:160] if msg else 'exit %s' % r.returncode)
    return True


def normalize_photo_xlsx(src, dst, per_page=2, log=print):
    """ไฟล์ Excel รูปถ่าย: ใส่ตัวแบ่งหน้า (Page Break) ให้ข้อมูลของแต่ละสถานีไม่ถูกตัดกลางรูป
    หาจุดเริ่มสถานีจากรหัส (เช่น FW.BBU.01) แล้วจัดหน้าละ per_page สถานี และลดสเกลให้พอดีหน้า
    คืน True ถ้าปรับแล้วบันทึกที่ dst"""
    import zipfile, openpyxl
    code = re.compile(r'[A-Z]{2,5}\.[A-Z0-9]{2,4}\.\d\d')
    try:
        wb = openpyxl.load_workbook(src, read_only=True)
        ws = wb.worksheets[0]
        starts = []
        last_row = 0
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip():
                    last_row = max(last_row, c.row)
                    if code.search(c.value) and (not starts or starts[-1] != c.row):
                        starts.append(c.row)
        wb.close()
        starts = sorted(set(starts))
        if len(starts) < 2:
            return False
        z = zipfile.ZipFile(src)
        sheet_name = 'xl/worksheets/sheet1.xml'
        if sheet_name not in z.namelist():
            return False
        xml = z.read(sheet_name).decode('utf-8')
        m = re.search(r'<sheetFormatPr[^>]*defaultRowHeight="([\d.]+)"', xml)
        default_h = float(m.group(1)) if m else 15.0
        heights = {int(r): float(h) for r, h in re.findall(r'<row r="(\d+)"[^>]*?\bht="([\d.]+)"', xml)}
        H = lambda r: heights.get(r, default_h)
        title_rows = re.search(r'Print_Titles[^>]*>[^<]*\$(\d+):\$(\d+)', z.read('xl/workbook.xml').decode('utf-8'))
        t1, t2 = (int(title_rows.group(1)), int(title_rows.group(2))) if title_rows else (0, 0)
        titles_h = sum(H(r) for r in range(t1, t2 + 1)) if t1 else 0
        # ช่วงแถวของแต่ละสถานี
        ends = [b - 1 for b in starts[1:]] + [max(last_row, starts[-1])]
        spans = list(zip(starts, ends))
        pm = re.search(r'<pageMargins[^>]*top="([\d.]+)"[^>]*bottom="([\d.]+)"', xml) or re.search(r'<pageMargins[^>]*bottom="([\d.]+)"[^>]*top="([\d.]+)"', xml)
        top = float(re.search(r'<pageMargins[^>]*\btop="([\d.]+)"', xml).group(1)) if 'top="' in xml else 0.75
        bot = float(re.search(r'<pageMargins[^>]*\bbottom="([\d.]+)"', xml).group(1)) if 'bottom="' in xml else 0.75
        ps = re.search(r'<pageSetup[^>]*paperSize="(\d+)"', xml)
        page_h_pt = {'9': 841.9, '8': 1190.6, '1': 792.0, '5': 1008.0}.get(ps.group(1) if ps else '9', 841.9)
        avail = page_h_pt - (top + bot) * 72 - 6
        cur = re.search(r'<pageSetup[^>]*\bscale="(\d+)"', xml)
        cur_scale = int(cur.group(1)) if cur else 100
        for n in (per_page, 1):
            groups = [spans[i:i + n] for i in range(0, len(spans), n)]
            need = max(titles_h + sum(sum(H(r) for r in range(a, b + 1)) for a, b in g) for g in groups)
            scale = min(cur_scale, int(avail / need * 100))
            if scale >= 70:
                break
        brks = ''.join('<brk id="%d" max="16383" man="1"/>' % g[-1][1] for g in groups[:-1])
        xml = re.sub(r'<rowBreaks.*?</rowBreaks>', '', xml, flags=re.S)
        ins = '<rowBreaks count="%d" manualBreakCount="%d">%s</rowBreaks>' % (len(groups) - 1, len(groups) - 1, brks)
        if '</headerFooter>' in xml:
            xml = xml.replace('</headerFooter>', '</headerFooter>' + ins, 1)
        else:
            xml = re.sub(r'(<pageSetup[^>]*/>)', r'\1' + ins, xml, count=1)
        xml = re.sub(r'(<pageSetup[^>]*?)\bscale="\d+"', r'\1scale="%d"' % scale, xml, count=1)
        zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
        for it in z.infolist():
            zout.writestr(it, xml.encode('utf-8') if it.filename == sheet_name else z.read(it.filename))
        zout.close()
        z.close()
        log('  จัดหน้าไฟล์ Excel รูปถ่าย: %d สถานี -> %d หน้า (หน้าละ %d สถานี, สเกล %d%%)' % (len(spans), len(groups), n, scale))
        return True
    except Exception as e:
        log('  ปรับตัวแบ่งหน้าไฟล์ Excel รูปถ่ายไม่ได้ (%s) -> ใช้ค่าเดิมในไฟล์' % e)
        return False


def xlsx_to_pdf(xl, outdir, mode='auto', log=print):
    """ไฟล์ Excel รูปถ่าย (.xlsm/.xlsx ที่มีรูปฝัง) -> PDF ตามที่ตั้งค่าพิมพ์ไว้ ; ใช้ Excel ถ้ามี ไม่งั้น LibreOffice"""
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(xl))[0] + '.pdf')
    if os.path.exists(out):
        os.remove(out)
    norm = os.path.join(outdir, os.path.splitext(os.path.basename(xl))[0] + '_fit' + os.path.splitext(xl)[1])
    if normalize_photo_xlsx(xl, norm, log=log):
        xl = norm
        out = os.path.join(outdir, os.path.splitext(os.path.basename(xl))[0] + '.pdf')
    if mode in ('auto', 'word') and sys.platform == 'win32':
        try:
            log('  แปลงไฟล์ Excel รูปถ่ายเป็น PDF ด้วย Microsoft Excel ...')
            if _office_via_powershell(xl, out, _PS_XL):
                return out
        except Exception as e:
            log('  ใช้ Excel ไม่ได้ (%s) -> ลอง LibreOffice' % e)
    return docx_to_pdf(xl, outdir, 'libreoffice', log)


def _word_via_powershell(docx, out):
    """เรียก Microsoft Word ผ่าน PowerShell (มีในทุกเครื่อง Windows) ไม่ต้องพึ่งไลบรารีเพิ่ม"""
    fd, ps = tempfile.mkstemp(suffix='.ps1')
    with os.fdopen(fd, 'w', encoding='utf-8-sig') as f:
        f.write(_PS)
    env = dict(os.environ, AMR_IN=os.path.abspath(docx), AMR_OUT=os.path.abspath(out))
    try:
        r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps],
                           env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=1500, creationflags=_NOWIN)
    finally:
        try:
            os.remove(ps)
        except OSError:
            pass
    if r.returncode != 0 or not os.path.exists(out):
        msg = (r.stderr or r.stdout or b'').decode('utf-8', 'replace').strip().splitlines()
        raise RuntimeError(msg[0][:160] if msg else 'exit %s' % r.returncode)
    return True


def docx_to_pdf(docx, outdir, mode='auto', log=print):
    """แปลงด้วย Microsoft Word (ถ้ามี) หรือ LibreOffice"""
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + '.pdf')
    if os.path.exists(out):
        os.remove(out)
    errors = []
    if mode in ('auto', 'word') and sys.platform == 'win32':
        try:
            from docx2pdf import convert
            log('  แปลงเป็น PDF ด้วย Microsoft Word ...')
            convert(os.path.abspath(docx), os.path.abspath(out))
            if os.path.exists(out):
                return out
        except Exception as e:
            errors.append('docx2pdf: %s' % e)
        try:
            if _word_via_powershell(docx, out):
                return out
        except Exception as e:
            errors.append('PowerShell/Word: %s' % e)
        if mode == 'word':
            raise RuntimeError('แปลงด้วย Word ไม่ได้ (' + '; '.join(errors) + ')')
    so = find_soffice()
    if not so:
        raise RuntimeError('แปลงเป็น PDF ไม่ได้: ไม่พบ LibreOffice' + (' และใช้ Word ไม่สำเร็จ (' + '; '.join(errors) + ')' if errors else ' / Microsoft Word'))
    log('  แปลงเป็น PDF ด้วย LibreOffice ...')
    prof = tempfile.mkdtemp(prefix='lo_prof_')
    cmd = [so, '-env:UserInstallation=file://' + prof.replace('\\', '/') if os.name != 'nt' else
           '-env:UserInstallation=file:///' + prof.replace('\\', '/'),
           '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx]
    subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=1500,
                   creationflags=_NOWIN)
    shutil.rmtree(prof, ignore_errors=True)
    if not os.path.exists(out):
        raise RuntimeError('แปลง PDF ไม่สำเร็จ: ' + docx)
    return out


def page_count(path):
    return len(pypdf.PdfReader(path).pages)


def page_size_cm(path):
    r = pypdf.PdfReader(path)
    b = r.pages[0].mediabox
    return float(b.width) / 72 * 2.54, float(b.height) / 72 * 2.54


def texts_fast(path):
    """ข้อความทุกหน้า ด้วย pdfium (เร็วกว่า pypdf มาก) ใช้กับ PDF ที่ Word/LO สร้าง (หาแค่ตัวอักษรอังกฤษ/เครื่องหมาย)"""
    try:
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(path)
        out = []
        for i in range(len(pdf)):
            tp = pdf[i].get_textpage()
            out.append(tp.get_text_range() or '')
            tp.close()
        pdf.close()
        if any(x.strip() for x in out):
            return out
        return texts(path)
    except Exception:
        return texts(path)


def texts(path, pages=None):
    r = pypdf.PdfReader(path)
    n = len(r.pages)
    out = []
    for i in range(n):
        if pages is not None and i not in pages:
            out.append('')
            continue
        try:
            out.append(r.pages[i].extract_text() or '')
        except Exception:
            out.append('')
    return out


STAMP_RE = re.compile(r'ห\s*น\s*[^\d\n]{0,14}?(\d{1,4})')


def stamped_number(text):
    m = STAMP_RE.search(text[:220])
    if not m:
        return None
    if re.match(r'\s*\+\s*\d', text[:220][m.end():]):      # เช่น "378+35" จากไฟล์ Excel -> ถือว่าไม่ตรงเสมอ
        return -1
    return int(m.group(1))


def locate_codes(page_texts, codes):
    """-> {code: (page_index, caption_date_tuple or None)} (พบครั้งแรก), และ dup list"""
    found, dups = {}, []
    pats = {c: re.compile(r'(?<![A-Za-z0-9.])' + re.escape(c) + r'(?![A-Za-z0-9])') for c in codes}
    date_re = r'.{0,200}?\((\d{1,2})\s*/\s*(\d{1,2})\s*/\s*(\d{4})'
    for i, t in enumerate(page_texts):
        if not t:
            continue
        for c, pat in pats.items():
            m = pat.search(t)
            if not m:
                continue
            if c in found:
                if found[c][0] != i:
                    dups.append((c, found[c][0], i))
                continue
            dm = re.search(re.escape(c) + date_re, t, re.S)
            found[c] = (i, (int(dm.group(1)), int(dm.group(2)), int(dm.group(3))) if dm else None)
    return found, dups


A4_PT = (595.276, 841.89)

_KEEP_FONTS = ('symbol', 'wingding', 'webding', 'segoe ui symbol', 'segoe ui emoji', 'marlett', 'mt extra', 'cambria math')


def _emf_patch_fonts(data, font):
    """แก้ชื่อฟอนต์ในรูป EMF (ตารางจาก Excel ที่วางมาเป็นรูปเวกเตอร์) ให้เป็นฟอนต์เดียวกับรายงาน"""
    import struct
    b = bytearray(data)
    if bytes(b[40:44]) != b' EMF':
        return data, 0
    new = font.encode('utf-16le')[:62]
    new = new + b'\x00' * (64 - len(new))
    i, n = 0, 0
    while i + 8 <= len(b):
        t, sz = struct.unpack_from('<II', b, i)
        if sz < 8 or i + sz > len(b):
            break
        if t == 82 and sz >= 12 + 28 + 64:                 # EMR_EXTCREATEFONTINDIRECTW
            off = i + 12 + 28
            face = bytes(b[off:off + 64]).decode('utf-16le', 'ignore').split('\x00')[0]
            if face and not any(k in face.lower() for k in _KEEP_FONTS) and face != font:
                b[off:off + 64] = new
                n += 1
        i += sz
    return bytes(b), n


def unify_docx_fonts(src, dst, font):
    """ทำสำเนา .docx ที่ใช้ฟอนต์เดียวทั้งไฟล์ (ข้อความ + รูป EMF) -> จำนวนจุดที่แก้"""
    import zipfile
    cnt = 0
    name_re = re.compile(r'(w:(?:ascii|hAnsi|cs|eastAsia)=")([^"]*)(")')

    def sub(m):
        nonlocal cnt
        v = m.group(2)
        if v == font or any(k in v.lower() for k in _KEEP_FONTS) or v.startswith('+'):
            return m.group(0)
        cnt += 1
        return m.group(1) + font + m.group(3)
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            fn = it.filename.lower()
            if fn.endswith('.emf'):
                data, k = _emf_patch_fonts(data, font)
                cnt += k
            elif fn.startswith('word/') and fn.endswith('.xml') and ('document' in fn or 'styles' in fn or 'header' in fn
                                                                      or 'footer' in fn or 'numbering' in fn):
                t = data.decode('utf-8')
                t2 = name_re.sub(sub, t)
                if t2 != t:
                    data = t2.encode('utf-8')
            zo.writestr(it, data)
    return cnt



def fit_a4(wp, tol=2.0):
    """ย่อ/ขยายหน้า (ที่อยู่ใน PdfWriter แล้ว) ให้พอดี A4 โดยคงสัดส่วนและจัดกึ่งกลาง (แนวตั้ง/แนวนอนตามหน้าเดิม)"""
    from pypdf import Transformation
    from pypdf.generic import RectangleObject
    try:
        wp.transfer_rotation_to_content()
    except Exception:
        pass
    pw, ph = float(wp.mediabox.width), float(wp.mediabox.height)
    tw, th = (A4_PT if ph >= pw else (A4_PT[1], A4_PT[0]))
    if abs(pw - tw) <= tol and abs(ph - th) <= tol:
        return
    x0, y0 = float(wp.mediabox.left), float(wp.mediabox.bottom)
    sc = min(tw / pw, th / ph)
    tx = (tw - pw * sc) / 2 - x0 * sc
    ty = (th - ph * sc) / 2 - y0 * sc
    wp.add_transformation(Transformation().scale(sc).translate(tx, ty))
    box = RectangleObject([0, 0, tw, th])
    wp.mediabox = box
    wp.cropbox = box
    wp.trimbox = box
    wp.bleedbox = box
    wp.artbox = box


def find_stamp_bbox(doc, page_idx):
    """หาตำแหน่งข้อความ "หน้าที่ N" บนหน้า (pdfium document) -> (x0, top, x1, bottom) หน่วย pt วัดจากมุมบนซ้าย
    หรือ None ถ้าไม่พบ (ใช้ตำแหน่งจริงของแต่ละหน้า เพราะขนาดกระดาษของไฟล์รูปแต่ละระบบไม่เท่ากัน)"""
    try:
        page = doc[page_idx]
        w, h = page.get_size()
        tp = page.get_textpage()
        n = min(tp.count_chars(), 220)
        t = tp.get_text_range(0, n)
        m = STAMP_RE.search(t)
        if not m:
            return None
        xs0, xs1, ys0, ys1 = [], [], [], []
        for j in range(m.start(), m.end()):
            l, b, r, tp_ = tp.get_charbox(j)
            if r - l <= 0 or tp_ - b <= 0:
                continue
            xs0.append(l); xs1.append(r); ys0.append(b); ys1.append(tp_)
        if not xs0:
            return None
        bb = (min(xs0), h - max(ys1), max(xs1), h - min(ys0))
        if bb[1] > 150:                       # ไม่ใช่หัวกระดาษ
            return None
        return bb
    except Exception:
        return None


def render_stamp(doc, page_idx, bbox, pad=1.5, scale=6):
    """ตัดภาพบริเวณ "หน้าที่ N" จากหน้าของไฟล์ที่ Word/LO สร้าง (bbox จาก find_stamp_bbox) -> PIL image"""
    page = doc[page_idx]
    w, h = page.get_size()
    x0, t, x1, b = bbox
    x0, t, x1, b = max(x0 - pad, 0), max(t - pad, 0), min(x1 + pad, w), min(b + pad, h)
    img = page.render(scale=scale, crop=(x0, h - b, w - x1, t)).to_pil()
    return img, (x1 - x0, b - t)


def make_overlay(page_w, page_h, old_bbox, img, img_size, pad=3.0):
    """ลบเลขหน้าเดิม (กล่องขาว) แล้ววางภาพ "หน้าที่ N" ใหม่ชิดขอบขวาเดิม ขนาดตัวอักษรใกล้เคียงของเดิม"""
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    ox0, ot, ox1, ob = old_bbox
    iw, ih = img_size
    oh = ob - ot
    s = min(max((oh + 3.0) / ih, 0.7), 1.3)       # ปรับให้สูงเท่าเดิม (จำกัดช่วง)
    nw, nh = iw * s, ih * s
    nx1 = ox1 + 1.5
    nx0 = nx1 - nw
    cy = (ot + ob) / 2.0
    nt, nb = cy - nh / 2.0, cy + nh / 2.0
    bx0 = min(ox0, nx0) - pad
    bx1 = max(ox1, nx1) + pad
    bt = min(ot, nt) - pad / 2
    bb = max(ob, nb) + pad / 2
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    c.setFillColorRGB(1, 1, 1)
    c.rect(bx0, page_h - bb, bx1 - bx0, bb - bt, fill=1, stroke=0)
    c.drawImage(ImageReader(img), nx0, page_h - nb, width=nw, height=nh, mask='auto')
    c.save()
    buf.seek(0)
    return pypdf.PdfReader(buf).pages[0]


# ---------------------------------------------------------------------------
# แยกหน้ารูปถ่ายสถานี (หัวข้อ + รูป) ออกมาเป็นข้อความและรูปแยก เพื่อสร้างหน้าที่แก้ไขได้ใน Word
# ---------------------------------------------------------------------------
_PUA = {0xF701: 'ิ', 0xF702: 'ี', 0xF703: 'ึ', 0xF704: 'ื',
        0xF705: '่', 0xF706: '้', 0xF707: '๊', 0xF708: '๋', 0xF709: '์',
        0xF70A: '่', 0xF70B: '้', 0xF70C: '๊', 0xF70D: '๋', 0xF70E: '์',
        0xF710: 'ั', 0xF711: 'ํ', 0xF712: '็',
        0xF713: '่', 0xF714: '้', 0xF715: '๊', 0xF716: '๋', 0xF717: '์',
        0xF718: 'ุ', 0xF719: 'ู', 0xF71A: 'ฺ'}


_STD = 'ตรวจเช็คระบบ ทำความสะอาด ระบบทำงานได้ตามปกติ'


def _strip_marks(t):
    return ''.join(ch for ch in t if not (ch in '\u0e31\u0e47\u0e48\u0e49\u0e4a\u0e4b\u0e4c\u0e4d' or '\u0e34' <= ch <= '\u0e3a')
                   and not ch.isspace()).replace('\u0e33', '\u0e32')


def _clean_caption(lines, names):
    import re, difflib
    out = []
    for i, t in enumerate(lines):
        m = re.match(r'^(\S+)\s+(.*?)\s*\((\d+/\d+/\d+)\s*\)\s*$', t)
        if m and m.group(1) in names:
            nm = names[m.group(1)]
            if difflib.SequenceMatcher(None, ''.join(m.group(2).split()), ''.join(nm.split())).ratio() < 0.97:
                t = '%s %s (%s)' % (m.group(1), nm, m.group(3))
        elif not m and difflib.SequenceMatcher(None, _strip_marks(t), _strip_marks(_STD)).ratio() > 0.8:
            t = _STD
        if t not in out:
            out.append(t)
    return out


def fix_thai(s):
    """แก้ข้อความไทยที่ดึงจาก PDF (ฟอนต์เก่า): อักขระ PUA, นิคหิต+า -> สระอำ"""
    import re
    s = ''.join(_PUA.get(ord(ch), '' if 0xE000 <= ord(ch) <= 0xF8FF else ch) for ch in s)
    s = re.sub('ํ([่-๋]?)า', lambda m: m.group(1) + 'ำ', s)
    return re.sub(r'\s+', ' ', s).strip()


def extract_native(doc, idx, outdir, tag, max_px=640, names=None):
    """doc = pypdfium2.PdfDocument ของไฟล์รูปต้นฉบับ -> dict(groups=[dict(lines, images)]) หรือ None ถ้าหน้าไม่ใช่รูปแบบหน้าสถานี"""
    import pypdfium2.raw as raw
    from PIL import ImageOps
    page = doc[idx]
    W, H = page.get_size()
    imgs = []
    for o in page.get_objects(filter=[raw.FPDF_PAGEOBJ_IMAGE]):
        l, b, r, t = o.get_bounds()
        if t > H * 0.86:          # โลโก้หัวกระดาษ
            continue
        imgs.append((l, b, r, t, o))
    if not 2 <= len(imgs) <= 12:
        return None
    if any((r - l) > W * 0.42 or (t - b) > H * 0.3 for l, b, r, t, _o in imgs):
        return None
    # รวมเป็นกลุ่ม (1 กลุ่ม = 1 สถานี) ตามช่องว่างแนวตั้ง
    imgs.sort(key=lambda x: -x[3])
    groups, cur = [], [imgs[0]]
    for im in imgs[1:]:
        if min(c[1] for c in cur) - im[3] > 35:
            groups.append(cur)
            cur = []
        cur.append(im)
    groups.append(cur)
    # บรรทัดข้อความ (เฉพาะส่วนเนื้อหา ใต้หัวกระดาษ)
    tp = page.get_textpage()
    segs = []
    for i in range(tp.count_rects()):
        l, b, r, t = tp.get_rect(i)
        if b > H * 0.88:
            continue
        segs.append((l, b, r, t, ''))
    lines = []
    for sg in sorted(segs, key=lambda x: -(x[1] + x[3]) / 2):
        yc = (sg[1] + sg[3]) / 2
        if lines and abs(lines[-1]['y'] - yc) < 5:
            lines[-1]['segs'].append(sg)
        else:
            lines.append(dict(y=yc, segs=[sg]))
    for ln in lines:
        l = min(x[0] for x in ln['segs']) - 0.5
        r = max(x[2] for x in ln['segs']) + 0.5
        b = min(x[1] for x in ln['segs'])
        t = max(x[3] for x in ln['segs'])
        ln['text'] = fix_thai(tp.get_text_bounded(l, b, r, t) or '')
    lines = [ln for ln in lines if ln['text']]
    import re
    if not any(re.match(r'^[A-Za-z]{1,5}\.[A-Za-z0-9]+(\.\d+)?\b', ln['text']) for ln in lines):
        return None
    lines = [ln for ln in lines if len(_strip_marks(ln['text'])) >= 3]
    tops = [max(c[3] for c in g) for g in groups]
    res = [dict(lines=[], images=[]) for _ in groups]
    for ln in lines:
        gi = len(groups) - 1
        for k, tp_ in enumerate(tops):      # กลุ่มแรก (จากบน) ที่อยู่ใต้บรรทัดนี้
            if ln['y'] > tp_ - 2:
                gi = k
                break
        res[gi]['lines'].append(ln['text'])
    for g in res:
        g['lines'] = _clean_caption(g['lines'], names or {})
    k_a4 = 595.3 / W if W <= H else 841.9 / W
    os.makedirs(outdir, exist_ok=True)
    n = 0
    for gi, g in enumerate(groups):
        rows = []
        for im in sorted(g, key=lambda x: (-round(x[3] / 8), x[0])):
            if not rows or abs(rows[-1][0][3] - im[3]) > 8:
                rows.append([im])
            else:
                rows[-1].append(im)
        for row in rows:
            row.sort(key=lambda x: x[0])
        res[gi]['rows'] = []
        for row in rows:
            cells = []
            for l, b, r, t, o in row:
                bm = o.get_bitmap().to_pil().convert('RGB')
                if max(bm.size) > max_px:
                    f = max_px / float(max(bm.size))
                    bm = bm.resize((max(1, int(bm.width * f)), max(1, int(bm.height * f))))
                bm = ImageOps.expand(bm, border=2, fill=(0, 0, 0))
                n += 1
                p = os.path.join(outdir, '%s_%d.jpg' % (tag, n))
                bm.save(p, "JPEG", quality=80, optimize=True)
                cells.append(dict(path=p, w_cm=(r - l) * k_a4 / 72 * 2.54, h_cm=(t - b) * k_a4 / 72 * 2.54, x=l))
            res[gi]['rows'].append(cells)
    return dict(groups=res, width_pt=W)
