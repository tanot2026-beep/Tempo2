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


def xlsx_to_pdf(xl, outdir, mode='auto', log=print):
    """ไฟล์ Excel รูปถ่าย (.xlsm/.xlsx ที่มีรูปฝัง) -> PDF ตามที่ตั้งค่าพิมพ์ไว้ ; ใช้ Excel ถ้ามี ไม่งั้น LibreOffice"""
    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(xl))[0] + '.pdf')
    if os.path.exists(out):
        os.remove(out)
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


def render_stamp(src_pdf, page_idx, box_pt, scale=5):
    """ตัดภาพบริเวณเลขหน้า (x0,top,x1,bottom หน่วย pt จากบนซ้าย) จาก PDF ที่ Word/LO สร้าง -> PIL image"""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(src_pdf)
    page = doc[page_idx]
    w, h = page.get_size()
    x0, t, x1, b = box_pt
    img = page.render(scale=scale, crop=(x0, h - b, w - x1, t)).to_pil()
    doc.close()
    return img


def make_overlay(page_w, page_h, box_pt, img):
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    x0, t, x1, b = box_pt
    c.setFillColorRGB(1, 1, 1)
    c.setStrokeColorRGB(1, 1, 1)
    c.rect(x0, page_h - b, x1 - x0, b - t, fill=1, stroke=0)
    c.drawImage(ImageReader(img), x0, page_h - b, width=x1 - x0, height=b - t, mask='auto')
    c.save()
    buf.seek(0)
    return pypdf.PdfReader(buf).pages[0]
