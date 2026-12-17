# -*- coding: utf-8 -*-
"""โปรแกรมสร้างรายงานประจำเดือน (หน้าจอ) — รันบนเครื่องนี้เท่านั้น ไม่ส่งข้อมูลออกอินเทอร์เน็ต
  python app.py          เปิดหน้าจอ (ถ้ามี pywebview จะเป็นหน้าต่างของโปรแกรม ไม่งั้นเปิดในเบราว์เซอร์)
"""
import os, sys, json, threading, time, shutil, subprocess, webbrowser, tempfile, traceback, urllib.parse
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import scanner
import build_report
from config import CONFIG, TH_MONTHS, TH_ABBR

ASSETS, CFG_DIR = build_report.app_dirs()
WEB_DIR = os.path.join(ASSETS, 'web')
WORK_ROOT = os.path.join(tempfile.gettempdir(), 'amr_report_app')
UPLOAD_DIR = os.path.join(WORK_ROOT, 'upload')

LOCK = threading.Lock()
S = dict(browser=None, sources=[], excluded=set(), source=None, picked=None, scan=None, job=None, last_ping=time.time(), cancel=False)
JOB = dict(status='idle', pct=0, total=None, stage='', result=None, error=None)


def docs_dir():
    d = os.path.join(os.path.expanduser('~'), 'Documents')
    return d if os.path.isdir(d) else os.path.expanduser('~')


def public_scan(r):
    return {k: v for k, v in r.items() if not k.startswith('_')}


def do_scan(add=(), out_dir=None):
    """รวมไฟล์/โฟลเดอร์ที่เลือกไว้ทั้งหมด (เพิ่มทีละครั้งได้) แล้วตรวจใหม่"""
    for p in add:
        if p not in S['sources']:
            S['sources'].append(p)
    if out_dir and not S['picked']:
        S['picked'] = out_dir
    r = scanner.scan(S['sources'], S['excluded'])
    S['scan'] = r
    return public_scan(r)


def pick_paths(mode):
    """เปิดหน้าต่างเลือกไฟล์ (หลายไฟล์) หรือโฟลเดอร์ของเครื่อง (tkinter) ; ไม่มี tkinter -> None ; ยกเลิก -> []"""
    try:
        import tkinter
        from tkinter import filedialog
    except Exception:
        return None
    root = tkinter.Tk()
    root.withdraw()
    try:
        root.attributes('-topmost', True)
    except Exception:
        pass
    if mode == 'files':
        ps = filedialog.askopenfilenames(title='เลือกไฟล์ข้อมูลของเดือน (เลือกได้หลายไฟล์)', filetypes=[
            ('ไฟล์ข้อมูล', '*.xlsx *.xls *.xlsm *.pdf *.docx'), ('ทุกไฟล์', '*.*')])
        res = list(ps)
    else:
        p = filedialog.askdirectory(title='เลือกโฟลเดอร์ข้อมูลของเดือน')
        res = [p] if p else []
    root.destroy()
    return res


def open_path(p):
    if sys.platform.startswith('win'):
        os.startfile(p)           # noqa
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', p])
    else:
        subprocess.Popen(['xdg-open', p])


def start_job(opt):
    r = S['scan']
    if not r or not r['ok']:
        return 'ไม่พบไฟล์ข้อมูล'
    month, be = int(opt['month']), int(opt['year'])
    stem = '%d-%02d' % (be, month)
    stage = os.path.join(WORK_ROOT, 'stage')
    if S['picked']:
        out = os.path.join(S['picked'], 'ผลลัพธ์')
    else:
        out = os.path.join(docs_dir(), 'รายงานประจำเดือน', stem)
    want_docx, want_pdf = bool(opt.get('word', True)), bool(opt.get('pdf', True))
    if not (want_docx or want_pdf):
        return 'เลือก Word หรือ PDF อย่างน้อยหนึ่งอย่าง'
    S['cancel'] = False
    JOB.update(status='running', pct=0, total=None, stage='', result=None, error=None)

    def progress(pct, total_pages=None, stage=None):
        JOB['pct'] = max(JOB['pct'], pct)
        if stage:
            JOB['stage'] = stage
        if total_pages:
            JOB['total'] = total_pages

    def worker():
        try:
            scanner.stage(r, stage)
            res = build_report.run(stage, month, be, output=out, font=(opt.get('font') or '').strip() or None,
                                   want_docx=want_docx, want_pdf=want_pdf, progress=progress,
                                   log=lambda m: None, cancel=lambda: S['cancel'])
            mb = lambda f: round(os.path.getsize(f) / 1048576, 1) if f and os.path.exists(f) else None
            res = dict(res, docx_mb=mb(res.get('docx')), pdf_mb=mb(res.get('pdf')),
                       label='%s %d' % (TH_MONTHS[month - 1], be))
            JOB.update(status='done', pct=100, result=res)
        except build_report.Cancelled:
            JOB.update(status='cancelled')
        except Exception as e:      # noqa
            traceback.print_exc()
            JOB.update(status='error', error='%s: %s' % (type(e).__name__, e))
        finally:
            shutil.rmtree(stage, ignore_errors=True)
    threading.Thread(target=worker, daemon=True).start()
    return None


def find_app_browser():
    """หา Edge / Chrome ในเครื่อง เพื่อเปิดเป็นหน้าต่างโปรแกรม (ไม่มีแถบที่อยู่/แท็บ)"""
    cands = []
    if sys.platform.startswith('win'):
        roots = [os.environ.get(k) for k in ('ProgramFiles(x86)', 'ProgramFiles', 'LOCALAPPDATA')]
        for r in filter(None, roots):
            cands += [os.path.join(r, 'Microsoft', 'Edge', 'Application', 'msedge.exe'),
                      os.path.join(r, 'Google', 'Chrome', 'Application', 'chrome.exe')]
    elif sys.platform == 'darwin':
        cands = ['/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
                 '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge']
    else:
        cands = [shutil.which(x) for x in ('google-chrome', 'chromium', 'chromium-browser', 'microsoft-edge')]
    return next((c for c in cands if c and os.path.exists(c)), None)


def open_app_window(url):
    """เปิดเป็นหน้าต่างของโปรแกรม; คืน Popen (ปิดหน้าต่าง = ปิดโปรแกรม) หรือ None"""
    exe = find_app_browser()
    if not exe:
        return None
    prof = os.path.join(WORK_ROOT, 'browser_profile')
    os.makedirs(prof, exist_ok=True)
    try:
        return subprocess.Popen([exe, '--app=' + url, '--window-size=1100,780', '--user-data-dir=' + prof,
                                 '--no-first-run', '--no-default-browser-check'])
    except OSError:
        return None


class H(BaseHTTPRequestHandler):
    protocol_version = 'HTTP/1.1'

    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype='application/json; charset=utf-8'):
        if not isinstance(body, bytes):
            body = json.dumps(body, ensure_ascii=False).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def _json(self):
        n = int(self.headers.get('Content-Length') or 0)
        return json.loads(self.rfile.read(n).decode('utf-8') or '{}') if n else {}

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        if u.path in ('/', '/index.html'):
            with open(os.path.join(WEB_DIR, 'index.html'), 'rb') as f:
                return self._send(200, f.read(), 'text/html; charset=utf-8')
        if u.path == '/logo.png':
            p = os.path.join(ASSETS, 'assets', 'icon.png')
            with open(p, 'rb') as f:
                return self._send(200, f.read(), 'image/png')
        if u.path == '/api/config':
            S['last_ping'] = time.time()
            y = time.localtime().tm_year + 543
            return self._send(200, dict(font=CONFIG['font'], months=TH_MONTHS, years=[y - 1, y, y + 1],
                                        month=time.localtime().tm_mon, year=y))
        if u.path == '/api/progress':
            S['last_ping'] = time.time()
            d = dict(JOB)
            d['pages_done'] = int(d['total'] * d['pct'] / 100) if d.get('total') else None
            return self._send(200, d)
        self._send(404, {'error': 'not found'})

    def do_PUT(self):
        u = urllib.parse.urlparse(self.path)
        if u.path != '/api/upload':
            return self._send(404, {'error': 'not found'})
        rel = urllib.parse.parse_qs(u.query).get('rel', [''])[0].replace('\\', '/')
        parts = [x for x in rel.split('/') if x not in ('', '.', '..')]
        if not parts:
            return self._send(400, {'error': 'bad path'})
        dst = os.path.join(UPLOAD_DIR, *parts)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        n = int(self.headers.get('Content-Length') or 0)
        with open(dst, 'wb') as f:
            while n > 0:
                chunk = self.rfile.read(min(1 << 20, n))
                if not chunk:
                    break
                f.write(chunk)
                n -= len(chunk)
        self._send(200, {'ok': True})

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        try:
            d = self._json()
            if u.path == '/api/upload-begin':
                os.makedirs(UPLOAD_DIR, exist_ok=True)
                return self._send(200, {'ok': True})
            if u.path == '/api/scan-upload':
                return self._send(200, do_scan([UPLOAD_DIR]))
            if u.path == '/api/pick':
                ps = pick_paths(d.get('mode', 'folder'))
                if ps is None:
                    return self._send(200, {'unsupported': True})
                if not ps:
                    return self._send(200, {'cancelled': True})
                first = ps[0]
                return self._send(200, do_scan(ps, out_dir=first if os.path.isdir(first) else os.path.dirname(first)))
            if u.path == '/api/remove':
                S['excluded'].add(os.path.normpath(d.get('path', '')))
                return self._send(200, do_scan())
            if u.path == '/api/start':
                err = start_job(d)
                return self._send(200, {'error': err} if err else {'ok': True})
            if u.path == '/api/cancel':
                S['cancel'] = True
                return self._send(200, {'ok': True})
            if u.path == '/api/reset':
                JOB.update(status='idle', pct=0, total=None, result=None, error=None)
                S.update(scan=None, source=None, picked=None, sources=[], excluded=set())
                shutil.rmtree(UPLOAD_DIR, ignore_errors=True)
                return self._send(200, {'ok': True})
            if u.path == '/api/open':
                res = JOB.get('result') or {}
                target = dict(docx=res.get('docx'), pdf=res.get('pdf'), qa=res.get('qa'), folder=res.get('out')).get(d.get('what'))
                if not target or not os.path.exists(target):
                    return self._send(200, {'error': 'ไม่พบไฟล์'})
                open_path(target)
                return self._send(200, {'ok': True})
            if u.path == '/api/bye':
                S['bye'] = time.time()
                return self._send(200, {'ok': True})
            if u.path == '/api/ping':
                S['last_ping'] = time.time()
                return self._send(200, {'ok': True})
            if u.path == '/api/quit':
                self._send(200, {'ok': True})
                b = S.get('browser')
                if b:
                    try:
                        b.terminate()
                    except OSError:
                        pass
                threading.Thread(target=lambda: (time.sleep(0.3), os._exit(0)), daemon=True).start()
                return
        except Exception as e:      # noqa
            traceback.print_exc()
            return self._send(500, {'error': '%s: %s' % (type(e).__name__, e)})
        self._send(404, {'error': 'not found'})


def watchdog(idle=150):
    """ปิดโปรแกรมเองเมื่อปิดหน้าต่างเบราว์เซอร์แล้ว (ไม่มีสัญญาณจากหน้าเว็บ) และไม่มีงานค้าง"""
    while True:
        time.sleep(1)
        if JOB['status'] == 'running':
            continue
        now = time.time()
        bye = S.get('bye')
        if bye and S['last_ping'] < bye and now - bye > 4:        # ปิดหน้าต่างแล้วไม่มีใครกลับมา
            os._exit(0)
        if now - S['last_ping'] > idle:
            os._exit(0)


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('--port', type=int, default=0)
    ap.add_argument('--no-open', action='store_true')
    ap.add_argument('--no-watchdog', action='store_true')
    a = ap.parse_args()
    shutil.rmtree(UPLOAD_DIR, ignore_errors=True)   # ไม่เอาไฟล์ค้างจากครั้งก่อน
    srv = ThreadingHTTPServer(('127.0.0.1', a.port), H)
    port = srv.server_address[1]
    url = 'http://127.0.0.1:%d/' % port
    print('เปิดที่ ' + url)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    S['last_ping'] = time.time()
    if not a.no_watchdog:
        threading.Thread(target=watchdog, daemon=True).start()
    if a.no_open:
        while True:
            time.sleep(3600)
    proc = open_app_window(url)
    if proc:
        S['browser'] = proc
        # Edge/Chrome บางเครื่องส่งต่อให้โปรเซสอื่นแล้วโปรเซสนี้จบทันที จึงไม่ใช้ proc.wait()
        # ปิดโปรแกรมด้วยสัญญาณ /api/bye จากหน้าเว็บ + watchdog แทน
        while True:
            time.sleep(3600)
    try:
        import webview            # ถ้าติดตั้ง pywebview ไว้จะเป็นหน้าต่างของโปรแกรมเอง
        webview.create_window('สร้างรายงานประจำเดือน', url, width=1100, height=760, min_size=(900, 640))
        webview.start()
        os._exit(0)
    except ImportError:
        webbrowser.open(url)
        while True:
            time.sleep(3600)


if __name__ == '__main__':
    try:
        main()
    except BaseException:
        try:
            os.makedirs(WORK_ROOT, exist_ok=True)
            with open(os.path.join(WORK_ROOT, 'app.log'), 'a', encoding='utf-8') as f:
                f.write(traceback.format_exc() + '\n')
        except OSError:
            pass
        raise
