"""จัดหน้ารูปถ่ายสถานีใหม่: อ่านหัวข้อ+รูปของแต่ละสถานี (unit) จากทุกหน้าของไฟล์รูป แล้วจัดลงหน้า A4 ใหม่
(ตามจำนวนรูปและความสูง) เพื่อให้หน้าที่มีสถานีเดียวถูกรวมกับสถานีถัดไป ใช้ร่วมกันทั้ง Word และ PDF"""
import os
import re
import math
import pypdfium2 as pdfium
import pdfops

USABLE_W = 21.0 - 2.5 - 2.5 - 0.3
USABLE_H = 21.8                  # ความสูงเนื้อหาต่อหน้า (ซม.) ถ้าล้นจริงจะย่อรูปอัตโนมัติแล้วสร้างใหม่
MIN_CW = 4.8                     # รูปกว้างอย่างน้อยกี่ซม. ถ้าน้อยกว่านี้จะไม่รวมสถานีเพิ่มในหน้าเดียวกัน
MAX_CW = 6.0                     # ขนาดรูปมาตรฐานทั้งรายงาน (ซม.) ย่อลงเฉพาะเมื่อหน้านั้นล้น ไม่ขยายเกินนี้
MAX_UNITS = 3
SHRINK = [1.0]                   # ตัวคูณย่อรูปเพิ่ม (ใช้ตอนหน้าล้นจริงใน Word/LibreOffice)
CODE_RE = re.compile(r'^([A-Za-z]{1,5}\.[A-Za-z0-9]+\.\d+)')


def merge_blocks(blocks):
    out = []
    for b in blocks:
        if out and out[-1]['t'] == 'img' and b['t'] == 'img':
            out[-1] = dict(t='img', rows=out[-1]['rows'] + b['rows'])
        else:
            out.append(b)
    return out


def layout_page(blocks, shrink=None):
    """จัดรูปเป็น 2 คอลัมน์เสมอ (6 รูป = 3 แถว, 8 รูป = 4 แถว) กรอบรูปเท่ากันทั้งหน้า
    แล้วขยายให้เต็มพื้นที่หน้ากระดาษ -> cw = ความกว้างรูปจริง (ซม.)"""
    grids = []
    for blk in blocks:
        if blk['t'] != 'img':
            grids.append(None)
            continue
        cells = [c for row in blk['rows'] for c in row]
        cols = 1 if len(cells) <= 1 else 2
        grids.append([cells[i:i + cols] for i in range(0, len(cells), cols)])
    allc = [c for g in grids if g for row in g for c in row]
    bw = max(c['w_cm'] for c in allc) if allc else 1.0
    bh = max(c['h_cm'] for c in allc) if allc else 1.0
    text_h = 0.0
    for blk in blocks:
        if blk['t'] == 'text':
            for pr in blk['paras']:
                nl = max(1, math.ceil(len(pr['text']) * pr['size'] * 0.45 / 72 * 2.54 / USABLE_W))
                text_h += nl * pr['size'] * 1.6 / 72 * 2.54 + 0.2
    nrows = max(1, sum(len(g) for g in grids if g))
    f_w = MAX_CW / bw
    f_h = (USABLE_H - text_h - nrows * 0.55) / (nrows * bh)
    f = max(0.3, min(f_w, f_h)) * (SHRINK[0] if shrink is None else shrink)
    return dict(grids=grids, bw=bw, bh=bh, f=f, cw=bw * f)


SHEET_W = 17.4
SHEET_H = 22.0
SHEET_PT = 8.0


def sheet_pages(sheet):
    """แบ่งตาราง Excel (ตรวจสอบเครื่องแม่ข่าย/แอร์) เป็นหน้า A4 -> [item native ที่มี block 't':'sheet']
    ความสูงแถวเป็นค่าที่ประมาณจากความยาวข้อความ (กำหนดความสูงตายตัวในตาราง จึงแบ่งหน้าได้แน่นอน)"""
    ch = SHEET_PT * 0.46 * 0.03528            # ความกว้างตัวอักษรโดยประมาณ (ซม.) แบบเผื่อ
    n = len(sheet['widths'])
    need = []
    for ci in range(n):
        lens = [len(r[ci]['t']) / max(1, r[ci]['span']) for r in sheet['rows'] if not r[ci]['skip'] and r[ci]['t']]
        need.append(max(1.25, min(6.2, (max(lens) if lens else 3) * ch + 0.3)))
    k = min(1.25, SHEET_W / sum(need))
    cw = [w * k for w in need]
    k2 = SHEET_W / sum(cw)
    cw = [w * k2 for w in cw]
    lh = SHEET_PT * 1.3 * 0.03528             # ความสูงบรรทัด (ซม.)

    def row_h(row):
        n = 1
        ci = 0
        for c in row:
            if c['skip']:
                ci += 1
                continue
            w = sum(cw[ci:ci + c['span']]) - 0.2
            ci += 1
            if not c['t']:
                continue
            txt = c['t']
            per = max(1, int(w / (ch * (1.08 if c['b'] else 1.0))))
            n = max(n, -(-len(txt) // per))
        return n * lh + 0.14

    rows = [dict(cells=r, h=row_h(r)) for r in sheet['rows']]
    hdr, body = rows[:sheet['header']], rows[sheet['header']:]
    cap = (SHEET_H * SHRINK[0]) - sum(r['h'] for r in hdr)
    pages, cur, used = [], [], 0.0
    for r in body:
        if cur and used + r['h'] > cap:
            pages.append(cur)
            cur, used = [], 0.0
        cur.append(r)
        used += r['h']
    if cur:
        pages.append(cur)
    items = []
    for pg in pages:
        blk = dict(t='sheet', widths=cw, size=SHEET_PT, rows=hdr + pg, header_n=len(hdr))
        items.append(dict(kind='native', blocks=[blk], text=''))
    return items


def _item(units):
    blocks = merge_blocks([b for u in units for b in u['blocks']])
    paras = [p['text'] for b in blocks if b['t'] == 'text' for p in b['paras']]
    return dict(kind='native', blocks=blocks, text='\n'.join(paras))


def _pack(units):
    pages, cur = [], []
    for u in units:
        trial = cur + [u]
        if cur and (len(trial) > MAX_UNITS or layout_page(merge_blocks([b for x in trial for b in x['blocks']]))['cw'] < MIN_CW):
            pages.append(cur)
            cur = [u]
        else:
            cur = trial
    if cur:
        pages.append(cur)
    return [_item(p) for p in pages]


def plan_key(pages, names, outdir, tag, cancel=None, pack=True, sheets=None, page_texts=None, force_src_from=None):
    """pages = [(file, idx)] -> list ของหน้าที่จัดใหม่: dict(kind='native', blocks, text) | dict(kind='src', src=ดัชนีหน้าเดิม)"""
    os.makedirs(outdir, exist_ok=True)
    docs = {}
    items, stream = [], []
    for p, (f, i) in enumerate(pages):
        if cancel and cancel():
            raise InterruptedError('cancelled')
        if force_src_from is not None and p >= force_src_from:
            nat = None
            pdfops.LAST_SKIP[0] = 'ฝังในโปรแกรม'
        else:
          try:
            if f not in docs:
                docs[f] = pdfium.PdfDocument(f)
            nat = pdfops.extract_native(docs[f], i, outdir, '%s_%03d' % (tag, p), names=names)
          except Exception:
            nat = None
        if nat is None:
            items += _pack(stream)
            stream = []
            items.append(dict(kind='src', src=p, why=(pdfops.LAST_SKIP[0] or '')))
            continue
        if not pack:
            it_ = _item([dict(blocks=nat['blocks'])])
            it_['orig'] = p
            items.append(it_)
            continue
        for b in nat['blocks']:
            if b['t'] == 'text' or not stream:
                stream.append(dict(blocks=[b]))
            else:
                stream[-1]['blocks'].append(b)       # รูปที่ต่อจากหัวข้อ/ต่อข้ามหน้า
    items += _pack(stream)
    plan_key.replaced = 0
    if sheets:
        flag = [i for i, it in enumerate(items) if it['kind'] == 'src' and it.get('why', '').startswith('เส้น/กรอบมาก')]
        if flag:
            new = []
            for sh in sheets:
                new += sheet_pages(sh)
            out = items[:flag[0]] + new + [it for i, it in enumerate(items) if i > flag[0] and i not in flag]
            plan_key.replaced = len(flag)
            items = out
        elif force_src_from is not None:
            for i, it in enumerate(items):
                if it['kind'] == 'src' and it['src'] == force_src_from:
                    new = []
                    for sh in sheets:
                        new += sheet_pages(sh)
                    items = items[:i + 1] + new + items[i + 1:]
                    plan_key.replaced = -1
                    break
        elif page_texts:
            # ไม่มีหน้าตารางเดิม (เช่น ใช้ส่วนตรวจสอบเครื่องแม่ข่ายที่ฝังในโปรแกรม) -> แทรกต่อจากหน้าคั่น "รายงานการตรวจสอบเครื่องแม่ข่าย"
            for i, it in enumerate(items):
                idx = it.get('orig', it.get('src'))
                if idx is not None and idx < len(page_texts) and 'รายงานการตรวจสอบเครื่องแม' in re.sub(r'\s+', '', page_texts[idx] or ''):
                    new = []
                    for sh in sheets:
                        new += sheet_pages(sh)
                    items = items[:i + 1] + new + items[i + 1:]
                    plan_key.replaced = -1
                    break
    return items
