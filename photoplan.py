"""จัดหน้ารูปถ่ายสถานีใหม่: อ่านหัวข้อ+รูปของแต่ละสถานี (unit) จากทุกหน้าของไฟล์รูป แล้วจัดลงหน้า A4 ใหม่
(ตามจำนวนรูปและความสูง) เพื่อให้หน้าที่มีสถานีเดียวถูกรวมกับสถานีถัดไป ใช้ร่วมกันทั้ง Word และ PDF"""
import os
import re
import math
import pypdfium2 as pdfium
import pdfops

USABLE_W = 21.0 - 2.5 - 2.5 - 0.3
USABLE_H = 19.8                  # ความสูงเนื้อหาที่ปลอดภัยต่อหน้า (ซม.)
MIN_RATIO = 0.82                 # ย่อรูปได้ไม่เกินนี้ก่อนจะขึ้นหน้าใหม่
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


def layout_page(blocks):
    """จัดแถวรูปใหม่ตามจำนวนรูป (<=4: 2 คอลัมน์, 5-6: 3, 7+: 4) และคำนวณตัวย่อ f ให้พอดีหนึ่งหน้า"""
    grids = []
    for blk in blocks:
        if blk['t'] != 'img':
            grids.append(None)
            continue
        cells = [c for row in blk['rows'] for c in row]
        n = len(cells)
        cols = 1 if n <= 1 else (2 if n <= 4 else (3 if n <= 6 else 4))
        if len(blk['rows']) > 1 and max(len(r) for r in blk['rows']) <= cols and n <= 4:
            grids.append(blk['rows'])
        else:
            grids.append([cells[i:i + cols] for i in range(0, n, cols)])
    allc = [c for g in grids if g for row in g for c in row]
    bw = max(c['w_cm'] for c in allc) if allc else 1.0
    bh = max(c['h_cm'] for c in allc) if allc else 1.0
    maxcols = max([len(row) for g in grids if g for row in g] or [1])
    fw = min(1.0, (USABLE_W / maxcols - 0.5) / bw)
    text_h = 0.0
    for blk in blocks:
        if blk['t'] == 'text':
            for pr in blk['paras']:
                nl = max(1, math.ceil(len(pr['text']) * pr['size'] * 0.45 / 72 * 2.54 / USABLE_W))
                text_h += nl * pr['size'] * 1.6 / 72 * 2.54 + 0.2
    nrows = sum(len(g) for g in grids if g)
    ratio = 1.0
    if nrows and text_h + nrows * (bh * fw + 0.55) > USABLE_H:
        ratio = (USABLE_H - text_h - nrows * 0.55) / (nrows * bh * fw)
    f = fw * max(0.4, ratio) * SHRINK[0]
    return dict(grids=grids, bw=bw, bh=bh, f=f, fw=fw, ratio=ratio)


def _item(units):
    blocks = merge_blocks([b for u in units for b in u['blocks']])
    paras = [p['text'] for b in blocks if b['t'] == 'text' for p in b['paras']]
    return dict(kind='native', blocks=blocks, text='\n'.join(paras))


def _pack(units):
    pages, cur = [], []
    for u in units:
        trial = cur + [u]
        if cur and (len(trial) > MAX_UNITS or layout_page(merge_blocks([b for x in trial for b in x['blocks']]))['ratio'] < MIN_RATIO):
            pages.append(cur)
            cur = [u]
        else:
            cur = trial
    if cur:
        pages.append(cur)
    return [_item(p) for p in pages]


def plan_key(pages, names, outdir, tag, cancel=None):
    """pages = [(file, idx)] -> list ของหน้าที่จัดใหม่: dict(kind='native', blocks, text) | dict(kind='src', src=ดัชนีหน้าเดิม)"""
    os.makedirs(outdir, exist_ok=True)
    docs = {}
    items, stream = [], []
    for p, (f, i) in enumerate(pages):
        if cancel and cancel():
            raise InterruptedError('cancelled')
        try:
            if f not in docs:
                docs[f] = pdfium.PdfDocument(f)
            nat = pdfops.extract_native(docs[f], i, outdir, '%s_%03d' % (tag, p), names=names)
        except Exception:
            nat = None
        if nat is None:
            items += _pack(stream)
            stream = []
            items.append(dict(kind='src', src=p))
            continue
        for b in nat['blocks']:
            if b['t'] == 'text' or not stream:
                stream.append(dict(blocks=[b]))
            else:
                stream[-1]['blocks'].append(b)       # รูปที่ต่อจากหัวข้อ/ต่อข้ามหน้า
    items += _pack(stream)
    return items
