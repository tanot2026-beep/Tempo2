# -*- coding: utf-8 -*-
"""สร้างไฟล์ Word (.docx) ของรายงานทั้งฉบับ

หน้ารูปภาพ (PDF ที่ผู้ใช้ทำเอง) จะถูกจองที่ไว้ด้วย "หน้าว่างสำรอง" จำนวนเท่ากับจำนวนหน้าของ PDF
เพื่อให้เลขหน้าถูกต้อง แล้ว pdfops.py จะสลับหน้าจริงเข้าไปตอนทำ PDF สุดท้าย
"""
import copy
import math, datetime as dt
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from config import CONFIG, TH_MONTHS, SYSTEMS, NETWORK, CM_SYSTEMS, CM_CAPTIONS
import datasrc
import photoplan

PH_TAG = '[[PHOTO:%s:%d/%d]]'   # ข้อความในหน้าสำรอง (ใช้หาตำแหน่งตอนทำ PDF)
MARGIN_PORTRAIT = dict(top=3.05, bottom=2.06, left=2.5, right=2.5)
MARGIN_LAND = dict(top=2.87, bottom=1.2, left=1.3, right=1.3)
MARGIN_WIDE = dict(top=3.05, bottom=1.4, left=1.1, right=1.1)


# ---------------------------------------------------------------- helpers ----
def _fonts(rpr, name):
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.insert(0, rf)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rf.set(qn(a), name)


_RPR = {}


def fmt_run(run, size=16, bold=False, color=None, italic=False):
    """ตั้งฟอนต์/ขนาด/สี ให้ run -- สร้างครั้งแรกด้วยวิธีช้า แล้วคัดลอก rPr ที่ได้ไปใช้ซ้ำ (เร็วกว่ามาก)"""
    key = (size, bool(bold), color, bool(italic), CONFIG['font'])
    proto = _RPR.get(key)
    if proto is None:
        _fmt_run_slow(run, size, bold, color, italic)
        rp = run._r.find(qn('w:rPr'))
        _RPR[key] = copy.deepcopy(rp)
        return run
    old = run._r.find(qn('w:rPr'))
    if old is not None:
        run._r.remove(old)
    run._r.insert(0, copy.deepcopy(proto))
    return run


def _fmt_run_slow(run, size=16, bold=False, color=None, italic=False):
    rpr = run._r.get_or_add_rPr()
    _fonts(rpr, CONFIG['font'])
    run.font.size = Pt(size)
    szcs = rpr.find(qn('w:szCs'))
    if szcs is None:
        szcs = OxmlElement('w:szCs')
        rpr.append(szcs)
    szcs.set(qn('w:val'), str(int(size * 2)))
    run.bold = bold
    if bold:
        b = OxmlElement('w:bCs')
        rpr.append(b)
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def para(container, text='', size=16, bold=False, align=None, first_indent=None, before=0, after=0,
         keep_next=False, page_break_before=False, color=None, line=None, left=None, anchor=None):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line:
        pf.line_spacing = line
    if first_indent is not None:
        pf.first_line_indent = Cm(first_indent)
    if left is not None:
        pf.left_indent = Cm(left)
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'right':
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == 'justify':
        p.alignment = WD_ALIGN_PARAGRAPH.THAI_JUSTIFY if hasattr(WD_ALIGN_PARAGRAPH, 'THAI_JUSTIFY') else WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.keep_with_next = keep_next
    pf.page_break_before = page_break_before
    if anchor:   # เครื่องหมายสีขาว ขนาดเล็ก ใช้หาเลขหน้าของหัวข้อหลังแปลงเป็น PDF
        fmt_run(p.add_run('[[A:%s]]' % anchor), 1, False, 'FFFFFF')
    if text:
        fmt_run(p.add_run(text), size, bold, color)
    return p


_ORDER = {
    'tcPr': ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection',
             'tcFitText', 'vAlign', 'hideMark'],
    'tblPr': ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW', 'jc',
              'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption',
              'tblDescription'],
    'rPr': ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
            'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern',
            'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs',
            'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'],
    'pPr': ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
            'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
            'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid',
            'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection',
            'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'],
}


def normalize_order(root):
    """เรียงลูกของ tcPr/tblPr/rPr/pPr ตามลำดับของ schema Word และลบตัวซ้ำ
    (Word เข้มงวดกว่า LibreOffice: ถ้าลำดับผิด จะข้ามบางส่วน เช่น เส้นขอบตาราง)"""
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    for tag, order in _ORDER.items():
        idx = {W + n: i for i, n in enumerate(order)}
        for el in root.iter(W + tag):
            kids = list(el)
            if len(kids) < 2:
                continue
            seen, keep = set(), []
            for k in reversed(kids):          # ตัวที่ซ้ำ ให้ตัวหลังสุดชนะ
                if k.tag in idx and k.tag in seen:
                    continue
                seen.add(k.tag)
                keep.append(k)
            keep.reverse()
            keep.sort(key=lambda k: idx.get(k.tag, 999))
            if keep != kids:
                for k in kids:
                    el.remove(k)
                for k in keep:
                    el.append(k)


def set_cell_borders(cell, sz=4, color='000000'):
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn('w:tcBorders'))
    if b is None:
        b = OxmlElement('w:tcBorders')
        tcPr.append(b)
    for old in list(b):
        b.remove(old)
    for side in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement('w:' + side)
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), str(sz)); e.set(qn('w:space'), '0'); e.set(qn('w:color'), color)
        b.append(e)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), fill)
    tcPr.append(sh)


def cell_margins(tbl, top=0, bottom=0, left=50, right=50):
    tblPr = tbl._tbl.tblPr
    m = OxmlElement('w:tblCellMar')
    for side, v in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        e = OxmlElement('w:' + side)
        e.set(qn('w:w'), str(v)); e.set(qn('w:type'), 'dxa')
        m.append(e)
    tblPr.append(m)


from docx.table import _Cell


def row_cells(row):
    """เซลล์ของแถว (O(จำนวนคอลัมน์) ไม่ผ่าน table._cells ที่ช้ามากกับตารางใหญ่)"""
    return [_Cell(tc, row.table) for tc in row._tr.tc_lst]


def fixed_layout(tbl, widths_cm):
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    tw = tblPr.find(qn('w:tblW'))
    if tw is None:
        tw = OxmlElement('w:tblW'); tblPr.append(tw)
    tw.set(qn('w:type'), 'dxa'); tw.set(qn('w:w'), str(int(sum(widths_cm) * 567)))
    grid = tbl._tbl.tblGrid
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths_cm):
        gc.set(qn('w:w'), str(int(w * 567)))
    for tr in tbl._tbl.tr_lst:
        gi = 0
        for tc in tr.tc_lst:
            span = tc.grid_span
            w = sum(widths_cm[gi:gi + span])
            gi += span
            tcPr = tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW'); tcPr.insert(0, tcW)
            tcW.set(qn('w:type'), 'dxa'); tcW.set(qn('w:w'), str(int(w * 567)))


def row_props(row, header=False, min_h=None, cant_split=True, exact=False):
    trPr = row._tr.get_or_add_trPr()
    if header:
        e = OxmlElement('w:tblHeader'); e.set(qn('w:val'), 'true'); trPr.append(e)
    if cant_split:
        e = OxmlElement('w:cantSplit'); e.set(qn('w:val'), 'true'); trPr.append(e)
    if min_h:
        row.height = Cm(min_h)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY if exact else WD_ROW_HEIGHT_RULE.AT_LEAST


_PPR = {}


def _cell_ppr(align, size=None):
    proto = _PPR.get((align, size))
    if proto is None:
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        jc = {'center': 'center', 'left': 'left', 'right': 'right'}[align]
        ln = ('' if not size else ' w:line="%d" w:lineRule="exact"' % int(round(size * 1.3 * 20)))
        proto = parse_xml('<w:pPr %s><w:spacing w:before="0" w:after="0"%s/><w:jc w:val="%s"/></w:pPr>' % (nsdecls('w'), ln, jc))
        _PPR[(align, size)] = proto
    return copy.deepcopy(proto)


def write_cell(cell, text, size=14, bold=False, align='center', valign='center', color=None):
    cell.vertical_alignment = {'center': WD_ALIGN_VERTICAL.CENTER, 'top': WD_ALIGN_VERTICAL.TOP,
                               'bottom': WD_ALIGN_VERTICAL.BOTTOM}[valign]
    lines = str(text).split('\n') if text is not None else ['']
    p = cell.paragraphs[0]
    for i, ln in enumerate(lines):
        if i:
            p = cell.add_paragraph()
        old = p._p.find(qn('w:pPr'))
        if old is not None:
            p._p.remove(old)
        p._p.insert(0, _cell_ppr(align, size))
        if ln:
            fmt_run(p.add_run(ln), size, bold, color)


def add_field(paragraph, instr, size, bold=False):
    def r(kind=None, text=None):
        run = paragraph.add_run()
        fmt_run(run, size, bold)
        if kind:
            fc = OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'), kind); run._r.append(fc)
        if text:
            it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = text; run._r.append(it)
        return run
    r('begin'); r(text=instr); r('separate')
    run = paragraph.add_run('1'); fmt_run(run, size, bold)
    r('end')


def page_number_start(section, n):
    sp = section._sectPr
    for e in sp.findall(qn('w:pgNumType')):
        sp.remove(e)
    e = OxmlElement('w:pgNumType'); e.set(qn('w:start'), str(n)); sp.append(e)


# --------------------------------------------------------------- document ----
class Builder:
    def __init__(self, ctx):
        self.c = ctx
        self.doc = Document()
        st = self.doc.styles['Normal']
        st.font.name = CONFIG['font']
        st.font.size = Pt(16)
        _fonts(st.element.get_or_add_rPr(), CONFIG['font'])
        st.paragraph_format.space_after = Pt(0)
        st.paragraph_format.space_before = Pt(0)
        self.month_name = TH_MONTHS[ctx['month'] - 1]
        self.period = '%s %d' % (self.month_name, ctx['be_year'])
        self.pw, self.ph = ctx.get('paper_cm', (21.0, 29.7))
        s0 = self.doc.sections[0]
        self._set_page(s0, False, MARGIN_PORTRAIT)
        self.cur_landscape = False
        self.sec_count = 0

    # ---- sections
    def _set_page(self, s, landscape, m):
        s.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
        w, h = (self.ph, self.pw) if landscape else (self.pw, self.ph)
        s.page_width, s.page_height = Cm(w), Cm(h)
        s.top_margin, s.bottom_margin = Cm(m['top']), Cm(m['bottom'])
        s.left_margin, s.right_margin = Cm(m['left']), Cm(m['right'])
        s.header_distance = Cm(0.51)
        s.footer_distance = Cm(0.66)

    def _tiny_last_paragraph(self):
        # python-docx วางย่อหน้าว่างที่มี sectPr ไว้ท้ายส่วน ทำให้เล็กที่สุดเพื่อไม่ดันเกิดหน้าเปล่า
        body = self.doc.element.body
        ps = body.findall(qn('w:p'))
        if ps:
            last = ps[-1]
            ppr = last.get_or_add_pPr()
            sp = OxmlElement('w:spacing'); sp.set(qn('w:before'), '0'); sp.set(qn('w:after'), '0')
            sp.set(qn('w:line'), '20'); sp.set(qn('w:lineRule'), 'exact'); ppr.append(sp)
            rpr = OxmlElement('w:rPr'); sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '2'); rpr.append(sz); ppr.append(rpr)

    def new_section(self, landscape=False, margins=None, header=True, start_number=None):
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        m = margins or (MARGIN_LAND if landscape else MARGIN_PORTRAIT)
        self._set_page(sec, landscape, m)
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False
        for e in sec._sectPr.findall(qn('w:pgNumType')):   # ไม่ให้เริ่มเลขหน้าใหม่ทุกส่วน
            sec._sectPr.remove(e)
        if header:
            self._build_header(sec, (self.ph if landscape else self.pw) - m['left'] - m['right'])
        if start_number is not None:
            page_number_start(sec, start_number)
        self.cur_landscape = landscape
        self.sec_count += 1
        return sec

    def _build_header(self, sec, width):
        hd = sec.header
        for p in list(hd.paragraphs):
            p._p.getparent().remove(p._p)
        p = hd.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_after = Pt(0)
        fmt_run(p.add_run('หน้าที่ '), 14)
        add_field(p, ' PAGE ', 14)
        tbl = hd.add_table(1, 2, Cm(width))
        left_w = 4.6
        fixed_layout(tbl, [left_w, width - left_w])
        c0, c1 = tbl.rows[0].cells
        c0.paragraphs[0].add_run().add_picture(self.c['logo'], height=Cm(1.75))
        c1.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        write_cell(c1, '', 14)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fmt_run(p1.add_run(CONFIG['header_title']), 14, True)
        p2 = c1.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fmt_run(p2.add_run('ประจำเดือน ' + self.period), 14, True)
        tcPr = c1._tc.get_or_add_tcPr()
        b = OxmlElement('w:tcBorders')
        e = OxmlElement('w:bottom'); e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '12'); e.set(qn('w:color'), '000000')
        b.append(e); tcPr.append(b)
        # ย่อหน้าท้ายของ header ให้เล็ก
        tail = hd.add_paragraph()
        tail.paragraph_format.space_after = Pt(0)
        r = tail.add_run(''); fmt_run(r, 2)

    # ---- generic blocks
    def cover(self, lines, big=28, before_pt=250, page_break=True, anchor=None):
        first = True
        for ln in lines:
            p = para(self.doc, ln, big, False, 'center', before=(before_pt if first else 4), after=4,
                     page_break_before=(page_break and first), anchor=(anchor if first else None))
            first = False

    def _anchored_picture(self, p, path, w_cm, h_cm):
        """วางรูปเต็มหน้ากระดาษ (ลอยอยู่หน้าข้อความ ตำแหน่ง 0,0 ของหน้า) ไม่ดันเนื้อหา จึงไม่เกิดหน้าเกิน"""
        run = p.add_run()
        inline = run.add_picture(path, width=Cm(w_cm), height=Cm(h_cm))._inline
        WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        anchor = OxmlElement('wp:anchor')
        for k, v in (('distT', '0'), ('distB', '0'), ('distL', '0'), ('distR', '0'), ('simplePos', '0'),
                     ('relativeHeight', '251658240'), ('behindDoc', '0'), ('locked', '0'),
                     ('layoutInCell', '1'), ('allowOverlap', '1')):
            anchor.set(k, v)
        sp = OxmlElement('wp:simplePos'); sp.set('x', '0'); sp.set('y', '0'); anchor.append(sp)
        for tag, rel in (('wp:positionH', 'page'), ('wp:positionV', 'page')):
            pos = OxmlElement(tag); pos.set('relativeFrom', rel)
            off = OxmlElement('wp:posOffset'); off.text = '0'; pos.append(off); anchor.append(pos)
        anchor.append(inline.find('{%s}extent' % WP))
        ee = OxmlElement('wp:effectExtent')
        for k in ('l', 't', 'r', 'b'):
            ee.set(k, '0')
        anchor.append(ee)
        anchor.append(OxmlElement('wp:wrapNone'))
        for tag in ('docPr', 'cNvGraphicFramePr'):
            e = inline.find('{%s}%s' % (WP, tag))
            if e is not None:
                anchor.append(e)
        for e in list(inline):
            if e.tag.endswith('}graphic'):
                anchor.append(e)
        drawing = inline.getparent()
        drawing.replace(inline, anchor)

    def placeholder(self, key, n, desc):
        emb = self.c.get('embed') or {}
        restore = False
        for i in range(1, n + 1):
            info = emb.get((key, i - 1))
            if info and info.get('native'):
                if self.cur_landscape:
                    self.new_section(False)
                self._native_page(info['native'])
                continue
            if info:
                if info['landscape'] != self.cur_landscape:
                    self.new_section(info['landscape'])
                    restore = restore or info['landscape']
                p = para(self.doc, '', 1, page_break_before=True, before=0)
                w, h = (29.7, 21.0) if info['landscape'] else (21.0, 29.7)
                self._anchored_picture(p, info['path'], w, h)
                continue
            if self.cur_landscape:
                self.new_section(False)
            p = para(self.doc, '', 10, page_break_before=True, align='center', before=0)
            fmt_run(p.add_run(PH_TAG % (key, i, n)), 8, False, 'BFBFBF')
            q = para(self.doc, '', 10, align='center')
            fmt_run(q.add_run('(หน้าสำรองสำหรับรูปภาพ: %s หน้าที่ %d จาก %d - จะถูกแทนด้วยไฟล์ PDF ตอนสร้าง PDF ฉบับสมบูรณ์)'
                              % (desc, i, n)), 8, False, 'BFBFBF')
        if self.cur_landscape:
            self.new_section(False)

    def _native_page(self, nat):
        """หน้ารูปถ่ายแบบแก้ไขได้: ข้อความเป็นข้อความ รูปแต่ละรูปอยู่ในตาราง กรอบรูปขนาดเท่ากันทั้งหน้า
        จัดตารางรูปตามจำนวนรูป (<=4: 2 คอลัมน์, 5-6: 3, 7+: 4) และย่อให้พอดีหนึ่งหน้าเสมอ"""
        d = self.doc
        blocks = nat['blocks']
        if blocks and blocks[0]['t'] == 'sheet':
            return self._sheet_page(blocks[0])
        lp = photoplan.layout_page(blocks, nat.get('shrink'))
        grids, bw, bh, f = lp['grids'], lp['bw'], lp['bh'], lp['f']
        first = True
        for bi, blk in enumerate(blocks):
            if blk['t'] == 'text':
                for pi, pr in enumerate(blk['paras']):
                    para(d, pr['text'], pr['size'], False, pr['align'], first_indent=(pr['indent'] or None),
                         before=(10 if (pi == 0 and not first) else 0), after=3, keep_next=True,
                         page_break_before=first, line=1.0)
                    first = False
                continue
            if first:
                para(d, '', 4, page_break_before=True)
                first = False
            rows = grids[bi]
            ncols = max(len(r) for r in rows)
            tbl = d.add_table(len(rows), ncols)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cw = bw * f + 0.5
            for ri, row in enumerate(rows):
                for ci, c in enumerate(row):
                    cell = row_cells(tbl.rows[ri])[ci]
                    pp = cell.paragraphs[0]
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pp.paragraph_format.space_before = Pt(3)
                    pp.paragraph_format.space_after = Pt(3)
                    pp.paragraph_format.line_spacing = 1.0
                    pp.paragraph_format.keep_with_next = not (bi == len(blocks) - 1 and ri == len(rows) - 1)
                    sc = min(bw / c['w_cm'], bh / c['h_cm'])
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    pp.add_run().add_picture(c['path'], width=Cm(c['w_cm'] * sc * f), height=Cm(c['h_cm'] * sc * f))
                row_props(tbl.rows[ri], min_h=bh * f + 0.05)
            fixed_layout(tbl, [cw] * ncols)
        para(d, '', 2)

    def _sheet_page(self, blk):
        """ตารางจาก Excel (ตรวจสอบเครื่องแม่ข่าย/แอร์) เป็นตาราง Word จริง ความสูงแถวตายตัวตามที่ประมาณไว้"""
        d = self.doc
        rows, widths, size = blk['rows'], blk['widths'], blk['size']
        para(d, '', 2, page_break_before=True)
        tbl = d.add_table(len(rows), len(widths))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for ri, rw in enumerate(rows):
            trs = row_cells(tbl.rows[ri])
            ci = 0
            while ci < len(widths):
                c = rw['cells'][ci]
                cell = trs[ci]
                if c['span'] > 1:
                    cell = cell.merge(trs[ci + c['span'] - 1])
                write_cell(cell, c['t'], size, c['b'], c['al'], 'center')
                if c['fill']:
                    shade(cell, 'D9D9D9')
                tcPr = cell._tc.get_or_add_tcPr()
                bd = OxmlElement('w:tcBorders')
                for side in ('top', 'left', 'bottom', 'right'):
                    if (side == 'top' and c['vcont']) or (side == 'bottom' and c['vstart']):
                        continue
                    e = OxmlElement('w:' + side)
                    e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4'); e.set(qn('w:space'), '0'); e.set(qn('w:color'), '000000')
                    bd.append(e)
                tcPr.append(bd)
                ci += max(1, c['span'])
            row_props(tbl.rows[ri], min_h=rw['h'], exact=True)
        cell_margins(tbl, top=0, bottom=0, left=50, right=50)
        fixed_layout(tbl, widths)
        para(d, '', 2)

    # ---- TOC
    def toc(self, entries):
        """entries: list of (text, page or None, kind) kind: 'h' หัวข้อ, 'i' รายการย่อย, 'n' ไม่มีเลขหน้า"""
        d = self.doc
        para(d, 'สารบัญ', 18, True, 'center', before=20, after=14)
        p = para(d, 'หน้า', 16, False, 'right', after=6)
        width = self.pw - MARGIN_PORTRAIT['left'] - MARGIN_PORTRAIT['right']
        for text, page, kind in entries:
            q = d.add_paragraph()
            q.paragraph_format.space_after = Pt(3)
            q.paragraph_format.space_before = Pt(0)
            ind = 1.0 if kind == 'i' else 0
            q.paragraph_format.left_indent = Cm(ind)
            q.paragraph_format.tab_stops.add_tab_stop(Cm(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            fmt_run(q.add_run(('- ' if kind == 'i' else '') + text), 14)
            if kind != 'n':
                fmt_run(q.add_run('\t' + (str(page) if page else '')), 14)

    # ---- body text
    def body_pm(self):
        c, d = self.c, self.doc
        para(d, CONFIG['main_title'], 18, True, 'center', after=6, anchor='body')
        para(d, 'ประจำเดือน ' + self.period, 18, True, 'center', after=10)
        para(d, 'ตามสัญญาจ้าง บำรุงรักษาศูนย์ควบคุมระบบป้องกันน้ำท่วม กรุงเทพมหานคร ระหว่าง %s กับ %s '
                'เลขที่สัญญา %s ลงวันที่ %s' % (CONFIG['client'], CONFIG['company'], CONFIG['contract_no'],
                                                CONFIG['contract_date']), 16, first_indent=1.27, after=4, align='justify')
        para(d, 'ทาง%s ได้ปฏิบัติงานระหว่างวันที่ %s และขอสรุปผลการปฏิบัติงานตามขอบเขตความรับผิดชอบในสัญญาจ้างบำรุงรักษาฯ ดังนี้'
             % (CONFIG['company'], c['period_text']), 16, first_indent=1.27, after=8, align='justify')
        para(d, '1.  การปฏิบัติงานซ่อมบำรุงเชิงป้องกัน (Preventive Maintenance)', 16, True, after=4, keep_next=True)
        para(d, 'การปฏิบัติงานซ่อมบำรุงเชิงป้องกัน (PM) วงรอบ 1 เดือน ได้ปฏิบัติงานตามแผนงานที่กำหนดไว้ ซึ่งแสดงผลการปฏิบัติงานแยกเป็นระบบงาน ได้ดังกราฟที่ 1',
             16, first_indent=1.27, after=8, align='justify', keep_next=True)
        pic = para(d, '', 10, align='center', keep_next=True)
        pic.add_run().add_picture(c['chart_pm'], width=Cm(16.4))
        para(d, 'กราฟที่ 1 สรุปการปฏิบัติงานซ่อมบำรุงเชิงป้องกัน (Preventive Maintenance)', 16, False, 'center', after=8)
        para(d, 'ในส่วนของวันที่เข้าปฏิบัติงานและผู้ที่ปฏิบัติงานในแต่ละสถานีแยกตามระบบงานแสดงได้ดังตารางที่ 1-7',
             16, first_indent=1.27, after=4, page_break_before=True, keep_next=True)
        n = 0
        for s in SYSTEMS:
            t = c['tabs'].get(s['key'])
            n += 1
            self._pm_table(n, s['table'], (t['rows'] if t else []), s['key'])
        n += 1
        self._pm_table(n, NETWORK['table'], c['network'], 'network')
        para(d, 'ในส่วนรายละเอียดของตารางสรุปผลการวัดค่าต่าง ๆ รูปการปฏิบัติงานบำรุงรักษาเชิงป้องกันของอุปกรณ์สถานีลูกข่าย '
                'แยกเป็นระบบงาน ตามภาคผนวก ก. เอกสารประกอบการปฏิบัติงานซ่อมบำรุงเชิงป้องกัน', 16, first_indent=1.27, before=10, align='justify')

    def _pm_table(self, n, title, rows, key):
        d = self.doc
        para(d, 'ตารางที่ %d แสดงวันเดือนปีที่เข้าปฏิบัติงานบำรุงรักษาเชิงป้องกันของ%s' % (n, title), 16,
             before=10, after=3, keep_next=True)
        widths = [1.3, 2.9, 6.3, 2.9, 2.1, 1.2]
        k = (self.pw - MARGIN_PORTRAIT['left'] - MARGIN_PORTRAIT['right']) / sum(widths)
        widths = [x * k for x in widths]
        tbl = d.add_table(1, 6)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell_margins(tbl, 0, 0, 60, 60)
        hdr = tbl.rows[0]
        for c, t in zip(row_cells(hdr), ['ลำดับ', 'รหัส', 'ชื่อสถานี', 'วันเดือนปี', 'ผู้ปฏิบัติงาน', 'หน้า']):
            write_cell(c, t, 14, False)
            shade(c, 'FFC000'); set_cell_borders(c)
        row_props(hdr, header=True, min_h=0.62)
        pages = self.c['station_pages']
        for r in rows:
            row = tbl.add_row()
            pg = pages.get(r['code'], '')
            vals = [r['no'], r['code'], r['name'], datasrc.fmt_date(r['date']) if r['date'] else '-',
                    r['who'] if r['date'] else '-', pg]
            for i, (c, v) in enumerate(zip(row_cells(row), vals)):
                write_cell(c, v, 14, False, 'left' if i == 2 else 'center')
                set_cell_borders(c)
            row_props(row, min_h=0.6)
        fixed_layout(tbl, widths)

    # ---- CM
    def body_cm(self):
        c, d = self.c, self.doc
        total = c['cm_total']
        para(d, '2.  งานซ่อมบำรุงเชิงแก้ไขและปรับปรุง (Corrective Maintenance)', 16, True, after=4, page_break_before=True, keep_next=True, anchor='cm')
        para(d, 'ในเดือน %s มีการแจ้งซ่อมของจำนวนงานรวมทุกระบบตามขอบเขตของสัญญาจำนวน %d งาน โดยแยกเป็นระบบได้ตามกราฟที่ 2'
             % (self.period, total), 16, first_indent=1.27, after=6, align='justify', keep_next=True)
        pic = para(d, '', 10, align='center', keep_next=True)
        pic.add_run().add_picture(c['cm_charts']['_total'], width=Cm(16.4))
        para(d, 'กราฟที่ 2 สรุปจำนวนงานซ่อมบำรุงรักษาเชิงแก้ไขปรับปรุง แยกเป็นระบบงาน', 16, False, 'center', after=8)
        para(d, 'จากกราฟที่ 2 เป็นรายละเอียดการแจ้งซ่อมแยกเป็นระบบงาน และจากการตรวจสอบและแก้ไขสามารถสรุปผลการตรวจสอบแยกตามประเภทของปัญหาของแต่ละระบบได้ตามกราฟที่ 3-9',
             16, first_indent=1.27, after=6, align='justify', keep_next=True)
        gno = 3
        for key, _, _, _ in CM_SYSTEMS:
            pic = para(d, '', 10, align='center', keep_next=True)
            pic.add_run().add_picture(c['cm_charts'][key], width=Cm(16.0))
            para(d, 'กราฟที่ %d %s' % (gno, CM_CAPTIONS[key]), 16, False, 'center', after=8)
            gno += 1
        para(d, 'ในส่วนรายละเอียดของตารางการแจ้งซ่อม ประกอบไปด้วยวันที่แจ้งซ่อม, อาการ, สาเหตุของปัญหา, การแก้ไข และวันที่แก้ไข '
                'แยกเป็นระบบงาน ตามภาคผนวก ข. เอกสารประกอบการปฏิบัติงานซ่อมบำรุงเชิงแก้ไขและปรับปรุง', 16, first_indent=1.27, before=6, align='justify')

    # ---- ตารางสรุปจาก Excel (แนวนอน)
    def sheet_table(self, info, key):
        g = info['grid']
        first, last = info['first'], info['last']
        ncols = 0
        for r in range(0, last + 1):
            for c in range(g.ncols):
                if g.get(r, c) is not None:
                    ncols = max(ncols, c + 1)
        for (r0, c0, r1, c1) in g.merges:
            if r0 <= last:
                ncols = max(ncols, min(c1 + 1, g.ncols))
        nrows = last + 1
        # ปรับท้ายตาราง: แถวหลังข้อมูลสุดท้ายที่มีข้อความ (เช่น หมายเหตุท้ายตาราง) ไม่เอามา
        size = 7.5 if ncols >= 14 else 9
        cw = 0.19 * size / 8.0          # กว้างต่อตัวอักษร (ซม.) โดยประมาณ (เผื่อฟอนต์สำรองที่กว้างกว่า)
        need = []
        for c in range(ncols):
            mx = 2
            for r in range(first, nrows):
                v = g.get(r, c)
                if v is not None and not any(m[1] <= c <= m[3] and m[0] <= r <= m[2] and m[3] > m[1] for m in g.merges):
                    mx = max(mx, len(self._cell_text(g, r, c)))
            hmx = 0
            for r in range(0, first):
                v = g.get(r, c)
                if isinstance(v, str) and not any(m[1] <= c <= m[3] and m[0] <= r <= m[2] and m[3] > m[1] for m in g.merges):
                    hmx = max(hmx, max(len(x) for x in v.split('\n')) * 0.6)
            need.append(min(max(mx, hmx), 46) * cw * (1.0 if c == 2 else 1.18) + 0.2)
        total_w = (self.ph - MARGIN_LAND['left'] - MARGIN_LAND['right'])
        grow = [c for c in range(ncols) if c == 2 or (info['note_col'] is not None and c >= info['note_col'])]
        fixed = [c for c in range(ncols) if c not in grow]
        fixed_sum = sum(need[c] for c in fixed)
        gneed = sum(need[c] for c in grow) or 1
        avail = total_w - fixed_sum
        if avail < 3.0 * len(grow):      # คอลัมน์แคบไม่พอ -> ย่อทุกคอลัมน์
            k = total_w / sum(need)
            widths = [x * k for x in need]
        else:                            # คอลัมน์ตัวเลข/รหัสคงที่ ขยาย/หดเฉพาะชื่อสถานีและหมายเหตุ
            widths = [need[c] if c not in grow else avail * need[c] / gneed for c in range(ncols)]
        widths = [max(w, 0.8) for w in widths]
        k = total_w / sum(widths)
        widths = [w * k for w in widths]
        d = self.doc
        tbl = d.add_table(nrows, ncols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell_margins(tbl, 0, 0, 30, 30)
        fixed_layout(tbl, widths)
        merged_tl = {}
        CG = [row_cells(rw) for rw in tbl.rows]
        for (r0, c0, r1, c1) in sorted(g.merges):
            if r0 >= nrows or c0 >= ncols:
                continue
            r1 = min(r1, nrows - 1); c1 = min(c1, ncols - 1)
            if (r0, c0) == (r1, c1):
                continue
            try:
                CG[r0][c0].merge(CG[r1][c1])
                merged_tl[(r0, c0)] = (r1, c1)
            except Exception:
                pass
        covered = set()
        for (r0, c0), (r1, c1) in merged_tl.items():
            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    if (rr, cc) != (r0, c0):
                        covered.add((rr, cc))
        name_col = 2
        rows_ = list(tbl.rows)
        for r in range(nrows):
            row = rows_[r]
            is_hdr = r < first
            for c in range(ncols):
                if (r, c) in covered:
                    # เซลล์ที่ถูก merge แนวตั้ง (vMerge) ยังมีอยู่ใน XML: Word ใช้เส้นขอบของเซลล์เหล่านี้วาดขอบซ้าย/ขวา/ล่างของช่วงที่ merge
                    cc = CG[r][c]
                    if r >= 2:
                        if r < first:
                            shade(cc, 'D9D9D9')
                        set_cell_borders(cc, 4)
                    continue
                cell = CG[r][c]
                txt = self._cell_text(g, r, c) if g.get(r, c) is not None else ''
                if is_hdr:
                    write_cell(cell, txt, size, r >= 2 or True, 'center')
                    if r >= 2:
                        shade(cell, 'D9D9D9')
                else:
                    al = 'left' if c == name_col or (info['note_col'] is not None and c >= info['note_col']) else 'center'
                    write_cell(cell, txt, size, False, al)
                if r >= 2:
                    set_cell_borders(cell, 4)
            row_props(row, header=is_hdr, min_h=(0.42 if not is_hdr else None))
        return tbl

    @staticmethod
    def _cell_text(g, r, c):
        v = g.get(r, c)
        if v is None:
            return ''
        if isinstance(v, (dt.datetime, dt.date)):
            return datasrc.fmt_date(v)
        if isinstance(v, bool):
            return str(v)
        if isinstance(v, float):
            s = ('%.10g' % v)
            return s
        s = str(v).strip()
        fn = (g.font[r][c] if r < len(g.font) and c < len(g.font[r]) else '') or ''
        if 'wingdings' in fn.lower() and s in ('P', 'p', 'ü', 'þ', 'a'):
            return '✓'
        return s

    # ---- CM table (ผนวก ข)
    def cm_table(self, rows):
        d = self.doc
        heads = ['ลำดับ', 'วันที่แจ้ง', 'ใบสั่งงาน', 'เครื่องจักรอุปกรณ์', 'ลักษณะ', 'รายละเอียดการแจ้งซ่อม', 'สาเหตุ',
                 'การแก้ไขปัญหา', 'สถานะ', 'Type', 'ประเภท\nปัญหา', 'วันที่\nปฏิบัติงาน\nเสร็จสิ้น', 'หมายเหตุ']
        keys = [None, 'วันที่แจ้ง', 'ใบสั่งงาน', 'เครื่องจักรอุปกรณ์', 'ลักษณะ', 'รายละเอียดการแจ้งซ่อม', 'สาเหตุ',
                'การแก้ไขปัญหา', 'สถานะ', 'Type', 'ประเภทปัญหา', 'วันที่ปฏิบัติงานเสร็จสิ้น', 'พนักงาน']
        w = [0.8, 1.45, 1.55, 2.0, 2.0, 1.9, 1.7, 2.1, 1.5, 1.1, 1.45, 1.45, 1.85]
        total = self.pw - MARGIN_WIDE['left'] - MARGIN_WIDE['right']
        k = total / sum(w)
        w = [x * k for x in w]
        tbl = d.add_table(1, len(heads))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell_margins(tbl, 10, 10, 30, 30)
        for c, t in zip(row_cells(tbl.rows[0]), heads):
            write_cell(c, t, 7, True, 'center', color='FFFFFF')
            shade(c, '0070C0'); set_cell_borders(c, 2, 'FFFFFF')
        row_props(tbl.rows[0], header=True, min_h=0.5)
        for i, r in enumerate(rows):
            row = tbl.add_row()
            for j, (c, k_) in enumerate(zip(row_cells(row), keys)):
                if k_ is None:
                    v = r['no']
                else:
                    v = r[k_]
                    if k_ in ('วันที่แจ้ง', 'วันที่ปฏิบัติงานเสร็จสิ้น'):
                        x = datasrc.parse_cm_date(v)
                        v = x.strftime('%d/%m/%Y') if x else (v or '')
                    elif k_ == 'พนักงาน' and v:
                        v = str(v).replace(',', ',\n')
                write_cell(c, '' if v is None else str(v), 6.5, False, 'center' if j in (0, 1, 2, 8, 9, 10, 11) else 'left', 'top')
                shade(c, 'E8F8FF' if i % 2 == 0 else 'FFFFFF'); set_cell_borders(c, 2, 'BFBFBF')
            row_props(row, min_h=0.45)
        fixed_layout(tbl, w)

    # ---- ลงชื่อปฏิบัติงาน
    def signin(self, si):
        d = self.doc
        days = si['days']
        per_page = int(math.ceil(len(days) / 2.0)) if len(days) > 15 else len(days)
        per_page = max(per_page, 1)
        chunks = [days[i:i + per_page] for i in range(0, len(days), per_page)]
        widths = [3.4, 4.6, 2.2, 1.8, 2.2, 1.8, 3.0]
        first = True
        for ch in chunks:
            p = para(d, 'เวลาเข้าปฏิบัติงานของพนักงานประจำศูนย์ควบคุมระบบป้องกันน้ำท่วม', 12, True, 'center', before=0,
                     after=0, page_break_before=True)
            para(d, 'ประจำเดือน ' + self.period, 12, True, 'center', before=6, after=10)
            tbl = d.add_table(1, 7)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell_margins(tbl, 0, 0, 50, 50)
            for c, t in zip(row_cells(tbl.rows[0]), ['วันที่ปฏิบัติงาน', 'ชื่อ -สกุล (ตัวบรรจง)', 'ลายมือชื่อ', 'เวลามา',
                                                'ลายมือชื่อ', 'เวลากลับ', 'หมายเหตุ']):
                write_cell(c, t, 11, True)
                set_cell_borders(c, 6)
            row_props(tbl.rows[0], header=True, min_h=0.65)
            for day in ch:
                people = day['people'] or [('', '', '', '')]
                start = len(tbl.rows)
                for (nm, tin, tout, rem) in people:
                    row = tbl.add_row()
                    vals = [None, nm, '', tin, '', tout, rem]
                    for j, (c, v) in enumerate(zip(row_cells(row), vals)):
                        if v is not None:
                            write_cell(c, v, 10, False, 'left' if j in (1, 6) else 'center')
                        set_cell_borders(c, 4)
                    row_props(row, min_h=0.62, exact=True)
                a = row_cells(tbl.rows[start])[0]
                if len(people) > 1:
                    a = a.merge(row_cells(tbl.rows[start + len(people) - 1])[0])
                write_cell(a, day['label'], 10, False, 'center')
            fixed_layout(tbl, widths)
        self._tiny_after_table()

    def _tiny_after_table(self):
        p = para(self.doc, '', 2)

    def certificate(self):
        d = self.doc
        para(d, 'รับรองการชำระค่าบริการฯตามขอบเขตงานข้อ 5.17', 16, True, after=8, page_break_before=True, anchor='cert')
        para(d, CONFIG['certificate_text'], 16, first_indent=1.27, align='justify')

    def photo_runs(self, runs):
        """runs = [(เลขหน้าเริ่มต้น, [nat, nat, ...])] -> เอกสารที่มีเฉพาะหน้ารูปถ่ายแบบแก้ไขได้ (ใช้ทำ PDF)
        แต่ละช่วงต่อเนื่องเป็นส่วนของตัวเอง เลขหน้าในหัวกระดาษเริ่มตามเลขหน้าจริงของรายงาน"""
        for ri, (start, pages) in enumerate(runs):
            if ri == 0:
                s0 = self.doc.sections[0]
                self._build_header(s0, self.pw - MARGIN_PORTRAIT['left'] - MARGIN_PORTRAIT['right'])
                s0.header_distance = Cm(0.51)
                page_number_start(s0, start)
            else:
                self.new_section(False, start_number=start)
            for nat in pages:
                self._native_page(nat)

    def save(self, path):
        normalize_order(self.doc.element)
        for sec in self.doc.sections:
            for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
                try:
                    normalize_order(part._element)
                except Exception:
                    pass
        self.doc.save(path)
