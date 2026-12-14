# -*- coding: utf-8 -*-
"""สร้างกราฟ (PNG) ด้วย matplotlib ให้หน้าตาใกล้เคียงกราฟ Excel เดิม"""
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager

BLUE, ORANGE, GREY = '#5B9BD5', '#ED7D31', '#A5A5A5'
_font_ready = False


_THAI_PREF = ['TH Sarabun New', 'THSarabunNew', 'TH SarabunPSK', 'Leelawadee UI', 'Leelawadee', 'Tahoma', 'Angsana New',
              'Cordia New', 'Browallia New', 'Noto Sans Thai', 'Noto Serif Thai', 'Norasi', 'Loma', 'Garuda', 'Tlwg Typo',
              'Umpush', 'Waree', 'Kinnari', 'Sawasdee']


def _has_thai(path):
    try:
        cm = font_manager.get_font(path).get_charmap()
        return 0x0E01 in cm and 0x0E33 in cm and 0x0E49 in cm
    except Exception:
        return False


def setup_font(font_files, name=None):
    """เลือกฟอนต์สำหรับกราฟ ต้องมีตัวอักษรไทยจริง: ไฟล์ฟอนต์ที่ให้มา -> ชื่อฟอนต์ที่ตั้งไว้ -> ฟอนต์ไทยอื่นที่มีในเครื่อง
    (ถ้าไม่มีฟอนต์ไทยเลย กราฟจะเป็นกล่องสี่เหลี่ยมแทนตัวอักษร)"""
    global _font_ready
    chosen = None
    for f in font_files:
        if os.path.exists(f) and _has_thai(f):
            font_manager.fontManager.addfont(f)
            chosen = font_manager.FontProperties(fname=f).get_name()
            break
    if chosen is None:
        by_name = {}
        for ft in font_manager.fontManager.ttflist:
            if ft.name not in by_name and _has_thai(ft.fname):
                by_name[ft.name] = ft.fname
        order = ([name] if name else []) + _THAI_PREF
        for n in order:
            if n in by_name:
                chosen = n
                break
        if chosen is None and by_name:
            chosen = sorted(by_name)[0]
    if chosen:
        plt.rcParams['font.family'] = [chosen, 'DejaVu Sans']
        _font_ready = True
    return chosen


from matplotlib.patches import Polygon


def _shade(col, f):
    import matplotlib.colors as mc
    r, g, b = mc.to_rgb(col)
    return (min(r * f, 1), min(g * f, 1), min(b * f, 1))


def _bar3d(ax, x, w, h, col, dx, dy):
    """แท่งกราฟ 3 มิติ (มุมมองเฉียงแบบ Excel 3-D Column): หน้า + ข้าง + บน"""
    x0, x1 = x - w / 2, x + w / 2
    ax.add_patch(Polygon([(x0, 0), (x1, 0), (x1, h), (x0, h)], closed=True, fc=col, ec='none', zorder=4))
    ax.add_patch(Polygon([(x1, 0), (x1 + dx, dy), (x1 + dx, h + dy), (x1, h)], closed=True,
                         fc=_shade(col, 0.72), ec='none', zorder=4))
    ax.add_patch(Polygon([(x0, h), (x1, h), (x1 + dx, h + dy), (x0 + dx, h + dy)], closed=True,
                         fc=_shade(col, 0.88), ec='none', zorder=4))


def _wall3d(ax, n, ymax, dx, dy, ticks):
    """ผนังหลัง + พื้น + เส้นกริด แบบ 3 มิติ"""
    x0, x1 = -0.6, n - 0.4
    ax.add_patch(Polygon([(x0, 0), (x1, 0), (x1 + dx, dy), (x0 + dx, dy)], closed=True, fc='#EDEDED', ec='#D9D9D9', lw=0.6, zorder=1))
    ax.add_patch(Polygon([(x0 + dx, dy), (x1 + dx, dy), (x1 + dx, ymax + dy), (x0 + dx, ymax + dy)], closed=True, fc='#FAFAFA', ec='none', zorder=0))
    for t in ticks:
        ax.plot([x0, x0 + dx, x1 + dx], [t, t + dy, t + dy], color='#D9D9D9', lw=0.7, zorder=2)


def _wrap(label, width=8):
    """ตัดบรรทัดชื่อหมวดที่ยาว (เช่น "Pump control" -> "Pump\ncontrol") เพื่อใช้ตัวอักษรใหญ่ได้"""
    w = str(label).split(' ')
    if len(str(label)) <= width or len(w) < 2:
        return str(label)
    out, cur = [], ''
    for x in w:
        if cur and len(cur) + 1 + len(x) > width:
            out.append(cur)
            cur = x
        else:
            cur = (cur + ' ' + x) if cur else x
    out.append(cur)
    return '\n'.join(out)


def _table_below(ax, cats, series, colors):
    cell = [[str(v) for v in s[1]] for s in series]
    wrapped = [_wrap(c) for c in cats]
    tb = ax.table(cellText=cell, rowLabels=[s[0] for s in series], colLabels=wrapped,
                  loc='bottom', cellLoc='center', rowColours=colors, colColours=['white'] * len(cats))
    tb.auto_set_font_size(False)
    tb.set_fontsize(9.5)
    two = any('\n' in c for c in wrapped)
    tb.scale(1, 1.5)
    if two:                                        # แถวหัวตารางที่มี 2 บรรทัด สูงขึ้น
        for (r, c), cl in tb.get_celld().items():
            if r == 0:
                cl.set_height(cl.get_height() * 2.0)
                cl.get_text().set_linespacing(1.0)
    for (r, c), cl in tb.get_celld().items():
        cl.set_edgecolor('#D9D9D9')
        cl.set_linewidth(0.6)
    return tb


def chart_pm(path, title, cats, plan, actual, closed):
    fig, ax = plt.subplots(figsize=(6.6, 4.3), dpi=300)
    n = len(cats)
    w = 0.31
    top = max(max(plan), 1)
    ymax = top * 1.12
    dx, dy = 0.10, ymax * 0.035
    ticks = _nice_ticks(ymax)
    _wall3d(ax, n, ymax, dx, dy, ticks)
    for k in range(n):
        for off, vals, col in ((-w, plan, BLUE), (0, actual, ORANGE), (w, closed, GREY)):
            _bar3d(ax, k + off, w * 0.92, vals[k], col, dx * 0.7, dy * 0.8)
            ax.text(k + off + dx * 0.35, vals[k] + dy * 0.8 + top * 0.012, str(vals[k]),
                    ha='center', va='bottom', fontsize=8, color='#404040', zorder=6)
    ax.set_xticks([])
    ax.set_yticks(ticks)
    ax.set_xlim(-0.6, n - 0.4 + dx)
    ax.set_ylim(0, ymax + dy)
    for sp in ('top', 'right', 'left', 'bottom'):
        ax.spines[sp].set_visible(False)
    ax.tick_params(axis='y', colors='#404040', labelsize=9.5, length=0)
    ax.set_title(title, fontsize=12.5, color='#262626', pad=8)
    _table_below(ax, cats, [('Plan', plan), ('Actual', actual), ('ปิดระบบ', closed)], [BLUE, ORANGE, GREY])
    fig.subplots_adjust(left=0.13, right=0.985, top=0.83, bottom=0.31)
    fig.savefig(path, facecolor='white')
    plt.close(fig)


def _nice_ticks(ymax):
    import math
    raw = ymax / 5.0
    mag = 10 ** math.floor(math.log10(raw)) if raw > 0 else 1
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            step = m * mag
            break
    t, out = 0, []
    while t <= ymax + 1e-9:
        out.append(round(t, 6))
        t += step
    return [int(v) if float(v).is_integer() else v for v in out]


def chart_single(path, title, cats, vals, label):
    fig, ax = plt.subplots(figsize=(6.6, 3.5), dpi=300)
    n = len(cats)
    top = max(max(vals), 1)
    ymax = top * 1.1
    dx, dy = 0.10, ymax * 0.035
    ticks = _nice_ticks(ymax)
    _wall3d(ax, n, ymax, dx, dy, ticks)
    for k, v in enumerate(vals):
        _bar3d(ax, k, 0.17, v, BLUE, dx * 0.6, dy * 0.8)
        ax.text(k + dx * 0.3, v + dy * 0.8 + top * 0.015, str(v), ha='center', va='bottom',
                fontsize=9.5, color='#404040', zorder=6)
    ax.set_xticks([])
    ax.set_yticks(ticks)
    ax.set_xlim(-0.6, n - 0.4 + dx)
    ax.set_ylim(0, ymax + dy)
    for sp in ('top', 'right', 'left', 'bottom'):
        ax.spines[sp].set_visible(False)
    ax.tick_params(axis='y', colors='#404040', labelsize=9.5, length=0)
    ax.set_title(title, fontsize=12.5, color='#262626', pad=8)
    _table_below(ax, cats, [(label, vals)], [BLUE])
    fig.subplots_adjust(left=0.10, right=0.985, top=0.83, bottom=0.29)
    fig.savefig(path, facecolor='white')
    plt.close(fig)
