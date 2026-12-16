# -*- coding: utf-8 -*-
"""生成范例用的占位图。

真实项目里这些图由 crop_figs.py 从论文 PDF 裁出来；范例不放论文原图（版权 + 体积），
改用程序画的占位图，形状比例与真实图表一致，这样版式效果和真图一样。
"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
ART = HERE / 'assets'
ART.mkdir(parents=True, exist_ok=True)

INK = (24, 36, 59)
GRAY = (81, 97, 123)
BLUE = (75, 100, 159)
PALE = (242, 246, 249)
LINE = (185, 198, 218)


def font(sz):
    for name in ('msyh.ttc', 'arial.ttf', 'DejaVuSans.ttf'):
        for d in ('C:/Windows/Fonts/', '/System/Library/Fonts/', '/usr/share/fonts/truetype/dejavu/'):
            p = Path(d) / name
            if p.exists():
                try:
                    return ImageFont.truetype(str(p), sz)
                except OSError:
                    continue
    return ImageFont.load_default()


def canvas(w, h, title, note=''):
    im = Image.new('RGB', (w, h), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([0, 0, w - 1, h - 1], outline=LINE, width=2)
    dr.rectangle([0, 0, w - 1, 34], fill=PALE)
    dr.text((14, 8), title, fill=BLUE, font=font(20))
    if note:
        dr.text((14, h - 28), note, fill=GRAY, font=font(16))
    return im, dr


def fig_pipeline():
    """宽图：三段流水线（对应 side_explain / wide_explain 的横向结构图）。"""
    w, h = 1500, 834
    im, dr = canvas(w, h, 'Figure 3: 方法总览（示例图）', '示例图 — 真实项目用 crop_figs.py 从 PDF 裁图')
    rows = [('Current episode', 90), ('Matching', 340), ('Generation', 590)]
    for label, y in rows:
        dr.rectangle([70, y, w - 70, y + 200], outline=LINE, width=2, fill=(250, 251, 253))
        dr.text((86, y + 10), label, fill=GRAY, font=font(18))
        for k in range(3):
            x = 110 + k * 430
            dr.rounded_rectangle([x, y + 44, x + 380, y + 170], radius=12, outline=BLUE, width=2)
            dr.text((x + 20, y + 60), f'Block {k + 1}', fill=INK, font=font(20))
            dr.text((x + 20, y + 96), 'module description here', fill=GRAY, font=font(16))
        if y != rows[-1][1]:
            dr.polygon([(w // 2 - 14, y + 200), (w // 2 + 14, y + 200), (w // 2, y + 232)], fill=BLUE)
    im.save(ART / 'fig-pipeline.png')
    return im.size


def fig_pie():
    """方图：环形图（对应 side_explain 的纵向方图）。"""
    import math
    w, h = 738, 588
    im, dr = canvas(w, h, 'Figure 4: 监督数据构成（示例图）')
    cx, cy, r_out, r_in = w // 2, h // 2 + 24, 170, 92
    parts = [(35.2, 'Full script', (75, 100, 159)), (41.6, 'Targeted', (46, 129, 95)),
             (11.3, 'General', (118, 83, 153)), (11.9, 'Replay', (191, 62, 85))]
    start = -90.0
    for pct, name, col in parts:
        end = start + pct * 3.6
        # 外环扇片 + 内圈挖白，做出环形
        dr.pieslice([cx - r_out, cy - r_out, cx + r_out, cy + r_out],
                    start, end, fill=col, outline=(255, 255, 255))
        mid = (start + end) / 2
        tx = cx + int((r_out + 52) * math.cos(math.radians(mid)))
        ty = cy + int((r_out + 52) * math.sin(math.radians(mid)))
        dr.text((tx - 44, ty - 10), f'{name} {pct}%', fill=INK, font=font(16))
        start = end
    dr.ellipse([cx - r_in, cy - r_in, cx + r_in, cy + r_in],
               fill=(255, 255, 255), outline=LINE, width=2)
    dr.text((cx - 58, cy - 18), 'Training', fill=INK, font=font(17))
    dr.text((cx - 34, cy + 4), 'data', fill=INK, font=font(17))
    im.save(ART / 'fig-pie.png')
    return im.size


def table_wide():
    """宽扁表（对应 wide_explain / full_explain 的表格图）。"""
    w, h = 1500, 642
    im, dr = canvas(w, h, 'Table 1: 主结果（示例图）')
    cols = ['Method', 'Content', 'Grounding', 'Media', 'Overall']
    xs = [80, 700, 880, 1060, 1240]
    y = 90
    for x, c in zip(xs, cols):
        dr.text((x, y), c, fill=INK, font=font(18))
    dr.line([70, y + 30, w - 70, y + 30], fill=INK, width=2)
    rows = [('Baseline A', '43.14', '54.45', '54.16', '48.34'),
            ('Baseline B', '53.76', '65.02', '65.11', '59.17'),
            ('Ours', '51.37', '54.77', '60.54', '55.77'),
            ('Pipeline', '62.09', '63.43', '64.97', '63.51')]
    for i, r in enumerate(rows):
        yy = y + 50 + i * 46
        for x, v in zip(xs, r):
            dr.text((x, yy), v, fill=INK if i else GRAY, font=font(17))
        dr.line([70, yy + 30, w - 70, yy + 30], fill=LINE, width=1)
    im.save(ART / 'table-main.png')
    return im.size


def fig_quad():
    """2×2 四联（对应 wide_explain 传 4 张图）。"""
    sizes = []
    for name, label in (('a', '(a) 领域分布'), ('b', '(b) 时间尺度'),
                        ('c', '(c) 标注条数'), ('d', '(d) 图像数量')):
        w, h = 747, 288
        im, dr = canvas(w, h, label)
        for k in range(4):
            x = 90 + k * 160
            hh = 40 + (k * 37) % 110
            dr.rectangle([x, h - 60 - hh, x + 90, h - 60], fill=PALE, outline=BLUE)
        dr.text((90, h - 44), '柱状图示意（真实项目用 crop_figs.py 裁原图）', fill=GRAY, font=font(15))
        im.save(ART / f'fig-quad-{name}.png')
        sizes.append(im.size)
    return sizes


def abstract_page():
    """摘要页左栏图：模拟"论文原页按句涂色"的效果。"""
    w, h = 762, 714
    im, dr = canvas(w, h, 'Abstract 摘要页（示例图）')
    lines = ['We introduce a new task that converts narrative videos',
             'into structured scripts with visual evidence. Each script',
             'combines scenes, shots, and speaker-attributed dialogue',
             'with character and scene reference images aligned by',
             'identity and time. We build a benchmark of 849 instances',
             'from 10 works, totaling 24.28 hours. We develop a',
             'construction pipeline and train a model that improves',
             'over its backbone by 7.43 Overall points.']
    tints = [(246, 221, 228), (221, 236, 249), (219, 241, 230), (237, 227, 245),
             (217, 239, 234), (223, 234, 249), (244, 231, 216), (246, 221, 228)]
    for i, ln in enumerate(lines):
        y = 70 + i * 74
        dr.rectangle([36, y, w - 30, y + 56], fill=tints[i % len(tints)])
        dr.text((48, y + 16), ln, fill=INK, font=font(15))
        dr.ellipse([12, y + 16, 36, y + 40], fill=BLUE)
        dr.text((18, y + 19), str(i + 1), fill=(255, 255, 255), font=font(15))
    im.save(ART / 'abstract-page.png')
    return im.size


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    print('fig-pipeline.png', fig_pipeline())
    print('fig-pie.png     ', fig_pie())
    print('table-main.png  ', table_wide())
    print('fig-quad-*.png  ', fig_quad())
    print('abstract-page.png', abstract_page())
    print('\n占位图已生成到', ART)
