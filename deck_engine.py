# -*- coding: utf-8 -*-
"""论文讲解 PPT 版式引擎（跨论文复用）。

用法：把本文件复制到新项目的 `0X_可编辑工程/` 下，然后：

    from deck_engine import Deck
    d = Deck(project=r'E:\\CHI论文\\新论文_论文讲解_YYYYMMDD', ref='assets/v1r14_readonly_reference.pptx')
    d.cover(...); d.reading(...); d.evidence(...)
    d.save('03_详细精读版/xxx_v1.pptx')

设计要点（都是踩过坑换来的）：
1. 版式克隆：从一份打磨过的参考 deck（v1r14）复制导航条/页脚元素，不重新设计。
2. 中文断行：用 PIL 真实字体度量算行宽，不靠估算——否则要么溢出要么浪费空间。
3. 字号自适应：长段落自动降字号直到塞进容器（while 循环 + 最小字号下限）。
4. 图注随图底自适应：`evidence()` 的题注 y 必须由图高算，写死会压住截图。
5. 页码：`page()` 先写占位，`save()` 时按最终页数统一重写，避免删页后分母不对。
"""
import copy, re
from pathlib import Path
from functools import lru_cache

import pymupdf as fitz
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

# ---------- 配色（沿用 M-Drama / v1r14 一套） ----------
BLUE = '4B649F'; INK = '18243B'; GRAY = '51617B'; PAPER = 'F5F5FB'
CARD = 'F2F6F9'; WARM = 'FCF4ED'; WHITE = 'FFFFFF'; BORDER = 'DCE4F0'
PALETTE = ['BF3E55', '2470AE', '22815F', '765399', '117970', '2863A1', '865135']
HILITE = ['F6DDE4', 'DDECF9', 'DBF1E6', 'EDE3F5', 'D9EFEA', 'DFEAF9', 'F4E7D8']

CANVAS_W, CANVAS_H = 1280, 720
E = lambda x: Emu(round(x * 9525))
R = lambda c: RGBColor.from_string(c)

# 章节 → 参考 deck 里取导航条的那一页（1-based）。换参考 deck 时改这里。
DEFAULT_SECTION_SRC = {0: 2, 1: 6, 2: 16, 3: 21, 4: 29, 5: 31}
SECTION_NAMES = {0: '封面', 1: 'Background 背景', 2: 'Benchmark 基准',
                 3: 'Evidence 证据', 4: 'Discussion 讨论', 5: 'Appendix 附录'}

# 字体候选（按优先级）。只用它做断行度量，不嵌入 pptx；pptx 里统一写
# "Arial + Microsoft YaHei"，由打开文档的机器自行替换。
FONT_CANDIDATES = {
    'cjk': 'msyh.ttc', 'cjk_bold': 'msyhbd.ttc',
    'latin': 'arial.ttf', 'latin_bold': 'arialbd.ttf',
}
FONT_DIRS = [
    'C:/Windows/Fonts',                                    # Windows
    '/System/Library/Fonts', '/Library/Fonts',             # macOS
    str(Path.home() / 'Library/Fonts'),
    '/usr/share/fonts/truetype/msttcorefonts',             # Linux (mscorefonts)
    '/usr/share/fonts/truetype/dejavu',
    '/usr/share/fonts/opentype/noto',
    '/usr/share/fonts/truetype/noto',
]


def find_font_dir():
    """找一个含中文字体的目录；找不到就返回第一个存在的目录（断行会退化为内置字体）。"""
    for d in FONT_DIRS:
        p = Path(d)
        if p.is_dir() and (p / FONT_CANDIDATES['cjk']).exists():
            return str(p)
    for d in FONT_DIRS:
        if Path(d).is_dir():
            return d
    return 'C:/Windows/Fonts'


class Deck:
    """一份讲解 deck 的构建上下文。所有页型方法都返回 slide，便于追加元素。"""

    def __init__(self, project, ref, section_src=None, font_dir=None,
                 max_slides=90, footer_prefix='Shi et al.'):
        self.project = Path(project).resolve()
        self.root = self.project.parent
        self.art = self.project / 'assets'
        self.art.mkdir(parents=True, exist_ok=True)
        self.font_dir = font_dir or find_font_dir()
        self.footer_prefix = footer_prefix
        self.pages = []
        self.pos = 0
        self.total = 0

        self.prs = Presentation(str(Path(ref)))
        srcs = section_src or DEFAULT_SECTION_SRC
        self.chrome = {sec: [copy.deepcopy(sh._element)
                             for sh in list(self.prs.slides[src - 1].shapes)[:11]]
                       for sec, src in srcs.items()}
        self.cover_chrome = [copy.deepcopy(sh._element)
                             for sh in list(self.prs.slides[0].shapes)[:11]]
        while len(self.prs.slides) < max_slides:
            self.prs.slides.add_slide(self.prs.slide_layouts[6])

        self._font_cache = {}

    # ---------- 字体与断行 ----------
    def _font(self, sz, bold, cjk):
        key = (sz, bold, cjk)
        if key not in self._font_cache:
            name = FONT_CANDIDATES['cjk_bold' if bold else 'cjk'] if cjk \
                else FONT_CANDIDATES['latin_bold' if bold else 'latin']
            path = Path(self.font_dir) / name
            if not path.exists():
                # 退回 PIL 内置字体：断行会略偏窄，但不会崩
                self._font_cache[key] = ImageFont.load_default()
            else:
                self._font_cache[key] = ImageFont.truetype(str(path), round(sz * 4))
        return self._font_cache[key]

    def text_width(self, st, z, b=False):
        return sum(self._font(z, b, ord(ch) > 0x2ff).getlength(ch) / 4 for ch in st)

    def wraps(self, value, w, z, b=False):
        """按真实字宽断行；中文逐字可断，英文按 token 断，行尾禁则避免标点打头。"""
        out = []
        for para in value.split('\n'):
            line, acc = '', 0
            for token in re.findall(r'[A-Za-z0-9][A-Za-z0-9@._/+%,’\-]*|[^\x00-\x7F]| +|.', para):
                tw = self.text_width(token, z, b)
                if line and acc + tw > w - 8 and token.strip() \
                        and token not in '，。；：？！）》、」’”':
                    out.append(line.rstrip()); line, acc = '', 0
                if line or token.strip():
                    line += token; acc += tw
            out.append(line.rstrip())
        return out

    def n_lines(self, st, w, z, b=False):
        return len(self.wraps(st, w, z, b))

    # ---------- 基础图元 ----------
    def box(self, s, x, y, w, h, fill=CARD, border=None):
        a = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(x), E(y), E(w), E(h))
        a.fill.solid(); a.fill.fore_color.rgb = R(fill)
        if border:
            a.line.color.rgb = R(border); a.line.width = Pt(.75)
        else:
            a.line.fill.background()
        return a

    def text(self, s, st, x, y, w, z=20, c=INK, b=False, center=False, lead=None,
             hi=(), height=None):
        """写一段文字并返回下一行的 y。hi=[(原文短语, 颜色)] 做彩色加粗下划线标记。"""
        lead = lead or z * 1.28
        rows = self.wraps(st, w, z, b or bool(hi))
        h = height or (len(rows) - 1) * lead + z * 1.42
        shape = s.shapes.add_textbox(E(x), E(y), E(w), E(h))
        f = shape.text_frame
        f.word_wrap = False; f.auto_size = MSO_AUTO_SIZE.NONE
        for a in ('left', 'right', 'top', 'bottom'):
            setattr(f, 'margin_' + a, 0)
        f.vertical_anchor = MSO_ANCHOR.TOP

        spans = []
        whole = ' '.join(rows)
        for phrase, color in hi:
            at = whole.lower().find(phrase.lower())
            if at >= 0:
                spans.append((at, at + len(phrase), color))

        k = 0
        for i, row in enumerate(rows):
            pp = f.paragraphs[0] if i == 0 else f.add_paragraph()
            pp.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
            pp.line_spacing = Pt(lead * .75)
            pp.space_before = Pt(0); pp.space_after = Pt(0)
            cuts = {0, len(row)}
            for a, q, _ in spans:
                if a < k + len(row) and q > k:
                    cuts.update([max(0, a - k), min(len(row), q - k)])
            edges = sorted(cuts)
            for a, q in zip(edges, edges[1:]):
                special = next((color for l, r, color in spans if l <= k + a < r), None)
                run = pp.add_run(); run.text = row[a:q]
                fo = run.font
                fo.name = 'Arial'; fo.size = Pt(z * .75)
                fo.bold = b or special is not None
                fo.color.rgb = R(special or c)
                fo.underline = special is not None
                rpr = run._r.get_or_add_rPr()
                ea = OxmlElement('a:ea'); ea.set('typeface', 'Microsoft YaHei'); rpr.append(ea)
            k += len(row) + 1
        return y + len(rows) * lead

    def fit_text(self, s, st, x, y, w, max_h, z0=19.0, zmin=13.0, **kw):
        """自动降字号直到塞进 max_h；返回 (下一行 y, 实用字号)。"""
        z = z0
        while z > zmin and self.n_lines(st, w, z, kw.get('b', False)) * z * 1.25 > max_h:
            z -= 0.5
        return self.text(s, st, x, y, w, z, **kw), z

    def connector(self, s, x1, y1, x2, y2, arrow=True, color=BLUE):
        l = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, E(x1), E(y1), E(x2), E(y2))
        l.line.color.rgb = R(color); l.line.width = Pt(1.45)
        if arrow:
            h = OxmlElement('a:tailEnd'); h.set('type', 'triangle')
            l._element.spPr.get_or_add_ln().append(h)

    def pic(self, s, path, x, y, w, h):
        """等比缩放居中放进 (x,y,w,h)。"""
        with Image.open(path) as im:
            iw, ih = im.size
        sc = min(w / iw, h / ih)
        dx, dy = (w - iw * sc) / 2, (h - ih * sc) / 2
        return s.shapes.add_picture(str(path), E(x + dx), E(y + dy),
                                    width=E(iw * sc), height=E(ih * sc))

    def asset(self, name):
        return self.art / f'{name}.png'

    # ---------- 页面骨架 ----------
    def page(self, title, sub, source, section=3, note='', cover=False):
        self.pos += 1
        ix = self.pos
        s = self.prs.slides[ix - 1]
        spr = s.shapes._spTree
        for sh in list(s.shapes):
            spr.remove(sh._element)
        for v in list(s._element):
            if v.tag.endswith('}transition') or v.tag.endswith('}timing') \
                    or v.tag.endswith('}AlternateContent'):
                s._element.remove(v)
        for k, v in list(s.part.rels.items()):
            if v.reltype not in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
                s.part.drop_rel(k)

        for el in (self.cover_chrome if cover else self.chrome[section]):
            spr.insert_element_before(copy.deepcopy(el), 'p:extLst')

        if not cover:
            self.text(s, title, 62, 106, 1158, 30, BLUE, True, lead=35)
            self.text(s, sub, 62, 161, 1158, 17, GRAY, lead=22)
        self.text(s, self.footer_prefix + ' · ' + source, 62, 691, 1047, 14, GRAY)
        self.text(s, f'{ix:02d} / 00', 1140, 691, 95, 14, GRAY)  # 占位，save() 时重写
        s.notes_slide.notes_text_frame.text = (note + '\n\n原文定位：' + source) if note else source
        self.pages.append(dict(page=ix, title=title, source=source, section=section, note=note))
        return s

    # ---------- 页型 ----------
    def cover(self, title_en, sub_en, sub2_en, title_cn, authors, roles, affils,
              meta, url, tagline, note=''):
        s = self.page('', '', '', 0, note, cover=True)
        self.text(s, title_en, 75, 132, 1130, 50, BLUE, True, center=True, lead=58)
        self.text(s, sub_en, 75, 222, 1130, 28, BLUE, True, center=True, lead=34)
        self.text(s, sub2_en, 75, 266, 1130, 20, BLUE, True, center=True, lead=26)
        self.text(s, title_cn, 75, 322, 1130, 24, INK, True, center=True, lead=30)
        y = 398
        for line in authors:
            self.text(s, line, 75, y, 1130, 14.5, GRAY, center=True, lead=19); y += 30
        self.text(s, roles, 75, y, 1130, 12.5, GRAY, center=True, lead=16)
        self.text(s, affils, 75, y + 30, 1130, 16.5, GRAY, center=True, lead=21)
        self.text(s, meta, 75, y + 68, 1130, 16, GRAY, center=True, lead=21)
        self.text(s, url, 75, y + 100, 1130, 13, GRAY, center=True, lead=17)
        self.text(s, tagline, 75, y + 140, 1130, 20, BLUE, center=True, lead=26)
        return s

    def reading(self, title, sub, source, paragraphs, points, summary, note, compact=False):
        """左栏英文原文（彩色标记）＋右栏中文要点卡。用于 Intro / Related Work / 摘要类。"""
        nt = summary + '\n\n' + '\n\n'.join(lb + '\n' + en for lb, en in paragraphs) \
             + '\n\n' + '\n'.join(h + '：' + b for _, h, b in points)
        s = self.page(title, sub, source, 1, nt or note)
        self.box(s, 58, 196, 824, 480, PAPER)
        self.box(s, 882, 196, 339, 480, WARM)
        y = 204
        hi = [(ph, PALETTE[[1, 2, 6][j % 3]]) for j, (ph, _, _) in enumerate(points)]
        z = 17.6 if compact else 19.0
        def total_h(zz):
            return sum(self.n_lines(en, 791, zz, True) for _, en in paragraphs) * zz * 1.22 \
                   + len(paragraphs) * 29
        while total_h(z) > 468 and z > 14:
            z -= 0.5
        for lb, en in paragraphs:
            self.text(s, lb, 76, y, 785, 14.5, BLUE, True)
            y = self.text(s, en, 76, y + 20, 791, z, INK, lead=z * 1.22, hi=hi) + 9
        y = self.text(s, summary, 901, 218, 299, 19.5, INK, True, lead=25) + 20
        for j, (_, h, b) in enumerate(points):
            c = hi[j][1]
            self.connector(s, 885, y + 13, 909, y + 13, color=c)
            y = self.text(s, f'{j+1}  {h}', 918, y, 283, 18.5, c, True, lead=23) + 4
            y = self.text(s, b, 918, y, 284, 18, INK, lead=24) + 16
        return s

    def evidence(self, title, sub, source, imgs, caption, items, note, section=3,
                 vy=206, vh=316):
        """宽图带＋图注＋下方发现行。图注 y 由图高算，别写死。"""
        s = self.page(title, sub, source, section, note)
        self.box(s, 58, 202, 1164, vh + 40, PAPER)
        if len(imgs) == 1:
            self.pic(s, imgs[0], 72, vy, 1136, vh)
        else:
            for j, p in enumerate(imgs):
                self.pic(s, p, 74 + j * 562, vy, 550, vh)
        cap_y = vy + vh + 8
        self.text(s, caption, 78, cap_y, 1128, 13.5, GRAY, lead=16)
        self.say(s, items, cap_y + 21)
        return s

    def say(self, s, items, y=568, z=16):
        for msg in items:
            y = self.text(s, msg, 78, y, 1128, z, INK, lead=z * 1.25) + 3
        return y

    def tall(self, title, sub, source, img, caption, items, note, section=3):
        """纵向方图：左大图＋右发现栏。"""
        s = self.page(title, sub, source, section, note)
        self.box(s, 58, 196, 800, 480, PAPER)
        self.pic(s, img, 70, 202, 776, 452)
        self.text(s, caption, 70, 658, 776, 13, GRAY, lead=16)
        self.box(s, 880, 196, 341, 480, CARD)
        y = 212
        for it in items:
            y = self.text(s, it, 898, y, 305, 15.5, INK, lead=21) + 12
        return s

    def text_page(self, title, sub, source, blocks, note='', section=5):
        """纯文字分块页：blocks=[(小标题, 正文)]。"""
        s = self.page(title, sub, source, section, note)
        self.box(s, 58, 196, 1164, 480, PAPER)
        y = 214
        for hd, bd in blocks:
            self.text(s, hd, 76, y, 1128, 19, BLUE, True)
            y = self.text(s, bd, 76, y + 30, 1128, 17, INK, lead=24) + 16
        return s

    def figure_split(self, img_path, parts, title, sub, source, note, findings=None,
                     section=3):
        """超长纵向图竖直切 N 段，每段一页；最后一段可带发现行。"""
        im = Image.open(img_path)
        w, h = im.size
        out = []
        for k in range(parts):
            p = self.art / f'{Path(img_path).stem}-part{k+1}.png'
            im.crop((0, h * k // parts, w, h * (k + 1) // parts)).save(str(p))
            last = (k == parts - 1)
            t = f'{title}（{k+1}/{parts}）' if parts > 1 else title
            nt = note + (f'\n\n本图为原图第 {k+1}/{parts} 段。' if parts > 1 else '')
            if last and findings:
                nt += '\n\n' + '\n'.join(findings)
            s = self.page(t, sub, source, section, nt)
            self.box(s, 58, 196, 1164, 480, PAPER)
            if last and findings:
                self.pic(s, p, 72, 206, 1136, 404)
                yy = 620
                for f in findings:
                    yy = self.text(s, f, 78, yy, 1128, 16, INK, lead=21) + 2
            else:
                self.pic(s, p, 72, 206, 1136, 460)
            out.append(s)
        return out

    # ---------- 保存 ----------
    def save(self, out, keep=None, meta=None):
        """写盘。keep=保留的页号列表（1-based）；页码按最终页数重写。"""
        self.total = len(self.pages)
        keep = list(keep) if keep else list(range(1, len(self.pages) + 1))
        for idx in reversed(range(len(self.prs.slides))):
            if idx + 1 not in keep:
                sid = self.prs.slides._sldIdLst[idx]
                self.prs.part.drop_rel(sid.rId)
                self.prs.slides._sldIdLst.remove(sid)
        n = len(keep)
        for newix in range(1, n + 1):
            sl = self.prs.slides[newix - 1]
            for sh in sl.shapes:
                if not sh.has_text_frame:
                    continue
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if re.fullmatch(r'\s*\d{2}\s*/\s*\d{2}\s*', r.text or ''):
                            r.text = f'{newix:02d} / {n:02d}'
        props = {'author': '', 'last_modified_by': '', 'comments': ''}
        props.update(meta or {})
        for k, v in props.items():
            setattr(self.prs.core_properties, k, v)
        Path(out).parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out))
        return n
