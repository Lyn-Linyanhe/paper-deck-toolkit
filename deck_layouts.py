# -*- coding: utf-8 -*-
"""通用论文讲解 PPT 页型（跨论文复用，不绑定具体论文）。

从 MMScript 项目提炼：三段式讲图、原生形状流程图、摘要单页、结论＋局限双栏、
中英双语图单击切换。论文专属内容（封面文案、摘要图名）一律由调用方传参。

LibreOffice inserts extra spacing between CJK and Latin runs, so lines measured
with PIL metrics render wider than computed and re-wrap. Every text box here is
therefore laid out with a narrower wrap width than its shape width.
"""
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Pt

from deck_engine import (Deck, BLUE, INK, GRAY, PAPER, CARD, WARM, WHITE, PALETTE, BORDER)

NL = chr(10)
SAFE = 0.92   # wrap width / shape width for mixed CJK-Latin text


def quote_cn(s):
    """Turn ASCII double quotes in Chinese text into full-width pairs."""
    if '"' not in s or not any(ord(c) > 0x2E80 for c in s):
        return s
    out, opening = [], True
    for ch in s:
        if ch == '"':
            out.append('\u201c' if opening else '\u201d')
            opening = not opening
        else:
            out.append(ch)
    return ''.join(out)


def fix_quotes(rows):
    """Move an opening full-width quote that lands at a line end to the next line."""
    for i in range(len(rows) - 1):
        if rows[i].endswith('\u201c') and rows[i + 1]:
            rows[i] = rows[i][:-1].rstrip()
            rows[i + 1] = '\u201c' + rows[i + 1]
    return rows


# ---------------------------------------------------------------------------
# 原生形状流程图：节点、分组、箭头、说明
# ---------------------------------------------------------------------------
TINTS = ['F2F6F9', 'EAF0F7', 'F4F1F8', 'EDF5F1', 'FBF3EA', 'F1F4F8']
EDGES = ['B9C6DA', 'C3B7D6', 'AFC9BE', 'D9C3AE']


class FlowMixin:
    """给 PaperDeck 用的流程图原语（都基于 PPT 原生形状，可在 PowerPoint 里改字）。"""

    def node(self, s, x, y, w, h, title, body='', fill=CARD, edge=BORDER,
             tz=13.0, bz=11.5, tc=INK, center=True, wrap=True, anchor='middle'):
        """原生圆角矩形节点。wrap=True 时按真实字宽断行，避免长说明溢出。"""
        shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, self.E(x), self.E(y),
                                 self.E(w), self.E(h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill)
        shp.line.color.rgb = RGBColor.from_string(edge)
        shp.line.width = Pt(0.9)
        shp.shadow.inherit = False
        try:
            shp.adjustments[0] = 0.08
        except (IndexError, KeyError):
            pass
        pad = 10
        tf = shp.text_frame
        tf.word_wrap = wrap
        tf.auto_size = MSO_AUTO_SIZE.NONE
        for m in ('left', 'right', 'top', 'bottom'):
            setattr(tf, 'margin_' + m, pad if m in ('left', 'right') else 5)
        tf.vertical_anchor = (MSO_ANCHOR.MIDDLE if anchor == 'middle'
                              else MSO_ANCHOR.TOP)
        inner = w - 2 * pad

        def put(text, z, bold, color, first):
            rows = (fix_quotes(self.wraps(quote_cn(text), inner * .98, z))
                    if wrap else [quote_cn(text)])
            for k, row in enumerate(rows):
                para = tf.paragraphs[0] if (first and k == 0) else tf.add_paragraph()
                para.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
                para.line_spacing = Pt(z * 1.28 * .75)
                if not (first and k == 0):
                    para.space_before = Pt(3 if k == 0 else 0)
                r = para.add_run()
                r.text = row
                r.font.name = 'Arial'
                r.font.size = Pt(z * .75)
                r.font.bold = bold
                r.font.color.rgb = RGBColor.from_string(color)
                self._ea(r)
        put(title, tz, True, tc, True)
        if body:
            for line in body.split(NL):
                put(line, bz, False, GRAY, False)
        return shp

    def _ea(self, run):
        rpr = run._r.get_or_add_rPr()
        ea = OxmlElement('a:ea')
        ea.set('typeface', 'Microsoft YaHei')
        rpr.append(ea)

    def band(self, s, x, y, w, h, label, fill=PAPER, edge=BORDER):
        shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, self.E(x), self.E(y),
                                 self.E(w), self.E(h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor.from_string(fill)
        shp.line.color.rgb = RGBColor.from_string(edge)
        shp.line.width = Pt(0.75)
        shp.shadow.inherit = False
        try:
            shp.adjustments[0] = 0.05
        except (IndexError, KeyError):
            pass
        tf = shp.text_frame
        tf.word_wrap = False
        for m in ('left', 'right', 'top', 'bottom'):
            setattr(tf, 'margin_' + m, 6)
        tf.vertical_anchor = MSO_ANCHOR.TOP
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = quote_cn(label)
        r.font.name = 'Arial'
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor.from_string(BLUE)
        self._ea(r)
        return shp

    def arrow(self, s, x1, y1, x2, y2, color=BLUE, width=1.4):
        self.connector(s, x1, y1, x2, y2, arrow=True, color=color)

    def note_line(self, s, x, y, w, text, z=11.5, color=GRAY):
        return self._text(s, text, x, y, w, z, color, lead=z * 1.3)


    # ---------- 流程页：横向 n 步（每步可带子项），下方一行结论 ----------
    def flow_row(self, slide, steps, y=250, h=132, gap=18, x=76, w=1128,
                 tints=None, close=None, note_y=None):
        """steps = [(标题, 说明), ...]；返回最后一步的右边 x。"""
        n = len(steps)
        bw = (w - gap * (n - 1)) / n
        for i, (title, body) in enumerate(steps):
            bx = x + i * (bw + gap)
            self.node(slide, bx, y, bw, h, title, body,
                      fill=(tints or TINTS)[i % len(TINTS)],
                      edge=EDGES[i % len(EDGES)], tz=13.0, bz=11.0)
            if i < n - 1:
                self.arrow(slide, bx + bw + 3, y + h / 2, bx + bw + gap - 4, y + h / 2)
        if close:
            self._text(slide, close, x, y + h + 22, w, 12.5, BLUE, True, lead=17)
        return x + w

    # ---------- 流程页：纵向 n 层（左侧标签＋右侧若干并列节点） ----------
    def flow_rows(self, slide, rows, y=210, row_h=96, gap=12, x=76, w=1128,
                  label_w=118, close=None, align='middle'):
        """rows = [(层标签, [(节点标题, 机制正文), ...][, 本行高]), ...]

        行高可以逐行给（第三项），因为机制正文的长短不一样；节点正文按
        真实字宽断行，行高不够时文字会溢出，所以要按内容给高度。
        align='left' 用于正文成段（2 行以上）的页，居中会显得参差。
        """
        cy = y
        for i, item in enumerate(rows):
            label, nodes = item[0], item[1]
            rh = item[2] if len(item) > 2 else row_h
            self.band(slide, x, cy, w, rh, label,
                      fill=PAPER if i % 2 == 0 else CARD)
            nx = x + label_w
            nw = (w - label_w - 12 - 12 * (len(nodes) - 1)) / len(nodes)
            for j, (t, b) in enumerate(nodes):
                self.node(slide, nx + j * (nw + 12), cy + 10, nw, rh - 20, t, b,
                          fill=WHITE, edge=EDGES[i % len(EDGES)], tz=12.5, bz=10.5,
                          center=(align == 'middle'))
            if i < len(rows) - 1:
                self.arrow(slide, x + w / 2, cy + rh + 1, x + w / 2, cy + rh + gap - 2)
            cy += rh + gap
        if close:
            self._text(slide, close, x, cy + 6, w, 12.5, BLUE, True, lead=17)

class PaperDeck(FlowMixin, Deck):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.quote_index = {}

    # ---------- 安全文字渲染（按窄宽度断行、按形状宽度出框） ----------
    def _text(self, s, st, x, y, w, z=20, c=INK, b=False, center=False, lead=None,
              hi=(), wrap_w=None):
        st = quote_cn(st)
        lead = lead or z * 1.28
        rows = fix_quotes(self.wraps(st, wrap_w or w * SAFE, z, b or bool(hi)))
        h = len(rows) * lead
        shape = s.shapes.add_textbox(self.E(x), self.E(y), self.E(w), self.E(h + 4))
        f = shape.text_frame
        f.word_wrap = False
        f.auto_size = MSO_AUTO_SIZE.NONE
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
            pp.space_before = Pt(0)
            pp.space_after = Pt(0)
            cuts = {0, len(row)}
            for a, q, _ in spans:
                if a < k + len(row) and q > k:
                    cuts.update([max(0, a - k), min(len(row), q - k)])
            edges = sorted(cuts)
            for a, q in zip(edges, edges[1:]):
                special = next((color for l, r, color in spans if l <= k + a < r), None)
                run = pp.add_run()
                run.text = row[a:q]
                fo = run.font
                fo.name = 'Arial'
                fo.size = Pt(z * .75)
                fo.bold = b or special is not None
                fo.color.rgb = RGBColor.from_string(special or c)
                fo.underline = special is not None
                rpr = run._r.get_or_add_rPr()
                ea = OxmlElement('a:ea')
                ea.set('typeface', 'Microsoft YaHei')
                rpr.append(ea)
            k += len(row) + 1
        return y + len(rows) * lead

    # ---------- 逐段精读页（左英文原文＋右中文卡，两栏都自动降字号） ----------
    def reading(self, title, sub, source, paragraphs, points, summary, note,
                compact=False, section=1):
        nt = summary + '\n\n' + '\n\n'.join(lb + '\n' + en for lb, en in paragraphs) \
             + '\n\n' + '\n'.join(h + '：' + b for _, h, b in points)
        slide = self.page(title, sub, source, section, nt or note)
        self.box(slide, 58, 196, 824, 480, PAPER)
        self.box(slide, 882, 196, 339, 480, WARM)
        hi = [(ph, PALETTE[[1, 2, 6][j % 3]]) for j, (ph, _, _) in enumerate(points)]
        LW = 791 * 0.95

        def left_h(zz):
            return sum(self.n_lines(en, LW, zz, True) for _, en in paragraphs) * zz * 1.22 \
                   + len(paragraphs) * 29
        z = 19.0
        while left_h(z) > 466 and z > 12.5:
            z -= 0.5
        y = 204
        for lb, en in paragraphs:
            self._text(slide, lb, 76, y, 785, 14.5, BLUE, True)
            y = self._text(slide, en, 76, y + 20, 791, z, INK, lead=z * 1.22, hi=hi,
                           wrap_w=LW) + 9

        RW = 284 * SAFE

        def right_h(zz):
            h = self.n_lines(summary, 299 * SAFE, zz, True) * zz * 1.28 + 20
            for _, hd, bd in points:
                h += self.n_lines(hd, 283 * SAFE, zz * .95, True) * zz * .95 * 1.25 + 4
                h += self.n_lines(bd, RW, zz * .92) * zz * .92 * 1.28 + 16
            return h
        zr = 19.5
        while right_h(zr) > 452 and zr > 12.0:
            zr -= 0.5
        y = 218
        y = self._text(slide, summary, 901, y, 299, zr, INK, True, lead=zr * 1.28,
                       wrap_w=299 * SAFE) + 20
        for j, (_, hd, bd) in enumerate(points):
            c = hi[j][1]
            self.connector(slide, 885, y + 13, 909, y + 13, color=c)
            y = self._text(slide, f'{j+1}  {hd}', 918, y, 283, zr * .95, c, True,
                           lead=zr * .95 * 1.25, wrap_w=283 * SAFE) + 4
            y = self._text(slide, bd, 918, y, 284, zr * .92, INK, lead=zr * .92 * 1.28,
                           wrap_w=RW) + 16
        full_note = note + '\n\n英文原文：\n' + '\n\n'.join(en for _, en in paragraphs)
        full_note += '\n\n页面要点：\n' + '\n'.join(h + '：' + b for _, h, b in points)
        full_note += '\n\n原文定位：' + source
        slide.notes_slide.notes_text_frame.text = full_note
        self.pages[-1]['note'] = full_note
        self.pages[-1]['fit'] = {'left_z': z, 'right_z': zr}
        self.quote_index[str(self.pos)] = [en for _, en in paragraphs]
        return slide

    # ---------- 纯文字分块页（整页统一降字号） ----------
    def text_page(self, title, sub, source, blocks, note='', section=5):
        slide = self.page(title, sub, source, section, note)
        self.box(slide, 58, 196, 1164, 480, PAPER)
        BW = 1128 * SAFE

        def total_h(zz):
            zh = zz * 1.05
            return sum(zh * 1.28 + 6 + self.n_lines(bd, BW, zz) * zz * 1.24 + 16
                       for _, bd in blocks)
        z = 18.0
        while total_h(z) > 458 and z > 11.5:
            z -= 0.5
        zh = z * 1.05
        y = 214
        for hd, bd in blocks:
            self._text(slide, hd, 76, y, 1128, zh, BLUE, True)
            y = self._text(slide, bd, 76, y + zh * 1.28 + 6, 1128, z, INK, lead=z * 1.24,
                           wrap_w=BW) + 16
        self.pages[-1]['fit'] = {'body_z': z}
        return slide

    # ---------- 摘要页：左原图按句涂色＋右中文卡（逐句分页版） ----------
    def abstract_page(self, index, ids, sentences, cards, img_name, source, note=''):
        """摘要逐句页：左整页原图按句涂色，右中文卡。摘要长、一页放不下时用它分页。

        img_name：assets 下的图片名（make_abstract_assets.py 生成）；
        source：页脚出处；note：备注，会自动追加本页英文原句。
        """
        nt = note or '讲解重点：左为论文摘要原图，本页句按句涂色＋序号，其余句保留原样作上下文；右为对应中文卡。'
        nt += chr(10) * 2 + (chr(10) * 2).join(sentences[i - 1] for i in ids)
        slide = self.page(f'Abstract｜逐句精读 {index}',
                          f'摘要句 {ids[0]}–{ids[-1]}｜左：论文原图按句涂色　右：中文翻译、术语与论证作用',
                          source, 0, nt)
        self.box(slide, 58, 196, 530, 480, PAPER)
        self.pic(slide, self.art / img_name, 70, 202, 506, 468)
        self.box(slide, 612, 196, 610, 480, WHITE)
        self._render_cards(slide, ids, cards)
        self.quote_index[str(self.pos)] = [sentences[i - 1] for i in ids]
        return slide

    def _render_cards(self, slide, ids, cards, x=612, w=610):
        CW = (w - 46) * SAFE
        zt, za = 18.0, 15.5

        def sizes():
            return [26 + self.n_lines(cards[i - 1][1], CW, zt) * zt * 1.20 +
                    self.n_lines(cards[i - 1][2], CW, za) * za * 1.20 + 14 for i in ids]
        heights = sizes()
        while sum(heights) + 10 * (len(ids) - 1) > 470 and zt > 9.5:
            zt -= .5
            za -= .4
            heights = sizes()
        extra = (470 - sum(heights) - 10 * (len(ids) - 1)) / len(ids)
        y = 202
        for i, height in zip(ids, heights):
            h = height + max(0, extra)
            color = PALETTE[(i - 1) % len(PALETTE)]
            self.box(slide, x, y, w, h, CARD)
            title, translation, analysis = cards[i - 1]
            yy = self._text(slide, f'{i:02d}  {title}', x + 16, y + 8, w - 32, 16, color, True, lead=19)
            yy = self._text(slide, translation, x + 16, yy + 3, w - 32, zt, INK, lead=zt * 1.20, wrap_w=CW)
            self._text(slide, analysis, x + 16, yy + 5, w - 32, za, GRAY, lead=za * 1.20, wrap_w=CW)
            y += h + 10

    # ---------- 摘要单页：左整页涂色图 ＋ 右两栏卡 ----------
    def abstract_one_page(self, sentences, cards, img_name, source, note='',
                          split=(4, 3), left_w=424):
        """把全部摘要卡压进一页：左栏窄图，右侧按 split 分成两列。

        img_name：assets 下的图片名（不含扩展名，与 d.asset() 一致）；
        split=(4,3) 表示左列 4 张、右列 3 张；left_w 为左图栏宽。
        """
        n = len(cards)
        slide = self.page('Abstract｜逐句精读',
                          f'摘要 {n} 句｜左：论文原图按句涂色　右：中文翻译、术语与论证作用',
                          source, 0, note or '讲解重点：左为摘要原图，全部句子按句涂色＋序号；右为对应中文卡。')
        self.box(slide, 58, 196, left_w, 480, PAPER)
        self.pic(slide, self.asset(img_name), 66, 202, left_w - 16, 382)
        self._text(slide, f'涂色＝本页 {n} 句；编号与右栏卡片一一对应。',
                  66, 592, left_w - 16, 11.0, GRAY, lead=14)
        cw = (1164 - left_w - 26) / 2
        first = split[0]
        x1 = 58 + left_w + 14
        x2 = x1 + cw + 12
        self._render_cards(slide, list(range(1, first + 1)), cards, x=x1, w=cw)
        self._render_cards(slide, list(range(first + 1, n + 1)), cards, x=x2, w=cw)
        self.quote_index[str(self.pos)] = [sentences[i - 1] for i in range(1, n + 1)]
        return slide

    # ---------- 讲图页：左图右解释 ----------
    def side_explain(self, title, sub, source, img, caption, narr, note,
                     section=3, z0=16.0, zmin=12.5, zh_img=None):
        """左图右文：右栏是「导语 → 要点 → 结论」三段叙述，不出现模板标签。

        zh_img 给出时，在英文原图之上再叠一张同尺寸中文译图；中文图初始隐藏，
        单击一次后出现，正好盖住英文图。第二次单击才翻页。
        """
        slide = self.page(title, sub, source, section, note)
        self.box(slide, 58, 196, 700, 480, PAPER)
        if zh_img:
            # 先放中文图（在下层），再放英文图（在上层）；两张几何完全相同。
            # 编辑视图与导出图看到的是英文图；放映时单击一次，英文图消失，中文图露出。
            # 这样不涉及任何坐标换算，落点天然精确。
            self.pic(slide, zh_img, 70, 204, 676, 432)
            eng = self.pic(slide, img, 70, 204, 676, 432)
            add_click_disappear(slide, eng)
            self.pages[-1]['zh_overlay'] = True
        else:
            eng = self.pic(slide, img, 70, 204, 676, 432)
        self._text(slide, caption, 70, 644, 676, 12.5, GRAY, lead=15)
        self.box(slide, 772, 196, 450, 480, CARD)
        z = z0
        while z > zmin and self._narr_h(narr, 414, z) > 450:
            z -= 0.5
        self._narr(slide, narr, 790, 210, 414, z)
        self.pages[-1]['fit'] = {'narr_z': z}
        return slide

    # ---------- 讲图页：上图下解释（宽图/宽表） ----------
    def wide_explain(self, title, sub, source, imgs, caption, narr, note,
                     section=3, vh=320, cols=2, z0=15.0, zmin=12.0):
        slide = self.page(title, sub, source, section, note)
        if len(imgs) == 4:
            # 2×2 四联：每格 550 宽，行高 vh/2，图注在图带下方
            band_h = vh + 44
            self.box(slide, 58, 196, 1164, band_h, PAPER)
            half = (band_h - 56) / 2
            for j, p in enumerate(imgs):
                cx = 74 + (j % 2) * 566
                cy = 204 + (j // 2) * (half + 8)
                self.pic(slide, p, cx, cy, 550, half)
            cap_y = 204 + band_h - 46
        else:
            self.box(slide, 58, 196, 1164, vh + 44, PAPER)
            if len(imgs) == 1:
                self.pic(slide, imgs[0], 72, 204, 1136, vh)
            else:
                for j, p in enumerate(imgs):
                    self.pic(slide, p, 74 + j * 566, 204, 550, vh)
            cap_y = 204 + vh + 10
        cap_end = self._text(slide, caption, 78, cap_y, 1128, 11.5, GRAY, lead=15)
        top = cap_end + 8
        if narr:
            colw = (1128 - 26 * (cols - 1)) / cols
            z = z0
            while z > zmin and self._narr_h(narr, colw, z, cols=cols) > 676 - top:
                z -= 0.5
            self._narr(slide, narr, 78, top, colw, z, cols=cols)
            self.pages[-1]['fit'] = {'narr_z': z}
        return slide

    # ---------- 讲图页：整页大图＋导语/结论（附录宽表） ----------
    def full_explain(self, title, sub, source, img, caption, narr, note, section=5, vh=380):
        slide = self.page(title, sub, source, section, note)
        self.box(slide, 58, 196, 1164, vh + 40, PAPER)
        self.pic(slide, img, 72, 202, 1136, vh)
        y = 202 + vh + 8
        self._text(slide, caption, 78, y, 1128, 12.5, GRAY, lead=15)
        y += 20
        if narr.get('lead'):
            y = self._text(slide, narr['lead'], 78, y, 1128, 13.0, GRAY, lead=17) + 4
        if narr.get('close'):
            self._text(slide, narr['close'], 78, y, 1128, 13.5, INK, lead=18, b=True)
        return slide

    # ---------- 三段式叙述的度量与绘制 ----------
    BULLET = '\u25aa'

    def _narr_h(self, narr, w, z, cols=1):
        iw = w * SAFE
        full = iw * cols + 26 * (cols - 1) if cols > 1 else iw
        h = 0
        if narr.get('lead'):
            h += self.n_lines(narr['lead'], full, z * .97) * z * .97 * 1.34 + 9
        pts = narr.get('points', [])
        if cols > 1:
            per = -(-len(pts) // cols)
            h += max(sum(self._point_h(p, iw, z) + 7 for p in pts[i * per:(i + 1) * per])
                     for i in range(cols))
        else:
            h += sum(self._point_h(p, iw, z) + 7 for p in pts)
        if narr.get('close'):
            h += 8 + self.n_lines(narr['close'], full, z * .97) * z * .97 * 1.34
        return h

    def _point_h(self, p, w, z):
        text = p if isinstance(p, str) else f'{p[0]}　{p[1]}'
        return self.n_lines(self.BULLET + ' ' + text, w, z) * z * 1.32

    def _narr(self, slide, narr, x, y, w, z, cols=1):
        points = narr.get('points', [])
        if cols > 1:
            full = w * cols + 26 * (cols - 1)
            if narr.get('lead'):
                y = self._text(slide, narr['lead'], x, y, full, z * .97, GRAY,
                               lead=z * .97 * 1.34, wrap_w=full * SAFE) + 9
            per = -(-len(points) // cols)
            tops = [y] * cols
            for i in range(cols):
                for p in points[i * per:(i + 1) * per]:
                    tops[i] = self._point(slide, p, x + i * (w + 26), tops[i], w, z) + 7
            y = max(tops) + 2
            if narr.get('close'):
                self.connector(slide, x, y, x + full * .2, y, arrow=False, color=BLUE)
                self._text(slide, narr['close'], x, y + 6, full, z * .97, BLUE, True,
                           lead=z * .97 * 1.34, wrap_w=full * SAFE)
            return
        if narr.get('lead'):
            y = self._text(slide, narr['lead'], x, y, w, z * .97, GRAY, lead=z * .97 * 1.34,
                           wrap_w=w * SAFE) + 9
        for p in points:
            y = self._point(slide, p, x, y, w, z) + 7
        if narr.get('close'):
            y += 6
            self.connector(slide, x, y, x + w * .34, y, arrow=False, color=BLUE)
            self._text(slide, narr['close'], x, y + 6, w, z * .97, BLUE, True,
                       lead=z * .97 * 1.34, wrap_w=w * SAFE)

    def _point(self, slide, p, x, y, w, z):
        label, text = (p, '') if isinstance(p, str) else p
        bullet, gap = self.BULLET + ' ', '\u3000'
        head = bullet + (label + gap if text else '')
        raw = head + text
        rows = fix_quotes(self.wraps(quote_cn(raw), w * SAFE, z))
        h = len(rows) * z * 1.32
        shape = slide.shapes.add_textbox(self.E(x), self.E(y), self.E(w), self.E(h + 4))
        f = shape.text_frame
        f.word_wrap = False
        f.auto_size = MSO_AUTO_SIZE.NONE
        for m in ('left', 'right', 'top', 'bottom'):
            setattr(f, 'margin_' + m, 0)
        f.vertical_anchor = MSO_ANCHOR.TOP
        consumed = 0
        for i, row in enumerate(rows):
            para = f.paragraphs[0] if i == 0 else f.add_paragraph()
            para.line_spacing = Pt(z * 1.32 * .75)
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            rest = row
            # 第一个 run 只在首行出现一次：项目符号（＋标签）
            if consumed < len(head):
                take = head[consumed:consumed + len(rest)]
                if take:
                    r0 = para.add_run()
                    r0.text = take
                    r0.font.name = 'Arial'
                    r0.font.size = Pt(z * .75)
                    r0.font.bold = True
                    r0.font.color.rgb = RGBColor.from_string(
                        BLUE if take.startswith(bullet) else INK)
                    rest = rest[len(take):]
                    consumed += len(take)
            if rest:
                r2 = para.add_run()
                r2.text = rest
                r2.font.name = 'Arial'
                r2.font.size = Pt(z * .75)
                r2.font.color.rgb = RGBColor.from_string(INK)
            for r in para.runs:
                rpr = r._r.get_or_add_rPr()
                ea = OxmlElement('a:ea')
                ea.set('typeface', 'Microsoft YaHei')
                rpr.append(ea)
        return y + h

    def _blocks_h(self, blocks, w, z):
        return sum(self.n_lines(f'【{label}】　{text}', w * SAFE, z) * z * 1.22 + 10
                   for label, text in blocks)

    def _blocks(self, slide, blocks, x, y, w, z):
        for label, text in blocks:
            y = self._para(slide, label, text, x, y, w, z) + 10
        return y

    def _para(self, slide, label, text, x, y, w, z):
        rows = fix_quotes(self.wraps(quote_cn(f'【{label}】　{text}'), w * SAFE, z))
        h = len(rows) * z * 1.22
        shape = slide.shapes.add_textbox(self.E(x), self.E(y), self.E(w), self.E(h + 4))
        f = shape.text_frame
        f.word_wrap = False
        f.auto_size = MSO_AUTO_SIZE.NONE
        for m in ('left', 'right', 'top', 'bottom'):
            setattr(f, 'margin_' + m, 0)
        f.vertical_anchor = MSO_ANCHOR.TOP
        for i, row in enumerate(rows):
            p = f.paragraphs[0] if i == 0 else f.add_paragraph()
            p.line_spacing = Pt(z * 1.22 * .75)
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            if i == 0:
                cut = len(label) + 2
                r1 = p.add_run()
                r1.text = row[:cut]
                r1.font.name = 'Arial'
                r1.font.size = Pt(z * .75)
                r1.font.bold = True
                r1.font.color.rgb = RGBColor.from_string(BLUE)
                rest = row[cut:]
            else:
                rest = row
            if rest:
                r2 = p.add_run()
                r2.text = rest
                r2.font.name = 'Arial'
                r2.font.size = Pt(z * .75)
                r2.font.color.rgb = RGBColor.from_string(INK)
            for r in p.runs:
                rpr = r._r.get_or_add_rPr()
                ea = OxmlElement('a:ea')
                ea.set('typeface', 'Microsoft YaHei')
                rpr.append(ea)
        return y + h

    # ---------- 结论＋局限双栏 ----------
    def duo_page(self, title, sub, source, left_blocks, right_blocks, note, section=4):
        slide = self.page(title, sub, source, section, note)
        self.box(slide, 58, 196, 578, 480, PAPER)
        self.box(slide, 654, 196, 568, 480, CARD)

        def height(blocks, w, zh, zb):
            h = 0
            for heading, body in blocks:
                h += self.n_lines(heading, w * SAFE, zh, True) * zh * 1.26 + 4
                h += self.n_lines(body, w * SAFE, zb) * zb * 1.37 + 18
            return h
        zh, zb = 19.0, 17.5
        while max(height(left_blocks, 542, zh, zb),
                  height(right_blocks, 532, zh, zb)) > 452 and zb > 13.0:
            zh -= 0.5
            zb -= 0.5
        for x, w, blocks in ((76, 542, left_blocks), (672, 532, right_blocks)):
            y = 210
            for heading, body in blocks:
                y = self._text(slide, heading, x, y, w, zh, BLUE, True, lead=zh * 1.26) + 4
                y = self._text(slide, body, x, y, w, zb, INK, lead=zb * 1.37) + 18
        self.pages[-1]['fit'] = {'duo_z': zb}
        return slide

    # ---------- 小工具 ----------
    def E(self, v):
        return Emu(round(v * 9525))


# ---------------------------------------------------------------------------
# 单击后中文图「飞入」覆盖英文原图。
#
# 设计：中文图初始停在画布右侧之外（完全不可见），单击时用 entrance 动画把它平移到
# 英文图的位置。这样：
#   · 编辑视图 / 导出 PDF 只看到英文原图；
#   · 放映时先看到英文，单击一次中文图滑入并完全盖住英文图；
#   · 不依赖 hidden 属性（PowerPoint 放映会整页跳过隐藏形状，入场动画救不回来）。
#
# p:timing 结构按 PowerPoint 自身保存的形态构造：
#   tnLst/par/cTn(id=1,tmRoot)/childTnLst/seq/cTn(id=2,mainSeq)/childTnLst
#     par/cTn(click 组, stCondLst delay=indefinite)/childTnLst
#       par/cTn(stCondLst delay=0)/childTnLst
#         par/cTn(presetClass=entr, nodeType=clickEffect)/childTnLst
#           p:anim calcmode=lin ... 或 p:animEffect
# ---------------------------------------------------------------------------
def _el(tag, **attrs):
    e = OxmlElement('p:' + tag)
    for k, v in attrs.items():
        e.set(k, str(v))
    return e


def _ensure_timing(slide):
    from pptx.oxml.ns import qn
    sld = slide._element
    timing = sld.find(qn('p:timing'))
    if timing is not None:
        return timing
    timing = _el('timing')
    ext = sld.find(qn('p:extLst'))
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)

    tnLst = _el('tnLst')
    par = _el('par')
    cTn = _el('cTn', id=1, dur='indefinite', restart='never', nodeType='tmRoot')
    child = _el('childTnLst')
    seq = _el('seq', concurrent=1, nextAc='seek')
    seq_cTn = _el('cTn', id=2, dur='indefinite', nodeType='mainSeq')
    seq_child = _el('childTnLst')
    seq_cTn.append(seq_child)
    seq.append(seq_cTn)

    prev = _el('prevCondLst')
    c = _el('cond', evt='onPrev', delay=0)
    t = _el('tgtEl'); t.append(_el('sldTgt')); c.append(t); prev.append(c)
    seq.append(prev)
    nxt = _el('nextCondLst')
    c = _el('cond', evt='onNext', delay=0)
    t = _el('tgtEl'); t.append(_el('sldTgt')); c.append(t); nxt.append(c)
    seq.append(nxt)

    child.append(seq)
    cTn.append(child)
    par.append(cTn)
    tnLst.append(par)
    timing.append(tnLst)
    return timing


def add_click_disappear(slide, shape, duration_ms=1):
    """单击后让 shape 消失（Exit / Disappear）。

    用在「中文图垫底、英文图在上」的组合上：单击时英文图消失，中文图自然露出来。
    好处是完全不涉及坐标换算——两张图本来就重叠，不存在落点偏差。
    """
    from pptx.oxml.ns import qn

    timing = _ensure_timing(slide)
    seq_child = None
    for c in timing.iter(qn('p:cTn')):
        if c.get('nodeType') == 'mainSeq':
            seq_child = c.find(qn('p:childTnLst'))
            break
    assert seq_child is not None

    base = 3 + len(seq_child.findall(qn('p:par'))) * 4
    spid = shape.shape_id

    grp = _el('par')
    g = _el('cTn', id=base, fill='hold')
    g_st = _el('stCondLst'); g_st.append(_el('cond', delay='indefinite'))
    g.append(g_st)
    g_child = _el('childTnLst')

    mid = _el('par')
    m = _el('cTn', id=base + 1, fill='hold')
    m_st = _el('stCondLst'); m_st.append(_el('cond', delay=0))
    m.append(m_st)
    m_child = _el('childTnLst')

    # Exit / Disappear：presetID=1, presetClass=exit
    eff = _el('par')
    e = _el('cTn', id=base + 2, presetID=1, presetClass='exit', presetSubtype=0,
            fill='hold', grpId=0, nodeType='clickEffect')
    e_st = _el('stCondLst'); e_st.append(_el('cond', delay=0))
    e.append(e_st)
    e_child = _el('childTnLst')

    set_el = _el('set')
    bhvr = _el('cBhvr')
    bhvr.append(_el('cTn', id=base + 3, dur=str(duration_ms), fill='hold'))
    tgt = _el('tgtEl'); tgt.append(_el('spTgt', spid=spid)); bhvr.append(tgt)
    names = _el('attrNameLst')
    an = _el('attrName'); an.text = 'style.visibility'
    names.append(an)
    bhvr.append(names)
    set_el.append(bhvr)
    to = _el('to')
    to.append(_el('strVal', val='hidden'))
    set_el.append(to)

    e_child.append(set_el)
    e.append(e_child)
    eff.append(e)
    m_child.append(eff)
    m.append(m_child)
    mid.append(m)
    g_child.append(mid)
    g.append(g_child)
    grp.append(g)
    seq_child.append(grp)
