# -*- coding: utf-8 -*-
"""Read-only content/package checks plus bounded review dumps for this deck."""
import hashlib
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from lxml import etree
from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent
AUDIT = ROOT / '07_验收'


def normalized(text):
    # Keep hyphens so lost compound hyphens (e.g. generated-image) are caught.
    return ''.join(c.lower() for c in text if c.isalnum() or c == '-')


def walk(shapes):
    for shape in shapes:
        if shape.shape_type == 6:
            yield from walk(shape.shapes)
        else:
            yield shape


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    pptx = Path(sys.argv[1]) if len(sys.argv) > 1 else AUDIT / '_draft_build.pptx'
    # PDF is a render artefact, not a deliverable: it lives in 07_验收/_render.
    pdf = pptx.with_suffix('.pdf')
    if not pdf.exists():
        pdf = AUDIT / '_render' / (pptx.stem + '.pdf')
    if not pdf.exists():
        raise SystemExit(f'找不到用于渲染检查的 PDF：{pdf}（先跑 make_deck.py）')
    prs = Presentation(pptx)
    doc = pymupdf.open(pdf)

    def load(name, default):
        """输入文件缺失或为空时用默认值——新项目刚建好时这些还没填。"""
        p = AUDIT / name
        if not p.exists():
            return default
        try:
            return json.loads(p.read_text(encoding='utf-8'))
        except json.JSONDecodeError:
            return default

    pages = load('page_map.json', [])
    quotes = load('source_quote_index.json', {})
    before = load('readonly_before.json', {})
    if len(pages) != len(prs.slides):
        pages = [{'title': f'（page_map 未填，共 {len(prs.slides)} 页）'} for _ in prs.slides]
    issues, warnings = [], []
    texts, with_notes, slides_only = {}, ['# 逐页实际文本与备注\n'], ['# 逐页实际可见文字\n']
    for ix, slide in enumerate(prs.slides, 1):
        chunks = [s.text for s in walk(slide.shapes) if s.has_text_frame and s.text.strip()]
        text = '\n\n'.join(chunks)
        texts[str(ix)] = text
        nt = slide.notes_slide.notes_text_frame.text
        heading = f'\n## P{ix:02d}｜{pages[ix-1]["title"]}\n\n'
        slides_only.append(heading + text + '\n')
        with_notes.append(heading + text + '\n\n### 备注\n\n' + nt + '\n')
        if not nt.strip():
            issues.append(f'p{ix}: missing notes')
        for banned in ('BizGenEval', 'DramaChain Bench', 'Shi et al.', 'Lorem', 'TODO', 'Click to add'):
            if banned.lower() in text.lower():
                issues.append(f'p{ix}: stale source text {banned}')
        if re.search(r'[A-Za-z]:[\\/]|/Users/|/home/', text + nt):
            issues.append(f'p{ix}: local path in visible text or notes')
        for sh in walk(slide.shapes):
            if sh.shape_type == 13 and not sh.image.blob:
                issues.append(f'p{ix}: empty image')
        if not re.search(rf'{ix:02d}\s*/\s*{len(prs.slides):02d}', text):
            issues.append(f'p{ix}: page-number mismatch')
        if not pages[ix-1]['title'].startswith('Abstract'):
            for expected in quotes.get(str(ix), []):
                if normalized(expected) not in normalized(text):
                    issues.append(f'p{ix}: quoted passage missing')
        p = doc[ix-1]
        body = []
        for block in p.get_text('blocks'):
            x0,y0,x1,y1,content,*_ = block
            if 145 < y0 < 511 and y1 > 516:
                warnings.append({'page': ix, 'kind': 'body text near footer', 'bbox': [x0,y0,x1,y1], 'text': content[:90]})
            if 140 < y0 < 511:
                body.append(block)
        for a, first in enumerate(body):
            for second in body[a+1:]:
                r = pymupdf.Rect(first[:4]) & pymupdf.Rect(second[:4])
                if not r.is_empty and r.width > 3 and r.height > 3:
                    smaller = min(pymupdf.Rect(first[:4]).get_area(), pymupdf.Rect(second[:4]).get_area())
                    if r.get_area()/max(smaller,1) > .15:
                        warnings.append({'page': ix, 'kind': 'rendered text overlap', 'texts': [first[4][:60],second[4][:60]]})
    unchanged = {}
    for name, item in before.items():
        h = hashlib.sha256(Path(item['path']).read_bytes()).hexdigest()
        unchanged[name] = h == item['sha256']
        if not unchanged[name]:
            issues.append(f'read-only input changed: {name}')
    ns = {'a':'http://schemas.openxmlformats.org/drawingml/2006/main', 'p':'http://schemas.openxmlformats.org/presentationml/2006/main'}
    with ZipFile(pptx) as package:
        bad_zip = package.testzip()
        if bad_zip:
            issues.append('zip checksum failed: ' + bad_zip)
        slide_xml = [n for n in package.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml',n)]
        for name in slide_xml:
            root = etree.fromstring(package.read(name))
            ids = root.xpath('//p:cNvPr/@id', namespaces=ns)
            if len(ids) != len(set(ids)):
                issues.append(name + ': duplicate shape IDs')
            for para in root.findall('.//a:p',ns):
                if len(para.findall('a:pPr',ns)) > 1:
                    issues.append(name + ': duplicate paragraph properties')
            # 只允许"点击出现覆盖图"这一种自建动画；其余继承来的切换/计时仍视为问题
            if root.xpath('./p:transition', namespaces=ns):
                issues.append(name + ': inherited transition')
            timing = root.find('p:timing', ns)
            if timing is not None:
                xml = etree.tostring(timing, encoding='unicode')
                # 允许的唯一自建动画：单击一次、用 set visibility 让一张图出现或消失
                # （P10–P12 的中英双语图就是靠它切换）
                allowed = (xml.count('nodeType="clickEffect"') == 1
                           and 'style.visibility' in xml
                           and ('presetClass="entr"' in xml or 'presetClass="exit"' in xml)
                           and xml.count('<p:set>') == 1
                           and 'delay="indefinite"' in xml)
                if not allowed:
                    issues.append(name + ': unexpected timing (non-overlay animation)')
    if len(prs.slides) != len(doc) or len(pages) != len(prs.slides):
        issues.append('page counts differ')
    (AUDIT/'ppt_dump.md').write_text(''.join(with_notes),encoding='utf-8')
    (AUDIT/'slides_visible.md').write_text(''.join(slides_only),encoding='utf-8')
    report = {'slides': len(prs.slides), 'pdf_pages': len(doc), 'quote_pages_verified':len(quotes),
              'read_only_inputs_unchanged':unchanged, 'issues': issues, 'layout_warnings': warnings,
              'pptx_sha256':hashlib.sha256(pptx.read_bytes()).hexdigest(),
              'render_pdf_sha256':hashlib.sha256(pdf.read_bytes()).hexdigest()}
    (AUDIT/'content_checks.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(report,ensure_ascii=False,indent=2))
    sys.exit(bool(issues))


if __name__ == '__main__':
    main()
