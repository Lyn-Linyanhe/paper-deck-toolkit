# -*- coding: utf-8 -*-
"""出片 + 核验一条龙。

跑完得到：PDF（只用于栅格化检查）、逐页 PNG、结构核验报告、逐页备注。
每一步都会打印结果，任何一步失败就停——不要用"没跑"冒充"通过"。

用法：
    python make_deck.py --project <项目>/08_可编辑工程 \
                        --pptx 03_详细精读版/<成品名>.pptx

需要 LibreOffice（soffice）用于渲染。找不到时可用 --soffice 指定路径，
或设环境变量 SOFFICE_BIN。
"""
import argparse, hashlib, json, os, re, shutil, subprocess, sys, time
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu

BAD = ['lorem', 'TODO', '[insert', 'Click to add', 'placeholder', '占位']
PATHRE = re.compile(r'[A-Za-z]:\\|/Users/|/home/')


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def find_soffice(explicit=None):
    """定位 soffice 可执行文件。跨平台，找不到就给出明确指引。"""
    if explicit:
        p = Path(explicit)
        if not p.exists():
            raise SystemExit(f'--soffice 指定的路径不存在：{p}')
        return p
    env = os.environ.get('SOFFICE_BIN')
    if env and Path(env).exists():
        return Path(env)
    cands = [
        Path(r'C:\Program Files\LibreOffice\program\soffice.exe'),
        Path(r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'),
        Path('/Applications/LibreOffice.app/Contents/MacOS/soffice'),
        Path('/usr/bin/soffice'),
        Path('/usr/local/bin/soffice'),
        Path('/snap/bin/libreoffice'),
    ]
    for c in cands:
        if c.exists():
            return c
    found = shutil.which('soffice') or shutil.which('libreoffice')
    if found:
        return Path(found)
    raise SystemExit(
        '找不到 LibreOffice（soffice）。它是把 pptx 渲染成 PDF 做视觉检查用的。\n'
        '  安装：Windows https://libreoffice.org/download/ ｜ macOS `brew install --cask libreoffice` ｜ Ubuntu `sudo apt install libreoffice`\n'
        '  已装但不在默认位置：用 --soffice <路径> 或设环境变量 SOFFICE_BIN')


def export_pdf(pptx, render_dir, soffice=None):
    """Render-only PDF.

    PDF is no longer a deliverable: it exists only so pages can be rasterised for
    visual checks. It is written into the project's render scratch dir, never next
    to the published pptx.

    用独立的 user profile（-env:UserInstallation）：否则本机已开着的 LibreOffice
    会占住 profile，headless 转换直接挂起——这是实测踩到的坑。
    """
    outdir = Path(render_dir)
    outdir.mkdir(parents=True, exist_ok=True)
    exe = find_soffice(soffice)
    profile = (outdir / '_lo_profile').as_uri()
    cmd = [str(exe), '--headless', '--norestore', '--invisible', '--nologo',
           f'-env:UserInstallation={profile}',
           '--convert-to', 'pdf', '--outdir', str(outdir), str(pptx)]
    last = None
    for _ in range(3):
        last = subprocess.run(cmd, capture_output=True, timeout=180)
        if last.returncode == 0:
            break
        time.sleep(3)
    else:
        raise SystemExit(f'PDF 渲染失败：soffice 连续 3 次返回 {last.returncode}\n'
                         f'{last.stderr.decode("utf-8", "ignore")[-400:]}')
    pdf = outdir / (Path(pptx).stem + '.pdf')
    if not pdf.exists():
        raise SystemExit('PDF 渲染失败：soffice 返回 0 但没有产出 PDF')
    return pdf


def render_png(pdf, outdir, zoom=1.5):
    import pymupdf
    outdir = Path(outdir); outdir.mkdir(parents=True, exist_ok=True)
    for p in outdir.glob('p*.png'):
        p.unlink()
    doc = pymupdf.open(str(pdf))
    for i in range(len(doc)):
        doc[i].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom)).save(str(outdir / f'p{i+1:02d}.png'))
    return len(doc)


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from walk(sh.shapes); continue
        yield sh


def verify(pptx, pdf, pages_dir, notes_out, expect=None):
    prs = Presentation(str(pptx))
    W, H = prs.slide_width, prs.slide_height
    issues, notes = [], ['# 逐页中文备注\n']
    n_notes = n_img = 0

    for i, s in enumerate(prs.slides, 1):
        nt = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''
        if nt.strip():
            n_notes += 1
        else:
            issues.append(f'p{i:02d} 缺少备注')
        notes.append(f'\n## P{i:02d}\n\n{nt}\n')
        for sh in walk(s.shapes):
            if sh.left is not None and sh.top is not None and sh.width and sh.height \
                    and sh.top > Emu(int(0.95 * 914400)):
                if sh.left < -Emu(2000) or sh.top < -Emu(2000) \
                        or sh.left + sh.width > W + Emu(9000) \
                        or sh.top + sh.height > H + Emu(9000):
                    issues.append(f'p{i:02d} 形状越界 {sh.name} '
                                  f'right={(sh.left+sh.width)/914400:.2f}in '
                                  f'bottom={(sh.top+sh.height)/914400:.2f}in')
            if sh.has_text_frame:
                t = sh.text_frame.text
                for b in BAD:
                    if b.lower() in t.lower():
                        issues.append(f'p{i:02d} 残留文案「{b}」: {t[:40]!r}')
                if PATHRE.search(t):
                    issues.append(f'p{i:02d} 含本机绝对路径: {t[:50]!r}')
            if sh.shape_type == 13:
                n_img += 1
                try:
                    if not sh.image.blob:
                        issues.append(f'p{i:02d} 空图像 {sh.name}')
                except Exception as e:
                    issues.append(f'p{i:02d} 图像关系失效 {sh.name}: {e}')

    import pymupdf
    n_pdf = len(pymupdf.open(str(pdf)))
    if len(prs.slides) != n_pdf:
        issues.append(f'页数不一致：pptx {len(prs.slides)} vs pdf {n_pdf}')

    rep = dict(pptx=str(pptx), pdf=str(pdf),
               pptx_slides=len(prs.slides), pdf_pages=n_pdf,
               notes_present=n_notes, images=n_img,
               pptx_sha256=sha(pptx), pdf_sha256=sha(pdf), issues=issues)
    if expect:
        for k, v in expect.items():
            got = sha(v)
            rep[f'{k}_sha256'] = got
            if 'expect' in (v, ) or False:
                pass
    Path(notes_out).write_text(''.join(notes), encoding='utf-8')
    return rep


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--project', required=True)
    ap.add_argument('--pptx', required=True)
    ap.add_argument('--no-render', '--no-pdf', dest='no_pdf', action='store_true',
                    help='跳过渲染 PDF 与逐页 PNG（PDF 只用于渲染，不是交付物）')
    ap.add_argument('--readonly', nargs='*', default=[],
                    help='只读输入文件，记录哈希用于比对（可多个）')
    ap.add_argument('--soffice', default=None,
                    help='LibreOffice 可执行文件路径（默认自动查找，或设 SOFFICE_BIN）')
    a = ap.parse_args()

    root = Path(a.project).resolve().parent
    pptx = root / a.pptx
    if not pptx.exists():
        raise SystemExit(f'找不到 {pptx}')

    pdf = None if a.no_pdf else export_pdf(pptx, root / '07_验收/_render', a.soffice)
    pages = root / '07_验收/pages'
    n = render_png(pdf, pages) if pdf else 0
    rep = verify(pptx, pdf, pages, root / '07_验收/notes.md')
    rep['pages_png'] = n
    for p in a.readonly:
        rep[f'readonly:{Path(p).name}'] = sha(p)
    (root / '07_验收/verify.json').write_text(
        json.dumps(rep, ensure_ascii=False, indent=1), encoding='utf-8')

    print(f"slides {rep['pptx_slides']} | render {rep['pdf_pages']} | "
          f"notes {rep['notes_present']} | images {rep['images']} | "
          f"ISSUES {len(rep['issues'])}")
    for x in rep['issues']:
        print(' -', x)
    sys.exit(1 if rep['issues'] else 0)


if __name__ == '__main__':
    main()
