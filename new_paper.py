# -*- coding: utf-8 -*-
"""新论文接入：一条命令建好项目骨架 + 素材 + 全量 dump。

用法：
    python new_paper.py --pdf "D:/CHI数据/论文/某某论文.pdf" --name "某某论文"

它会做：
  1. 建 <工作区>/<name>_论文讲解_YYYYMMDD/ 目录树（沿用既有五项目命名）
  2. 拷贝 PDF 到 01_论文原文/source.pdf（原 PDF 不动）
  3. 拷 deck_engine / deck_layouts / crop_figs / make_deck / audit_deck / check_points 到 08_可编辑工程/
  4. 拷参考母本到 08_可编辑工程/assets/
  5. 生成论文全文 dump（07_验收/audit/paper_dump.md）
  6. 扫描全文图表题注，生成 crop_spec.json 草稿 + 打印清单
  7. 生成 00_开始阅读.md 与 08_可编辑工程/build.py 骨架

跑完你只需要：看题注清单补 crop_spec.json → 裁图 → 写 build.py 的页面内容。
"""
import argparse, hashlib, json, os, re, shutil, sys
from datetime import date
from pathlib import Path

import pymupdf

TOOLKIT = Path(__file__).resolve().parent
# 默认在当前目录建项目；可用 --workspace 或环境变量 PAPER_PPT_WORKSPACE 指定
DEFAULT_WORKSPACE = Path.cwd()
REF_NAME = 'v1r14_readonly_reference.pptx'

BUILD_TEMPLATE = '''# -*- coding: utf-8 -*-
"""{name} 讲解 PPT 构建器。版式由 deck_layouts 提供，本文件只写内容。"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_layouts import PaperDeck
from deck_engine import BLUE, INK, GRAY, PAPER, CARD, WHITE, BORDER
from deck_layouts import EDGES, TINTS

PROJ = Path(__file__).resolve().parent          # 08_可编辑工程
ROOT = PROJ.parent
ART = PROJ / 'assets'
OUT = ROOT / '03_详细精读版'

d = PaperDeck(project=PROJ, ref=ART / '{ref}', footer_prefix='{footer}')

# ============ 页面内容（按论文论证单元逐页写） ============
# 页型速查（完整签名见 deck_layouts.py 的 docstring）：
#
# 原文页
#   d.reading(title, sub, source, [(段落标签, 英文原文)],
#             [(高亮短语, 中文标题, 中文说明)], summary, note)
#     ← 左英文原文逐字＋右中文卡。摘要/Intro/RW 都用它。
#
# 讲图页（三段式：导语 → 要点 → 结论；不出现"读法/钩子/任务定义"这类元话语）
#   d.side_explain(title, sub, source, img, caption,
#                  {{'lead': 导语, 'points': [(短标签, 说明), ...]}}, note, zh_img=None)
#     ← 左图右文，单图。
#   d.wide_explain(title, sub, source, [img1, img2], caption, narr, note, vh=320, cols=2)
#     ← 上图下解释。2 张图并排；4 张自动 2×2。
#   d.full_explain(title, sub, source, img, caption, {{'lead':..., 'close':...}}, note, vh=380)
#     ← 整页大图＋导语/结论，附录宽表用。
#
# 流程/矩阵页（原生形状，可在 PowerPoint 里改字）
#   d.node(s, x, y, w, h, 标题, 正文)   # 圆角矩形节点
#   d.band(s, x, y, w, h, 分组标题)      # 浅底分组框
#   d.arrow(s, x1, y1, x2, y2)           # 箭头
#   d.flow_row(s, [(标题, 正文), ...], y=250, h=132)         # 横排 n 步
#   d.flow_rows(s, [(层标签, [(标题, 正文), ...], 行高), ...], align='left')
#     ← 竖排分层；行高可逐行给。**正文必须写机制，不能只写四字标签**。
#
# 其他
#   d.abstract_page(index, ids, sentences, cards, img_name, source)   # 摘要逐句分页
#   d.abstract_one_page(sentences, cards, img_name, source)           # 摘要压一页
#   d.duo_page(title, sub, source, 左块, 右块, note)                  # 结论＋局限双栏
#   d.text_page(title, sub, source, [(小标题, 正文)], note)           # 纯文字分块
#   d.page(title, sub, source, section, note)                        # 空白页（自己摆形状）

# TODO: 在这里逐页写
# d.reading(...)

if __name__ == '__main__':
    OUT.mkdir(exist_ok=True)
    n = d.save(OUT / '{deck_name}')
    print('pages', n)
'''

READING_TEMPLATE = '''# {name}｜开始阅读

## 这是什么

{name} 的详细精读讲解 PPT。事实只来自 `01_论文原文/source.pdf`，讲稿判断单独标记。

## 当前状态

- [ ] 已读论文、定页表
- [ ] 已裁图表素材
- [ ] 已写页面
- [ ] 已出片核验

## 目录

| 目录 | 内容 |
|---|---|
| `01_论文原文/` | source.pdf（只读，勿改） |
| `03_详细精读版/` | 成品 pptx + pdf |
| `04_备课备注/` | 逐页备注导出 |
| `07_验收/` | 逐页 PNG、verify.json、验收记录 |
| `08_可编辑工程/` | build.py、assets/、工具脚本 |

## 关键信息

- 论文页数：{npages}
- 图表数量：Table × {ntab}，Figure × {nfig}
- 物理页 vs 印刷页偏移：**{offset}**（需人工确认）
'''


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def guess_offset(doc):
    """粗猜物理页与印刷页的偏移：找第一页上出现的孤立页码数字。"""
    for i, page in enumerate(doc[:4]):
        nums = [w[4] for w in page.get_text('words')
                if re.fullmatch(r'\d{1,3}', w[4]) and w[3] > page.rect.height * 0.9]
        if nums:
            try:
                printed = int(nums[-1])
            except ValueError:
                continue
            return i + 1 - printed
    return 0


def scan_captions(doc):
    out = []
    for i, page in enumerate(doc, 1):
        for line in page.get_text().split('\n'):
            m = re.match(r'^\s*(Table|Figure)\s+(\d+)\s*[:.]\s*(.{0,80})', line)
            if m:
                out.append(dict(page=i, kind=m.group(1), num=int(m.group(2)),
                                caption=m.group(3).strip()))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pdf', required=True)
    ap.add_argument('--name', required=True, help='论文简称，用于目录名与标题')
    ap.add_argument('--workspace', default=os.environ.get('PAPER_PPT_WORKSPACE', str(DEFAULT_WORKSPACE)),
                    help='项目建在哪个目录（默认当前目录，或设 PAPER_PPT_WORKSPACE）')
    ap.add_argument('--footer', default='', help='页脚作者前缀，如 "Shi et al."；留空则用论文名')
    ap.add_argument('--date', default=date.today().strftime('%Y%m%d'))
    a = ap.parse_args()

    pdf = Path(a.pdf).resolve()
    if not pdf.exists():
        raise SystemExit(f'找不到 PDF：{pdf}')
    proj = Path(a.workspace) / f'{a.name}_论文讲解_{a.date}'
    if proj.exists() and any(proj.iterdir()):
        raise SystemExit(f'目录已存在且非空，换名或换日期：{proj}')

    # 1. 目录树
    for sub in ['01_论文原文', '03_详细精读版', '04_备课备注',
                '07_验收/pages', '07_验收/audit', '08_可编辑工程/assets']:
        (proj / sub).mkdir(parents=True, exist_ok=True)

    # 2. 拷 PDF（原文件不动）
    src_pdf = proj / '01_论文原文/source.pdf'
    shutil.copy2(pdf, src_pdf)

    # 3. 拷工具
    eng = proj / '08_可编辑工程'
    for f in ['deck_engine.py', 'deck_layouts.py', 'crop_figs.py',
              'make_deck.py', 'audit_deck.py', 'check_points.py']:
        shutil.copy2(TOOLKIT / f, eng / f)

    # 4. 拷参考母本
    ref = TOOLKIT / REF_NAME
    if not ref.exists():
        raise SystemExit(f'工具包里缺参考母本 {REF_NAME}，请先放进去')
    shutil.copy2(ref, eng / 'assets' / REF_NAME)

    # 5. 全文 dump
    doc = pymupdf.open(str(src_pdf))
    dump = [f'# {a.name} 全文 dump（共 {len(doc)} 页）\n']
    for i, page in enumerate(doc, 1):
        dump.append(f'\n===== PDF p{i:02d} =====\n' + page.get_text())
    (proj / '07_验收/audit/paper_dump.md').write_text(''.join(dump), encoding='utf-8')

    # 6. 题注扫描 → crop_spec 草稿
    caps = scan_captions(doc)
    spec = [dict(name=f"{c['kind'].lower()}-{c['num']}", page=c['page'],
                 top=f"{c['kind']} {c['num']}:", bottom=None, imgs=(c['kind'] == 'Figure'))
            for c in caps]
    (eng / 'crop_spec.json').write_text(
        json.dumps(spec, ensure_ascii=False, indent=1), encoding='utf-8')

    # 6b. audit_deck.py 需要的三份输入，先建空骨架（audit 不再因缺文件报错）
    audit = proj / '07_验收'
    (audit / 'page_map.json').write_text('[]', encoding='utf-8')
    (audit / 'source_quote_index.json').write_text('{}', encoding='utf-8')
    (audit / 'readonly_before.json').write_text(
        json.dumps({'source.pdf': {'path': str(src_pdf.resolve()),
                                   'sha256': sha(src_pdf)}},
                   ensure_ascii=False, indent=2), encoding='utf-8')

    # 7. 骨架文件
    deck_name = f'{a.name}_论文讲解_详细版_v1.pptx'
    (eng / 'build.py').write_text(
        BUILD_TEMPLATE.format(name=a.name, ref=REF_NAME, deck_name=deck_name,
                              footer=a.footer or a.name), encoding='utf-8')
    ntab = sum(1 for c in caps if c['kind'] == 'Table')
    nfig = sum(1 for c in caps if c['kind'] == 'Figure')
    off = guess_offset(doc)
    (proj / '00_开始阅读.md').write_text(
        READING_TEMPLATE.format(name=a.name, npages=len(doc), ntab=ntab, nfig=nfig,
                                offset=f'+{off}' if off > 0 else str(off)), encoding='utf-8')

    print(f'项目已建：{proj}')
    print(f'  论文 {len(doc)} 页 | Table×{ntab} Figure×{nfig} | 页码偏移猜测 {off:+d}（需确认）')
    print(f'  source.pdf SHA: {sha(src_pdf)}')
    print(f'  题注清单：{eng / "crop_spec.json"}（{len(spec)} 条，补 bottom 后即可裁）')
    print('\n下一步：')
    print(f'  1) 读 07_验收/audit/paper_dump.md，定页表')
    print(f'  2) 补 {eng / "crop_spec.json"} 的 bottom 字段，然后：')
    print(f'     python crop_figs.py --pdf "{src_pdf}" --out "{eng / "assets"}" --spec "{eng / "crop_spec.json"}"')
    print(f'  3) 写 {eng / "build.py"} 的页面内容')
    print(f'  4) python make_deck.py --project "{eng}" --pptx "03_详细精读版/{deck_name}"')


if __name__ == '__main__':
    main()
