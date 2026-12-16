# -*- coding: utf-8 -*-
"""论文图表裁切工具：锚点定位 + 高倍渲染。

为什么不用固定坐标：论文图表位置随排版变，固定坐标一定会裁断。这里用"题注/标题文字"
当锚点，自动找上下边界，再按文字实际 x 范围定宽，3 倍渲染保证投影清晰。

两种用法：

  A. 命令行（推荐，新论文直接用）
     python crop_figs.py --pdf <论文.pdf> --out <assets目录> --list
        → 列出论文里所有 "Table N:" / "Figure N:" 题注所在页，帮你写 CONFIG
     python crop_figs.py --pdf <论文.pdf> --out <assets目录> --spec spec.json
        → 按 spec.json 批量裁

  B. 改本文件 CONFIG 后直接跑（快速试）
     python crop_figs.py --pdf <论文.pdf> --out <assets目录>

spec.json 格式：
  [{"name": "table-1", "page": 6, "top": "Table 1: ...", "bottom": "3 DramaChain", "imgs": false},
   {"name": "fig-12",  "page": 26, "top": null, "bottom": "three-annotator means", "imgs": true}]

字段：
  name    输出 assets/<name>.png
  page    论文物理页号（1-based）
  top     上边界锚点字符串；None 表示从页顶开始
  bottom  下边界锚点字符串；None 表示裁到页底
  imgs    True 表示把该区域图片 bbox 也纳入 x 范围（图表混排时用）
  pad     [上留白, 下留白]（pt），默认 [3, 7]
"""
import argparse, json, re
from pathlib import Path
import pymupdf

CONFIG = []  # 用法 B 时在这里填


def _column_of(page, x):
    """判断某个 x 坐标落在左栏还是右栏（用全页文字行起点的分布判双栏）。"""
    starts = [w[0] for w in page.get_text('words')]
    if not starts:
        return None
    mid = page.rect.width / 2
    left = sum(1 for s in starts if s < mid - 30)
    right = sum(1 for s in starts if s > mid + 10)
    if left < 10 or right < 10:      # 不是双栏
        return None
    return 'L' if x < mid else 'R'


def x_range(page, y0, y1, include_imgs=False, col=None):
    """算裁切的横向范围。

    col='auto' 时按「与题注同栏」收窄：双栏论文里裁图顺手把邻栏正文框进来是常见废图原因。
    判栏不依赖位图（很多论文的图是矢量绘制的），而是看全页文字行起点分布。
    """
    ws = [w for w in page.get_text('words') if y0 <= (w[1] + w[3]) / 2 <= y1]
    if not ws:
        raise SystemExit(f'第 {page.number+1} 页 y={y0:.0f}–{y1:.0f} 区间没有文字，请检查锚点')

    x0 = min(w[0] for w in ws) - 4
    x1 = max(w[2] for w in ws) + 4

    if col == 'auto':
        side = _column_of(page, min(w[0] for w in ws))
        if side:
            mid = page.rect.width / 2
            same = [w for w in ws if (w[0] < mid) == (side == 'L')]
            if same:
                x0 = max(min(w[0] for w in same) - 4, page.rect.x0 + 20)
                x1 = min(max(w[2] for w in same) + 4, page.rect.x1 - 20)

    if include_imgs:
        for info in page.get_image_info():
            b = info['bbox']
            if b[1] >= y0 - 6 and b[3] <= y1 + 6:
                x0 = min(x0, b[0] - 2); x1 = max(x1, b[2] + 2)
    return x0, x1


def auto_bottom(page, y0, col=None):
    """bottom=None 时的兜底：裁到「同栏」最后一个文字块的底部，而不是页底。

    双栏论文整页都是字，直接裁到页底会把邻栏无关正文也框进来。
    """
    ws = [w for w in page.get_text('words') if w[1] >= y0 - 2]
    if not ws:
        return page.rect.height - 20
    if col == 'auto':
        side = _column_of(page, min(w[0] for w in ws))
        if side:
            mid = page.rect.width / 2
            same = [w for w in ws if (w[0] < mid) == (side == 'L')]
            if same:
                ws = same
    return min(max(w[3] for w in ws) + 6, page.rect.height - 20)


def list_captions(doc):
    """扫描全文，列出所有图表题注，方便写 spec。"""
    rows = []
    for i, page in enumerate(doc, 1):
        for line in page.get_text().split('\n'):
            m = re.match(r'^\s*(Table|Figure)\s+(\d+)\s*[:.]\s*(.{0,70})', line)
            if m:
                rows.append((i, m.group(1), m.group(2), m.group(3).strip()))
    if not rows:
        print('没找到 "Table N:" / "Figure N:" 形式的题注，请改用 --spec 手写锚点')
        return
    print(f'{"页":>4}  {"类型":<7}{"编号":<5}题注开头')
    for pg, kind, num, txt in rows:
        print(f'{pg:>4}  {kind:<7}{num:<5}{txt}')
    print(f'\n共 {len(rows)} 条。把需要的写进 spec.json 的 top 字段（用完整题注文字更稳）。')


def crop_one(doc, cfg, outdir):
    page = doc[cfg['page'] - 1]
    pad = cfg.get('pad', [3, 7])
    pad_t, pad_b = (pad if isinstance(pad, (list, tuple)) else [3, 7])[:2]

    y0 = 34.0
    if cfg.get('top'):
        hits = page.search_for(cfg['top'])
        if not hits:
            raise SystemExit(f"第 {cfg['page']} 页找不到上锚点：{cfg['top']!r}")
        y0 = hits[0].y0
    if cfg.get('bottom'):
        hits = page.search_for(cfg['bottom'])
        if not hits:
            raise SystemExit(f"第 {cfg['page']} 页找不到下锚点：{cfg['bottom']!r}")
        y1 = hits[-1].y1
    else:
        y1 = auto_bottom(page, y0, cfg.get('col')) if cfg.get('auto_bottom', True) \
            else page.rect.height - 20

    x0, x1 = x_range(page, y0, y1, cfg.get('imgs', False), cfg.get('col'))
    clip = pymupdf.Rect(x0, y0 - pad_t, x1, y1 + pad_b)

    # 质量预警：这三类情况裁出来一定是废图，提前告警而不是等你看图才发现
    warn = []
    if cfg.get('imgs') and not [i for i in page.get_image_info()
                                if i['bbox'][1] >= y0 - 6 and i['bbox'][3] <= y1 + 6]:
        warn.append('该区域没有内嵌位图（题注可能是正文引用，或图是矢量/在别页）')
    if (x1 - x0) > page.rect.width * 0.92:
        warn.append(f'横向占了整页 {100*(x1-x0)/page.rect.width:.0f}%，双栏论文可能把邻栏文字框进来了（试 col="auto"）')
    if (y1 - y0) > page.rect.height * 0.75:
        warn.append(f'纵向占了整页 {100*(y1-y0)/page.rect.height:.0f}%，bottom 锚点可能没定好')

    z = cfg.get('zoom', 3)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip)
    out = Path(outdir) / f"{cfg['name']}.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(out))
    print(f"{cfg['name']}.png  {pix.width}x{pix.height}  "
          f"p{cfg['page']} pt({x0:.0f},{y0:.0f})-({x1:.0f},{y1:.0f})")
    for w in warn:
        print(f'   [!] {w}')
    print('       -> 裁完务必目检这张 PNG；题注与图跨页时需手动改 page 号')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pdf', required=True, help='论文 PDF 路径')
    ap.add_argument('--out', required=True, help='素材输出目录（一般 <项目>/08_可编辑工程/assets）')
    ap.add_argument('--spec', help='spec.json 路径；不给则用本文件 CONFIG')
    ap.add_argument('--list', action='store_true', help='只列出全文图表题注，不裁')
    a = ap.parse_args()

    doc = pymupdf.open(a.pdf)
    print(f'论文共 {len(doc)} 页\n')
    if a.list:
        list_captions(doc); return

    specs = json.loads(Path(a.spec).read_text(encoding='utf-8')) if a.spec else CONFIG
    if not specs:
        raise SystemExit('没有裁切任务：给 --spec，或先在 CONFIG 里填，或先跑 --list 看题注')
    for cfg in specs:
        crop_one(doc, cfg, a.out)


if __name__ == '__main__':
    main()
