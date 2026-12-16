# -*- coding: utf-8 -*-
"""逐页知识点清单校验。

**为什么需要它**：把纯文字页改成流程图/矩阵，或者为了压页数合并页面时，最容易出的
问题是"形式变好看、信息变少"。版式检查（越界、重叠、页数）完全查不出这类问题——
MMScript 那轮把 7 页改成流程图，P13 从 762 字掉到 440 字、P20 从 1199 掉到 524，
audit 一路绿灯，是用户肉眼发现的。

**用法**：
1. 每写完一页，就把这一页必须出现的关键知识点加进 POINTS。
   写"能唯一定位这条知识的短语"，不要写整句话——措辞可以改，机制不能丢。
2. 跑：
       python check_points.py 07_验收/_draft_build.pptx
   缺一条就非零退出。

**写清单的三条经验**（MMScript 387 条清单踩出来的）：
- 机制细节优先：如"场景边界跟随地点或故事时间的变化，并与镜头边界对齐"要拆成
  '场景边界'、'镜头边界对齐'、'地点或故事时间' 三条，而不是整句。
- 数字必进清单：样本量、权重、阈值、提升幅度。数字被压缩掉是最常见的损失。
- 图内文字不要进清单：PDF 截图里的标签查不到（那是位图），只查你写的讲解文字。
  但"这张图讲了什么"的结论要进，比如 '(a) 由什么构成'。
"""
import json
import sys
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent

# 每页必须出现的知识点：{页码: [短语, ...]}
# 页码是 1-based，与 page_map.json 一致。
POINTS = {
    # 2: ['这一页必须出现的机制', '关键数字 84,176', '结论性判断'],
    # 3: [...],
}


def walk(shapes):
    for shape in shapes:
        if shape.shape_type == 6:
            yield from walk(shape.shapes)
        else:
            yield shape


def norm(text):
    """去空白后比较，避免断行位置变化导致误报。"""
    return ''.join(text.split())


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    if not POINTS:
        raise SystemExit('POINTS 是空的：先把每页必须出现的关键知识点填进去（见文件头说明）。')
    pptx = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / '07_验收/_draft_build.pptx'
    prs = Presentation(str(pptx))
    missing, total = [], 0
    for page, points in sorted(POINTS.items()):
        slide = prs.slides[page - 1]
        text = norm('\n'.join(s.text for s in walk(slide.shapes)
                              if s.has_text_frame and s.text.strip()))
        total += len(points)
        for p in points:
            if norm(p) not in text:
                missing.append(f'P{page:02d} 缺知识点：{p}')
    print(f'知识点 {total} 条，缺失 {len(missing)} 条')
    for m in missing:
        print(' -', m)
    report = {'checked_pages': sorted(POINTS), 'points': total, 'missing': missing}
    (ROOT / '07_验收/points_check.json').write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    sys.exit(bool(missing))


if __name__ == '__main__':
    main()
