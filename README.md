# 论文讲解 PPT 工具包

把一篇论文 PDF 做成一套"详细精读"讲解 PPTX：左栏英文原文逐字、右栏中文解释，
图表页三段式讲图，结论与作者局限分栏，我们的讨论单独一页。

这套东西是脚本管线，不是模板。你写内容（`build.py`），版式、断行、字号自适应、
页码、审核都由脚本负责。

## 它解决什么问题

手搓讲解 PPT 的四个老问题：

1. **数字写错**。论文里的样本量、权重、阈值散在正文和附录里，抄错一个就全错。
2. **版式崩**。中文断行、字号溢出、图表压字，改一处崩一片。
3. **信息丢失**。为了好看把文字改成流程图，机制细节被压缩掉，自己还看不出来。
4. **审核靠肉眼**。没有可复核的检查，只能一页页看。

对应四个工具：事实边界清单（人写）、`deck_layouts`（版式）、`check_points.py`
（知识点清单校验）、`audit_deck.py` + `make_deck.py`（自动化审核）。

## 快速开始

```bash
# 0. 环境
pip install -r requirements.txt
# 另装 LibreOffice（见 requirements.txt 末尾）

# 1. 建项目（在当前目录生成 <简称>_论文讲解_YYYYMMDD/）
python new_paper.py --pdf "/path/to/paper.pdf" --name "某某论文" --footer "Zhang et al."

# 2. 读论文、定页表（这一步最花时间，也最省时间）
#    看 <项目>/07_验收/audit/paper_dump.md

# 3. 补裁图锚点后裁图
python crop_figs.py --pdf "<项目>/01_论文原文/source.pdf" \
                    --out "<项目>/08_可编辑工程/assets" \
                    --spec "<项目>/08_可编辑工程/crop_spec.json"

# 4. 写页面内容（只改 build.py 的页面部分，不碰版式代码）
#    参考 <项目>/08_可编辑工程/build.py 顶部的页型速查

# 5. 出片 + 三重审核
python make_deck.py  --project "<项目>/08_可编辑工程" --pptx "03_详细精读版/xxx_v1.pptx"
python audit_deck.py  "<项目>/03_详细精读版/xxx_v1.pptx"
python check_points.py "<项目>/03_详细精读版/xxx_v1.pptx"
```

三条命令都要过（`ISSUES 0` / `issues: []` / 缺失 0），**但几何通过不等于视觉通过**——
最后必须自己打开 `07_验收/pages/*.png` 逐页看。

## 目录

```
论文讲解PPT工具包/
├── new_paper.py                 新论文入口：建项目、拷工具、生成 dump 与裁图清单
├── deck_engine.py               版式底座：断行、字号自适应、页码、基础图元
├── deck_layouts.py              页型层：三段式讲图、流程图、摘要页、双栏
├── crop_figs.py                 锚点裁图（3× 渲染、双栏感知、质量预警）
├── make_deck.py                 出片 + 结构核验（PDF 只写到 07_验收/_render/）
├── audit_deck.py                内容/包结构审核（引文核对、形状 ID、动画、页数）
├── check_points.py              知识点清单校验（模板，需填 POINTS）
├── v1r14_readonly_reference.pptx 参考母本（版式来源，只读，勿改）
├── requirements.txt
├── 制作流程SOP.md               ★ 完整流程与踩过的坑，先读这个
└── 新会话启动提示词.md          给 AI 助手用的开工提示词
```

## 页型一览

| 场景 | 方法 |
|---|---|
| 左英文原文＋右中文卡 | `reading()` |
| 左图右三段式（导语→要点→结论） | `side_explain()` |
| 上图下三段式（2 图并排 / 4 图 2×2） | `wide_explain()` |
| 附录整页大表 | `full_explain()` |
| 流程图 / 矩阵（原生形状，可改字） | `node()` `band()` `arrow()` `flow_row()` `flow_rows()` |
| 摘要逐句分页 / 压一页 | `abstract_page()` / `abstract_one_page()` |
| 结论＋作者局限双栏 | `duo_page()` |
| 纯文字分块 | `text_page()` |

## 三条设计原则

1. **事实只来自论文**。数字、样本量、口径、引号内英文都要能回到物理页。作者没写的
   写"未报告"，不补常识。自己的判断显式标成讲义判断。
2. **左栏英文原文逐字不可改**。断行交给引擎，塞不下就降字号，不许删句子。
3. **作者局限与"我们的讨论"必须分开**。

## 页数

**正文默认 ≤20 页**，附录按需另排、不计入上限。压页时合并同主题的图表页，不删知识点。
参考结构见 `制作流程SOP.md` §2.2。

## 已知限制

- **只支持中文讲解 + 英文原文**的论文。全英文或全中文论文需要改版式参数。
- 版式依赖参考母本 `v1r14_readonly_reference.pptx` 的导航条/页脚元素，换母本要改
  `deck_engine.DEFAULT_SECTION_SRC`。
- 断行度量依赖系统中文字体（Windows 雅黑 / macOS 华文黑 / Linux Noto 等），换平台
  后行宽会有细微差异，必须重新看渲染 PNG。
- `audit_deck.py` 的引文核对依赖 `source_quote_index.json`，由 `reading()` 自动写入；
  没走过 `reading()` 的页不做引文核对。
- LibreOffice 渲染与 PowerPoint 渲染存在细微差异（中英间距），已用 `SAFE=0.92` 补偿，
  但仍建议在 PowerPoint 里过一遍再交付。

## 许可

MIT，见 `LICENSE`。

参考母本 `v1r14_readonly_reference.pptx` 是本项目自制的版式文件，随仓库一并以 MIT
许可提供——可自由使用、修改、再分发，包括商用。它只含导航条、页脚等版式元素，
不含任何第三方论文的图表或正文。

## 来源

从 DramaChain / M-Drama / BizGenEval / PrevizWhiz / PaperTok / MMScript 六个项目
的实际制作过程里提炼。每条设计决策背后都有一个踩过的坑，见 `制作流程SOP.md` §7。

## 完整范例

`examples/` 里有一份可跑的 12 页 deck，覆盖全部 9 种页型：

```bash
cd examples
python make_placeholder_assets.py   # 生成占位图（不依赖论文原图）
python build.py                     # → examples/out/example_deck.pptx
python ../make_deck.py --project out --pptx out/example_deck.pptx
```

看 `examples/build.py` 就知道每种页型怎么写。它用程序画的占位图代替论文原图，
所以能随仓库公开分发。
