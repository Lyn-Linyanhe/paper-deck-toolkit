# 完整范例：12 页讲解 deck

这份范例覆盖全部 9 种页型，可以直接跑，也可以当模板改。

## 怎么跑

```bash
cd examples

# 1. 生成占位图（不依赖论文原图，所以能公开分发）
python make_placeholder_assets.py

# 2. 构建 12 页
python build.py
#    → examples/out/example_deck.pptx

# 3. 出片核验（在 examples 目录下跑，项目根就是这里）
python ../make_deck.py --project out --pptx out/example_deck.pptx
#    → examples/07_验收/pages/*.png
```

打开 `07_验收/pages/` 里的 PNG 逐页看效果。

## 页型对照

| 页 | 页型 | 学什么 |
|---|---|---|
| 01 | `page()` + `text()` | 封面自己摆 |
| 02 | `abstract_one_page()` | 摘要压一页：左原页涂色＋右 4+3 两列卡 |
| 03 | `reading()` | 左英文原文逐字＋右中文卡，`hi=` 做彩色高亮 |
| 04 | `side_explain()` | 左图右三段式（纵向方图） |
| 05 | `wide_explain()` | 上图下三段式（宽图） |
| 06 | `wide_explain()` 传 4 图 | 自动 2×2 四联 |
| 07 | `flow_rows()` | 竖排分层流程图（**节点写机制，不写四字标签**） |
| 08 | `flow_row()` + `node()` | 横排 n 步＋三张约束卡 |
| 09 | `wide_explain()` | 宽表 |
| 10 | `duo_page()` | 作者结论 vs 作者局限，左右双栏 |
| 11 | `text_page()` | 纯文字分块（我们的讨论） |
| 12 | `full_explain()` | 附录整页大表 |

## 改造成自己的论文

1. 把 `build.py` 拷到你的 `08_可编辑工程/`，改 `ART` / `REF` 指向你的目录。
2. 换 `ABSTRACT` / `INTRO` 为你论文里的英文原句（**逐字，不能改**）。
3. 换每页的标题、导语、要点——只改文字，不动坐标。
4. 图从 `img('fig-pie')` 换成 `crop_figs.py` 裁出来的真图（名字不含扩展名）。

## 两个注意

- **占位图不要出现在正式交付里**。它们只是让范例能跑；真实项目必须用 `crop_figs.py`
  从论文 PDF 裁图，并在页脚标出处页码。
- **`audit_deck.py` 要在项目内跑**。它按脚本自身位置推断项目根目录，所以真实项目里
  它被拷进 `08_可编辑工程/`，在那里跑才对。范例里没拷进去，所以只演示 `make_deck.py`。
