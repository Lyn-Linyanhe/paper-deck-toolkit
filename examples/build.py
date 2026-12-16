# -*- coding: utf-8 -*-
"""完整范例：一份 12 页的讲解 deck，覆盖全部页型。

**这份文件怎么用**：
  1. 先在 examples/ 目录跑 `python make_placeholder_assets.py` 生成占位图；
  2. 再跑 `python build.py`，得到 examples/out/example_deck.pptx；
  3. 打开它，对照本文件的注释看每一页是怎么写出来的。

**真实项目里你只需要改两处**：
  · 上面的 PROJ / ART 指向你的 08_可编辑工程 与 assets；
  · 每一页的文案（标题、导语、要点）。
  版式、断行、字号、页码都由 deck_layouts 处理，不要自己摆坐标。

**页型速查**（详细签名见 deck_layouts.py）：
  reading()          左英文原文＋右中文卡（摘要/Intro/RW）
  abstract_page()    摘要逐句分页（每页 4 句左右）
  abstract_one_page() 摘要压一页（正文 20 页预算下用这个）
  side_explain()     左图右三段式（导语→要点→结论）
  wide_explain()     上图下三段式；传 2 图并排、4 图自动 2×2
  full_explain()     整页大图＋导语/结论（附录宽表）
  node/band/arrow/flow_row/flow_rows  原生形状流程图
  duo_page()         结论＋局限双栏
  text_page()        纯文字分块
"""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))          # 让 import 找到工具包根目录

from deck_engine import BLUE, INK, GRAY, PAPER, CARD, WHITE, BORDER
from deck_layouts import PaperDeck, EDGES, TINTS

ART = HERE / 'assets'
OUT = HERE / 'out'
REF = HERE.parent / 'v1r14_readonly_reference.pptx'

# 论文里的英文原句（真实项目由 source_passages.json 或直接抄原文）
ABSTRACT = [
    'We introduce a new task that converts narrative videos into structured scripts with visual evidence.',
    'Each script combines scenes, shots, character actions, and speaker-attributed dialogue with reference images aligned by identity and time.',
    'We build a benchmark of 849 instances from 10 works, totaling 24.28 hours, to evaluate content accuracy, grounding, and media evidence quality.',
    'We develop a construction pipeline that uses past-episode context and provides supervision for a direct-prediction model.',
    'Our model improves over its backbone by 7.43 Overall points.',
    'With shared reference media, our reconstructions are preferred in 72.9% of pairwise comparisons.',
    'Derived supervision also improves subject fidelity and motion smoothness in video generation.',
]
INTRO = ('Recent advances in video understanding produce increasingly detailed and structured '
         'representations of audiovisual narratives. These approaches organize content into '
         'temporally grounded events, character-centered descriptions, and hierarchical scripts, '
         'connecting actions and dialogue across shots and scenes. Such scripts make a model\u2019s '
         'interpretation of the narrative available for inspection. Alongside narrative structure, '
         'a video representation can preserve the visual appearance of characters and settings. '
         'In narrative videos, retaining this visual information allows narrative descriptions to '
         'be examined alongside images of the characters and settings they refer to. This motivates '
         'an understanding output in which source images are linked to the corresponding narrative '
         'elements, becoming part of the script itself.')


def make_deck():
    d = PaperDeck(HERE, REF, max_slides=20, footer_prefix='Zhang et al.')
    img = d.asset

    # ============================================================
    # P01 封面：用 page() + text() 自己摆，或换成你项目的封面写法
    # ============================================================
    s = d.page('', '', 'Example Paper · arXiv v1', 0,
               '讲解重点：这是一个可运行的范例，全部图表都是占位图。\n'
               '把 examples/build.py 拷到你自己的项目里，替换文案即可。')
    d.text(s, 'Example Paper Title', 75, 150, 1130, 44, BLUE, True, center=True)
    d.text(s, 'A Reading Deck Built With This Toolkit', 75, 214, 1130, 28, BLUE, True, center=True)
    d.text(s, '示例论文讲解：这套工具包能做出什么样的课件', 75, 274, 1130, 24, INK, True, center=True)
    d.text(s, 'Zhang San · Li Si', 75, 360, 1130, 19, GRAY, center=True)
    d.text(s, 'Some University', 75, 396, 1130, 20, GRAY, center=True)
    d.text(s, 'arXiv:0000.00000v1 · 预印本', 75, 448, 1130, 17, GRAY, center=True)
    d.text(s, '任务＋基准＋方法＋结果＋讨论', 75, 502, 1130, 18, BLUE, True, center=True)

    # ============================================================
    # P02 摘要压一页：左原页涂色图 ＋ 右 4+3 两列卡
    #   正文 20 页预算下用这个；摘要很长、要逐句展开时改用 abstract_page() 分页
    # ============================================================
    cards = [
        ('新任务：视频→结构化剧本',
         '把叙事视频转成一份带视觉证据的结构化剧本。', ''),
        ('剧本里装什么',
         '场景、镜头、角色动作、带说话人归属的对白，配上按身份与时间对齐的参考图。',
         '摘要句点到的组成＝四类文本元素＋两类图像证据。'),
        ('配套基准',
         '849 个实例、10 部作品、24.28 小时；评三件事：内容对不对、能不能找到对应、配图好不好。',
         ''),
        ('方法两件套',
         '利用前面各集上下文的构造流水线，加上用其产出训练的直预测模型。', ''),
        ('＋7.43 Overall',
         '比基座模型高 7.43 分（0–100）。', '出处：p6 Table 1。'),
        ('重建偏好 72.9%',
         '共享参考媒体设置下，793 个片段的两两比较中 72.9% 被判更优。',
         '另一设置（无参考媒体）是 79.5%，两者测试集不同，不能相减。'),
        ('训练监督',
         '把标注当训练数据去微调视频生成模型，主体保真与运动平滑提升。',
         '代价是动态程度下降。'),
    ]
    d.abstract_one_page(ABSTRACT, cards, 'abstract-page',
                        'Example · PDF p1 · Abstract',
                        '讲解重点：左为摘要原页按句涂色，右为对应中文卡。\n'
                        '证据边界：72.9% 是共享参考媒体设置下的成对偏好。')

    # ============================================================
    # P03 原文页：左英文原文逐字 ＋ 右中文卡
    #   hi=[(短语, 颜色)] 给原文关键短语加彩色加粗下划线
    # ============================================================
    d.reading('Introduction｜问题与动机',
              '§1 第一段｜左：英文原文　右：论证作用与术语',
              'Example · PDF p1 · §1',
              [('① 前人基础', INTRO)],
              [('temporally grounded events', '结构化表示已成体系',
                '视频理解已能把内容组织成带时间定位的事件、以角色为中心的描述和分层剧本。'),
               ('hierarchical scripts', '分层剧本',
                '按场景→镜头分层组织，跨镜头连接动作与对白。'),
               ('connecting actions and dialogue', '把动作与对白连起来',
                '这是结构化剧本相对纯描述的优势：能看出谁在什么时候说了什么。')],
              '前人把视频读成结构化文本剧本，主要保留叙事结构。',
              '讲解重点：先肯定已有进展，再指出缺口。\n'
              '本段是动机陈述，不含实验结论。')

    # ============================================================
    # P04 讲图页（单图，纵向方图）：左图右三段式
    # ============================================================
    d.side_explain('Figure 4｜训练数据构成',
                   '§3.3 数据｜左：环形图　右：每一环在读什么',
                   'Example · PDF p4 · Figure 4', img('fig-pie'),
                   'Figure 4（示例图）· 真实项目请用 crop_figs.py 从 PDF 裁图｜内环＝大类，外环＝子类。',
                   {'lead': '这张图回答一个问题：训练数据里有多少是在教"写完整剧本"，多少是在教别的。',
                    'points': [
                        ('总量', '87,948 条指令—回复对，其中训练 84,176、验证 3,772。所有占比都以 84,176 为分母。'),
                        ('最大一块', '完整剧本 35.2%：整份剧本从头写一遍。'),
                        ('定向监督', '41.6%：单项能力 19.1%（只练一个字段）、组合增强 13.5%、纠错 9.0%。'),
                        ('通用与回放', '通用视觉理解 11.3%、指令回放 11.9%，用来兜住通用能力。'),
                        ('怎么读', '外环各段归入内环大类；分开计数是为了消融时能单独抽掉一类。')]},
                   '讲解重点：这张图说的是训练配比，不是模型能力。\n'
                   '所有占比的分母都是训练集 84,176，不是总数 87,948。',
                   section=2)

    # ============================================================
    # P05 讲图页（宽图，单图）：上图下三段式
    # ============================================================
    d.wide_explain('Figure 3｜方法总览',
                   '§3.2 方法｜上图：三段流水线　下：每段在做什么',
                   'Example · PDF p4 · Figure 3', [img('fig-pipeline')],
                   'Figure 3（示例图）· 真实项目请用 crop_figs.py 从 PDF 裁图｜上排输入，中排匹配，下排生成。',
                   {'lead': '流水线按集串行：先认出人和地方，再分两层写剧本。',
                    'points': [
                        ('① 吃进本集', '带时间戳的帧按镜头边界切分；整集音频做 ASR 与 OCR，两者都带时间戳。'),
                        ('② 查记忆', '角色记录＝姓名、别名、累积信息＋代表图；地点记录＝描述＋视觉线索；叙事上下文＝上一集摘要与故事时间。'),
                        ('③ 认人认地', '人脸先聚类再与历史参考比对；地点线索检索历史地点参考图。'),
                        ('④ 两层写', '场景级出摘要、场景划分与对白；镜头级写动作、表情、景别与运镜。')]},
                   '讲解重点：这是方法总览图，对应 §3.2 两段文字。\n'
                   '图中示例身份是虚构的；论文未给出人脸匹配准确率。',
                   section=2, vh=280, cols=2)

    # ============================================================
    # P06 讲图页（四联）：wide_explain 传 4 张图自动 2×2
    # ============================================================
    d.wide_explain('Figure 6｜数据统计',
                   'Figure 6 (a)(b)(c)(d)｜上：规模与时长　下：标注量与图像量',
                   'Example · PDF p6 · Figure 6',
                   [img('fig-quad-a'), img('fig-quad-b'),
                    img('fig-quad-c'), img('fig-quad-d')],
                   'Figure 6（示例图）· 真实项目请用 crop_figs.py 从 PDF 裁图｜(a) 领域分布 (b) 时间尺度 (c) 标注条数 (d) 图像数量。',
                   {'lead': '四个面板分别回答：由什么构成、时间尺度多细、标了多少、配了多少图。',
                    'points': [
                        ('(a) 构成', '4 部漫剧 374 集（44.1%）＋3 部短剧 283 集（33.3%）＋3 部电影 192 段（22.6%）。'),
                        ('(b) 尺度', '中位：集 94.5 s、场景 36.8 s、镜头 2.1 s、对白 1.4 s。'),
                        ('(c) 标注量', '1,897 个场景、31,047 个镜头、31,916 句对白。'),
                        ('(d) 图像量', '1,985 张角色图、3,838 张场景帧——是"每个场景几张"，不是"每个镜头一张"。')]},
                   '讲解重点：四个面板合排一页，上排规模与时长，下排标注量与图像量。\n'
                   '这些是全基准的累计条数，不能直接换算成"每个实例"的平均值。',
                   section=2, vh=300, cols=2)

    # ============================================================
    # P07 流程图页（竖排分层，左侧标签＋右侧节点）
    #   ★ 关键：节点正文必须写机制，不能只写四字标签
    # ============================================================
    s = d.page('§3.2｜记忆与构建：每集怎么变成剧本',
               '§3.2 细节｜四层：吃进 → 查记忆 → 认人认地 → 两层写',
               'Example · PDF p3 · §3.2', 2,
               '讲解重点：把 §3.2 两段文字拆成四层流程。\n'
               '本页无实验数字；人脸匹配与地点检索的准确率论文未报告。')
    d.box(s, 58, 196, 1164, 480, PAPER)
    d.flow_rows(s, [
        ('① 吃进本集', [('带时间戳的帧', '按检测到的镜头边界切分，供场景级与镜头级两步生成使用'),
                      ('整集音频', 'ASR 转写＋OCR 字幕，两者都带时间戳，用于对白与音色'),
                      ('镜头边界', '流水线自己检测，同时约束场景边界必须落在镜头上')], 80),
        ('② 查跨集记忆', [('角色记录', '姓名、别名、累积叙事信息＋代表图，按集累积'),
                        ('地点记录', '地点描述＋视觉线索，配历史地点参考图'),
                        ('叙事上下文', '上一集摘要与场景描述、累积角色关系、故事时间')], 86),
        ('③ 认人认地', [('人脸检测聚类', '本集人脸先聚类，再与历史角色参考比对'),
                      ('未识别人脸', '与匹配到的参考一起，作为本集的身份线索'),
                      ('地点线索', '引导检索历史地点参考图；选中的图连同描述一起送进模型')], 86),
        ('④ 两层写＋收尾', [('场景级', '出集摘要、场景划分、带说话人的对白。场景边界跟随地点或故事时间的变化，并与镜头边界对齐'),
                          ('镜头级', '用场景描述、对白与角色参考，写每个镜头的可见动作、表情、景别与运镜'),
                          ('挂图＋写回', '角色参考图挂到角色档案、代表镜头的帧挂到场景；本集结束用新观测更新记录')], 124)],
        y=204, row_h=84, gap=9, align='left')
    d._text(s, '边界：记忆只提供身份线索与参考图，不直接充当答案；论文写的是按记录匹配与线索检索，未涉及向量嵌入检索。',
            76, 622, 1128, 12.0, BLUE, True, lead=16)

    # ============================================================
    # P08 流程图页（横排 n 步）
    # ============================================================
    s = d.page('§3.3｜训练与推理：数据怎么变成模型',
               '§3.3 训练｜五步：产出 → 构对 → 微调 → 预测 → 选图',
               'Example · PDF p4 · §3.3', 2,
               '讲解重点：训练目标与推理方式。\n'
               '提示词约束详见附录页；本页只讲主干。')
    d.box(s, 58, 196, 1164, 480, PAPER)
    d.flow_row(s, [('流水线产出', '整份剧本＋各类任务对；完整剧本回复含叙事结构与视觉参考选择'),
                   ('构造指令对', '输入＝任务指令＋可用的视觉、音频与叙事上下文；任务型样本监督单项字段或纠错'),
                   ('监督微调', '自回归微调，交叉熵损失，只在目标回复部分计损失'),
                   ('直接预测', '吃本集证据＋基准给的镜头划分，出场景分组、镜头描述、对白、参考选择'),
                   ('解析选图', '参考 ID 解析为源视频中的帧；历史上下文来自模型自己的预测，不用真值')],
                y=206, h=126)
    d.band(s, 76, 344, 1128, 150, '提示词的三条硬约束')
    d.node(s, 96, 378, 344, 100, '① 证据边界',
           '本集内容只能来自本集帧、整集音频与时间元数据；不得用参考答案、未来事件、全剧角色表。证据不足保留 unknown。',
           fill=WHITE, edge=EDGES[0], tz=12.5, bz=11.5, center=False, anchor='top')
    d.node(s, 456, 378, 344, 100, '② 输出格式',
           '只输出一个合法 JSON，顶层恰好六个字段；镜头 ID 原样复制、不得增删合并。',
           fill=WHITE, edge=EDGES[1], tz=12.5, bz=11.5, center=False, anchor='top')
    d.node(s, 816, 378, 368, 100, '③ 图像选择',
           'scene.image_id 只能选时间戳落在该场景时间范围内、且来自本集的帧。',
           fill=WHITE, edge=EDGES[2], tz=12.5, bz=11.5, center=False, anchor='top')
    d._text(s, '边界：主评测用基准提供的参考镜头划分，镜头切分本身不计分。',
            76, 512, 1128, 12.0, BLUE, True, lead=16)

    # ============================================================
    # P09 宽表页：上图下解释
    # ============================================================
    d.wide_explain('Table 1｜主结果',
                   '§4.2 主结果｜通用模型、自家模型、流水线三组放一起比',
                   'Example · PDF p6 · Table 1', [img('table-main')],
                   'Table 1（示例图）· 真实项目请用 crop_figs.py 从 PDF 裁图｜四个指标（0–100），上半直接生成，下半流水线。',
                   {'lead': '表里四列：Content 内容对不对、Grounding 指向对不对、Media 配图好不好用、Overall＝√(Content×Media)。',
                    'points': [
                        ('比谁', '上半通用大模型＋自家模型；下半两条流水线（用不同骨干）。'),
                        ('自家成绩', 'Overall 55.77，比骨干高 7.43，在直接生成里排第二。'),
                        ('流水线', '两条流水线都更高，但额外用了 ASR、OCR 与人脸聚类，口径不同。'),
                        ('注意', '论文只说明自家模型用了历史预测，其余基线是否用历史没交代。')]},
                   '讲解重点：这是主结果表。\n'
                   '上半与下半的口径差异是讲义审计，不是作者结论。',
                   section=3, vh=280, cols=2)

    # ============================================================
    # P10 双栏页：作者结论 vs 我们的话
    # ============================================================
    d.duo_page('Conclusion & Limitations｜结论与局限',
               '§5 结论＋Limitations｜左：作者结论　右：作者自己承认的局限',
               'Example · PDF p8 · §5',
               [('作者结论', '作者提出新任务、基准、构造流水线与直预测模型；实验支持把该表示当作生成条件与训练监督。'),
                ('四句话说清', '① 新任务：视频→带证据的结构化剧本。② 三件交付：基准、流水线、模型。'
                              '③ 有竞争力。④ 卖点是"描述↔源图像"的显式链接。')],
               [('① 领域有限', '只有 10 部作品。'),
                ('② 依赖给定镜头划分', '换成自动检测，稳健性未测。'),
                ('③ 依赖自动裁判', '语义分与参考图分都来自自动裁判。'),
                ('④ 评测有选择偏倚', '只统计两边都生成成功的配对。')],
               '讲解重点：左栏是作者结论，右栏是作者自己承认的局限，两者都不含我们的判断。',
               section=4)

    # ============================================================
    # P11 纯文字页：讨论（我们的判断，必须与作者结论分开）
    # ============================================================
    d.text_page('Discussion｜这篇论文对我们意味着什么',
                '我们的讨论｜不是作者结论',
                'Example · 基于全文的阅读讨论',
                [('定位：一套预处理工具',
                  '它不评成片，但能把一集视频拆成场景／镜头／对白／角色的结构化记录——这正是人工标注最缺的那一层。'),
                 ('能用的三处',
                  '① 预标注省人力；② 算叙事层指标（钩子位置、反转次数、场景切换率）；③ 跨集一致性审计。'),
                 ('落地前要自己补',
                  '论文在参考镜头划分下评测，用自采数据要靠流水线自己检测镜头边界；集边界仍需自己切。')],
                note='这三块是我们的判断，不归给作者。\n'
                     '指标与流程出自 §3.4；下游实验出自 §4.3。', section=4)

    # ============================================================
    # P12 附录整页大表
    # ============================================================
    d.full_explain('Appendix A｜全量结果表',
                   '附录 A｜所有模型的七维内容分',
                   'Example · PDF p12 · Table 8', img('table-main'),
                   'Table 8（示例图）· 真实项目请用 crop_figs.py 从 PDF 裁图｜七个内容维度的全量结果。',
                   {'lead': '这是正文诊断表的全量版：正文只挑代表模型，这里列全部。',
                    'close': '本页仅作备查，不承担新的论证。'},
                   '讲解重点：附录全量表，用于核对正文的代表性。',
                   section=5, vh=380)

    assert len(d.pages) == 12, f'预期 12 页，实际 {len(d.pages)}'
    return d


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    OUT.mkdir(exist_ok=True)
    d = make_deck()
    n = d.save(OUT / 'example_deck.pptx',
               meta={'title': '论文讲解 PPT 工具包范例',
                     'subject': 'paper-deck-toolkit example'})
    print(f'已生成 {OUT / "example_deck.pptx"}（{n} 页）')
    print('下一步：')
    print(f'  python ../make_deck.py --project "{HERE}" --pptx "out/example_deck.pptx"')
    print(f'  python ../audit_deck.py "{OUT / "example_deck.pptx"}"')
