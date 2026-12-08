# -*- coding: utf-8 -*-
"""
生成《网络评论有用性预测建模》课程作业 PPT（14 页，黑白极简）

风格约定：
- 纯白底，主文字近黑，次要文字深灰，仅「重点页」标题与关键数字使用暗红强调
- 全片不使用中文间隔号与竖线类符号
- 数据与结论全部取自 metrics.json / robustness.json / 建模报告.md，不新增未验证内容

输出：./网络评论有用性预测建模.pptx
"""
import math
import os

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ------------------------------------------------------------------ 配色
INK = RGBColor(0x1A, 0x1A, 0x1A)      # 主文字
SUB = RGBColor(0x55, 0x55, 0x55)      # 次要文字
ACCENT = RGBColor(0x8B, 0x2E, 0x2E)   # 暗红：仅用于重点页与关键数字
LINE = RGBColor(0xD2, 0xD2, 0xD2)     # 分隔线
HEADBG = RGBColor(0x2E, 0x2E, 0x2E)   # 表头底
FONT = "Microsoft YaHei"

BASE = "."
FIG = os.path.join(BASE, "figures")
OUT = "./网络评论有用性预测建模.pptx"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
W = 13.333


# ------------------------------------------------------------------ 基础元件
def _textbox(slide, l, t, w, h, text, size=14, color=INK, bold=False,
             align=PP_ALIGN.LEFT, line=1.25, space_after=4, font=FONT):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    lines = text.split("\n") if isinstance(text, str) else list(text)
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ln
        p.alignment = align
        p.line_spacing = line
        p.space_after = Pt(space_after)
        for r in p.runs:
            r.font.size = Pt(size); r.font.bold = bold
            r.font.color.rgb = color; r.font.name = font
    return tb


def title_bar(slide, text, key=False):
    """页标题 + 分隔线；key=True 为重点页（暗红标题 + 左侧竖线标记）"""
    if key:
        bar = slide.shapes.add_shape(1, Inches(0.72), Inches(0.52),
                                     Inches(0.055), Inches(0.62))
        bar.fill.solid(); bar.fill.fore_color.rgb = ACCENT; bar.line.fill.background()
    _textbox(slide, 0.95 if key else 0.72, 0.46, 11.6, 0.75, text,
             size=25, bold=True, color=ACCENT if key else INK)
    ln = slide.shapes.add_shape(1, Inches(0.72), Inches(1.30), Inches(11.9), Inches(0.018))
    ln.fill.solid(); ln.fill.fore_color.rgb = LINE; ln.line.fill.background()


def page_num(slide, n, total=14):
    _textbox(slide, 11.3, 6.95, 1.4, 0.32, f"{n} / {total}",
             size=9, color=RGBColor(0x99, 0x99, 0x99), align=PP_ALIGN.RIGHT)
    _textbox(slide, 0.72, 6.95, 6.0, 0.32, "网络评论有用性预测建模",
             size=9, color=RGBColor(0x99, 0x99, 0x99))


def _lines(txt, size, width_in):
    """按字号与可用宽度估算行数（中文按全字宽，英文数字按 0.55 字宽）"""
    cn = sum(1 for c in txt if ord(c) > 0x2E80)
    en = len(txt) - cn
    need = cn * size + en * size * 0.55
    avail = (width_in - 0.10) * 72
    return max(1, math.ceil(need / max(avail, 1)))


def bullets(slide, items, l=0.78, t=1.62, w=11.7, size=14, gap=0.14, line=1.35):
    """要点列表：实心方块 + 文字。步进按文字实际行数动态计算，避免换行后重叠"""
    y = t
    for it in items:
        txt, hl = (it if isinstance(it, tuple) else (it, False))
        n = _lines(txt, size, w - 0.30)
        h = n * (size * line / 72.0 + 0.06) + 0.03   # 与自检脚本的估算口径保持一致
        sq = slide.shapes.add_shape(1, Inches(l), Inches(y + 0.09),
                                    Inches(0.10), Inches(0.10))
        sq.fill.solid()
        sq.fill.fore_color.rgb = ACCENT if hl else INK
        sq.line.fill.background()
        _textbox(slide, l + 0.30, y - 0.05, w - 0.30, h, txt,
                 size=size, color=ACCENT if hl else INK, bold=hl, line=line)
        y += h + gap
    return y


def table(slide, data, l, t, w, col_w=None, size=12, head_size=12, row_h=0.42):
    rows, cols = len(data), len(data[0])
    shape = slide.shapes.add_table(rows, cols, Inches(l), Inches(t),
                                   Inches(w), Inches(row_h * rows))
    tbl = shape.table
    if col_w:
        total = sum(col_w)
        for i, cw in enumerate(col_w):
            tbl.columns[i].width = Inches(w * cw / total)
    for r in range(rows):
        tbl.rows[r].height = Inches(row_h)
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.text = str(data[r][c])
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.10)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT
            for run in p.runs:
                run.font.size = Pt(head_size if r == 0 else size)
                run.font.name = FONT
                run.font.bold = (r == 0)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF) if r == 0 else INK
            cell.fill.solid()
            cell.fill.fore_color.rgb = HEADBG if r == 0 else RGBColor(0xF7, 0xF7, 0xF7) \
                if r % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF)
    return shape


# ================================================================== 01 封面
s = prs.slides.add_slide(BLANK)
_textbox(s, 1.15, 2.35, 11.0, 1.3, "网络评论有用性预测建模", size=44, bold=True)
ln = s.shapes.add_shape(1, Inches(1.20), Inches(3.72), Inches(2.2), Inches(0.045))
ln.fill.solid(); ln.fill.fore_color.rgb = ACCENT; ln.line.fill.background()
_textbox(s, 1.20, 3.95, 10.0, 0.6, "基于电商评论数据的建模与分析", size=17, color=SUB)
_textbox(s, 1.20, 5.55, 6.0, 0.45, "课程作业", size=15, color=SUB)
_textbox(s, 1.20, 6.05, 6.0, 0.40, "姓名：[请填写]", size=13, color=SUB)
_textbox(s, 1.20, 6.45, 6.0, 0.40, "2026年10月", size=13, color=SUB)

# ================================================================== 02 目录
s = prs.slides.add_slide(BLANK)
title_bar(s, "目录")
left = ["01  研究背景与问题", "02  数据集概况与数据清洗", "03  标签构建（重点）",
        "04  特征工程", "05  模型设置", "06  实验主结果与消融分析"]
right = ["07  关键发现：正文重复导致数据泄漏（重点）", "08  业务核心发现",
         "09  稳健性检验", "10  局限性与研究边界", "11  拓展方案：半监督伪标签", "12  总结"]
for i, t in enumerate(left):
    _textbox(s, 1.10, 1.85 + i * 0.72, 6.2, 0.5, t, size=15,
             color=ACCENT if "重点" in t else INK, bold="重点" in t)
for i, t in enumerate(right):
    _textbox(s, 6.85, 1.85 + i * 0.72, 6.2, 0.5, t, size=15,
             color=ACCENT if "重点" in t else INK, bold="重点" in t)
page_num(s, 2)

# ============================================================= 03 研究背景
s = prs.slides.add_slide(BLANK)
title_bar(s, "01  研究背景与问题")
bullets(s, [
    ("研究问题：电商评论有用性预测，识别哪些评论更容易被用户认为有用", False),
    ("现实难点一：用户投票不是客观真值，受曝光排序、从众心理、观点认同干扰", False),
    ("现实难点二：大量评论没有投票标签，全部样本中仅 26.61% 拥有投票", False),
], t=1.72, size=15.5)
box = s.shapes.add_shape(5, Inches(0.78), Inches(3.62), Inches(11.75), Inches(1.35))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
box.line.color.rgb = LINE
_textbox(s, 1.05, 3.80, 11.2, 0.4, "研究目标", size=13.5, bold=True)
_textbox(s, 1.05, 4.18, 11.2, 0.7,
         "在有投票的样本上构建模型，预测同等曝光条件下评论的相对用户认可度，"
         "并量化评论内容本身与曝光环境各自的贡献", size=13, color=INK, line=1.35)
page_num(s, 3)

# ========================================================= 04 数据集与清洗
s = prs.slides.add_slide(BLANK)
title_bar(s, "02  数据集概况与数据清洗")
table(s, [
    ["项目", "数值"],
    ["原始评论总数", "359,547 条（去完全重复后 359,540 条）"],
    ["覆盖产品数", "5,320 个"],
    ["评论发布跨度", "2006年7月 至 2014年4月"],
    ["拥有投票的评论", "95,675 条（26.61%）"],
    ["无投票的评论", "263,865 条（主实验不使用，不补标签）"],
], 0.80, 1.68, 7.55, col_w=[34, 66], size=12.5, row_h=0.45)
bullets(s, [
    ("清洗一：修复 7 条千分位逗号格式的投票字段", False),
    ("清洗二：价格缺失 2,391 条，按同产品内价格中位数填补", False),
    ("清洗三：去除完全重复记录 7 条", False),
], l=0.80, t=4.42, w=7.6, size=13)
warn = s.shapes.add_shape(5, Inches(8.65), Inches(1.68), Inches(3.95), Inches(3.35))
warn.fill.solid(); warn.fill.fore_color.rgb = RGBColor(0xFB, 0xF3, 0xF3)
warn.line.color.rgb = ACCENT
_textbox(s, 8.90, 1.90, 3.5, 0.4, "隐藏缺陷", size=14.5, bold=True, color=ACCENT)
_textbox(s, 8.90, 2.32, 3.45, 2.4,
         "大量相同正文被错误挂载到多个产品下\n\n"
         "会造成文本跨训练测试集的数据泄漏\n\n"
         "详见第 07 页\n\n"
         "最终建模样本为正文去重后的 19,156 条",
         size=12.5, line=1.30)
page_num(s, 4)

# ======================================================= 05 标签构建（重点）
s = prs.slides.add_slide(BLANK)
title_bar(s, "03  标签构建（重点）", key=True)
_textbox(s, 0.78, 1.55, 6.0, 0.4, "为什么放弃全局绝对阈值二分类", size=14, bold=True, color=ACCENT)
bullets(s, [
    ("全局加权有用率高达 0.8353，绝大多数被投票评论都是高有用的", False),
    ("采用 0.6 与 0.3 的固定阈值切分后，负样本几乎消失，模型退化成票数预测器", False),
], l=0.80, t=1.95, w=6.0, size=12.5, gap=0.0)
table(s, [
    ["阈值 K 值", "K=2", "K=5", "K=10"],
    ["正 0.6 负 0.3", "0.63%", "0.11%", "0.01%"],
    ["正 0.75 负 0.5", "5.53%", "1.33%", "0.38%"],
], 0.80, 3.05, 4.6, col_w=[40, 20, 20, 20], size=11.5, row_h=0.38)
_textbox(s, 0.80, 4.35, 4.6, 0.35, "表中为负类样本占比，越低说明方案越不可用",
         size=10.5, color=SUB)

_textbox(s, 7.10, 1.55, 5.6, 0.4, "最终方案：分层相对标签法", size=14, bold=True)
bullets(s, [
    ("第一步 过滤单票噪声样本，只保留总投票数不小于 2 的评论", False),
    ("第二步 贝叶斯平滑修正，平滑有用率等于 (x + Kp) 除以 (y + K)，取 K 等于 2", False),
    ("第三步 按总投票数分 7 档，组内按 30 与 70 分位划分正负，丢弃中间模糊样本", False),
], l=7.10, t=1.95, w=5.5, size=12.5, gap=0.0)
line = s.shapes.add_shape(1, Inches(7.10), Inches(3.62), Inches(5.55), Inches(0.018))
line.fill.solid(); line.fill.fore_color.rgb = LINE; line.line.fill.background()
bullets(s, [
    ("标签含义：同等曝光量级下的相对认可度，不是绝对有用或无用", True),
    ("26 万条无投票样本主实验不使用，伪标签仅作为拓展加分项", False),
], l=7.10, t=3.80, w=5.5, size=12.5, gap=0.0)
page_num(s, 5)

# ============================================================= 06 特征工程
s = prs.slides.add_slide(BLANK)
title_bar(s, "04  特征工程：五大类 35 个特征")
table(s, [
    ["类别", "代表特征", "构造思路"],
    ["文本详实度", "字符数、词数、实词数、信息有效密度", "分词与词性统计"],
    ["内容相关性", "产品维度命中数、具象描述词数", "自建维度词典匹配"],
    ["情感特征", "情感极性、强度、矛盾度", "情感词典加程度副词修正"],
    ["评分行为", "评分偏离度、极端评分标记", "评分减产品平均分"],
    ["产品上下文与时间曝光", "价格、产品评论数、发布距今天数、产品内时序分位", "原始字段取对数与时序排序"],
], 0.80, 1.72, 11.75, col_w=[24, 44, 32], size=12.5, row_h=0.52)
note = s.shapes.add_shape(5, Inches(0.80), Inches(5.35), Inches(11.75), Inches(0.95))
note.fill.solid(); note.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
note.line.color.rgb = LINE
_textbox(s, 1.05, 5.52, 11.2, 0.6,
         "关键约束：有用票数与总投票数本身不作为特征。这两个字段是标签的构造原料，"
         "直接入模属于循环论证", size=13, line=1.30)
page_num(s, 6)

# ============================================================= 07 模型设置
s = prs.slides.add_slide(BLANK)
title_bar(s, "05  模型设置")
table(s, [
    ["模型", "角色定位", "取舍理由"],
    ["逻辑回归 LR", "线性基线", "拟合能力有限，作为参照下限"],
    ["随机森林 RF", "并行集成树", "与提升树互为对照，交叉验证结论"],
    ["LightGBM", "主模型", "梯度提升树，效果好且可输出特征重要性"],
    ["KNN", "不使用", "35 维特征下距离度量失效，且无可解释性"],
], 0.80, 1.75, 11.75, col_w=[22, 22, 56], size=12.5, row_h=0.55)
bullets(s, [
    ("主任务：二分类，预测同等曝光下评论相对认可度的高低", False),
    ("辅任务：回归，直接预测平滑有用率，作为稳健性检验", False),
    ("全部主实验基于正文去重后的 19,156 条独立样本", False),
], t=4.55, size=14)
page_num(s, 7)

# ================================================== 08 主结果与消融（图+表）
s = prs.slides.add_slide(BLANK)
title_bar(s, "06  实验主结果与消融分析")
_textbox(s, 0.80, 1.55, 4.2, 0.35, "三模型 AUC 对比", size=13, bold=True)
table(s, [
    ["模型", "仅内容特征", "全特征"],
    ["逻辑回归", "0.587", "0.674"],
    ["随机森林", "0.623", "0.806"],
    ["LightGBM", "0.632", "0.819"],
], 0.80, 1.92, 4.15, col_w=[38, 31, 31], size=11.5, row_h=0.40)
_textbox(s, 0.80, 3.55, 4.15, 0.9,
         "模型秩序合理\n提升树 优于 并行集成树 优于 线性模型",
         size=12, color=SUB, line=1.30)
s.shapes.add_picture(os.path.join(FIG, "fig7_消融柱状图.png"),
                     Inches(5.30), Inches(1.62), height=Inches(3.35))
box = s.shapes.add_shape(5, Inches(0.80), Inches(5.15), Inches(11.75), Inches(1.0))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xFB, 0xF3, 0xF3)
box.line.color.rgb = ACCENT
_textbox(s, 1.05, 5.32, 11.2, 0.7,
         "核心现象：加入产品与曝光特征后 AUC 由 0.632 提升至 0.819，增幅 0.187，"
         "而纯内容特征自身的贡献十分有限",
         size=13.5, bold=True, color=ACCENT, line=1.30)
page_num(s, 8)

# ============================================= 09 数据泄漏（重点，含 fig6）
s = prs.slides.add_slide(BLANK)
title_bar(s, "07  关键发现：正文重复导致数据泄漏（重点）", key=True)
bullets(s, [
    ("现象：候选样本 39,094 条中唯一正文仅 19,156 条", True),
    ("同一条评论被挂载到多个产品下，最多重复 16 次", True),
    ("问题：随机划分会造成文本跨集泄漏", True),
    ("树模型能够记住重复文本，AUC 被虚高", True),
], l=0.78, t=1.52, w=5.85, size=13, gap=0.0)
table(s, [
    ["数据版本与切分方式", "LR", "RF", "LGBM"],
    ["未去重    随机切分", "0.683", "0.955", "0.925"],
    ["未去重    产品级切分", "0.657", "0.947", "0.906"],
    ["去重后    随机切分", "0.674", "0.806", "0.819"],
], 0.78, 3.15, 5.85, col_w=[40, 20, 20, 20], size=11, row_h=0.40)
s.shapes.add_picture(os.path.join(FIG, "fig6_泄漏对照.png"),
                     Inches(6.95), Inches(1.58), width=Inches(5.55))
_textbox(s, 6.95, 3.65, 5.55, 0.4, "第三行为主结果口径，前两行为未去重的虚高结果",
         size=10.5, color=SUB)
bullets(s, [
    ("逻辑回归几乎不受影响，随机森林虚高最严重，说明虚高来自模型容量而非特征本身", True),
    ("处理方式：建模前按正文去重，保留票数最多的一条，全部主结果均以去重样本为准", False),
], l=0.78, t=4.85, w=11.7, size=13.5, gap=0.0)
page_num(s, 9)

# ========================================================== 10 业务核心发现
s = prs.slides.add_slide(BLANK)
title_bar(s, "08  业务核心发现")
bullets(s, [
    ("曝光偏差占主导：被多少人看到，比评论内容本身对观测有用性的影响更大", True),
    ("与产品平均分相悖的评论更容易获得认可，用户看重不同观点", False),
    ("详实度有稳定正向作用，情感特征贡献很小，理性客观的评论更受认可", False),
    ("控制曝光后老评论认可度偏低，评论存在时效性衰减", False),
], t=1.85, size=16)
box = s.shapes.add_shape(5, Inches(0.80), Inches(4.30), Inches(11.75), Inches(1.55))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
box.line.color.rgb = LINE
_textbox(s, 1.05, 4.48, 11.2, 0.4, "对应的量化证据", size=13.5, bold=True)
_textbox(s, 1.05, 4.85, 11.2, 0.9,
         "纯内容特征 AUC 仅 0.632，加入产品与曝光特征后提升至 0.819\n"
         "消融实验中情感特征仅带来 0.020 的增益，是六组特征里贡献最低的一类",
         size=12.5, line=1.35)
page_num(s, 10)

# ========================================================== 11 稳健性检验
s = prs.slides.add_slide(BLANK)
title_bar(s, "09  稳健性检验")
bullets(s, [
    ("随机森林与 LightGBM 的特征重要性高度一致，秩相关 1.000，前 10 名交集 9 个，结论不依赖单一算法", False),
    ("产品级分组切分后性能小幅下降，产品身份带来的泄漏极小，结论稳健", False),
    ("产品内去均值后内容特征 AUC 由 0.632 升至 0.762，产品层面差异会掩盖个体内容信号", False),
    ("产品内部秩相关检验中，各特征符号方向与全局结论保持一致", False),
], t=1.85, size=14.5)
box = s.shapes.add_shape(5, Inches(0.80), Inches(4.35), Inches(11.75), Inches(1.35))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
box.line.color.rgb = LINE
_textbox(s, 1.05, 4.52, 11.2, 0.4, "两算法共同认定的前 5 名特征", size=13.5, bold=True)
_textbox(s, 1.05, 4.88, 11.2, 0.7,
         "价格（对数）、产品评论数（对数）、同产品间隔天数、评论距今天数、产品内时序分位"
         "，全部为产品与曝光上下文特征，无一来自评论内容",
         size=12.5, line=1.32)
page_num(s, 11)

# ============================================================== 12 局限性
s = prs.slides.add_slide(BLANK)
title_bar(s, "10  局限性与研究边界")
bullets(s, [
    ("样本选择偏差：仅 26.61% 的评论有投票，无投票不等于内容差", True),
    ("用户投票不是客观真值：受马太效应、从众心理、观点认同干扰", True),
    ("原始数据存在正文重复的采集缺陷，本报告已去重处理", False),
    ("情感词典法是弱监督近似，覆盖率有限", False),
    ("逻辑回归系数存在多重共线性，个别系数方向不宜单独解读", False),
    ("数据采自 2014 年前后，平台机制与用户行为已变迁，结论有时效边界", False),
], t=1.78, size=14.5)
box = s.shapes.add_shape(5, Inches(0.80), Inches(5.15), Inches(11.75), Inches(0.95))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
box.line.color.rgb = LINE
_textbox(s, 1.05, 5.32, 11.2, 0.65,
         "结论口径：本模型的结论代表被用户看到的评论中，哪些特征更易被评为有用，"
         "不等于全部评论的客观有用性", size=13, line=1.30)
page_num(s, 12)

# ================================================================ 13 拓展
s = prs.slides.add_slide(BLANK)
title_bar(s, "11  拓展方案：无投票样本如何利用")
table(s, [
    ["方案", "是否采用", "理由"],
    ["无监督学习", "不采用", "无法定义有用的目标，只能聚类，不能完成预测"],
    ["图半监督 LabelPropagation", "不采用", "样本规模大，构图内存开销不可行"],
    ["自训练伪标签半监督", "仅拓展", "用高置信样本再训练，不作为主实验结果"],
], 0.80, 1.90, 11.75, col_w=[28, 16, 56], size=13, row_h=0.62)
box = s.shapes.add_shape(5, Inches(0.80), Inches(4.75), Inches(11.75), Inches(1.10))
box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF4, 0xF4)
box.line.color.rgb = LINE
_textbox(s, 1.05, 4.92, 11.2, 0.85,
         "主线纪律：主实验严格只使用有投票的样本，26 万条无投票样本不参与建模、不补标签。"
         "伪标签自训练仅列为拓展方向，其结论不进入主结论", size=13, line=1.30)
page_num(s, 13)

# ================================================================ 14 总结
s = prs.slides.add_slide(BLANK)
title_bar(s, "12  总结")
bullets(s, [
    ("采用分层相对标签，规避了绝对阈值在本数据集上负样本消失的失效问题", True),
    ("识别并处理了数据集正文重复带来的泄漏问题，去重后得到可靠结果", True),
    ("曝光偏差是影响评论观测有用性的最强因素，评论内容有解释力但有限", True),
    ("模型结论受数据集固有局限约束，后续可用伪标签半监督进一步拓展", False),
], t=2.00, size=16)
ln = s.shapes.add_shape(1, Inches(0.80), Inches(5.30), Inches(11.75), Inches(0.02))
ln.fill.solid(); ln.fill.fore_color.rgb = LINE; ln.line.fill.background()
_textbox(s, 0.80, 5.55, 11.7, 0.6,
         "最终模型：LightGBM 全特征，AUC 0.819，样本 19,156 条独立评论",
         size=14, bold=True, color=ACCENT)
page_num(s, 14)

prs.save(OUT)
print("已保存:", OUT, "共", len(prs.slides.__iter__.__self__._sldIdLst), "页")
