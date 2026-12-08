# -*- coding: utf-8 -*-
"""
生成《网络评论有用性预测建模》精简合并版 PPT（11 页，黑白极简）

风格约定：
- 纯白底，主文字近黑，次要文字深灰，仅「重点页」标题与关键数字使用暗红强调
- 全片不使用中文间隔号与竖线类符号
- 数据与结论全部取自 metrics.json / robustness.json / 建模报告.md，不新增未验证内容

输出：./网络评论有用性预测建模_精简版.pptx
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
TOTAL = 11

BASE = "."
FIG = os.path.join(BASE, "figures")
OUT = "./网络评论有用性预测建模_精简版.pptx"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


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


def page_num(slide, n):
    _textbox(slide, 11.3, 6.95, 1.4, 0.32, f"{n} / {TOTAL}",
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


def panel(slide, l, t, w, h, title, body, size=12.5, accent=False,
          title_size=13.5, line=1.32):
    """浅灰（或浅红）结论框：标题 + 正文"""
    box = slide.shapes.add_shape(5, Inches(l), Inches(t), Inches(w), Inches(h))
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xFB, 0xF3, 0xF3) if accent else RGBColor(0xF4, 0xF4, 0xF4)
    box.line.color.rgb = ACCENT if accent else LINE
    _textbox(slide, l + 0.25, t + 0.16, w - 0.5, 0.4, title,
             size=title_size, bold=True, color=ACCENT if accent else INK)
    _textbox(slide, l + 0.25, t + 0.56, w - 0.5, h - 0.72, body,
             size=size, color=ACCENT if accent else INK,
             bold=accent, line=line)


def sub(slide, l, t, w, text, size=13.5, color=INK):
    """分栏小标题"""
    return _textbox(slide, l, t, w, 0.4, text, size=size, bold=True, color=color)


# ================================================================== P1 封面
s = prs.slides.add_slide(BLANK)
_textbox(s, 1.15, 2.35, 11.0, 1.3, "网络评论有用性预测建模", size=44, bold=True)
ln = s.shapes.add_shape(1, Inches(1.20), Inches(3.72), Inches(2.2), Inches(0.045))
ln.fill.solid(); ln.fill.fore_color.rgb = ACCENT; ln.line.fill.background()
_textbox(s, 1.20, 3.95, 10.0, 0.6, "基于电商评论数据的建模与分析", size=17, color=SUB)
_textbox(s, 1.20, 5.55, 6.0, 0.45, "课程作业", size=15, color=SUB)
_textbox(s, 1.20, 6.05, 6.0, 0.40, "姓名：[请填写]", size=13, color=SUB)
_textbox(s, 1.20, 6.45, 6.0, 0.40, "2026年10月24日", size=13, color=SUB)

# ================================================================== P2 目录
s = prs.slides.add_slide(BLANK)
title_bar(s, "目录")
left = ["01  研究背景与数据集", "02  标签构建（重点）",
        "03  特征工程与模型设置", "04  实验主结果与消融分析"]
right = ["05  关键发现：正文重复导致数据泄漏（重点）",
         "06  结果解读：业务发现与稳健性检验",
         "07  研究局限与拓展思路", "08  总结"]
for i, t in enumerate(left):
    _textbox(s, 1.10, 2.05 + i * 0.95, 6.2, 0.6, t, size=16,
             color=ACCENT if "重点" in t else INK, bold="重点" in t)
for i, t in enumerate(right):
    _textbox(s, 6.85, 2.05 + i * 0.95, 6.2, 0.6, t, size=16,
             color=ACCENT if "重点" in t else INK, bold="重点" in t)
page_num(s, 2)

# ================================================= P3 研究背景与数据集
s = prs.slides.add_slide(BLANK)
title_bar(s, "01  研究背景与数据集")
sub(s, 0.78, 1.52, 5.9, "研究问题")
bullets(s, [
    ("电商评论有用性预测，探究哪些评论更容易被用户认可", False),
    ("用户投票不是客观真值，受曝光排序、从众、个人观点干扰", False),
    ("仅 26.61% 评论拥有投票标签，大量评论没有投票", False),
], l=0.80, t=1.92, w=5.9, size=13.5, gap=0.10)
panel(s, 0.78, 4.35, 5.95, 1.75, "研究目标",
      "基于有投票样本，预测同等曝光条件下评论的相对用户认可度，"
      "区分评论内容与曝光环境各自带来的影响", size=12.5, line=1.35)

sub(s, 7.05, 1.52, 5.5, "数据集概况")
table(s, [
    ["项目", "数值"],
    ["原始评论总数", "359,547 条"],
    ["产品数量", "5,320 个"],
    ["有投票评论", "95,675 条"],
    ["无投票评论", "263,865 条（不使用，不补标签）"],
], 7.05, 1.92, 5.5, col_w=[38, 62], size=12, row_h=0.42)
sub(s, 7.05, 4.30, 5.5, "数据清洗")
bullets(s, [
    ("修复投票千分位格式错误，中位数填充价格缺失，去除完全重复记录", False),
    ("隐藏采集缺陷：相同评论文本被错误挂载多个产品，会造成文本跨训练测试集泄漏", True),
], l=7.07, t=4.70, w=5.5, size=12.5, gap=0.06)
panel(s, 7.05, 5.95, 5.5, 0.85, "最终建模样本",
      "正文去重后 19,156 条独立评论", size=13, accent=True)
page_num(s, 3)

# ==================================================== P4 标签构建（重点）
s = prs.slides.add_slide(BLANK)
title_bar(s, "02  标签构建（重点）", key=True)
_textbox(s, 0.78, 1.55, 6.0, 0.4, "为什么放弃全局绝对阈值二分类",
         size=14, bold=True, color=ACCENT)
bullets(s, [
    ("全局加权有用率高达 0.8353，大部分评论投票结果都是高有用", False),
    ("使用固定阈值划分会造成负样本几乎消失，模型退化为票数预测器", False),
], l=0.80, t=1.95, w=6.0, size=12.5, gap=0.02)
table(s, [
    ["阈值设置", "K=2", "K=5"],
    ["正 0.6  负 0.3", "0.63%", "0.11%"],
], 0.80, 3.05, 4.6, col_w=[46, 27, 27], size=11.5, row_h=0.40)
_textbox(s, 0.80, 3.95, 4.6, 0.35, "表中为负类样本占比，越低说明方案越不可用",
         size=10.5, color=SUB)

_textbox(s, 7.10, 1.55, 5.6, 0.4, "最终方案：分层相对标签法", size=14, bold=True)
bullets(s, [
    ("过滤单票噪声：保留总投票数不小于 2 的样本", False),
    ("贝叶斯平滑：平滑有用率等于 x 加 Kp 除以 y 加 K，取 K 等于 2", False),
    ("按总投票数分 7 档，组内取 30 与 70 分位划分正负，丢弃中间模糊样本", False),
], l=7.10, t=1.95, w=5.5, size=12.5, gap=0.02)
line = s.shapes.add_shape(1, Inches(7.10), Inches(3.72), Inches(5.55), Inches(0.018))
line.fill.solid(); line.fill.fore_color.rgb = LINE; line.line.fill.background()
bullets(s, [
    ("标签语义：同等曝光量级下的相对认可度，不等于绝对有用或无用", True),
    ("26 万条无投票样本主实验不参与建模，伪标签仅作为拓展", False),
], l=7.10, t=3.90, w=5.5, size=12.5, gap=0.02)
page_num(s, 4)

# ================================================== P5 特征工程与模型设置
s = prs.slides.add_slide(BLANK)
title_bar(s, "03  特征工程与模型设置")
sub(s, 0.78, 1.52, 6.0, "五大类共 35 个特征")
table(s, [
    ["类别", "核心特征"],
    ["文本详实度", "字符、词数、实词、信息有效密度"],
    ["内容相关性", "产品维度命中、具象描述词统计"],
    ["情感特征", "情感极性、强度、矛盾度"],
    ["评分行为", "评分偏离度、极端评分标记"],
    ["产品与曝光时序", "价格、产品评论数、评论时序分位"],
], 0.78, 1.92, 6.05, col_w=[34, 66], size=12, row_h=0.50)
panel(s, 0.78, 5.15, 6.05, 1.05, "重要约束",
      "有用票数与总投票数不作为特征，它们是标签原料，直接入模属于循环论证",
      size=12.5, line=1.30)

sub(s, 7.15, 1.52, 5.4, "模型选择")
table(s, [
    ["模型", "定位"],
    ["逻辑回归 LR", "线性基线，作为效果参照下限"],
    ["随机森林 RF", "并行集成树，与提升树交叉验证结论"],
    ["LightGBM", "主模型，梯度提升树，输出特征重要性"],
    ["KNN", "不采用，高维特征距离失效且不可解释"],
], 7.15, 1.92, 5.4, col_w=[32, 68], size=11.5, row_h=0.50)
bullets(s, [
    ("主任务：二分类，预测评论的相对认可度", False),
    ("辅任务：回归，预测平滑有用率，作为稳健性校验", False),
    ("全部实验基于去重后的 19,156 条样本", False),
], l=7.17, t=4.72, w=5.4, size=12.5, gap=0.06)
page_num(s, 5)

# ============================================ P6 实验主结果与消融分析
s = prs.slides.add_slide(BLANK)
title_bar(s, "04  实验主结果与消融分析")
sub(s, 0.80, 1.52, 4.2, "三模型 AUC 对比")
table(s, [
    ["模型", "仅内容", "全特征"],
    ["逻辑回归", "0.587", "0.674"],
    ["随机森林", "0.623", "0.806"],
    ["LightGBM", "0.632", "0.819"],
], 0.80, 1.90, 4.15, col_w=[34, 33, 33], size=11.5, row_h=0.42)
_textbox(s, 0.80, 3.70, 4.15, 0.9,
         "规律\nLightGBM 优于 随机森林 优于 逻辑回归",
         size=12.5, color=SUB, line=1.32)
s.shapes.add_picture(os.path.join(FIG, "fig7_消融柱状图.png"),
                     Inches(5.30), Inches(1.62), height=Inches(3.35))
panel(s, 0.80, 5.35, 11.75, 1.05, "核心现象",
      "仅靠评论内容 AUC 为 0.632，加入产品与曝光特征后提升至 0.819，"
      "评论内容有解释力，但曝光环境带来的提升幅度更大", size=13.5, accent=True)
page_num(s, 6)

# ======================================== P7 数据泄漏（重点，含 fig6）
s = prs.slides.add_slide(BLANK)
title_bar(s, "05  关键发现：正文重复导致数据泄漏（重点）", key=True)
bullets(s, [
    ("现象：候选样本 39,094 条，唯一正文仅 19,156 条", True),
    ("同一条评论被错误挂载到多个产品下，最高重复 16 次", True),
    ("随机划分时同一段文本同时进入训练集与测试集，产生文本级泄漏", True),
], l=0.78, t=1.50, w=5.85, size=12.5, gap=0.02)
table(s, [
    ["数据版本与切分方式", "LR", "RF", "LGBM"],
    ["未去重  随机切分", "0.683", "0.955", "0.925"],
    ["未去重  产品级切分", "0.657", "0.947", "0.906"],
    ["去重后  随机切分", "0.674", "0.806", "0.819"],
], 0.78, 3.05, 5.85, col_w=[40, 20, 20, 20], size=11, row_h=0.42)
_textbox(s, 0.78, 4.82, 5.85, 0.35, "末行为主实验口径，前两行为未去重的虚高结果",
         size=10.5, color=SUB)
s.shapes.add_picture(os.path.join(FIG, "fig6_泄漏对照.png"),
                     Inches(7.00), Inches(1.55), width=Inches(5.55))
_textbox(s, 7.00, 3.60, 5.55, 0.4, "图为六种口径下的完整对照矩阵",
         size=10.5, color=SUB)
bullets(s, [
    ("逻辑回归几乎不受影响，随机森林虚高最严重，虚高来自树模型的记忆能力而非特征本身", True),
    ("处理方案：按正文去重，保留票数最多的评论，全部主实验使用去重样本", False),
], l=0.78, t=5.35, w=11.7, size=13.5, gap=0.04)
page_num(s, 7)

# ================================= P8 结果解读：业务发现与稳健性检验
s = prs.slides.add_slide(BLANK)
title_bar(s, "06  结果解读：业务发现与稳健性检验")
sub(s, 0.78, 1.52, 5.85, "业务核心发现")
bullets(s, [
    ("曝光偏差占主导：被多少人看到，对观测有用性的影响大于评论本身", True),
    ("与产品平均分相悖的评论更容易获得认可，用户重视多元观点", False),
    ("详实度正向作用稳定，情感特征贡献很小，理性客观评论更受认可", False),
    ("控制曝光后老评论认可度更低，评论存在时效性衰减", False),
], l=0.80, t=1.92, w=5.85, size=12.5, gap=0.06)
sub(s, 7.05, 1.52, 5.5, "稳健性验证")
bullets(s, [
    ("随机森林与 LightGBM 特征重要性高度一致，秩相关 1.000，结论不依赖单一算法", False),
    ("产品级分组切分性能小幅下降，不存在严重的产品泄漏", False),
    ("剔除产品层面混杂后内容特征解释力上升，产品差异会掩盖内容信号", False),
    ("产品内部检验中，各特征方向与全局结论保持一致", False),
], l=7.07, t=1.92, w=5.5, size=12.5, gap=0.06)
panel(s, 0.78, 5.15, 11.75, 1.25, "一句话概括",
      "不是内容不重要，是平台曝光放大了观测到的有用性差异。\n"
      "纯内容特征 AUC 为 0.632，产品内去均值后升至 0.762，产品差异确实会掩盖内容信号。",
      size=13, line=1.34)
page_num(s, 8)

# ============================================ P9 研究局限与拓展思路
s = prs.slides.add_slide(BLANK)
title_bar(s, "07  研究局限与拓展思路")
sub(s, 0.78, 1.52, 5.85, "研究局限性")
bullets(s, [
    ("样本选择偏差：仅 26.61% 评论有投票，无投票不等于内容差", True),
    ("用户投票不是客观真值，受马太效应、从众心理干扰", True),
    ("原始数据集存在正文重复的采集缺陷，已做去重处理", False),
    ("情感词典属于弱监督近似，特征存在多重共线性", False),
    ("数据为 2014 年，平台用户行为已经变迁，结论存在时效边界", False),
], l=0.80, t=1.92, w=5.85, size=12.5, gap=0.04)
sub(s, 7.05, 1.52, 5.5, "拓展思路")
table(s, [
    ["方案", "是否采用", "理由"],
    ["无监督学习", "不采用", "无法定义有用目标，仅可聚类"],
    ["图半监督", "不采用", "样本量大，内存开销过高"],
    ["自训练伪标签", "仅拓展", "高置信样本辅助训练，不作主实验"],
], 7.05, 1.92, 5.5, col_w=[32, 20, 48], size=11.5, row_h=0.55)
panel(s, 7.05, 4.55, 5.5, 1.85, "主线纪律",
      "以上拓展仅为探索方向，不纳入主实验结论。\n"
      "主实验严格只使用有投票的样本，26 万条无投票样本不参与建模、不补标签。",
      size=12.5, line=1.34)
page_num(s, 9)

# ================================================================== P10 总结
s = prs.slides.add_slide(BLANK)
title_bar(s, "08  总结")
bullets(s, [
    ("使用分层相对标签法，解决绝对阈值方案负样本消失的失效问题", True),
    ("排查识别正文重复带来的文本泄漏，去重后得到可靠实验结果", True),
    ("曝光偏差是最强影响因素，评论内容存在解释力，但贡献有限", True),
    ("模型受数据集固有局限，伪标签半监督可作为后续拓展方向", False),
], t=2.05, size=16, gap=0.18)
ln = s.shapes.add_shape(1, Inches(0.80), Inches(5.30), Inches(11.75), Inches(0.02))
ln.fill.solid(); ln.fill.fore_color.rgb = LINE; ln.line.fill.background()
_textbox(s, 0.80, 5.55, 11.7, 0.6,
         "最终主模型 LightGBM 全特征 AUC 0.819，样本 19,156 条独立评论",
         size=14, bold=True, color=ACCENT)
page_num(s, 10)

# ================================================================== P11 Q&A
s = prs.slides.add_slide(BLANK)
ln = s.shapes.add_shape(1, Inches(4.90), Inches(2.60), Inches(3.5), Inches(0.045))
ln.fill.solid(); ln.fill.fore_color.rgb = ACCENT; ln.line.fill.background()
_textbox(s, 3.00, 3.00, 7.35, 1.2, "Q & A",
         size=52, bold=True, align=PP_ALIGN.CENTER)
_textbox(s, 3.00, 4.35, 7.35, 0.8, "谢谢观看，敬请老师批评指正",
         size=20, color=SUB, align=PP_ALIGN.CENTER)
page_num(s, 11)

prs.save(OUT)
print("已保存:", OUT, "共", len(prs.slides._sldIdLst), "页")
