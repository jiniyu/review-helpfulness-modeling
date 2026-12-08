# -*- coding: utf-8 -*-
"""特征清单表：35 个特征，三栏（特征名[英文+中文] / 怎么算 / 变量类型）。
分两页：第1页 内容层 25 个，第2页 上下文 10 个。"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE = "."
OUT = os.path.join(BASE, "特征清单_35个特征.pptx")

NAVY   = RGBColor(0x1F, 0x3A, 0x5F)
TEAL   = RGBColor(0x13, 0x8D, 0x8B)
CRIM   = RGBColor(0xC0, 0x39, 0x2B)
OLIVE  = RGBColor(0x6E, 0x8B, 0x3D)
ORANGE = RGBColor(0xD9, 0x82, 0x2B)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x22, 0x2A, 0x33)
LGRAY  = RGBColor(0xF1, 0xF3, 0xF5)
HEAD   = RGBColor(0x2B, 0x3A, 0x4A)

# 维度色 与 浅色底（用于特征名单元格底色，暗示分类）
DIM = {
    "文本详实度": (NAVY,   RGBColor(0xE8, 0xEE, 0xF5)),
    "内容相关性": (TEAL,   RGBColor(0xE3, 0xF2, 0xF1)),
    "情感":       (CRIM,   RGBColor(0xF7, 0xE6, 0xE3)),
    "评分行为":   (OLIVE,  RGBColor(0xEE, 0xF2, 0xE2)),
    "产品&时序":  (ORANGE, RGBColor(0xFB, 0xED, 0xE0)),
}
TYPE_COLOR = {"连续型": TEAL, "计数型": OLIVE, "二值型": CRIM}

# (维度, 英文, 中文, 怎么算, 类型标签)
FEATURES = [
    # ---------- ① 文本详实度 (13) ----------
    ("文本详实度","char_len","正文字符数","评价正文字符数 len(正文)","计数型"),
    ("文本详实度","sqrt_char_len","字符数(平方根)","字符数的平方根（缓解长度边际效应）","连续型"),
    ("文本详实度","log_char_len","字符数(对数)","字符数的对数","连续型"),
    ("文本详实度","word_len","分词词数","jieba 分词后总词数","计数型"),
    ("文本详实度","title_char_len","标题长度","标题字符数","计数型"),
    ("文本详实度","content_word_cnt","实词数","实词数（剔除介词/连词/助词等虚词）","计数型"),
    ("文本详实度","info_density","信息有效密度","实词数 ÷ 总词数（废话越少越高）","连续型"),
    ("文本详实度","sent_cnt","句子数","按 。！？； 等切分的句子数","计数型"),
    ("文本详实度","avg_sent_len","平均句长","总词数 ÷ 句子数","连续型"),
    ("文本详实度","digit_cnt","数字出现次数","全文数字字符数（如「5.5寸」「3小时」）","计数型"),
    ("文本详实度","has_question","是否含问号","正文是否含问号（咨询/质疑倾向）","二值型"),
    ("文本详实度","exclaim_cnt","感叹号数","正文感叹号个数（情绪强度代理）","计数型"),
    ("文本详实度","title_body_overlap","标题-正文重合度","标题词 ∩ 正文词 ÷ 标题词数","连续型"),
    # ---------- ② 内容相关性 (3) ----------
    ("内容相关性","aspect_hit_cnt","维度命中数","正文命中的产品维度词个数（屏幕/续航/做工/材质…）","计数型"),
    ("内容相关性","aspect_word_cnt","维度词频次","命中的产品维度词总出现次数","计数型"),
    ("内容相关性","concrete_word_cnt","具象描述词数","命中具象现象词个数（毛刺/卡顿/发热/漏光…）","计数型"),
    # ---------- ③ 情感 (5) ----------
    ("情感","sent_polarity","情感极性","正/负强度净值 ÷ 情感词数（−1~1，带方向）","连续型"),
    ("情感","pos_word_cnt","正面词数","命中正面情感词个数","计数型"),
    ("情感","neg_word_cnt","负面词数","命中负面情感词个数","计数型"),
    ("情感","sent_strength","情感强度","强度累积（含程度副词加权、否定词翻转）","连续型"),
    ("情感","sent_ambivalence","情感矛盾度","1 − |正−负|/(正+负)（既夸又骂→接近1）","连续型"),
    # ---------- ④ 评分行为 (4) ----------
    ("评分行为","star","评论星级","评论者打分（1–5）","计数型"),
    ("评分行为","rating_dev","评分偏离(带方向)","星级 − 产品平均分","连续型"),
    ("评分行为","rating_dev_abs","评分偏离(绝对值)","偏离均值的绝对值","连续型"),
    ("评分行为","is_extreme_rating","极端评分","是否 1 星或 5 星","二值型"),
    # ---------- ⑤ 产品&时序 (10) ----------
    ("产品&时序","log_price","价格(对数)","产品价格取对数（缺失用同产品众数填补）","连续型"),
    ("产品&时序","log_prod_review_cnt","产品评论数(对数)","该产品评论总数取对数（热度）","连续型"),
    ("产品&时序","prod_avg_star","产品平均分","产品平均得分","连续型"),
    ("产品&时序","review_rank_pct","产品内时序分位","本条评论在产品内时间排序分位","连续型"),
    ("产品&时序","prev_gap_days","同产品间隔天数","与上一条同产品评论间隔天数","连续型"),
    ("产品&时序","days_since_pub","评论距今天数","距数据抓取日的天数（新鲜度）","连续型"),
    ("产品&时序","pub_year","发布年","评论发布年份","计数型"),
    ("产品&时序","pub_month","发布月","评论发布月份","计数型"),
    ("产品&时序","pub_quarter","发布季度","评论发布季度","计数型"),
    ("产品&时序","is_weekend","是否周末发","发布日是否为周末","二值型"),
]

def set_run(r, text, size, bold=False, color=DARK, font="Microsoft YaHei"):
    r.text = text; r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = color; r.font.name = font
    rPr = r._r.get_or_add_rPr()
    ea = rPr.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}ea',
                         {'typeface': font}); rPr.append(ea)

def fill_cell(cell, color):
    cell.fill.solid(); cell.fill.fore_color.rgb = color

def build_table(slide, rows, top):
    n = len(rows)
    gf = slide.shapes.add_table(n + 1, 3, Inches(0.4), top, Inches(12.53), Inches(0.2 * (n + 1)))
    t = gf.table
    t.columns[0].width = Inches(3.05)
    t.columns[1].width = Inches(7.48)
    t.columns[2].width = Inches(2.00)

    # 表头
    hdr = [("特征名（英文 · 中文）", HEAD), ("怎么算", HEAD), ("变量类型", HEAD)]
    for j, (h, _) in enumerate(hdr):
        c = t.cell(0, j); fill_cell(c, HEAD)
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        c.margin_left = Inches(0.07); c.margin_right = Inches(0.05)
        p = c.text_frame.paragraphs[0]; set_run(p.add_run(), h, 10, bold=True, color=WHITE)
    t.rows[0].height = Inches(0.28)

    for i, (dim, en, zh, how, typ) in enumerate(rows, start=1):
        _, tint = DIM[dim]
        # 特征名：底色按维度浅色，英文加粗 + 中文
        c0 = t.cell(i, 0); fill_cell(c0, tint)
        c0.vertical_anchor = MSO_ANCHOR.MIDDLE
        c0.margin_left = Inches(0.08); c0.margin_top = Inches(0.01); c0.margin_bottom = Inches(0.01)
        p0 = c0.text_frame.paragraphs[0]
        set_run(p0.add_run(), en + "  ", 9, bold=True, color=DARK)
        set_run(p0.add_run(), zh, 9, bold=False, color=DARK)
        # 怎么算
        c1 = t.cell(i, 1); fill_cell(c1, WHITE)
        c1.vertical_anchor = MSO_ANCHOR.MIDDLE
        c1.margin_left = Inches(0.07); c1.margin_top = Inches(0.01); c1.margin_bottom = Inches(0.01)
        p1 = c1.text_frame.paragraphs[0]; p1.word_wrap = True
        set_run(p1.add_run(), how, 8.5, color=DARK)
        # 变量类型
        c2 = t.cell(i, 2); fill_cell(c2, WHITE)
        c2.vertical_anchor = MSO_ANCHOR.MIDDLE
        p2 = c2.text_frame.paragraphs[0]; p2.alignment = PP_ALIGN.CENTER
        set_run(p2.add_run(), typ, 8.5, bold=True, color=TYPE_COLOR.get(typ, DARK))
        t.rows[i].height = Inches(0.225)

def add_legend(slide):
    lx = 8.55
    for i, (lab, (col, _)) in enumerate(DIM.items()):
        bx = slide.shapes.add_textbox(Inches(lx + i * 1.0), Inches(0.30), Inches(1.0), Inches(0.3))
        tf = bx.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        r1 = p.add_run(); r1.text = "■ "; r1.font.size = Pt(9); r1.font.color.rgb = col; r1.font.name = "Microsoft YaHei"
        r2 = p.add_run(); r2.text = lab; r2.font.size = Pt(8); r2.font.color.rgb = DARK; r2.font.name = "Microsoft YaHei"

def title_block(slide, title, sub):
    t = slide.shapes.add_textbox(Inches(0.4), Inches(0.16), Inches(8.0), Inches(0.5))
    p = t.text_frame.paragraphs[0]; set_run(p.add_run(), title, 20, bold=True, color=NAVY)
    s = slide.shapes.add_textbox(Inches(0.4), Inches(0.64), Inches(12.0), Inches(0.3))
    p = s.text_frame.paragraphs[0]; set_run(p.add_run(), sub, 9.5, color=RGBColor(0x66,0x6E,0x76))

def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    content = FEATURES[:25]
    context = FEATURES[25:]

    # ---- 第 1 页：内容层 25 个 ----
    s1 = prs.slides.add_slide(blank)
    title_block(s1, "特征清单（一）：内容层特征 · 25 个",
                "①文本详实度 ②内容相关性 ③情感 ④评分行为 ｜ 基于 jieba 分词 + 词典标注 + 领域词典（n=19,156）")
    add_legend(s1)
    build_table(s1, content, Inches(1.05))
    _footer(s1, "共 35 个特征：内容层 25（文本13 + 相关性3 + 情感5 + 评分4）、上下文 10")

    # ---- 第 2 页：上下文 10 个 ----
    s2 = prs.slides.add_slide(blank)
    title_block(s2, "特征清单（二）：上下文特征 · 10 个",
                "⑤产品 & 时序上下文 ｜ 产品曝光偏差与时间信息（价格 / 热度 / 新鲜度 / 时序位置）")
    build_table(s2, context, Inches(1.05))
    _footer(s2, "共 35 个特征：内容层 25、上下文 10 ｜ 变量类型：连续型 / 计数型（离散）/ 二值型")

    prs.save(OUT)
    print("saved ->", OUT, " 总特征数 =", len(FEATURES))

def _footer(slide, text):
    fb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.4), Inches(6.92),
                                Inches(12.53), Inches(0.42))
    fb.fill.solid(); fb.fill.fore_color.rgb = NAVY; fb.line.fill.background(); fb.shadow.inherit = False
    tf = fb.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    set_run(p.add_run(), text, 9.5, bold=True, color=WHITE)

if __name__ == "__main__":
    build()
