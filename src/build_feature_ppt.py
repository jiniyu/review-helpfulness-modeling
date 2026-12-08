# -*- coding: utf-8 -*-
"""照参考图风格，生成「特征工程总览 + 特征有效性分析」2 页 PPT。"""
import json, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE = "."
FIG = os.path.join(BASE, "figures")
OUT = os.path.join(BASE, "特征工程与有效性分析.pptx")
os.makedirs(FIG, exist_ok=True)

# ---------------------------------------------------------------- 配色（对照参考图）
NAVY   = RGBColor(0x1F, 0x3A, 0x5F)   # 文本详实度
TEAL   = RGBColor(0x13, 0x8D, 0x8B)   # 内容相关性
CRIM   = RGBColor(0xC0, 0x39, 0x2B)   # 情感
OLIVE  = RGBColor(0x6E, 0x8B, 0x3D)   # 评分行为
ORANGE = RGBColor(0xD9, 0x82, 0x2B)   # 产品&时序
CREAM  = RGBColor(0xFB, 0xF3, 0xE2)   # ⑤ 高亮底
LGRAY  = RGBColor(0xF1, 0xF3, 0xF5)   # 表头底
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x22, 0x2A, 0x33)
TEAL_T = RGBColor(0x13, 0x8D, 0x8B)
TEAL_L = RGBColor(0x5B, 0xC0, 0xBE)
OLIVE_T= RGBColor(0x6E, 0x8B, 0x3D)

DIM_COLOR = {
    "文本详实度": NAVY, "内容相关性": TEAL, "情感": CRIM,
    "评分行为": OLIVE, "产品&时序": ORANGE,
}

# ---------------------------------------------------------------- 各维度特征清单
CARDS = [
    ("①", "文本详实度", NAVY,
     "整体最有效 · info_density 排第 9 > 字数排第 11",
     [("info_density","实词数 ÷ 总词数，废话越少越高","连续型"),
      ("char_len","正文字符数 len(正文)","计数型"),
      ("word_len","jieba 分词后词数","计数型"),
      ("content_word_cnt","实词数（剔除介词/连词等虚词）","计数型"),
      ("avg_sent_len","词数 ÷ 句子数（平均句长）","连续型")]),

    ("②", "内容相关性", TEAL,
     "有用但非最强 · 受词典覆盖率限制",
     [("aspect_hit_cnt","命中产品维度词数（屏/电池/像素/做工…）","计数型"),
      ("concrete_word_cnt","命中具象现象词数（划痕/卡顿/漏光…）","计数型")]),

    ("③", "情感特征", CRIM,
     "五维最弱 · 情感极性几乎不预测有用性",
     [("sent_polarity","正/负强度净值 ÷ 情感词数（−1~1，带方向）","连续型"),
      ("sent_strength","强度累积（含程度副词加权、否定词翻转）","连续型"),
      ("sent_ambivalence","既夸又骂程度（越辩证越接近 1）","连续型")]),

    ("④", "评分行为", OLIVE,
     "内容层最强 · rating_dev 排第 6",
     [("rating_dev","星级 − 产品平均分（带方向）★内容最强","连续型"),
      ("rating_dev_abs","评分偏离绝对值","连续型"),
      ("star","评论者星级 1–5","计数型"),
      ("is_extreme_rating","是否 1 星或 5 星（极端评价）","二值型")]),

    ("⑤", "产品 & 时序上下文", ORANGE,
     "全局最强 · 重要性前 7 占 6 席，主导观测有用性",
     [("log_price","价格取对数（缺失用同产品众数填补）","连续型"),
      ("log_prod_review_cnt","产品评论数取对数（热度）","连续型"),
      ("prev_gap_days","同产品上一条评论间隔天数","连续型"),
      ("days_since_pub","距抓取日天数（新鲜度）","连续型"),
      ("prod_avg_star","产品平均得分","连续型")], True),
]

TYPE_COLOR = {"连续型": TEAL_T, "计数型": TEAL_L, "二值型": OLIVE_T}


def set_cell(cell, text, size, bold=False, color=DARK, font="Microsoft YaHei", align=PP_ALIGN.LEFT):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06); cell.margin_right = Inches(0.04)
    cell.margin_top = Inches(0.01); cell.margin_bottom = Inches(0.01)
    tf = cell.text_frame; tf.word_wrap = True
    tf.clear(); p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = color; r.font.name = font
    # 让 CJK 也用同字体
    rPr = r._r.get_or_add_rPr()
    ea = rPr.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}ea',
                         {'typeface': font}); rPr.append(ea)


def add_card(slide, left, top, width, num, title, bcolor, takeaway, rows, highlight=False):
    bar_h = Inches(0.30)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, bar_h)
    bar.fill.solid(); bar.fill.fore_color.rgb = bcolor; bar.line.fill.background()
    bar.shadow.inherit = False

    tb = slide.shapes.add_textbox(left + Inches(0.10), top, width - Inches(3.6), bar_h)
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; r = p.add_run(); r.text = f"{num} {title}"
    r.font.size = Pt(12); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Microsoft YaHei"

    tk = slide.shapes.add_textbox(left + width - Inches(3.55), top, Inches(3.45), bar_h)
    tf2 = tk.text_frame; tf2.word_wrap = True; tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
    p2 = tf2.paragraphs[0]; p2.alignment = PP_ALIGN.RIGHT
    r2 = p2.add_run(); r2.text = takeaway
    r2.font.size = Pt(8); r2.font.color.rgb = WHITE; r2.font.name = "Microsoft YaHei"

    ndata = len(rows)
    nrows = ndata + 1
    gf = slide.shapes.add_table(nrows, 3, left, top + bar_h, width, Inches(0.18 * nrows + 0.17 * ndata))
    table = gf.table
    table.columns[0].width = Inches(2.30)
    table.columns[1].width = Inches(8.00)
    table.columns[2].width = Inches(1.50)

    for j, h in enumerate(["特征", "怎么算", "类型"]):
        c = table.cell(0, j); c.fill.solid(); c.fill.fore_color.rgb = LGRAY
        set_cell(c, h, 9, bold=True, color=DARK)

    for i, (f, how, typ) in enumerate(rows, start=1):
        c0 = table.cell(i, 0); c1 = table.cell(i, 1); c2 = table.cell(i, 2)
        if highlight:
            for c in (c0, c1, c2):
                c.fill.solid(); c.fill.fore_color.rgb = CREAM
        else:
            for c in (c0, c1, c2):
                c.fill.solid(); c.fill.fore_color.rgb = WHITE
        set_cell(c0, f, 9, bold=True, color=bcolor, font="Courier New")
        set_cell(c1, how, 9, color=DARK, font="Microsoft YaHei")
        set_cell(c2, typ, 9, bold=True, color=TYPE_COLOR.get(typ, DARK),
                 font="Microsoft YaHei", align=PP_ALIGN.CENTER)
        table.rows[i].height = Inches(0.17)
    table.rows[0].height = Inches(0.18)
    return top + bar_h + Inches(0.18 + 0.17 * ndata) + Inches(0.07)


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # 标题
    t = slide.shapes.add_textbox(Inches(0.4), Inches(0.18), Inches(9.5), Inches(0.5))
    tf = t.text_frame; p = tf.paragraphs[0]; r = p.add_run()
    r.text = "特征工程总览：五大类 35 个特征"
    r.font.size = Pt(22); r.font.bold = True; r.font.color.rgb = NAVY; r.font.name = "Microsoft YaHei"

    s = slide.shapes.add_textbox(Inches(0.4), Inches(0.66), Inches(9.5), Inches(0.3))
    tf = s.text_frame; p = tf.paragraphs[0]; r = p.add_run()
    r.text = "基于 jieba 分词 + 词典标注 + 领域词典构建 ｜ 样本 n = 19,156（正文去重后）"
    r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x66,0x6E,0x76); r.font.name = "Microsoft YaHei"

    # 图例（右上）
    lx = 9.6
    for i, (lab, col) in enumerate([("连续型", TEAL_T), ("计数型", TEAL_L), ("二值型", OLIVE_T)]):
        bx = slide.shapes.add_textbox(Inches(lx + i * 1.25), Inches(0.30), Inches(1.2), Inches(0.35))
        tf = bx.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
        r1 = p.add_run(); r1.text = "● "; r1.font.size = Pt(11); r1.font.color.rgb = col; r1.font.name = "Microsoft YaHei"
        r2 = p.add_run(); r2.text = lab; r2.font.size = Pt(9); r2.font.color.rgb = DARK; r2.font.name = "Microsoft YaHei"

    # 五张卡片
    top = Inches(1.05); left = Inches(0.4); width = Inches(12.53)
    for c in CARDS:
        num, title, bcolor, take, rows = c[0], c[1], c[2], c[3], c[4]
        hl = c[5] if len(c) > 5 else False
        top = add_card(slide, left, top, width, num, title, bcolor, take, rows, highlight=hl)

    # 底部结论条
    fb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.4), Inches(6.86),
                                Inches(12.53), Inches(0.5))
    fb.fill.solid(); fb.fill.fore_color.rgb = NAVY; fb.line.fill.background(); fb.shadow.inherit = False
    tf = fb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("一句话结论：预测「有用性」的主力是产品曝光上下文（价格 / 热度 / 时间）与评分偏离均值；"
              "情感极性与绝对字数贡献最小 —— 反驳「写得多、夸得狠就有用」的直觉。")
    r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Microsoft YaHei"

    # ============================ 第 2 页：特征有效性分析 ============================
    slide2 = prs.slides.add_slide(blank)
    # 先画 matplotlib 图
    chart_path = make_chart()
    auc_c, auc_f = load_auc()

    t2 = slide2.shapes.add_textbox(Inches(0.4), Inches(0.18), Inches(12.5), Inches(0.5))
    tf = t2.text_frame; p = tf.paragraphs[0]; r = p.add_run()
    r.text = "特征有效性验证：上下文主导，情感最弱"
    r.font.size = Pt(22); r.font.bold = True; r.font.color.rgb = NAVY; r.font.name = "Microsoft YaHei"

    s2 = slide2.shapes.add_textbox(Inches(0.4), Inches(0.66), Inches(12.5), Inches(0.3))
    tf = s2.text_frame; p = tf.paragraphs[0]; r = p.add_run()
    r.text = f"LightGBM 全模型特征增益（gain）排名 ｜ 仅内容特征 AUC = {auc_c} → 内容+上下文 AUC = {auc_f}（+{round(auc_f-auc_c,3)}）"
    r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x66,0x6E,0x76); r.font.name = "Microsoft YaHei"

    # 图表（左）
    pic = slide2.shapes.add_picture(chart_path, Inches(0.4), Inches(1.15), height=Inches(5.7))

    # 右侧结论框
    rx = Inches(8.7); rw = Inches(4.2)
    bullets = [
        ("产品 & 时序上下文", ORANGE, "重要性前 7 名占 6 席（价格 / 热度 / 时间新鲜度），直接主导观测有用性。"),
        ("评分行为", OLIVE, "rating_dev（评分偏离均值，带方向）排第 6，是内容层最强信号。"),
        ("文本详实度", NAVY, "整体有效，但「信息密度」比「绝对字数」更管用（排第 9 > 第 11）。"),
        ("内容相关性", TEAL, "有用但非最强，受手工词典覆盖率限制。"),
        ("情感特征", CRIM, "五维最弱：情感极性几乎预测不了有用性。"),
    ]
    by = Inches(1.2)
    for lab, col, txt in bullets:
        box = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, rx, by, rw, Inches(0.92))
        box.fill.solid(); box.fill.fore_color.rgb = LGRAY; box.line.color.rgb = col; box.line.width = Pt(1.5)
        box.shadow.inherit = False
        tf = box.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.12); tf.margin_top = Inches(0.06)
        p = tf.paragraphs[0]; r = p.add_run(); r.text = lab
        r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = col; r.font.name = "Microsoft YaHei"
        p2 = tf.add_paragraph(); r2 = p2.add_run(); r2.text = txt
        r2.font.size = Pt(9); r2.font.color.rgb = DARK; r2.font.name = "Microsoft YaHei"
        by = by + Inches(1.02)

    # 底部稳健性条
    fb2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.4), Inches(6.95),
                                  Inches(12.53), Inches(0.42))
    fb2.fill.solid(); fb2.fill.fore_color.rgb = NAVY; fb2.line.fill.background(); fb2.shadow.inherit = False
    tf = fb2.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run()
    r.text = ("稳健性：随机森林与 LightGBM 的特征重要性排序 Spearman ρ = 1.0（Top10 交集 9/10）—— 上述「上下文主导」结论非单一算法产物。")
    r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = WHITE; r.font.name = "Microsoft YaHei"

    prs.save(OUT)
    print("saved ->", OUT)


def load_auc():
    m = json.load(open(os.path.join(BASE, "metrics.json"), encoding="utf-8"))
    c = m["分类结果"]["A_内容特征"]["metrics"]["LightGBM"]["AUC"]
    f = m["分类结果"]["B_内容+上下文"]["metrics"]["LightGBM"]["AUC"]
    return c, f


def make_chart():
    m = json.load(open(os.path.join(BASE, "metrics.json"), encoding="utf-8"))
    imp = m["特征重要性_全模型"]
    plt.rcParams["font.sans-serif"] = ["PingFang SC", "Arial Unicode MS", "Heiti TC"]
    plt.rcParams["axes.unicode_minus"] = False
    F2DIM = {}
    for grp, feats in {
        "文本详实度": ["char_len","sqrt_char_len","log_char_len","word_len","title_char_len","content_word_cnt","info_density","sent_cnt","avg_sent_len","digit_cnt","has_question","exclaim_cnt","title_body_overlap"],
        "内容相关性": ["aspect_hit_cnt","aspect_word_cnt","concrete_word_cnt"],
        "情感": ["sent_polarity","pos_word_cnt","neg_word_cnt","sent_strength","sent_ambivalence"],
        "评分行为": ["star","rating_dev","rating_dev_abs","is_extreme_rating"],
        "产品&时序": ["log_price","log_prod_review_cnt","prod_avg_star","review_rank_pct","prev_gap_days","days_since_pub","pub_year","pub_month","pub_quarter","is_weekend"],
    }.items():
        for f in feats: F2DIM[f] = grp
    CN = {
        "log_price":"价格(对数)","log_prod_review_cnt":"产品评论数(对数)","prev_gap_days":"同产品间隔天数",
        "days_since_pub":"距今天数","review_rank_pct":"产品内时序分位","rating_dev":"评分偏离(带方向)",
        "prod_avg_star":"产品平均分","star":"评论星级","info_density":"信息有效密度","avg_sent_len":"平均句长",
        "char_len":"正文字符数","content_word_cnt":"实词数","rating_dev_abs":"评分偏离(绝对值)",
        "title_char_len":"标题长度","word_len":"分词词数","sent_polarity":"情感极性","sent_strength":"情感强度",
        "aspect_hit_cnt":"维度命中数","concrete_word_cnt":"具象词数","exclaim_cnt":"感叹号数",
        "title_body_overlap":"标题正文重合","sent_cnt":"句子数","digit_cnt":"数字次数","sent_ambivalence":"情感矛盾度",
        "has_question":"是否含问号","is_extreme_rating":"极端评分","pos_word_cnt":"正面词数","neg_word_cnt":"负面词数",
        "pub_month":"发布月","pub_year":"发布年","pub_quarter":"发布季度","is_weekend":"是否周末",
    }
    items = sorted(imp.items(), key=lambda x: -x[1])[:16]
    labels = [CN.get(k, k) for k, _ in items][::-1]
    vals = [v for _, v in items][::-1]
    cols = ["#%02X%02X%02X" % tuple(DIM_COLOR[F2DIM.get(k, "文本详实度")]) for k, _ in items][::-1]

    fig, ax = plt.subplots(figsize=(7.6, 5.4), dpi=150)
    bars = ax.barh(labels, vals, color=cols, edgecolor="white")
    for b, v in zip(bars, vals):
        ax.text(v + max(vals)*0.01, b.get_y()+b.get_height()/2, f"{v:,.0f}",
                va="center", ha="left", fontsize=8, color="#333")
    ax.set_xlabel("特征增益 gain", fontsize=10)
    ax.set_title("Top16 特征重要性（按维度着色）", fontsize=12, color="#1F3A5F", fontweight="bold")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    # 图例
    from matplotlib.patches import Patch
    handles = [Patch(color="#%02X%02X%02X"%tuple(c), label=l) for l, c in DIM_COLOR.items()]
    ax.legend(handles=handles, fontsize=7.5, loc="lower right", frameon=False)
    plt.tight_layout()
    path = os.path.join(FIG, "fig_feature_gain.png")
    plt.savefig(path, bbox_inches="tight"); plt.close()
    return path


if __name__ == "__main__":
    build()
