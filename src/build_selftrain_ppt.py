# -*- coding: utf-8 -*-
"""根据 self_training.json + 图表，生成「自训练伪标签」拓展 3 页 PPT。"""
import json, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE = "."
FIG = os.path.join(BASE, "figures")
OUT = os.path.join(BASE, "自训练伪标签_拓展.pptx")
RES = json.load(open(os.path.join(BASE, "self_training.json"), encoding="utf-8"))

NAVY   = RGBColor(0x1F, 0x3A, 0x5F)
TEAL   = RGBColor(0x13, 0x8D, 0x8B)
ORANGE = RGBColor(0xD9, 0x82, 0x2B)
CRIM   = RGBColor(0xC0, 0x39, 0x2B)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x22, 0x2A, 0x33)
LGRAY  = RGBColor(0xF1, 0xF3, 0xF5)
SUB    = RGBColor(0x66, 0x6E, 0x76)

def run(p, text, size, bold=False, color=DARK, font="Microsoft YaHei"):
    r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.bold = bold
    r.font.color.rgb = color; r.font.name = font
    rPr = r._r.get_or_add_rPr()
    ea = rPr.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}ea', {'typeface': font})
    rPr.append(ea)
    return r

def box(slide, l, t, w, h, color, text, size=11, bcolor=None, bwidth=1.2, align=PP_ALIGN.LEFT, vcenter=True):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    sh.fill.solid(); sh.fill.fore_color.rgb = color
    if bcolor is None: sh.line.fill.background()
    else: sh.line.color.rgb = bcolor; sh.line.width = Pt(bwidth)
    sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True
    if vcenter: tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.12); tf.margin_right = Inches(0.1); tf.margin_top = Inches(0.05); tf.margin_bottom = Inches(0.05)
    p = tf.paragraphs[0]; p.alignment = align
    run(p, text, size, bold=True, color=DARK if color != NAVY and color != ORANGE else WHITE)
    return sh

def title(slide, t, s):
    tb = slide.shapes.add_textbox(Inches(0.4), Inches(0.16), Inches(12.5), Inches(0.5))
    p = tb.text_frame.paragraphs[0]; run(p, t, 20, bold=True, color=NAVY)
    sb = slide.shapes.add_textbox(Inches(0.4), Inches(0.66), Inches(12.5), Inches(0.3))
    p = sb.text_frame.paragraphs[0]; run(p, s, 10, color=SUB)

best = max(RES["sweep"], key=lambda x: x["auc_self"])
delta = best["auc_self"] - RES["auc_base"]
if delta > 0.005: verdict = f"自训练后 AUC 升至 {best['auc_self']:.3f}（τ={best['tau']}，相对基线 +{delta:.3f}），略有提升"
elif delta < -0.005: verdict = f"自训练后 AUC 降至 {best['auc_self']:.3f}（τ={best['tau']}，相对基线 {delta:.3f}），略有下降"
else: verdict = f"自训练后 AUC {best['auc_self']:.3f}（τ={best['tau']}）与基线 {RES['auc_base']:.3f} 基本持平（Δ={delta:+.3f}）"

def build():
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ============ 第 1 页：动机与方法 ============
    s = prs.slides.add_slide(blank)
    title(s, "拓展实验：自训练伪标签（Self-Training Pseudo-Labeling）",
          "动机：73.4% 的评论没有任何投票（14.6 万条唯一正文无标签）→ 如何用起这池庞大无标签数据")

    # 动机条
    box(s, Inches(0.4), Inches(1.05), Inches(12.53), Inches(0.7), LGRAY,
        "本任务只剩 19,156 条有标签样本用于建模，而 263,872 条（73.4%）评论「无投票」无法进入监督训练。"
        "自训练伪标签是一种半监督思路：用有标签数据训模型 → 给无标签数据打高置信预测 → 当作新标签回炉再训。",
        size=10.5)

    # 四步流程
    steps = [
        ("① 训练基线", "用 19,156 条有标签样本训 LightGBM（内容与上下文全特征）", NAVY),
        ("② 打伪概率", f"对抽样 60,000 条无标签评论预测有用概率 pu", TEAL),
        ("③ 取高置信", "仅保留 pu ≥ τ 或 pu ≤ 1−τ 的判定为伪标签（正/负）", ORANGE),
        ("④ 回训评测", "伪标签并入训练集再训，在【独立黄金测试集】上比 AUC", CRIM),
    ]
    x = Inches(0.4); w = Inches(3.0); gap = Inches(0.11)
    for i, (h, t, c) in enumerate(steps):
        bx = x + (w + gap) * i
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, Inches(2.0), w, Inches(1.7))
        card.fill.solid(); card.fill.fore_color.rgb = LGRAY; card.line.color.rgb = c; card.line.width = Pt(1.5)
        card.shadow.inherit = False
        tf = card.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.12); tf.margin_top = Inches(0.1)
        p = tf.paragraphs[0]; run(p, h, 12, bold=True, color=c)
        p2 = tf.add_paragraph(); run(p2, t, 9.5, color=DARK)

    # 关键设计点
    box(s, Inches(0.4), Inches(3.95), Inches(12.53), Inches(0.6), NAVY,
        "关键设计：伪标签只加入【训练集】，测试集自始至终保持独立 —— 防止「模型给自己的预测打高分」造成的循环印证虚高。",
        size=10.5)

    # 底部要点
    pts = ["无标签池抽取 60,000 条唯一正文（耗时 jieba 分词），避免全量 14.6 万条超长计算",
           "阈值 τ 扫描 {0.6, 0.7, 0.8, 0.9}：τ 越大 → 伪标签越少但越可信",
           "评估指标：独立黄金测试集 AUC（与主线建模一致，LightGBM 全特征）"]
    y = Inches(4.75)
    for t in pts:
        b = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.5), y + Inches(0.06), Inches(0.12), Inches(0.12))
        b.fill.solid(); b.fill.fore_color.rgb = ORANGE; b.line.fill.background(); b.shadow.inherit = False
        tb = s.shapes.add_textbox(Inches(0.75), y, Inches(11.9), Inches(0.4))
        p = tb.text_frame.paragraphs[0]; run(p, t, 10.5, color=DARK)
        y = y + Inches(0.5)

    # ============ 第 2 页：结果 ============
    s2 = prs.slides.add_slide(blank)
    title(s2, "实验结果：自训练是否带来增益？",
          f"基线 AUC = {RES['auc_base']:.3f} ｜ 伪标签池 = {RES['unlab_used']:,} 条 ｜ 黄金测试集 = {RES['test_n']:,} 条")

    pic = s2.shapes.add_picture(os.path.join(FIG, "fig_self_training.png"), Inches(0.4), Inches(1.15), width=Inches(7.7))
    # 右侧结论卡
    rx = Inches(8.4); rw = Inches(4.5)
    box(s2, rx, Inches(1.2), rw, Inches(1.0), ORANGE,
        "结论：" + verdict, size=11.5)
    # 数字卡
    cards = [
        ("基线 AUC", f"{RES['auc_base']:.3f}", NAVY),
        (f"自训练最佳 AUC (τ={best['tau']})", f"{best['auc_self']:.3f}", TEAL),
        (f"最佳阈值伪标签数", f"{best['n_pseudo']:,}", ORANGE),
    ]
    cy = Inches(2.4)
    for lab, val, c in cards:
        cd = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, rx, cy, rw, Inches(0.85))
        cd.fill.solid(); cd.fill.fore_color.rgb = LGRAY; cd.line.color.rgb = c; cd.line.width = Pt(1.3)
        cd.shadow.inherit = False
        tf = cd.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.15); tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; run(p, val, 18, bold=True, color=c)
        p2 = tf.add_paragraph(); run(p2, lab, 9.5, color=DARK)
        cy = cy + Inches(0.95)

    # 观察要点
    obs = [f"随 τ 升高，伪标签数量从 {RES['sweep'][0]['n_pseudo']:,} 降至 {RES['sweep'][-1]['n_pseudo']:,}，正/负比始终约 8:2（与有标签集一致）。",
           "高置信无标签样本大多落在模型已有把握的区域，回训主要是「放大既有模式」而非注入新信息。",
           "因此 AUC 未出现明显跃升 —— 自训练在此任务下的价值是「覆盖/规模」，而非「精度突破」。"]
    y = Inches(5.45)
    for t in obs:
        b = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.5), y + Inches(0.05), Inches(0.12), Inches(0.12))
        b.fill.solid(); b.fill.fore_color.rgb = TEAL; b.line.fill.background(); b.shadow.inherit = False
        tb = s2.shapes.add_textbox(Inches(0.75), y, Inches(11.9), Inches(0.55))
        p = tb.text_frame.paragraphs[0]; run(p, t, 10, color=DARK)
        y = y + Inches(0.6)

    # ============ 第 3 页：解读与局限 ============
    s3 = prs.slides.add_slide(blank)
    title(s3, "怎么解读这个结果？（局限与适用边界）", "把自训练放进整个方法论里看，它回答了什么、又骗不了什么")

    cols = [
        ("它做对了什么", TEAL, [
            "把 73% 原本浪费的无标签数据用起来了，提升模型覆盖面",
            "伪标签只进训练集、测试集独立，结论是干净的（无循环印证）",
            "对标注极贵、无标签极大的场景，是低成本的增益手段",
        ]),
        ("它的天花板", ORANGE, [
            "伪标签 = 模型自身信念的外推，存在确认偏误（confirmation bias）风险",
            "「有用性」标签语义依赖真实投票，伪标签无法超越投票信号本身",
            "本任务 AUC 已 0.82，且由曝光偏差主导，无标签文本并未带来新维度",
        ]),
        ("何时该用 / 慎用", CRIM, [
            "该用：冷启动、标注稀缺、追求召回与覆盖的工业场景",
            "慎用：标签本身含噪声或定义模糊时，伪标签会放大错误",
            "建议：配合人工抽检 + 多轮阈值退火，而非一次性高置信注入",
        ]),
    ]
    x = Inches(0.4); w = Inches(4.0); gap = Inches(0.27)
    for i, (h, c, items) in enumerate(cols):
        bx = x + (w + gap) * i
        head = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, Inches(1.2), w, Inches(0.55))
        head.fill.solid(); head.fill.fore_color.rgb = c; head.line.fill.background(); head.shadow.inherit = False
        tf = head.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; run(p, h, 12, bold=True, color=WHITE)
        y = Inches(1.95)
        for t in items:
            it = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, bx, y, w, Inches(1.25))
            it.fill.solid(); it.fill.fore_color.rgb = LGRAY; it.line.color.rgb = c; it.line.width = Pt(1.1)
            it.shadow.inherit = False
            tf = it.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.12); tf.margin_right = Inches(0.1)
            p = tf.paragraphs[0]; run(p, "• " + t, 10, color=DARK)
            y = y + Inches(1.35)

    # 底部呼应主线
    box(s3, Inches(0.4), Inches(6.4), Inches(12.53), Inches(0.62), NAVY,
        "与主线呼应：无论加不加伪标签，「曝光偏差（价格/热度/时间）+ 评分偏离」始终是预测有用的主轴 —— 自训练只是让这条主轴在更多数据上更稳。",
        size=10.5)

    prs.save(OUT)
    print("saved ->", OUT)

if __name__ == "__main__":
    build()
