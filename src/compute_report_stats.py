# -*- coding: utf-8 -*-
"""补齐实验报告所需的统计：单变量AUC、精确漏斗、表1中间列、产品内相关、散点数据。
输出 report_data2.json，供重写报告与绘图使用。"""
import json, os, time, warnings
import numpy as np
import pandas as pd
warnings.filterwarnings("ignore")
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from sklearn.metrics import roc_auc_score
from lightgbm import LGBMClassifier
from scipy.stats import spearmanr

from review_helpfulness import (load_raw, build_label, CONTENT_FEATURES,
                                CONTEXT_FEATURES, RANDOM_SEED)

BASE = "."
FIG = os.path.join(BASE, "figures")
CACHE = os.path.join(BASE, "cache")
os.makedirs(FIG, exist_ok=True)
plt.rcParams["font.sans-serif"] = ["PingFang SC", "Arial Unicode MS", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False
C_DIM = {"文本详实度": "#1f4e79", "内容相关性": "#138d8b",
         "情感特征": "#c0392b", "评分行为": "#2e7d32", "产品&时序": "#d9822b"}
DIM_OF = {**{f: "文本详实度" for f in CONTENT_FEATURES[:13]},
          **{f: "内容相关性" for f in CONTENT_FEATURES[13:16]},
          **{f: "情感特征" for f in CONTENT_FEATURES[16:21]},
          **{f: "评分行为" for f in CONTENT_FEATURES[21:25]},
          **{f: "产品&时序" for f in CONTEXT_FEATURES}}
ALL = CONTENT_FEATURES + CONTEXT_FEATURES

t0 = time.time()
# ---------- 1. 精确漏斗（从原始数据复算，验证口径） ----------
raw = load_raw()
v = raw["有用人数"].astype(str).str.replace(",", "", regex=False).str.extract(r"^(\d+)/(\d+)")
xu = pd.to_numeric(v[0], errors="coerce")
yv = pd.to_numeric(v[1], errors="coerce")
valid = yv.notna() & (yv > 0)
total_all = int(len(raw))
n_voted = int(valid.sum())
voted_raw = raw[valid].copy()
voted_raw["_y"] = yv[valid]
n_ge2 = int((voted_raw["_y"] >= 2).sum())
# 标签复算以得 39094 与正类率（build_label 已含标签，无需特征）
voted, _ = build_label(raw)
cand0 = voted[voted["_keep"]].copy()                     # 39,094 去重前候选
pos_cand = float(cand0["label"].mean())
funnel = {"total": total_all, "voted": n_voted, "ge2": n_ge2,
          "cand": int(len(cand0)), "gold": 19156,
          "pos_rate_cand": round(pos_cand, 4), "pos_rate_gold": 0.4632}
print(f"[{time.time()-t0:.0f}s] funnel:", funnel)

# ---------- 2. 标签动机表1：直接复用已验证的 report_data.json（p=0.8353） ----------
rd0 = json.load(open(os.path.join(BASE, "report_data.json"), encoding="utf-8"))
lm = rd0["label_motivation"]
Ks = [1, 2, 5, 10, 20, 50]
tbl1 = []
for K in Ks:
    neg = lm["neg_rate_by_K"][str(K)]; pos = lm["pos_rate_by_K"][str(K)]
    tbl1.append({"K": K, "neg": round(neg*100, 2), "pos": round(pos*100, 2),
                 "mid": round((1-neg-pos)*100, 2)})
print("表1:", tbl1)

# ---------- 3. 单变量 AUC（35特征）：直接读取已含特征的金标缓存 ----------
gold = pd.read_pickle(os.path.join(CACHE, "voted_feat.pkl"))
cand = pd.read_pickle(os.path.join(CACHE, "cand_feat.pkl"))
Y = gold["label"].astype(int).values
single_auc = {}
for f in ALL:
    col = pd.to_numeric(gold[f], errors="coerce").replace([np.inf, -np.inf], np.nan).values
    mask = ~np.isnan(col)
    if mask.sum() < 50 or np.unique(col[mask]).size < 2:
        single_auc[f] = None; continue
    X = col[mask].reshape(-1, 1)
    y = Y[mask]
    try:
        m = LGBMClassifier(n_estimators=120, num_leaves=7, learning_rate=0.05,
                           random_state=RANDOM_SEED, n_jobs=4, verbose=-1)
        m.fit(X, y)
        auc = roc_auc_score(y, m.predict_proba(X)[:, 1])
    except Exception:
        auc = None
    single_auc[f] = None if auc is None else round(float(auc), 4)
print("单变量AUC示例:", {k: single_auc[k] for k in list(single_auc)[:6]})

# ---------- 4. 产品内相关（曝光偏差证据） ----------
def within_corr(feat, label="label"):
    gs = gold.groupby("Product_ID")
    rhos = []
    for _, g in gs:
        if g[feat].nunique() < 2 or g[label].nunique() < 2:
            continue
        r, _ = spearmanr(g[feat], g[label])
        if not np.isnan(r):
            rhos.append(r)
    return float(np.nanmean(rhos)) if rhos else float("nan")
within = {f: (round(within_corr(f), 3) if not np.isnan(within_corr(f)) else None) for f in
          ["days_since_pub", "log_price", "log_prod_review_cnt", "rating_dev", "prev_gap_days"]}
print("产品内相关:", within)

# ---------- 5. 绘图：图A 单变量AUC条形 ----------
order = sorted([f for f in ALL if single_auc[f] is not None],
               key=lambda f: single_auc[f])
vals = [single_auc[f] for f in order]
cols = [C_DIM[DIM_OF[f]] for f in order]
fig, ax = plt.subplots(figsize=(9, 6.2))
y_pos = np.arange(len(order))
ax.barh(y_pos, vals, color=cols)
ax.axvline(0.5, color="gray", ls="--", lw=1.2)
ax.set_yticks(y_pos); ax.set_yticklabels(order, fontsize=7.5)
ax.set_xlabel("单变量 AUC（仅用该特征训练 LightGBM）")
ax.set_title("图A  35个特征的单变量判别力：没有任何单一特征能单独决定 y\n"
             "（虚线为 0.5 随机；上下文特征略高但最大也有限）", fontsize=11, fontweight="bold")
ax.set_xlim(0.45, max(vals)*1.05)
for i, vv in enumerate(vals):
    ax.text(vv+0.002, i, f"{vv:.3f}", va="center", fontsize=6.5)
# 图例
from matplotlib.patches import Patch
leg = [Patch(color=C_DIM[k], label=k) for k in C_DIM]
ax.legend(handles=leg, fontsize=7, loc="lower right")
fig.tight_layout()
fig.savefig(os.path.join(FIG, "report_figA_single_auc.png"), dpi=150); plt.close(fig)
print("saved report_figA_single_auc.png")

# ---------- 6. 绘图：图C |ρ| vs 联合增益 散点 ----------
m = json.load(open(os.path.join(BASE, "metrics.json"), encoding="utf-8"))
gain = m["特征重要性_全模型"]
rd = json.load(open(os.path.join(BASE, "report_data.json"), encoding="utf-8"))
rho = rd["feat_y"]
xs, ys, cs, labs = [], [], [], []
for f in ALL:
    if f in rho and f in gain and single_auc[f] is not None:
        xs.append(abs(rho[f]["rho"])); ys.append(gain[f]); cs.append(C_DIM[DIM_OF[f]]); labs.append(f)
fig, ax = plt.subplots(figsize=(7.5, 5.2))
ax.scatter(xs, ys, c=cs, s=55, edgecolor="white", linewidth=0.6, zorder=3)
for f, xx, yy in zip(labs, xs, ys):
    ax.annotate(f, (xx, yy), fontsize=6.5, xytext=(3, 3), textcoords="offset points")
ax.set_xlabel("单变量 |Spearman ρ|（特征与 y 的相关）")
ax.set_ylabel("联合模型特征增益 gain（LightGBM）")
ax.set_title("图C  单变量相关弱 ≠ 联合无效\n上下文信号分散在多个弱相关特征中，联合后 AUC 跃升",
             fontsize=11, fontweight="bold")
ax.grid(alpha=0.25)
# 图例
ax.legend(handles=leg, fontsize=7, loc="upper left")
fig.tight_layout()
fig.savefig(os.path.join(FIG, "report_figC_rho_gain.png"), dpi=150); plt.close(fig)
print("saved report_figC_rho_gain.png")

# ---------- 7. 重制 图B：分桶正类率（y轴改“正类率”） ----------
def feat_y_summary(s, feat):
    col = s[feat].astype(float); y = s["label"].astype(int)
    d = pd.DataFrame({"c": col, "y": y}).replace([np.inf, -np.inf], np.nan).dropna()
    cvals = d["c"].dropna(); is_int = len(cvals) > 0 and bool(np.allclose(cvals % 1, 0))
    uniq = d["c"].nunique()
    if is_int and uniq <= 25:
        vals_ = sorted(d["c"].unique())
        if len(vals_) > 8:
            head = vals_[:7]; tail = f">={int(head[-1])+1}"
            d["b"] = d["c"].apply(lambda v: str(int(v)) if v in head else tail)
            order_ = [str(int(v)) for v in head] + [tail]
        else:
            d["b"] = d["c"].astype(int).astype(str); order_ = [str(int(v)) for v in vals_]
        g = d.groupby("b")["y"].agg(["mean", "count"]).reindex(order_)
    else:
        try: b = pd.qcut(d["c"], 8, duplicates="drop")
        except Exception: b = pd.cut(d["c"], 8)
        g = d.groupby(b)["y"].agg(["mean", "count"]); order_ = [f"Q{i+1}" for i in range(len(g))]
    rho_ = d["c"].corr(d["y"], method="spearman")
    return list(g.index), g["mean"].values, (0.0 if pd.isna(rho_) else float(rho_)), int(d.shape[0])

def plot_grid(s, items, nrow, ncol, title, fname, base_rate):
    fig, axes = plt.subplots(nrow, ncol, figsize=(ncol*4.0, nrow*3.0))
    axes = np.atleast_1d(axes).ravel()
    for ax, (feat, concl) in zip(axes, items):
        xs, means, rho_, n = feat_y_summary(s, feat)
        dim = DIM_OF.get(feat, "文本详实度"); color = C_DIM[dim]
        ax.plot(range(len(means)), means, "o-", color=color, lw=2, ms=5)
        ax.axhline(base_rate, color="gray", ls="--", lw=1)
        ax.set_xticks(range(len(xs))); ax.set_xticklabels(xs, fontsize=7)
        ax.set_ylim(0, max(1.0, means.max()*1.15))
        ax.set_ylabel("正类率", fontsize=8)
        ax.set_title(f"{concl}\n(ρ={rho_:+.2f})", fontsize=8.5, color=color)
        ax.tick_params(labelsize=7); ax.grid(alpha=0.25)
    for ax in axes[len(items):]: ax.axis("off")
    fig.suptitle(title, fontsize=12, fontweight="bold")
    fig.tight_layout(rect=[0, 0, 1, 0.95])
    fig.savefig(os.path.join(FIG, fname), dpi=150); plt.close(fig)
    print("saved", fname)

base_rate = 0.4632
content_items = [("char_len","字数越长，正类率越高"),("info_density","信息密度与正类率弱相关"),
    ("aspect_hit_cnt","提到越多产品维度，正类率越高"),("concrete_word_cnt","具象现象词越多越有用"),
    ("sent_polarity","情感极性几乎不影响正类率"),("sent_strength","情感强度与正类率弱相关"),
    ("rating_dev","评分偏离越大越有用(带方向)"),("star","极端星级更易被判定有用")]
plot_grid(gold, content_items, 2, 4, "图B-1  特征与标签 y（内容层）：分桶后的正类率",
          "report_eda_content.png", base_rate)
ctx_items = [("log_price","价格越高，正类率略升(弱正)"),("log_prod_review_cnt","产品评论越多，单条相对正类率略降"),
    ("prod_avg_star","产品均分与正类率弱负相关"),("review_rank_pct","越晚发的评论，相对正类率略高"),
    ("days_since_pub","越老的评论，相对正类率越高"),("prev_gap_days","与上一条间隔越久，正类率越高")]
plot_grid(gold, ctx_items, 2, 3, "图B-2  特征与标签 y（产品&时序上下文）：分桶后的正类率",
          "report_eda_context.png", base_rate)

# ---------- 8. 落盘 ----------
out = {"funnel": funnel, "table1": tbl1, "p_global": lm["p_global"],
       "single_auc": single_auc, "within_corr": within,
       "content_single_mean": round(float(np.nanmean([single_auc[f] for f in CONTENT_FEATURES])), 4),
       "context_single_mean": round(float(np.nanmean([single_auc[f] for f in CONTEXT_FEATURES])), 4)}
json.dump(out, open(os.path.join(BASE, "report_data2.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=2)
print(f"[{time.time()-t0:.0f}s] done -> report_data2.json")
print("内容层单变量AUC均值", out["content_single_mean"], " 上下文层", out["context_single_mean"])
