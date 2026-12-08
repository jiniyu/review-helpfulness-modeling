# -*- coding: utf-8 -*-
"""为实验报告生成「特征↔标签y」关联与证据图。
核心目标：把"35个特征与判别目标y之间的关系"用图直接呈现（现象证据），
并补上「标签动机(绝对阈值失效)」「数据泄漏现象」两张证据图。
所有子图自带现象结论标题，图本身就是观点证据。
"""
import json, os, time
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from review_helpfulness import (load_raw, build_label, build_features,
                                CONTENT_FEATURES, CONTEXT_FEATURES, RANDOM_SEED)

BASE = "."
FIG = os.path.join(BASE, "figures")
CACHE = os.path.join(BASE, "cache")
os.makedirs(CACHE, exist_ok=True)
VOTED_PKL = os.path.join(CACHE, "voted_feat.pkl")
OUT_JSON = os.path.join(BASE, "report_data.json")

# 中文字体
plt.rcParams["font.sans-serif"] = ["PingFang SC", "Arial Unicode MS", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False

# 5 类配色（与 PPT 一致）
C_DIM = {"文本详实度": "#1f4e79", "内容相关性": "#138d8b",
         "情感特征": "#c0392b", "评分行为": "#2e7d32",
         "产品&时序": "#d9822b"}
DIM_OF = {**{f: "文本详实度" for f in CONTENT_FEATURES[:13]},
          **{f: "内容相关性" for f in CONTENT_FEATURES[13:16]},
          **{f: "情感特征" for f in CONTENT_FEATURES[16:21]},
          **{f: "评分行为" for f in CONTENT_FEATURES[21:25]},
          **{f: "产品&时序" for f in CONTEXT_FEATURES}}


def build_gold():
    if os.path.exists(VOTED_PKL):
        gold = pd.read_pickle(VOTED_PKL)
        cand = pd.read_pickle(VOTED_PKL.replace("voted_feat", "cand_feat"))
        print("load cached")
    else:
        df = load_raw()
        voted, _ = build_label(df)
        voted = build_features(voted)
        cand = voted[voted["_keep"]].copy()              # 去重前候选（含重复正文）
        gold = cand.sort_values("total_vote", ascending=False)\
                   .drop_duplicates("评价正文", keep="first").copy()  # 去重后
        cand.to_pickle(VOTED_PKL.replace("voted_feat", "cand_feat"))
        gold.to_pickle(VOTED_PKL)
        print(f"built gold={len(gold)} cand={len(cand)}")
    return gold, cand


def feat_y_summary(s, feat):
    """返回 (x标签, 每桶y均值, spearman rho, 每桶样本数)。
    整数计数型按值分组(合并尾部)，连续型按分位数分8桶。"""
    col = s[feat].astype(float)
    y = s["label"].astype(int)
    d = pd.DataFrame({"c": col, "y": y}).replace([np.inf, -np.inf], np.nan).dropna()
    cvals = d["c"].dropna()
    is_int = len(cvals) > 0 and bool(np.allclose(cvals % 1, 0))
    uniq = d["c"].nunique()
    if is_int and uniq <= 25:
        vals = sorted(d["c"].unique())
        if len(vals) > 8:
            head = vals[:7]
            tail_label = f">={int(head[-1])+1}"
            d["b"] = d["c"].apply(lambda v: str(int(v)) if v in head else tail_label)
            order = [str(int(v)) for v in head] + [tail_label]
        else:
            d["b"] = d["c"].astype(int).astype(str)
            order = [str(int(v)) for v in vals]
        g = d.groupby("b")["y"].agg(["mean", "count"]).reindex(order)
        xs = list(g.index)
        means = g["mean"].values
    else:
        try:
            b = pd.qcut(d["c"], 8, duplicates="drop")
        except Exception:
            b = pd.cut(d["c"], 8)
        g = d.groupby(b)["y"].agg(["mean", "count"])
        xs = [f"Q{i+1}" for i in range(len(g))]
        means = g["mean"].values
    rho = d["c"].corr(d["y"], method="spearman")
    return xs, means, (0.0 if pd.isna(rho) else float(rho)), int(d.shape[0])


def plot_grid(s, items, nrow, ncol, title, fname, base_rate):
    """items: [(feat, concl)]；每子图标题含现象结论"""
    fig, axes = plt.subplots(nrow, ncol, figsize=(ncol*4.0, nrow*3.0))
    axes = np.atleast_1d(axes).ravel()
    for ax, (feat, concl) in zip(axes, items):
        xs, means, rho, n = feat_y_summary(s, feat)
        dim = DIM_OF.get(feat, "文本详实度")
        color = C_DIM[dim]
        ax.plot(range(len(means)), means, "o-", color=color, lw=2, ms=5)
        ax.axhline(base_rate, color="gray", ls="--", lw=1)
        ax.set_xticks(range(len(xs)))
        ax.set_xticklabels(xs, fontsize=7)
        ax.set_ylim(0, max(1.0, means.max()*1.15))
        ax.set_title(f"{concl}\n(Spearman ρ={rho:+.2f})", fontsize=8.5, color=color)
        ax.tick_params(labelsize=7)
        ax.grid(alpha=0.25)
    for ax in axes[len(items):]:
        ax.axis("off")
    fig.suptitle(title, fontsize=12, fontweight="bold")
    fig.tight_layout(rect=[0, 0, 1, 0.95])
    fig.savefig(os.path.join(FIG, fname), dpi=150)
    plt.close(fig)
    print("saved", fname)


def main():
    t0 = time.time()
    gold, cand = build_gold()
    Y = gold["label"].astype(int)
    base_rate = float(Y.mean())
    print(f"[{time.time()-t0:.0f}s] base_rate(y=1)={base_rate:.3f}")

    stats = {"base_rate": base_rate, "n_gold": int(len(gold)),
             "n_cand": int(len(cand)), "feat_y": {}}

    # ============ 图C：内容层 4类×2 ============
    content_items = [
        ("char_len", "字数越长，有用率越高"),
        ("info_density", "信息密度与有用率弱相关"),
        ("aspect_hit_cnt", "提到越多产品维度，越有用"),
        ("concrete_word_cnt", "具象现象词越多越有用"),
        ("sent_polarity", "情感极性几乎不影响有用率"),
        ("sent_strength", "情感强度与有用率弱相关"),
        ("rating_dev", "评分偏离越大越有用(带方向)"),
        ("star", "极端星级更易被判定有用"),
    ]
    plot_grid(gold, content_items, 2, 4,
              "特征与标签y（内容层）：单变量边际关联",
              "report_eda_content.png", base_rate)
    for f, _ in content_items:
        xs, m, rho, n = feat_y_summary(gold, f)
        stats["feat_y"][f] = {"rho": round(rho, 3), "buckets": len(m), "n": n}

    # ============ 图D：上下文层 6 ============
    ctx_items = [
        ("log_price", "价格越高，有用率略升(弱正)"),
        ("log_prod_review_cnt", "产品评论越多，单条相对有用率略降"),
        ("prod_avg_star", "产品均分与有用率弱负相关"),
        ("review_rank_pct", "越晚发的评论，相对有用率略高"),
        ("days_since_pub", "越老的评论，相对有用率越高"),
        ("prev_gap_days", "与上一条间隔越久，有用率越高"),
    ]
    plot_grid(gold, ctx_items, 2, 3,
              "特征与标签y（产品&时序上下文）：单变量边际关联",
              "report_eda_context.png", base_rate)
    for f, _ in ctx_items:
        xs, m, rho, n = feat_y_summary(gold, f)
        stats["feat_y"][f] = {"rho": round(rho, 3), "buckets": len(m), "n": n}

    # ============ 图A：标签动机（绝对阈值失效） ============
    df = load_raw()
    v = df["有用人数"].astype(str).str.replace(",", "", regex=False).str.extract(r"^(\d+)/(\d+)")
    x = pd.to_numeric(v[0], errors="coerce")
    yv = pd.to_numeric(v[1], errors="coerce")
    valid = yv.notna() & (yv > 0)
    x, yv = x[valid], yv[valid]
    p = x.sum() / yv.sum()                      # 全局加权有用率
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.2))
    # A1：不同K下负样本占比
    Ks = [1, 2, 5, 10, 20, 50]
    neg_rate, pos_rate = [], []
    for K in Ks:
        s = (x + K * p) / (yv + K)
        neg_rate.append(float((s <= 0.3).mean()))
        pos_rate.append(float((s >= 0.6).mean()))
    ax = axes[0]
    ax.plot(Ks, np.array(neg_rate)*100, "s-", color="#c0392b", lw=2, label="负样本占比(≤0.3)")
    ax.plot(Ks, np.array(pos_rate)*100, "o-", color="#2e7d32", lw=2, label="正样本占比(≥0.6)")
    ax.axhline(50, color="gray", ls=":", lw=1)
    ax.set_xscale("log")
    ax.set_xlabel("贝叶斯平滑强度 K"); ax.set_ylabel("样本占比 (%)")
    ax.set_title(f"绝对阈值方案：负样本随K增大趋近于0\n(全局加权有用率 p={p:.3f}，大部分评论本就高有用)")
    ax.legend(fontsize=8); ax.grid(alpha=0.25)
    # A2：平滑有用率分布
    ax = axes[1]
    s_all = (x + 2 * p) / (yv + 2)
    ax.hist(s_all, bins=40, color="#1f4e79", alpha=0.85)
    ax.axvline(0.3, color="#c0392b", ls="--", lw=1.5, label="负阈值0.3")
    ax.axvline(0.6, color="#2e7d32", ls="--", lw=1.5, label="正阈值0.6")
    ax.set_xlabel("平滑有用率 s"); ax.set_ylabel("评论数")
    ax.set_title("有投票评论的平滑有用率分布：\n高度集中在0.6以上 → 固定阈值分不出负样本")
    ax.legend(fontsize=8)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, "report_label_motivation.png"), dpi=150)
    plt.close(fig)
    stats["label_motivation"] = {"p_global": round(float(p), 4),
                                 "neg_rate_by_K": dict(zip([str(k) for k in Ks],
                                                          [round(r, 4) for r in neg_rate])),
                                 "pos_rate_by_K": dict(zip([str(k) for k in Ks],
                                                          [round(r, 4) for r in pos_rate]))}
    print("saved report_label_motivation.png")

    # ============ 图B：数据泄漏现象 ============
    grp = cand.groupby("评价正文").size()
    size_dist = {"1个产品": int((grp == 1).sum()),
                 "2-3个": int(((grp >= 2) & (grp <= 3)).sum()),
                 "4-9个": int(((grp >= 4) & (grp <= 9)).sum()),
                 "10-15个": int(((grp >= 10) & (grp <= 15)).sum()),
                 "≥16个": int((grp >= 16).sum())}
    max_rep = int(grp.max())
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    labels = list(size_dist.keys()); vals = list(size_dist.values())
    bars = ax.bar(labels, vals, color="#1f4e79")
    for b, vval in zip(bars, vals):
        ax.text(b.get_x()+b.get_width()/2, vval+max(vals)*0.01, f"{vval:,}",
                ha="center", fontsize=9)
    ax.set_ylabel("唯一正文数量")
    ax.set_title(f"数据泄漏现象：同一条评论被挂载到多个产品下\n"
                 f"(候选{len(cand):,}条中，唯一正文仅{len(grp):,}条；单条最高重复{max_rep}次)")
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, "report_leakage.png"), dpi=150)
    plt.close(fig)
    stats["leakage"] = {"n_cand": int(len(cand)), "n_unique": int(len(grp)),
                         "max_repeat": max_rep, "size_dist": size_dist}
    print("saved report_leakage.png")

    json.dump(stats, open(OUT_JSON, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print("saved", OUT_JSON, f"[{time.time()-t0:.0f}s]")


if __name__ == "__main__":
    main()
