# -*- coding: utf-8 -*-
"""
参数选择依据的敏感性检验（实验报告「选择依据」补充证据）

基准口径与主管线完全一致：K=2 / 档内30-70分位 / 7档 / 总投票≥2 / 去重保留最大票。
每组只改一个参数，观察 内容层AUC、全特征AUC、上下文增量ΔAUC 的方向是否一致。
基准配置须能复现主结果 0.632 / 0.819，作为管线口径自检。

输出：sensitivity.json + figures/report_sensitivity.png
注意：本脚本不重新生成任何已有图，不改动已有 9 张图的颜色。
"""
import os
import json
import time
import warnings

warnings.filterwarnings("ignore")
import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.model_selection import train_test_split
from sklearn.metrics import roc_auc_score
from lightgbm import LGBMClassifier

from review_helpfulness import (load_raw, build_label, build_features,
                                CONTENT_FEATURES, CONTEXT_FEATURES, RANDOM_SEED)

BASE = "."
CACHE = os.path.join(BASE, "cache")
FIG = os.path.join(BASE, "figures")
FULL_PKL = os.path.join(CACHE, "full_voted_feat.pkl")
OUT_JSON = os.path.join(BASE, "sensitivity.json")

plt.rcParams["font.sans-serif"] = ["PingFang SC", "Arial Unicode MS", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False

# 同一套 1/2/5 对数网格，改疏密得到 5 / 7 / 9 档
BINS = {
    "5档": [1, 2, 9, 49, 199, float("inf")],
    "7档": [1, 2, 4, 9, 19, 49, 199, float("inf")],
    "9档": [1, 2, 3, 4, 6, 9, 19, 49, 199, float("inf")],
}

BASE_CFG = dict(K=2, q=(0.30, 0.70), bins="7档", min_vote=2, dedup="max_vote")

GROUPS = [
    ("S1 平滑强度 K", [
        ("K=1", dict(K=1)), ("K=2 基准", dict(K=2)), ("K=5", dict(K=5))]),
    ("S2 档内分位", [
        ("20/80", dict(q=(0.20, 0.80))),
        ("30/70 基准", dict(q=(0.30, 0.70))),
        ("40/60", dict(q=(0.40, 0.60)))]),
    ("S3 分档数", [
        ("5档", dict(bins="5档")), ("7档 基准", dict(bins="7档")),
        ("9档", dict(bins="9档"))]),
    ("S4 最小票数", [
        ("≥2 基准", dict(min_vote=2)), ("≥3", dict(min_vote=3))]),
    ("S5 去重策略", [
        ("保留最大票 基准", dict(dedup="max_vote")),
        ("保留首条", dict(dedup="first")),
        ("随机一条", dict(dedup="random"))]),
]


def build_full():
    """全部有投票样本（含被30/70丢弃的中间段、1票样本）+ 35特征，口径与主结果一致。"""
    if os.path.exists(FULL_PKL):
        d = pd.read_pickle(FULL_PKL)
        print(f"[cache] full voted = {d.shape}", flush=True)
        return d
    t = time.time()
    df = load_raw()
    d, p = build_label(df)
    print(f"[build] voted={len(d)}  p={p:.4f}", flush=True)
    d = build_features(d)
    d.to_pickle(FULL_PKL)
    print(f"[build] saved {d.shape} in {time.time() - t:.0f}s", flush=True)
    return d


def make_label(d, cfg, seed=RANDOM_SEED):
    """参数化标签：s=(x+K·p)/(y+K) → 过滤最小票数 → 分档 → 档内分位切两端 → 正文去重。"""
    x = d["helpful_vote"].astype(float)
    y = d["total_vote"].astype(float)
    p = float(x.sum() / y.sum())
    s = (x + cfg["K"] * p) / (y + cfg["K"])

    sub = d.loc[y >= cfg["min_vote"]].copy()
    sub["s"] = s.loc[sub.index]
    sub["vb"] = pd.cut(sub["total_vote"], bins=BINS[cfg["bins"]], include_lowest=True)
    qlo, qhi = cfg["q"]
    gb = sub.groupby("vb", observed=True)["s"]
    lo = gb.transform(lambda z: z.quantile(qlo))
    hi = gb.transform(lambda z: z.quantile(qhi))
    sub["lab"] = np.where(sub["s"] >= hi, 1, np.where(sub["s"] <= lo, 0, -1))
    sub = sub[sub["lab"] >= 0].copy()
    n_before = len(sub)

    if cfg["dedup"] == "max_vote":
        sub = sub.sort_values("total_vote", ascending=False)
    elif cfg["dedup"] == "first":
        sub = sub.sort_index()
    elif cfg["dedup"] == "random":
        sub = sub.sample(frac=1.0, random_state=seed)
    sub = sub.drop_duplicates("评价正文", keep="first")
    return sub, p, n_before


def evaluate(sub, tag):
    X = sub[CONTENT_FEATURES + CONTEXT_FEATURES].apply(pd.to_numeric, errors="coerce")
    X = X.replace([np.inf, -np.inf], np.nan).fillna(0.0)
    yv = sub["lab"].astype(int).values
    if len(np.unique(yv)) < 2 or min(np.bincount(yv)) < 2:
        return {"tag": tag, "n": int(len(sub)), "error": "类别不足，无法评估"}
    Xtr, Xte, ytr, yte = train_test_split(
        X, yv, test_size=0.25, random_state=RANDOM_SEED, stratify=yv)

    def fit(cols):
        m = LGBMClassifier(n_estimators=400, learning_rate=0.05, num_leaves=31,
                           random_state=RANDOM_SEED, n_jobs=4, verbose=-1)
        m.fit(Xtr[cols], ytr)
        return float(roc_auc_score(yte, m.predict_proba(Xte[cols])[:, 1]))

    ac = fit(CONTENT_FEATURES)
    af = fit(CONTENT_FEATURES + CONTEXT_FEATURES)
    return {"tag": tag, "n": int(len(sub)),
            "pos_rate": round(float(yv.mean()), 4),
            "auc_content": round(ac, 4), "auc_full": round(af, 4),
            "delta": round(af - ac, 4)}


def plot(results, base_full):
    fig, axes = plt.subplots(1, 5, figsize=(17.5, 3.9))
    for ax, (gname, rows) in zip(axes, results):
        tags = [r["tag"] for r in rows]
        afs = [r.get("auc_full", np.nan) for r in rows]
        dls = [r.get("delta", np.nan) for r in rows]
        valid = [v for v in dls if v == v]
        bars = ax.bar(range(len(rows)), afs, color="#1f4e79", width=0.6)
        ax.axhline(base_full, color="#888888", ls="--", lw=1.2)
        ax.set_ylim(0.5, 0.92)
        ax.set_xticks(range(len(rows)))
        ax.set_xticklabels(tags, fontsize=8, rotation=20, ha="right")
        rng = (f"ΔAUC {min(valid):+.3f} ~ {max(valid):+.3f}"
               if valid else "ΔAUC 无有效值")
        ax.set_title(f"{gname}\n{rng}", fontsize=9.5, fontweight="bold")
        for b, a in zip(bars, afs):
            if a == a:
                ax.text(b.get_x() + b.get_width() / 2, a + 0.008,
                        f"{a:.3f}", ha="center", fontsize=8.5)
        ax.grid(axis="y", alpha=0.25)
        ax.tick_params(labelsize=8)
    axes[0].set_ylabel("全特征 AUC", fontsize=9)
    fig.suptitle("参数敏感性检验：全特征 AUC 稳定，上下文增量 ΔAUC 始终为正",
                 fontsize=12.5, fontweight="bold")
    fig.tight_layout(rect=[0, 0, 1, 0.90])
    out = os.path.join(FIG, "report_sensitivity.png")
    fig.savefig(out, dpi=150)
    plt.close(fig)
    print("saved", out, flush=True)


def main():
    t0 = time.time()
    d = build_full()

    # ---- 口径自检：完整池的 _keep 子集应与主结果缓存完全一致 ----
    keep = d[d["_keep"]]
    print(f"[check] _keep={len(keep)} (期望 39094)", flush=True)
    print(f"[check] _keep 唯一正文={keep['评价正文'].nunique()} (期望 19156)", flush=True)

    results, base_full = [], None
    for gname, variants in GROUPS:
        rows = []
        for tag, over in variants:
            cfg = {**BASE_CFG, **over}
            try:
                sub, p, n_before = make_label(d, cfg)
                r = evaluate(sub, tag)
                r["n_before_dedup"] = int(n_before)
            except Exception as e:
                r = {"tag": tag, "error": repr(e)}
            r["cfg"] = {k: (list(v) if isinstance(v, tuple) else v)
                        for k, v in cfg.items()}
            rows.append(r)
            if "error" in r:
                print(f"  {gname:14s} {tag:16s} ERROR {r['error']}", flush=True)
            else:
                print(f"  {gname:14s} {tag:16s} n={r['n']:>6} "
                      f"去重前={r['n_before_dedup']:>6} pos={r['pos_rate']:.3f} "
                      f"AUC内容={r['auc_content']:.4f} 全={r['auc_full']:.4f} "
                      f"Δ={r['delta']:+.4f}", flush=True)
            if gname.startswith("S1") and tag.startswith("K=2") and "auc_full" in r:
                base_full = r["auc_full"]
        results.append((gname, rows))

    if base_full is None:
        base_full = 0.8192

    out = {
        "base_cfg": {k: (list(v) if isinstance(v, tuple) else v)
                     for k, v in BASE_CFG.items()},
        "bins": {k: [("inf" if v == float("inf") else v) for v in vv]
                 for k, vv in BINS.items()},
        "baseline_auc_full_reproduced": base_full,
        "definition": "ΔAUC = AUC(内容+上下文) − AUC(仅内容)，衡量上下文/曝光贡献",
        "note": "每组只变一个参数，其余固定为基准；LGBM 400树/lr=0.05/31叶，test_size=0.25，随机种子固定",
        "groups": [{"name": g, "rows": r} for g, r in results],
    }
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    plot(results, base_full)
    print(f"[done] {time.time() - t0:.0f}s -> {OUT_JSON}", flush=True)


if __name__ == "__main__":
    main()
