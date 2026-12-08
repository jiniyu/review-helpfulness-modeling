# -*- coding: utf-8 -*-
"""自训练伪标签（self-training pseudo-labeling）拓展实验。
动机：73.4% 评论无投票 → 巨大无标签池；用有标签样本训模型，给无标签打高置信伪标签，回训再看是否有增益。
评估：伪标签只加入【训练集】，在【独立黄金测试集】上比 AUC（避免循环印证）。
"""
import json, os, time
import numpy as np
import pandas as pd
import lightgbm as lgb
from sklearn.model_selection import train_test_split
from sklearn.metrics import roc_auc_score
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from review_helpfulness import (load_raw, build_label, build_features,
                                CONTENT_FEATURES, CONTEXT_FEATURES, RANDOM_SEED, TEST_SIZE)

BASE = "."
FIG = os.path.join(BASE, "figures")
RES = os.path.join(BASE, "self_training.json")
UNLAB_PKL = "/tmp/reviews_unlab_feat.pkl"
VOTED_PKL = "/tmp/reviews_voted_feat.pkl"
N_UNLAB = 60000
TAUS = [0.6, 0.7, 0.8, 0.9]
FEATS = CONTENT_FEATURES + CONTEXT_FEATURES

plt.rcParams["font.sans-serif"] = ["PingFang SC", "Arial Unicode MS", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False


def mk():
    return lgb.LGBMClassifier(n_estimators=400, learning_rate=0.05, num_leaves=31,
                              subsample=0.9, subsample_freq=1, colsample_bytree=0.9,
                              min_child_samples=30, random_state=RANDOM_SEED, verbose=-1)


def main():
    t0 = time.time()
    # ---------------- 黄金有标签集（复用缓存，免重跑 jieba） ----------------
    if os.path.exists(VOTED_PKL):
        voted = pd.read_pickle(VOTED_PKL)
    else:
        df = load_raw(); voted, _ = build_label(df); voted = build_features(voted)
        voted.to_pickle(VOTED_PKL)
    gold = voted[voted["_keep"]].copy()
    gold = gold.sort_values("total_vote", ascending=False).drop_duplicates("评价正文", keep="first").copy()
    Xg = gold[FEATS].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
    yg = gold["label"].astype(int)
    print(f"[{time.time()-t0:.0f}s] gold={len(gold)} pos%={yg.mean():.3f}")

    Xtr, Xte, ytr, yte = train_test_split(Xg, yg, test_size=TEST_SIZE,
                                          random_state=RANDOM_SEED, stratify=yg)
    Xtrv, ytrv, Xtev = Xtr.values, ytr.values, Xte.values

    base = mk(); base.fit(Xtrv, ytrv)
    auc_base = roc_auc_score(yte.values, base.predict_proba(Xtev)[:, 1])
    print(f"[{time.time()-t0:.0f}s] auc_base={auc_base:.4f}")

    # ---------------- 无标签池（去重 + 抽样，jieba 后缓存） ----------------
    if os.path.exists(UNLAB_PKL):
        unlab = pd.read_pickle(UNLAB_PKL)
        print(f"[{time.time()-t0:.0f}s] reuse unlab cache n={len(unlab)}")
    else:
        df = load_raw()
        v = df["有用人数"].astype(str).str.replace(",", "", regex=False).str.extract(r"^(\d+)/(\d+)")
        tv = pd.to_numeric(v[1], errors="coerce")
        unlab = df[tv.isna() | (tv <= 0)].copy()
        unlab = unlab.drop_duplicates("评价正文", keep="first").copy()
        if len(unlab) > N_UNLAB:
            unlab = unlab.sample(N_UNLAB, random_state=RANDOM_SEED).copy()
        unlab = build_features(unlab)
        unlab.to_pickle(UNLAB_PKL)
        print(f"[{time.time()-t0:.0f}s] unlab built n={len(unlab)}")

    Xu = unlab[FEATS].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0).values
    pu = base.predict_proba(Xu)[:, 1]

    # ---------------- 阈值扫描 ----------------
    sweep = []
    for tau in TAUS:
        hi = pu >= tau; lo = pu <= (1 - tau)
        mask = hi | lo
        n = int(mask.sum())
        if n == 0:
            sweep.append({"tau": tau, "n_pseudo": 0, "n_pos": 0, "n_neg": 0, "auc_self": auc_base})
            continue
        pl = np.where(hi[mask], 1, 0)
        X2 = np.vstack([Xtrv, Xu[mask]]); y2 = np.concatenate([ytrv, pl])
        m = mk(); m.fit(X2, y2)
        auc = roc_auc_score(yte.values, m.predict_proba(Xtev)[:, 1])
        rec = {"tau": tau, "n_pseudo": n, "n_pos": int(pl.sum()),
               "n_neg": int((1 - pl).sum()), "auc_self": round(float(auc), 4)}
        sweep.append(rec)
        print(f"[{time.time()-t0:.0f}s] tau={tau} npseudo={n} pos={int(pl.sum())} neg={int((1-pl).sum())} auc_self={auc:.4f}")

    out = {"auc_base": round(float(auc_base), 4), "gold_n": int(len(gold)),
           "unlab_used": int(len(unlab)), "test_n": int(len(yte)),
           "sweep": sweep}
    json.dump(out, open(RES, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print("saved", RES)

    # ---------------- 图 ----------------
    fig, ax = plt.subplots(1, 2, figsize=(12, 4.6))
    # 左：AUC 对比
    ax[0].axhline(auc_base, color="#888", ls="--", lw=1.3, label=f"基线 AUC={auc_base:.3f}")
    aucs = [s["auc_self"] for s in sweep]
    bars = ax[0].bar([str(s["tau"]) for s in sweep], aucs, color="#D9822B", width=0.55)
    for b, a in zip(bars, aucs):
        ax[0].text(b.get_x()+b.get_width()/2, a+0.002, f"{a:.3f}", ha="center", fontsize=9)
    ax[0].set_xlabel("置信阈值 τ"); ax[0].set_ylabel("AUC（独立黄金测试集）")
    ax[0].set_title("自训练 vs 基线：AUC 随阈值变化"); ax[0].set_ylim(min(aucs+[auc_base])-0.02, max(aucs+[auc_base])+0.02)
    ax[0].legend(fontsize=8)
    # 右：伪标签数量
    ns = [s["n_pseudo"] for s in sweep]
    bars2 = ax[1].bar([str(s["tau"]) for s in sweep], ns, color="#138D8B", width=0.55)
    for b, s in zip(bars2, sweep):
        ax[1].text(b.get_x()+b.get_width()/2, b.get_height()+400,
                   f"{s['n_pseudo']}\n({s['n_pos']}正/{s['n_neg']}负)", ha="center", fontsize=8)
    ax[1].set_xlabel("置信阈值 τ"); ax[1].set_ylabel("伪标签数量")
    ax[1].set_title("高置信伪标签数量随阈值变化")
    plt.tight_layout(); plt.savefig(os.path.join(FIG, "fig_self_training.png"), dpi=150); plt.close()
    print(f"[{time.time()-t0:.0f}s] done")


if __name__ == "__main__":
    main()
