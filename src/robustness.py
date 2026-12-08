# -*- coding: utf-8 -*-
"""
严谨性检验（课程作业「稳健性讨论」章节的证据）
    A. 分组消融：逐组加入特征，看每类特征贡献多少 AUC
    B. 产品级分组切分：同一产品的评论不跨 train/test，排除产品身份泄漏
    C. 产品内去均值（固定效应近似）：把混杂在产品层面的因素剔掉后，内容特征还剩多少解释力
    D. 产品内部纯对照：在每个产品内部单独看「文本详实度 → 有用性」的相关性

运行前需先跑过 review_helpfulness.py（生成特征缓存）
"""
import json
import warnings

import numpy as np
import pandas as pd
import lightgbm as lgb
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy.stats import spearmanr
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import roc_auc_score
from sklearn.model_selection import train_test_split, GroupShuffleSplit

from config_lexicon import OUT_DIR, FIG_DIR, VOTED_FEAT_PKL, RANDOM_SEED, TEST_SIZE

warnings.filterwarnings("ignore")
plt.rcParams["font.sans-serif"] = ["PingFang SC", "Heiti TC", "Arial Unicode MS"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 150

FEATURE_GROUPS = {
    "① 文本详实度": [
        "char_len", "sqrt_char_len", "log_char_len", "word_len", "title_char_len",
        "content_word_cnt", "info_density", "sent_cnt", "avg_sent_len",
        "digit_cnt", "has_question", "exclaim_cnt", "title_body_overlap",
    ],
    "② 内容相关性": ["aspect_hit_cnt", "aspect_word_cnt", "concrete_word_cnt"],
    "③ 情感": ["sent_polarity", "pos_word_cnt", "neg_word_cnt",
               "sent_strength", "sent_ambivalence"],
    "④ 评分行为": ["star", "rating_dev", "rating_dev_abs", "is_extreme_rating"],
    "⑤ 产品上下文": ["log_price", "log_prod_review_cnt", "prod_avg_star"],
    "⑥ 时间/曝光代理": ["review_rank_pct", "prev_gap_days", "days_since_pub",
                        "pub_year", "pub_month", "pub_quarter", "is_weekend"],
}


def gbm_auc(Xtr, ytr, Xte, yte, algo="lgb") -> float:
    if algo == "rf":
        m = RandomForestClassifier(n_estimators=300, max_features="sqrt", min_samples_leaf=5,
                                   class_weight="balanced_subsample", n_jobs=-1,
                                   random_state=RANDOM_SEED)
    else:
        m = lgb.LGBMClassifier(n_estimators=400, learning_rate=0.05, num_leaves=31,
                               subsample=0.9, subsample_freq=1, colsample_bytree=0.9,
                               min_child_samples=30, random_state=RANDOM_SEED, verbose=-1)
    m.fit(Xtr, ytr)
    return float(roc_auc_score(yte, m.predict_proba(Xte)[:, 1]))


def main():
    d = pd.read_pickle(VOTED_FEAT_PKL)
    d = d[d["_keep"]].copy()
    # 与主 pipeline 保持一致：同一正文只保留票数最多的一条（消除文本级泄漏）
    d = (d.sort_values("total_vote", ascending=False)
           .drop_duplicates("评价正文", keep="first").copy())
    y = d["label"].astype(int)
    print(f"建模样本 {len(d)} 条（已正文去重）/ 产品数 {d['Product_ID'].nunique()}")

    out = {}

    # ---------------- A. 分组消融（随机切分）
    print("\n【A】分组消融（行=新增特征组，列=累计 AUC）")
    Xtr_i, Xte_i = train_test_split(np.arange(len(d)), test_size=TEST_SIZE,
                                    random_state=RANDOM_SEED, stratify=y)
    tr, te = d.iloc[Xtr_i], d.iloc[Xte_i]
    ytr, yte = y.iloc[Xtr_i], y.iloc[Xte_i]

    acc_feats, rows = [], []
    for gname, feats in FEATURE_GROUPS.items():
        acc_feats += feats
        Xtr = tr[acc_feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        Xte = te[acc_feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        auc_l = gbm_auc(Xtr, ytr, Xte, yte, "lgb")
        auc_r = gbm_auc(Xtr, ytr, Xte, yte, "rf")
        rows.append({"特征组": gname, "累计特征数": len(acc_feats),
                     "LightGBM_AUC": round(auc_l, 4), "RandomForest_AUC": round(auc_r, 4)})
        print(f"  +{gname:14s} 累计{len(acc_feats):2d}维  "
              f"LightGBM={auc_l:.4f}  随机森林={auc_r:.4f}")
    ab = pd.DataFrame(rows)
    ab["LightGBM增量"] = ab["LightGBM_AUC"].diff().fillna(0).round(4)
    ab["随机森林增量"] = ab["RandomForest_AUC"].diff().fillna(0).round(4)
    out["A_分组消融"] = ab.to_dict("records")

    # ---------------- B. 产品级分组切分（防同一产品跨集泄漏）
    print("\n【B】产品级分组切分（同产品评论不跨 train/test）")
    gss = GroupShuffleSplit(n_splits=1, test_size=TEST_SIZE, random_state=RANDOM_SEED)
    tr_idx, te_idx = next(gss.split(d, y, groups=d["Product_ID"]))
    tr, te = d.iloc[tr_idx], d.iloc[te_idx]
    ytr, yte = y.iloc[tr_idx], y.iloc[te_idx]

    for name, feats in [
        ("纯内容特征(①-④)", sum([FEATURE_GROUPS[k] for k in list(FEATURE_GROUPS)[:4]], [])),
        ("全特征(①-⑥)", sum(FEATURE_GROUPS.values(), [])),
    ]:
        Xtr = tr[feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        Xte = te[feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        auc_l = gbm_auc(Xtr, ytr, Xte, yte, "lgb")
        auc_r = gbm_auc(Xtr, ytr, Xte, yte, "rf")
        print(f"  {name:16s} LightGBM={auc_l:.4f}  随机森林={auc_r:.4f}")
        out.setdefault("B_产品级切分", {})[name] = {
            "LightGBM_AUC": round(auc_l, 4), "RandomForest_AUC": round(auc_r, 4)}

    # ---------------- C. 产品内去均值（近似产品固定效应）
    print("\n【C】产品内去均值：剔除产品层面混杂后内容特征还剩多少解释力")
    content = sum([FEATURE_GROUPS[k] for k in list(FEATURE_GROUPS)[:4]], [])
    dm = d.copy()
    grp = dm.groupby("Product_ID")[content]
    dm[content] = dm[content] - grp.transform("mean")          # 组内去均值
    Xtr_i, Xte_i = train_test_split(np.arange(len(dm)), test_size=TEST_SIZE,
                                    random_state=RANDOM_SEED, stratify=y)
    tr, te = dm.iloc[Xtr_i], dm.iloc[Xte_i]
    ytr, yte = y.iloc[Xtr_i], y.iloc[Xte_i]
    auc_dm = gbm_auc(tr[content].astype(float).fillna(0), ytr,
                     te[content].astype(float).fillna(0), yte)
    Xtr_i2, Xte_i2 = train_test_split(np.arange(len(d)), test_size=TEST_SIZE,
                                      random_state=RANDOM_SEED, stratify=y)
    auc_raw = gbm_auc(d.iloc[Xtr_i2][content].astype(float).fillna(0), y.iloc[Xtr_i2],
                      d.iloc[Xte_i2][content].astype(float).fillna(0), y.iloc[Xte_i2])
    print(f"  未去均值 AUC={auc_raw:.4f} → 产品内去均值后 AUC={auc_dm:.4f}")
    out["C_产品内去均值"] = {"未去均值AUC": round(auc_raw, 4), "去均值后AUC": round(auc_dm, 4)}

    # ---------------- D. 产品内部纯对照（秩相关）
    print("\n【D】产品内部对照：每个产品内部单独计算「文本特征 ↔ 有用率」秩相关")
    keys = ["char_len", "word_len", "info_density", "aspect_hit_cnt",
            "concrete_word_cnt", "sent_polarity", "rating_dev_abs",
            "days_since_pub", "log_prod_review_cnt"]
    sub = d[d.groupby("Product_ID")["Product_ID"].transform("size") >= 20]
    res = {}
    for k in keys:
        rhos = []
        for _, gdf in sub.groupby("Product_ID"):
            if gdf[k].nunique() >= 3 and gdf["smooth_rate"].nunique() >= 2:
                rho, _ = spearmanr(gdf[k], gdf["smooth_rate"])
                if np.isfinite(rho):
                    rhos.append(rho)
        res[k] = round(float(np.mean(rhos)), 4)
        print(f"  产品内平均 Spearman｜{k:22s} = {np.mean(rhos):+.4f}  (有效产品 {len(rhos)} 个)")
    out["D_产品内秩相关"] = res

    # ---------------- 图
    fig, axes = plt.subplots(1, 2, figsize=(13.5, 4.6))
    ax = axes[0]
    for col, color, mk_ in [("LightGBM_AUC", "#c0504d", "o"), ("RandomForest_AUC", "#3b7dd8", "s")]:
        ax.plot(range(len(ab)), ab[col], marker=mk_, color=color, lw=1.8, ms=5, label=col.replace("_AUC", ""))
    for i, (v1, v2) in enumerate(zip(ab["LightGBM_AUC"], ab["RandomForest_AUC"])):
        ax.text(i, v1 + 0.014, f"{v1:.3f}", ha="center", fontsize=8.5, color="#c0504d")
        ax.text(i, v2 - 0.030, f"{v2:.3f}", ha="center", fontsize=8.5, color="#3b7dd8")
    ax.set_xticks(range(len(ab)))
    ax.set_xticklabels(ab["特征组"], rotation=18, fontsize=9)
    ax.set_ylim(0.45, 1.0); ax.grid(alpha=.25); ax.legend(fontsize=9)
    ax.set_title("特征分组消融：累计 AUC（双算法一致性）")

    ax = axes[1]
    CN = {"char_len": "正文字符数", "word_len": "分词词数", "info_density": "信息有效密度",
          "aspect_hit_cnt": "维度命中数", "concrete_word_cnt": "具象描述词数",
          "sent_polarity": "情感极性", "rating_dev_abs": "评分偏离(绝对)",
          "days_since_pub": "评论距今天数", "log_prod_review_cnt": "产品评论数(对数)"}
    names = [k for k in res if np.isfinite(res[k])]     # 剔除组内无变异的特征
    vals = [res[k] for k in names]
    cols = ["#c0504d" if v > 0 else "#3b7dd8" for v in vals]
    ax.barh(range(len(names)), vals, color=cols)
    ax.set_yticks(range(len(names)))
    ax.set_yticklabels([CN.get(k, k) for k in names], fontsize=9)
    for i, v in enumerate(vals):
        ax.text(v + (0.002 if v >= 0 else -0.002), i, f"{v:+.3f}",
                va="center", ha="left" if v >= 0 else "right", fontsize=8)
    ax.axvline(0, color="#333", lw=.8)
    ax.set_title("产品内部（≥20条评论）平均秩相关", fontsize=11)
    ax.invert_yaxis(); ax.grid(alpha=.25, axis="x")
    plt.tight_layout()
    plt.savefig(f"{FIG_DIR}/fig5_稳健性检验.png")
    plt.close()

    with open(f"{OUT_DIR}/robustness.json", "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    print(f"\n结果已写入 {OUT_DIR}/robustness.json，图表 {FIG_DIR}/fig5_稳健性检验.png")


if __name__ == "__main__":
    main()
