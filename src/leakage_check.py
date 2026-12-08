# -*- coding: utf-8 -*-
"""
泄漏对照实验（呼应报告 §6.1：论证「正文去重」的必要性）

统一口径下的完整对照矩阵：
    数据版本 × 切分方式 × 模型

    数据版本：raw（39,094 条，未去重） / dedup（19,156 条，正文去重后）
    切分方式：random（随机，会泄漏） / text_group（按正文分组）/ product_group（按产品分组）
    模型    ：LogisticRegression / RandomForest / LightGBM（均使用全特征 ①-⑥）

产出：figures/fig6_泄漏对照.png + robustness.json 中写入 leakage_matrix
"""
import json
import warnings

import numpy as np
import pandas as pd
import lightgbm as lgb
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import roc_auc_score
from sklearn.model_selection import train_test_split, GroupShuffleSplit

from config_lexicon import OUT_DIR, FIG_DIR, VOTED_FEAT_PKL, RANDOM_SEED, TEST_SIZE

warnings.filterwarnings("ignore")
plt.rcParams["font.sans-serif"] = ["PingFang SC", "Heiti TC", "Arial Unicode MS"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 150

CONTENT = [
    "char_len", "sqrt_char_len", "log_char_len", "word_len", "title_char_len",
    "content_word_cnt", "info_density", "sent_cnt", "avg_sent_len",
    "digit_cnt", "has_question", "exclaim_cnt", "title_body_overlap",
    "aspect_hit_cnt", "aspect_word_cnt", "concrete_word_cnt",
    "sent_polarity", "pos_word_cnt", "neg_word_cnt", "sent_strength", "sent_ambivalence",
    "star", "rating_dev", "rating_dev_abs", "is_extreme_rating",
]
CONTEXT = [
    "log_price", "log_prod_review_cnt", "prod_avg_star", "review_rank_pct",
    "prev_gap_days", "days_since_pub", "pub_year", "pub_month", "pub_quarter", "is_weekend",
]
FEATS = CONTENT + CONTEXT
MODELS = ["LogisticRegression", "RandomForest", "LightGBM"]


def fit_predict(model, Xtr, ytr, Xte):
    if model == "LogisticRegression":
        sc = StandardScaler().fit(Xtr)
        m = LogisticRegression(max_iter=2000, C=1.0, class_weight="balanced",
                               random_state=RANDOM_SEED)
        m.fit(sc.transform(Xtr), ytr)
        return m.predict_proba(sc.transform(Xte))[:, 1]
    if model == "RandomForest":
        m = RandomForestClassifier(n_estimators=300, max_features="sqrt", min_samples_leaf=5,
                                   class_weight="balanced_subsample", n_jobs=-1,
                                   random_state=RANDOM_SEED)
    else:
        m = lgb.LGBMClassifier(n_estimators=400, learning_rate=0.05, num_leaves=31,
                               subsample=0.9, subsample_freq=1, colsample_bytree=0.9,
                               min_child_samples=30, random_state=RANDOM_SEED, verbose=-1)
    m.fit(Xtr, ytr)
    return m.predict_proba(Xte)[:, 1]


def split_idx(d, y, mode):
    """返回 train/test 索引。mode ∈ {random, text_group, product_group}"""
    if mode == "random":
        return train_test_split(np.arange(len(d)), test_size=TEST_SIZE,
                                random_state=RANDOM_SEED, stratify=y)
    groups = d["评价正文"] if mode == "text_group" else d["Product_ID"]
    return next(GroupShuffleSplit(n_splits=1, test_size=TEST_SIZE,
                                  random_state=RANDOM_SEED).split(d, y, groups=groups))


def main():
    voted = pd.read_pickle(VOTED_FEAT_PKL)
    raw = voted[voted["_keep"]].copy()
    dedup = (raw.sort_values("total_vote", ascending=False)
                .drop_duplicates("评价正文", keep="first").copy())

    combos = [
        ("raw", "random", raw), ("raw", "text_group", raw), ("raw", "product_group", raw),
        ("dedup", "random", dedup), ("dedup", "text_group", dedup), ("dedup", "product_group", dedup),
    ]
    matrix, rows = {}, []
    print(f"{'数据':<7}{'切分':<15}{'模型':<20}AUC")
    print("-" * 56)
    for dname, mode, d in combos:
        X = d[FEATS].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        y = d["label"].astype(int)
        tr, te = split_idx(d, y, mode)
        Xtr, Xte, ytr, yte = X.iloc[tr], X.iloc[te], y.iloc[tr], y.iloc[te]
        matrix[f"{dname}+{mode}"] = {}
        for m in MODELS:
            auc = float(roc_auc_score(yte, fit_predict(m, Xtr, ytr, Xte)))
            matrix[f"{dname}+{mode}"][m] = round(auc, 4)
            rows.append({"数据版本": dname, "切分方式": mode, "模型": m, "AUC": round(auc, 4)})
            print(f"{dname:<7}{mode:<15}{m:<20}{auc:.4f}")
    df = pd.DataFrame(rows)

    # ---------------- 图
    fig, axes = plt.subplots(1, 2, figsize=(14.5, 5))
    ax = axes[0]
    w, idx = 0.26, np.arange(3)
    for i, (dname, mode, _) in enumerate(combos):
        key = f"{dname}+{mode}"
        vals = [matrix[key][m] for m in MODELS]
        if i < 3:
            color, hatch = "#8c8c8c", "//"      # 未去重：灰 + 斜纹（含泄漏）
        else:
            color, hatch = ["#3b7dd8", "#e8a33d", "#c0504d"][i - 3], None
        ax.bar(idx + (i % 3 - 1) * w, vals, w, color=color, hatch=hatch,
               edgecolor="white", label=f"{dname} + {mode}")
        for j, v in enumerate(vals):
            ax.text(j + (i % 3 - 1) * w, v + 0.008, f"{v:.3f}",
                    ha="center", fontsize=7, rotation=90 if i >= 3 else 0)
    ax.set_xticks(idx); ax.set_xticklabels(["逻辑回归", "随机森林", "LightGBM"], fontsize=10)
    ax.set_ylim(0.45, 1.02); ax.set_ylabel("AUC"); ax.grid(alpha=.25, axis="y")
    ax.set_title("泄漏对照矩阵：同一切分口径下三模型 AUC（斜纹=未去重，含泄漏）")
    ax.legend(fontsize=7.5, ncol=2)

    ax = axes[1]
    for m, color, mk in zip(MODELS, ["#3b7dd8", "#e8a33d", "#c0504d"], ["o", "s", "^"]):
        diffs = [matrix[f"raw+{md}"][m] - matrix[f"dedup+{md}"][m] for md in ["random", "text_group", "product_group"]]
        ax.plot(range(3), diffs, marker=mk, color=color, lw=1.7, ms=6, label=m)
    ax.axhline(0, color="#333", lw=.9)
    ax.set_xticks(range(3))
    ax.set_xticklabels(["随机切分", "正文级切分", "产品级切分"], fontsize=10)
    ax.set_ylabel("AUC 虚高量 = 未去重 − 去重")
    ax.set_title("去重前后差值：切分越松，泄漏造成的虚高越大")
    ax.grid(alpha=.25)
    ax.legend(fontsize=9)
    plt.tight_layout()
    plt.savefig(f"{FIG_DIR}/fig6_泄漏对照.png"); plt.close()

    # ---------------- 落盘
    path = f"{OUT_DIR}/robustness.json"
    prev = json.load(open(path, encoding="utf-8")) if __import__("os").path.exists(path) else {}
    prev["6_泄漏对照矩阵"] = matrix
    prev["6_泄漏对照明细"] = df.to_dict("records")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(prev, f, ensure_ascii=False, indent=2)
    print(f"\n已写入 {path} 与 {FIG_DIR}/fig6_泄漏对照.png")


if __name__ == "__main__":
    main()
