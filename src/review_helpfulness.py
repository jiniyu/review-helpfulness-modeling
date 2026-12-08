# -*- coding: utf-8 -*-
"""
网络评论「有用性」预测 —— 完整 Pipeline（课程作业版）

数据：京东风格商品评论 359,547 条 / 5,320 个产品 / 编号字段为原始抓取格式
任务主线：
    主任务 —— 二分类：在同曝光量层级内，识别「相对更有用」的评论（LogisticRegression + LightGBM）
    辅任务 —— 回归：预测贝叶斯平滑后的有用率，用于稳健性检验

用法：
    python review_helpfulness.py            # 全量运行
    python review_helpfulness.py --limit 8000  # 冒烟测试（随机抽样）
"""

# ------------------------------------------------------------------ imports
from __future__ import annotations
import argparse
import json
import os
import re
import sys
import time
import warnings

import numpy as np
import pandas as pd

import jieba
import jieba.posseg as pseg

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from sklearn.model_selection import train_test_split
from sklearn.preprocessing import StandardScaler
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import (
    roc_auc_score, accuracy_score, f1_score, precision_score, recall_score,
    confusion_matrix, roc_curve, mean_squared_error, r2_score,
)
from scipy.stats import spearmanr
import lightgbm as lgb

from config_lexicon import (
    RAW_XLSX, OUT_DIR, FIG_DIR, CACHE_PKL, FEAT_PKL, VOTED_FEAT_PKL,
    MIN_VOTES, SMOOTH_K, POS_Q, NEG_Q, VOTE_BINS, VOTE_BIN_LABELS,
    POS_WORDS, NEG_WORDS, DEGREE_WORDS, NEGATION_WORDS,
    ASPECT_WORDS, CONCRETE_WORDS, is_content_word,
    RANDOM_SEED, TEST_SIZE,
)

warnings.filterwarnings("ignore")
jieba.setLogLevel(60)

plt.rcParams["font.sans-serif"] = ["PingFang SC", "Heiti TC", "Arial Unicode MS"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 150


def log(msg: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


# =================================================================== 1. 载入解析
def load_raw(limit: int | None = None) -> pd.DataFrame:
    """读取原始 Excel（带 pkl 缓存），并清洗成结构化字段。"""
    if os.path.exists(CACHE_PKL):
        df = pd.read_pickle(CACHE_PKL)
        log(f"读取缓存 {df.shape}")
    else:
        log("首次读取 Excel（约 15s）…")
        df = pd.read_excel(RAW_XLSX, engine="openpyxl")
        df.to_pickle(CACHE_PKL)

    if limit:
        df = df.sample(n=min(limit, len(df)), random_state=RANDOM_SEED).copy()

    # ---- 文本列去空白
    # pandas 3.0 下 astype(str) 会保留 NA → 必须先 fillna
    for c in ["标题", "评价正文"]:
        df[c] = df[c].fillna("").astype("object").map(lambda v: str(v)).replace(
            {"nan": "", "None": ""}
        ).str.strip()

    # ---- 投票字段：形如 "2/2 人认为此评论有用"，注意存在千分位逗号
    vote_str = df["有用人数"].astype(str).str.replace(",", "", regex=False)
    vote = vote_str.str.extract(r"^(\d+)/(\d+)")
    df["helpful_vote"] = pd.to_numeric(vote[0], errors="coerce")
    df["total_vote"] = pd.to_numeric(vote[1], errors="coerce")

    # ---- 数值/日期/文本型原始字段
    df["star"] = df["评论者打分"].astype(str).str.extract(r"([\d.]+)").astype(float)
    df["prod_avg_star"] = df["产品平均得分"].astype(str).str.extract(r"([\d.]+)").astype(float)
    df["prod_review_cnt"] = df["产品评论数量"].astype(str).str.extract(r"(\d+)").astype(float)
    df["price_raw"] = df["价格"].astype(str).str.replace(",", "", regex=False)
    df["price"] = df["price_raw"].str.extract(r"￥([\d.]+)").astype(float)
    df["pub_date"] = pd.to_datetime(df["发布时间"], format="%Y年%m月%d日", errors="coerce")

    n_price_miss = df["price"].isna().sum()
    if n_price_miss:
        # 价格缺失 → 用「同产品内」的价格众数填补，无则用全局中位数
        df["price"] = df.groupby("Product_ID")["price"].transform(
            lambda s: s.fillna(s.median())
        )
        df["price"] = df["price"].fillna(df["price"].median())
    log(f"字段解析完成；价格缺失填补 {n_price_miss} 条")

    # ---- 去掉明显重复行
    before = len(df)
    df = df.drop_duplicates(subset=["Product_ID", "评论者", "标题", "评价正文", "pub_date"])
    log(f"去重 {before - len(df)} 条，剩余 {len(df)} 条")
    return df


# ============================================================ 2. 标签：+ 诊断
def build_label(df: pd.DataFrame) -> pd.DataFrame:
    """
    标签构造三步走：
      Step1 有用率 r = helpful_vote / total_vote
      Step2 贝叶斯平滑  s = (x + K*p) / (y + K)，其中 p 为全局先验
      Step3 二分标签 —— 【关键】不做绝对阈值切分，而是在「同票数层级」内做相对分位切分

    为什么不用绝对阈值（如 s≥0.6 判正、s≤0.3 判负）？
      因为本数据全局先验 p≈0.835 极高 → s 的下界 = K*p/(y+K) 永远 > 0.3，
      负样本几乎不存在（实测负类占比不足 0.5%），且标签与 total_vote 强纠缠，
      模型会退化成「票数预测器」。详见 print_diagnosis 输出。
    """
    voted = df["total_vote"].notna() & (df["total_vote"] > 0)
    d = df[voted].copy()
    d["raw_rate"] = d["helpful_vote"] / d["total_vote"]

    p = d["helpful_vote"].sum() / d["total_vote"].sum()      # 全局加权先验
    K = SMOOTH_K
    d["smooth_rate"] = (d["helpful_vote"] + K * p) / (d["total_vote"] + K)

    d["vote_bin"] = pd.cut(d["total_vote"], bins=VOTE_BINS, labels=VOTE_BIN_LABELS,
                           include_lowest=True)

    # 组内相对分位
    def _qcut_pos(s):
        return s >= s.quantile(POS_Q)

    def _qcut_neg(s):
        return s <= s.quantile(NEG_Q)

    d["is_pos"] = d.groupby("vote_bin", observed=True)["smooth_rate"].transform(_qcut_pos)
    d["is_neg"] = d.groupby("vote_bin", observed=True)["smooth_rate"].transform(_qcut_neg)

    d["label"] = np.where(d["is_pos"], 1, np.where(d["is_neg"], 0, -1))

    # 过滤动作交给调用方，这里返回「带 label 的全部有投票样本」，避免重复分词
    d["_keep"] = (d["total_vote"] >= MIN_VOTES) & (d["label"] >= 0)
    return d, p


def print_diagnosis(full_voted: pd.DataFrame, p: float) -> None:
    """输出标签方案的诊断对比，是作业『方法论』章节的核心证据。"""
    log("\n" + "=" * 70)
    log("【标签诊断】为什么放弃「绝对阈值法」")
    log(f"  全局加权先验 p = {p:.4f}")
    log("  绝对阈值法负类占比（越低说明方案越不可用）：")
    for thr_pos, thr_neg in [(0.6, 0.3), (0.6, 0.4), (0.75, 0.5)]:
        for k_ in [2, 5, 10]:
            s = (full_voted["helpful_vote"] + k_ * p) / (full_voted["total_vote"] + k_)
            pos = (s >= thr_pos).sum()
            neg = (s <= thr_neg).sum()
            if neg > 0:
                log(f"    正≥{thr_pos} 负≤{thr_neg} K={k_:>2} → 正{pos:6d} 负{neg:5d} "
                    f"负类占比 {neg / (pos + neg):.3%}")
            else:
                log(f"    正≥{thr_pos} 负≤{thr_neg} K={k_:>2} → 负样本 0 条【方案失效】")
    log("=" * 70 + "\n")


# ================================================================ 3. 特征工程
SENT_SPLIT = re.compile(r"[。！？!?；;\n…]+|[~～]+")


def _sentiment_score(words: list[str]) -> tuple[float, int, int, float, float]:
    """词典法情感：返回 (极性得分, 正面词数, 负面词数, 强度, 矛盾度)"""
    pos_n = neg_n = 0
    strength = 0.0
    for i, w in enumerate(words):
        pol = 0
        if w in POS_WORDS:
            pol = 1
        elif w in NEG_WORDS:
            pol = -1
        if pol == 0:
            continue
        amp = 1.0
        # 回看 2 个窗口内的程度副词 / 否定词
        for prev in words[max(0, i - 2):i]:
            if prev in DEGREE_WORDS:
                amp *= DEGREE_WORDS[prev]
            if prev in NEGATION_WORDS:
                pol *= -1
        if pol > 0:
            pos_n += 1
            strength += amp
        else:
            neg_n += 1
            strength -= amp
    polarity = (strength) / max(pos_n + neg_n, 1)
    ambivalence = 1 - abs(pos_n - neg_n) / max(pos_n + neg_n, 1)  # 正负面都提 → 更辩证
    return polarity, pos_n, neg_n, abs(strength), ambivalence


def extract_text_features(text: str, title: str, aspect_words: set) -> dict:
    """单条评论的文本类特征（详实度 / 相关性 / 情感）"""
    # 防御：极端情况下传入非字符串
    text = "" if text is None or (isinstance(text, float) and np.isnan(text)) else str(text)
    title = "" if title is None or (isinstance(title, float) and np.isnan(title)) else str(title)
    words_raw = [w for w in pseg.cut(text) if w.word.strip()]
    words = [w.word for w in words_raw]
    tags = [w.flag for w in words_raw]

    content_cnt = sum(is_content_word(t) for t in tags)
    full_text = title + " " + text

    # 标题-正文重合度
    title_words = {w for w in jieba.cut(title) if len(w.strip()) > 1}
    overlap = (len(title_words & set(words)) / len(title_words)) if title_words else 0.0

    sents = [s for s in SENT_SPLIT.split(text) if s and s.strip()]
    polarity, pos_n, neg_n, strength, ambivalence = _sentiment_score(words)

    aspect_hit = {w for w in words if w in aspect_words}
    concrete_cnt = sum(1 for w in words if w in CONCRETE_WORDS)
    digits = sum(1 for ch in full_text if ch.isdigit())

    return {
        "char_len": len(text),
        "word_len": len(words),
        "title_char_len": len(title),
        "content_word_cnt": content_cnt,
        "info_density": content_cnt / max(len(words), 1),
        "sent_cnt": max(len(sents), 1),
        "avg_sent_len": len(words) / max(len(sents), 1),
        "digit_cnt": digits,
        "has_question": int("?" in text or "？" in text),
        "exclaim_cnt": text.count("!") + text.count("！"),
        "title_body_overlap": overlap,
        "aspect_hit_cnt": len(aspect_hit),
        "aspect_word_cnt": sum(1 for w in words if w in aspect_words),
        "concrete_word_cnt": concrete_cnt,
        "sent_polarity": polarity,
        "pos_word_cnt": pos_n,
        "neg_word_cnt": neg_n,
        "sent_strength": strength,
        "sent_ambivalence": ambivalence,
    }


def build_features(d: pd.DataFrame) -> pd.DataFrame:
    """在『有投票样本』上构造全部特征（结构类 + 文本类）"""
    log(f"开始提取文本特征：{len(d)} 条（jieba 分词，约需 1-3 分钟）…")
    t0 = time.time()

    feats = [
        extract_text_features(txt, ttl, ASPECT_WORDS)
        for txt, ttl in zip(d["评价正文"], d["标题"])
    ]
    X = pd.DataFrame(feats, index=d.index)
    d = pd.concat([d, X], axis=1)

    # ---------------- 评分行为特征
    d["rating_dev"] = d["star"] - d["prod_avg_star"]
    d["rating_dev_abs"] = d["rating_dev"].abs()
    d["is_extreme_rating"] = d["star"].isin([1.0, 5.0]).astype(int)

    # ---------------- 产品上下文 / 时序特征
    collection_date = d["pub_date"].max()
    d["days_since_pub"] = (collection_date - d["pub_date"]).dt.days

    d = d.sort_values(["Product_ID", "pub_date"])
    g = d.groupby("Product_ID", observed=True)
    d["review_rank_pct"] = g.cumcount() / g["Product_ID"].transform("size")
    d["prev_gap_days"] = g["pub_date"].diff().dt.days
    d["prev_gap_days"] = d["prev_gap_days"].fillna(d["prev_gap_days"].median())

    d["log_prod_review_cnt"] = np.log1p(d["prod_review_cnt"])
    d["log_price"] = np.log1p(d["price"])
    d["pub_year"] = d["pub_date"].dt.year
    d["pub_month"] = d["pub_date"].dt.month
    d["pub_quarter"] = d["pub_date"].dt.quarter
    d["pub_dow"] = d["pub_date"].dt.dayofweek
    d["is_weekend"] = (d["pub_dow"] >= 5).astype(int)

    # 文本长度的非线性项（有用性通常对长度边际递减）
    d["sqrt_char_len"] = np.sqrt(d["char_len"])
    d["log_char_len"] = np.log1p(d["char_len"])

    log(f"特征提取完成，用时 {time.time() - t0:.1f}s，共 {d.shape[1]} 列")
    return d


# ==================================================================== 4. 建模
CONTENT_FEATURES = [
    "char_len", "sqrt_char_len", "log_char_len", "word_len", "title_char_len",
    "content_word_cnt", "info_density", "sent_cnt", "avg_sent_len",
    "digit_cnt", "has_question", "exclaim_cnt", "title_body_overlap",
    "aspect_hit_cnt", "aspect_word_cnt", "concrete_word_cnt",
    "sent_polarity", "pos_word_cnt", "neg_word_cnt", "sent_strength", "sent_ambivalence",
    "star", "rating_dev", "rating_dev_abs", "is_extreme_rating",
]
CONTEXT_FEATURES = [
    "log_price", "log_prod_review_cnt", "prod_avg_star",
    "review_rank_pct", "prev_gap_days", "days_since_pub",
    "pub_year", "pub_month", "pub_quarter", "is_weekend",
]


def run_classification(d: pd.DataFrame) -> dict:
    """主任务：二分类。对比『仅内容特征』与『内容+上下文』两套模型。"""
    results = {}
    for name, feats in [
        ("A_内容特征", CONTENT_FEATURES),
        ("B_内容+上下文", CONTENT_FEATURES + CONTEXT_FEATURES),
    ]:
        X = d[feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
        y = d["label"].astype(int)
        Xtr, Xte, ytr, yte = train_test_split(
            X, y, test_size=TEST_SIZE, random_state=RANDOM_SEED, stratify=y
        )

        # ---- Logistic Regression（可解释性强，看系数）
        scaler = StandardScaler().fit(Xtr)
        lr = LogisticRegression(max_iter=2000, C=1.0, class_weight="balanced",
                                random_state=RANDOM_SEED)
        lr.fit(scaler.transform(Xtr), ytr)
        p_lr = lr.predict_proba(scaler.transform(Xte))[:, 1]

        # ---- 随机森林（并行集成树，作为与 GBDT 互为对照的第二棵“非线性基准”）
        #      说明：本任务不引入 KNN —— 35 维特征下距离度量退化，且无可解释性。
        rf = RandomForestClassifier(
            n_estimators=300, max_features="sqrt", min_samples_leaf=5,
            class_weight="balanced_subsample", n_jobs=-1, random_state=RANDOM_SEED,
        )
        rf.fit(Xtr, ytr)
        p_rf = rf.predict_proba(Xte)[:, 1]

        # ---- LightGBM（梯度提升树，主模型）
        gbm = lgb.LGBMClassifier(
            n_estimators=400, learning_rate=0.05, num_leaves=31,
            subsample=0.9, subsample_freq=1, colsample_bytree=0.9,
            min_child_samples=30, random_state=RANDOM_SEED, verbose=-1,
        )
        gbm.fit(Xtr, ytr)
        p_gbm = gbm.predict_proba(Xte)[:, 1]

        metrics = {}
        for mname, pred in [("LogisticRegression", p_lr),
                            ("RandomForest", p_rf),
                            ("LightGBM", p_gbm)]:
            yhat = (pred >= 0.5).astype(int)
            metrics[mname] = {
                "AUC": round(roc_auc_score(yte, pred), 4),
                "Accuracy": round(accuracy_score(yte, yhat), 4),
                "F1": round(f1_score(yte, yhat), 4),
                "Precision": round(precision_score(yte, yhat), 4),
                "Recall": round(recall_score(yte, yhat), 4),
                "混淆矩阵": confusion_matrix(yte, yhat).tolist(),
            }
            log(f"  [{name}] {mname:20s} AUC={metrics[mname]['AUC']:.4f} "
                f"Acc={metrics[mname]['Accuracy']:.4f} F1={metrics[mname]['F1']:.4f}")

        # LightGBM 特征重要性（gain）
        imp = pd.Series(gbm.booster_.feature_importance("gain"), index=feats)
        imp = imp.sort_values(ascending=False)
        # 随机森林特征重要性（基尼不纯度下降）
        rf_imp = pd.Series(rf.feature_importances_, index=feats).sort_values(ascending=False)

        results[name] = {
            "n_train": int(len(Xtr)), "n_test": int(len(Xte)),
            "features": feats, "metrics": metrics,
            "importance": {k: float(v) for k, v in imp.items()},
            "rf_importance": {k: float(v) for k, v in rf_imp.items()},
            "lr_coef": dict(zip(feats, np.round(lr.coef_[0], 4))),
            "_imp_series": imp,
            "_rf_imp_series": rf_imp,
            "_roc": {"lr": roc_curve(yte, p_lr), "rf": roc_curve(yte, p_rf),
                     "gbm": roc_curve(yte, p_gbm), "yte": yte},
        }
    return results


def run_regression(all_voted: pd.DataFrame) -> dict:
    """辅任务：回归预测平滑有用率（稳健性检验，覆盖全部有投票样本）。"""
    feats = CONTENT_FEATURES + CONTEXT_FEATURES
    feats = [f for f in feats if f in all_voted.columns]
    X = all_voted[feats].astype(float).replace([np.inf, -np.inf], np.nan).fillna(0)
    y = all_voted["smooth_rate"]
    Xtr, Xte, ytr, yte = train_test_split(X, y, test_size=TEST_SIZE, random_state=RANDOM_SEED)

    gbm = lgb.LGBMRegressor(n_estimators=400, learning_rate=0.05, num_leaves=31,
                            random_state=RANDOM_SEED, verbose=-1)
    gbm.fit(Xtr, ytr)
    pred = gbm.predict(Xte)
    rho, _ = spearmanr(yte, pred)
    res = {
        "n": int(len(X)),
        "RMSE": round(float(np.sqrt(mean_squared_error(yte, pred))), 4),
        "R2": round(float(r2_score(yte, pred)), 4),
        "Spearman": round(float(rho), 4),
        "baseline_RMSE": round(float(np.sqrt(mean_squared_error(yte, np.full(len(yte), y.mean())))), 4),
    }
    log(f"  [回归] RMSE={res['RMSE']:.4f} (基线{res['baseline_RMSE']:.4f}) "
        f"R²={res['R2']:.4f} Spearman={res['Spearman']:.4f}")
    return res


# ==================================================================== 5. 图表
CN_NAME = {
    "char_len": "正文字符数", "sqrt_char_len": "字符数(平方根)", "log_char_len": "字符数(对数)",
    "word_len": "分词词数", "title_char_len": "标题长度", "content_word_cnt": "实词数",
    "info_density": "信息有效密度", "sent_cnt": "句子数", "avg_sent_len": "平均句长",
    "digit_cnt": "数字出现次数", "has_question": "是否含问号", "exclaim_cnt": "感叹号数",
    "title_body_overlap": "标题-正文重合度", "aspect_hit_cnt": "维度命中数",
    "aspect_word_cnt": "维度词频次", "concrete_word_cnt": "具象描述词数",
    "sent_polarity": "情感极性", "pos_word_cnt": "正面词数", "neg_word_cnt": "负面词数",
    "sent_strength": "情感强度", "sent_ambivalence": "情感矛盾度",
    "star": "评论星级", "rating_dev": "评分偏离(带方向)", "rating_dev_abs": "评分偏离(绝对值)",
    "is_extreme_rating": "极端评分", "log_price": "价格(对数)",
    "log_prod_review_cnt": "产品评论数(对数)", "prod_avg_star": "产品平均分",
    "review_rank_pct": "产品内时序分位", "prev_gap_days": "同产品间隔天数",
    "days_since_pub": "评论距今天数", "pub_year": "发布年", "pub_month": "发布月",
    "pub_quarter": "发布季度", "is_weekend": "是否周末发",
}


def make_plots(d: pd.DataFrame, results: dict, reg_res: dict, all_voted: pd.DataFrame) -> None:
    """产出作业用图表"""
    # 图1：标签分布对比
    fig, axes = plt.subplots(1, 3, figsize=(15, 4.2))
    ax = axes[0]
    ax.hist(d["raw_rate"], bins=20, color="#3b7dd8", alpha=.85)
    ax.set_title("① 原始有用率分布（多票分层合并）")
    ax.set_xlabel("有用率 r = x/y"); ax.set_ylabel("评论数")

    ax = axes[1]
    cnt = d.groupby(["vote_bin", "label"], observed=True).size().unstack(fill_value=0)
    cnt = cnt.reindex(VOTE_BIN_LABELS).fillna(0)
    x_pos = np.arange(len(cnt)); w = 0.38
    ax.bar(x_pos - w/2, cnt.get(0, pd.Series(0, index=cnt.index)), w, label="低有用(负类)", color="#5b9bd5")
    ax.bar(x_pos + w/2, cnt.get(1, pd.Series(0, index=cnt.index)), w, label="高有用(正类)", color="#c0504d")
    ax.set_xticks(x_pos); ax.set_xticklabels(cnt.index, rotation=30, fontsize=9)
    ax.set_title("② 分层相对法的正负样本均衡性"); ax.set_ylabel("评论数"); ax.legend(fontsize=9)

    ax = axes[2]
    for name, color in [("A_内容特征", "#c0504d"), ("B_内容+上下文", "#3b7dd8")]:
        fpr, tpr, _ = results[name]["_roc"]["gbm"]
        ax.plot(fpr, tpr, color=color, lw=1.6,
                label=f"{name}·LightGBM AUC={results[name]['metrics']['LightGBM']['AUC']:.3f}")
    lr_fpr, lr_tpr, _ = results["B_内容+上下文"]["_roc"]["lr"]
    rf_fpr, rf_tpr, _ = results["B_内容+上下文"]["_roc"]["rf"]
    ax.plot(lr_fpr, lr_tpr, color="#7f7f7f", lw=1.2, ls="--",
            label=f"逻辑回归(全特征) AUC={results['B_内容+上下文']['metrics']['LogisticRegression']['AUC']:.3f}")
    ax.plot(rf_fpr, rf_tpr, color="#e8a33d", lw=1.2, ls="-.",
            label=f"随机森林(全特征) AUC={results['B_内容+上下文']['metrics']['RandomForest']['AUC']:.3f}")
    ax.plot([0, 1], [0, 1], color="#999", lw=.8, ls=":")
    ax.set_title("③ ROC 曲线"); ax.set_xlabel("FPR"); ax.set_ylabel("TPR"); ax.legend(fontsize=7.5)
    plt.tight_layout(); plt.savefig(f"{FIG_DIR}/fig1_标签与ROC.png"); plt.close()

    # 图2：双算法特征重要性 + 一致性验证（证明结论不是单一算法的产物）
    full = results["B_内容+上下文"]
    imp_lgb, imp_rf = full["_imp_series"], full["_rf_imp_series"]
    rank_lgb = imp_lgb.rank(ascending=False)
    rank_rf = imp_rf.rank(ascending=False)
    rho = spearmanr(rank_lgb.values, rank_rf.values)[0]
    top_inter = len(set(imp_lgb.head(10).index) & set(imp_rf.head(10).index))

    fig, axes = plt.subplots(2, 2, figsize=(15, 10.5))

    for ax, (imp, title, unit) in zip(
        axes[0],
        [(imp_lgb, "LightGBM（累计增益 gain）", "累计增益贡献"),
         (imp_rf, "随机森林（基尼不纯度下降）", "平均不纯度下降")],
    ):
        sub = imp.head(14)[::-1]
        labels = [CN_NAME.get(i, i) for i in sub.index]
        colors = ["#c0504d" if k in CONTEXT_FEATURES else "#3b7dd8" for k in sub.index]
        ax.barh(labels, sub.values, color=colors)
        ax.set_title(f"{title}：全特征模型", fontsize=11)
        ax.set_xlabel(unit, fontsize=9)
        ax.text(0.02, 0.03, "红=产品/曝光上下文   蓝=评论内容",
                transform=ax.transAxes, fontsize=8, color="#555")

    # (1,0) 排名迁移斜率图：两条线越平行 → 两种算法认定的重要性排序越一致
    ax = axes[1][0]
    top = list(imp_lgb.head(15).index)
    y_l, y_r = [rank_lgb[f] for f in top], [rank_rf[f] for f in top]
    for yl, yr, f in zip(y_l, y_r, top):
        c = "#c0504d" if f in CONTEXT_FEATURES else "#3b7dd8"
        ax.plot([0, 1], [yl, yr], marker="o", ms=5, lw=1.3, color=c, alpha=.85)
        ax.text(-0.04, yl, CN_NAME.get(f, f), ha="right", va="center", fontsize=8)
        ax.text(1.04, yr, f"第{int(yr)}名", ha="left", va="center", fontsize=8)
    ax.set_xlim(-0.75, 1.5); ax.set_xticks([0, 1])
    ax.set_xticklabels(["LightGBM 排名", "随机森林 排名"], fontsize=10)
    ax.invert_yaxis(); ax.set_ylabel("重要性排名（越靠前越小）")
    ax.set_title(f"Top15 特征排名迁移：Spearman ρ = {rho:.3f}，Top10 交集 {top_inter}/10",
                 fontsize=11)
    ax.tick_params(axis="y", left=False, labelleft=False)

    # (1,1) 三模型 AUC 对比
    ax = axes[1][1]
    models = ["LogisticRegression", "RandomForest", "LightGBM"]
    short = ["逻辑回归", "随机森林", "LightGBM"]
    w, idx = 0.38, np.arange(3)
    for i, (gname, c) in enumerate([("A_内容特征", "#c0504d"), ("B_内容+上下文", "#3b7dd8")]):
        vals = [results[gname]["metrics"][m]["AUC"] for m in models]
        ax.bar(idx + (i - 0.5) * w, vals, w, color=c, label=gname.replace("_", " "))
        for j, v in enumerate(vals):
            ax.text(j + (i - 0.5) * w, v + 0.008, f"{v:.3f}", ha="center", fontsize=8.5)
    ax.set_xticks(idx); ax.set_xticklabels(short, fontsize=10)
    ax.set_ylim(0.4, 1.0); ax.set_ylabel("AUC"); ax.legend(fontsize=9)
    ax.set_title("三模型对比（未引入 KNN：高维下距离退化且不可解释）", fontsize=11)
    ax.grid(alpha=.25, axis="y")

    plt.tight_layout(); plt.savefig(f"{FIG_DIR}/fig2_特征重要性.png"); plt.close()

    # 图3：核心特征的单调关系（分箱均值）
    keys = [("char_len", "正文字符数"), ("info_density", "信息有效密度"),
            ("aspect_hit_cnt", "维度命中数"), ("days_since_pub", "评论距今天数"),
            ("log_prod_review_cnt", "产品评论数(对数)"), ("rating_dev_abs", "评分偏离(绝对值)")]
    fig, axes = plt.subplots(2, 3, figsize=(15, 7))
    for ax, (k, nm) in zip(axes.ravel(), keys):
        sub = d[[k, "smooth_rate"]].copy()
        sub["bin"] = pd.qcut(sub[k], 8, duplicates="drop")
        prof = sub.groupby("bin", observed=True)["smooth_rate"].mean()
        ax.plot(range(len(prof)), prof.values, marker="o", color="#c0504d", lw=1.6, ms=5)
        ax.set_xticks(range(len(prof)))
        ax.set_xticklabels([f"Q{i+1}" for i in range(len(prof))], fontsize=8)
        ax.set_title(f"{nm} → 平均平滑有用率", fontsize=10)
        ax.set_ylabel("平滑有用率", fontsize=9); ax.grid(alpha=.25)
    plt.tight_layout(); plt.savefig(f"{FIG_DIR}/fig3_特征与有用率关系.png"); plt.close()

    # 图4：逻辑回归系数（全特征，标准化后 → 可比）
    coef = pd.Series(results["B_内容+上下文"]["lr_coef"]).sort_values()
    top = pd.concat([coef.head(10), coef.tail(10)])
    labels = [CN_NAME.get(i, i) for i in top.index]
    colors = ["#4e9a51" if v > 0 else "#c0504d" for v in top.values]
    plt.figure(figsize=(9, 6))
    plt.barh(labels, top.values, color=colors)
    plt.axvline(0, color="#333", lw=.8)
    plt.title("逻辑回归系数（已标准化，↑正向影响有用性 / ↓负向）")
    plt.xlabel("系数值"); plt.tight_layout()
    plt.savefig(f"{FIG_DIR}/fig4_逻辑回归系数.png"); plt.close()

    log(f"图表已输出至 {FIG_DIR}")


# ====================================================================== main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=None, help="抽样条数（冒烟测试用）")
    ap.add_argument("--skip-nlp", action="store_true", help="复用已缓存的特征文件")
    args = ap.parse_args()

    df = load_raw(args.limit)

    # 诊断用：『全量有投票样本』
    voted_all = df[df["total_vote"].notna() & (df["total_vote"] > 0)].copy()
    p_prior = voted_all["helpful_vote"].sum() / voted_all["total_vote"].sum()
    print_diagnosis(voted_all, p_prior)

    # ---- 标签 + 特征：只对「有投票样本」做一次分词，供主/辅任务复用
    voted, p = build_label(df)
    log(f"有投票样本 {len(voted)} 条，其中进入二分类建模 {int(voted['_keep'].sum())} 条")

    # 注意：抽样模式不复用/不写入全量缓存，避免污染
    use_cache = (args.limit is None) and os.path.exists(VOTED_FEAT_PKL)
    if args.skip_nlp and use_cache:
        voted = pd.read_pickle(VOTED_FEAT_PKL)
        log(f"复用特征缓存 {voted.shape}")
    else:
        voted = build_features(voted)
        if args.limit is None:
            voted.to_pickle(VOTED_FEAT_PKL)

    d_full = voted[voted["_keep"]].copy()

    # ------------------------------------------------------------------
    # 【关键清洗】正文去重 —— 不做这一步会严重高估模型效果
    #   数据缺陷：同一条评论正文平均被关联到 2.04 个产品（最多出现 16 次），
    #   跨产品重复占比 42.2%。39,094 条建模样本里实际只有 19,156 条唯一正文。
    #   若不去重，随机切分下同一正文会同时落在 train/test → 文本级泄漏，
    #   完全生长的随机森林可“背答案”把 AUC 虚抬到 0.95（实测），失去泛化意义。
    #   处理：同一正文保留 total_vote 最大的一条（信息最完整的观测）。
    # ------------------------------------------------------------------
    n_before = len(d_full)
    d = d_full.sort_values("total_vote", ascending=False) \
              .drop_duplicates("评价正文", keep="first").copy()
    log(f"正文去重：{n_before} → {len(d)} 条（剩余唯一正文 {d['评价正文'].nunique()} 条）")
    log(f"二分类样本：{len(d)} 条，正类占比 {d['label'].mean():.3f}")

    # ---- 辅任务：回归（覆盖全部有投票样本，稳健性检验）
    reg_res = None
    if len(voted) > 5000:
        log("开始辅任务：回归（全量有投票样本）…")
        reg_res = run_regression(voted)
    else:
        log("样本过小，跳过回归任务")

    # ---- 建模
    log("开始主任务：二分类建模…")
    results = run_classification(d)

    # ---- 图表
    make_plots(d, results, reg_res, voted)

    # ---- 指标落盘
    _full = results["B_内容+上下文"]
    _rho = float(spearmanr(_full["_imp_series"].rank(ascending=False).values,
                           _full["_rf_imp_series"].rank(ascending=False).values)[0])
    _inter = len(set(_full["_imp_series"].head(10).index)
                 & set(_full["_rf_imp_series"].head(10).index))

    out = {
        "样本构成": {
            "原始评论总数": int(len(df)),
            "有投票评论数": int((df["total_vote"].notna() & (df["total_vote"] > 0)).sum()),
            "有投票占比": round(float((df["total_vote"].notna() & (df["total_vote"] > 0)).mean()), 4),
            "无投票评论数(不参与建模/不补标签)": int(df["total_vote"].isna().sum()),
            "二分类样本_去重前": n_before,
            "二分类样本_去重后": int(len(d)),
            "唯一正文数": int(d["评价正文"].nunique()),
            "正类占比": round(float(d["label"].mean()), 4),
        },
        "标签参数": {
            "全局先验p": round(float(p), 4),
            "贝叶斯平滑K": SMOOTH_K,
            "最小投票门槛": MIN_VOTES,
            "组内分位(正/负)": [POS_Q, NEG_Q],
        },
        "分类结果": {k: {"n_train": v["n_train"], "n_test": v["n_test"],
                        "metrics": v["metrics"]} for k, v in results.items()},
        "特征重要性_全模型": results["B_内容+上下文"]["importance"],
        "随机森林特征重要性_全模型": results["B_内容+上下文"]["rf_importance"],
        "RF与LGBM排名一致性": {
            "Spearman": round(_rho, 4),
            "Top10交集数": _inter,
            "Top10": {
                "LightGBM": list(_full["_imp_series"].head(10).index),
                "RandomForest": list(_full["_rf_imp_series"].head(10).index),
            },
        },
        "回归结果": reg_res,
    }
    with open(f"{OUT_DIR}/metrics.json", "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    log(f"指标已写入 {OUT_DIR}/metrics.json")

    # 覆盖率：各分位数主角 Ob
    log("\n" + "=" * 70)
    log("【结论速览】")
    log(f"  随机森林 vs LightGBM 重要性排序一致性：Spearman ρ={_rho:.4f}，Top10 交集 {_inter}/10")
    a = results["A_内容特征"]["metrics"]["LightGBM"]["AUC"]
    b = results["B_内容+上下文"]["metrics"]["LightGBM"]["AUC"]
    log(f"  仅用内容特征 AUC = {a:.4f}；加入上下文后 AUC = {b:.4f}（提升 {b - a:+.4f}）")
    if reg_res:
        log(f"  回归任务 R² = {reg_res['R2']:.4f}（基线 RMSE {reg_res['baseline_RMSE']:.4f}）")
    log("=" * 70)


if __name__ == "__main__":
    main()
