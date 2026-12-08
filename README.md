# 网络评论有用性预测建模

从大规模商品评论中构建分层相对标签，系统比较「纯内容特征」与「含产品 / 曝光上下文的全特征」模型，并配套标签泄漏检查、消融、自训练、稳健性与敏感性分析。

## 目录结构

```
├── src/                 # 主模型 + 特征、诊断、去重与报告生成脚本
├── results/             # 指标 JSON（AUC、消融、稳健性、敏感性等）
├── docs/
│   ├── DATA.md
│   └── METHODOLOGY.md   # 完整建模报告（含结论与图表说明）
├── data/sample/            # 随仓库附带的练习数据与在线预览
└── requirements.txt
```

## 数据说明

脚本按相对路径读取项目根下的 `网络评论原始数据(1).xlsx`（常量见 `src/config_lexicon.py`、`src/find_duplicates.py`）；部分脚本以 `BASE = "."` 定位项目根，请**在项目根目录运行**。

> **随仓库附带的练习数据已脱敏、合成或来自公开数据集，不含任何个人身份信息、密钥或隐私内容。** 数据来源、字段含义、文件格式与注意事项见 [`docs/DATA.md`](docs/DATA.md)，下载入口见下方「练习数据」。

## 练习数据 · 查看 / 下载

本仓库附带可直接用于练习的数据。在 GitHub 上点开 CSV 可**在线查看表格**，进入文件详情页后用 `Raw` 或 `Download` **下载**；也可以 `git clone` 整个仓库一次性取回。

| 文件 | 格式 | 规模 | 大小 | 性质 |
|---|---|---|---|---|
| [`data/sample/review_preview_200.csv`](data/sample/review_preview_200.csv) | CSV | 200 行 × 11 列 | 54 KB | 在线预览（前 200 行） |
| [`data/sample/网络评论原始数据(1).xlsx`](data/sample/网络评论原始数据(1).xlsx) | XLSX | 600 行 × 11 列 | 49 KB | 合成样本（非真实评论） |

清单与合规说明见 [`data/sample/README.md`](data/sample/README.md)，完整字段字典见 [`docs/DATA.md`](docs/DATA.md)。

[查看全部 6 个项目的数据总览 →](DATA_CATALOG.md)

### 放到脚本能读的位置

```bash
cp "data/sample/网络评论原始数据(1).xlsx" "./网络评论原始数据(1).xlsx"
python src/review_helpfulness.py
```

## 运行 / 使用

### 环境准备

```bash
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

### 运行步骤

```bash
# 将原始数据放到项目根目录后
python src/review_helpfulness.py        # 主建模流程
python src/leakage_check.py             # 标签泄漏对照
python src/robustness.py                # 稳健性检验
python src/sensitivity.py               # 敏感性分析
python src/find_duplicates.py           # 正文去重清单
python src/generate_report_figures.py   # 生成图表到 figures/
```

## 结果摘要

全特征 LightGBM 模型 AUC = 0.8192；纯内容特征仅 0.6316，加入产品 / 曝光上下文后提升 +0.1876。完整结论见 `docs/METHODOLOGY.md`，预生成指标见 `results/`。

## 复现与注意事项

- 原始评论数据与 18MB 的重复评论清单均不入库；运行 `find_duplicates.py` 才会生成。
- 图表 PNG 为运行产物，由 `generate_report_figures.py` 生成。
- 评论文本可能含用户生成内容，自备数据请先脱敏。

## 许可

代码与文档采用 [MIT](LICENSE) 许可。原始数据权利归原提供方所有；第三方库与数据集请遵守各自许可与引用要求。
