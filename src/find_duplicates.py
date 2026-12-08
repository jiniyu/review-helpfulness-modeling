# -*- coding: utf-8 -*-
"""
查找「同一条评论被挂载到多个产品下」的重复记录，输出可核对的清单 CSV

判定口径：评论者 + 评价正文 + 发布时间 三者完全相同，且横跨多个不同 Product_ID
这个口径比单看正文更严格，能排除"不同人写了同样的话"的情况

输出：./重复评论清单.csv
"""
import pandas as pd
import warnings

warnings.filterwarnings("ignore")

SRC = "./网络评论原始数据(1).xlsx"
OUT = "./重复评论清单.csv"

# 投票字段带千分位逗号，需转数值后才能判断组内是否一致
df = pd.read_excel(SRC, engine="openpyxl")
df["_vote"] = (df["有用人数"].astype("string")
               .str.replace(",", "", regex=False)
               .str.extract(r"^(\d+)/(\d+)")[0].astype("float"))
df["_total"] = (df["有用人数"].astype("string")
                .str.replace(",", "", regex=False)
                .str.extract(r"^(\d+)/(\d+)")[1].astype("float"))

KEY = ["评论者", "评价正文", "发布时间"]
# pandas 3.0 下 astype(str) 不会把 NA 转成字符串，必须先 fillna
df["_key"] = (df["评论者"].fillna("").astype(str) + "|"
              + df["评价正文"].fillna("").astype(str) + "|"
              + df["发布时间"].fillna("").astype(str))

g = df.groupby("_key")
dup = g.filter(lambda x: len(x) > 1 and x["Product_ID"].nunique() > 1)

rows = []
for key, sub in dup.groupby("_key"):
    rows.append({
        "评论者": sub["评论者"].iloc[0],
        "发布时间": sub["发布时间"].iloc[0],
        "评价正文": str(sub["评价正文"].iloc[0])[:80],
        "正文长度": int(sub["评价正文"].iloc[0].__len__()),
        "重复行数": len(sub),
        "横跨产品数": sub["Product_ID"].nunique(),
        "有用票数是否一致": "一致" if sub["_vote"].nunique(dropna=True) <= 1 else "不一致",
        "总票数是否一致": "一致" if sub["_total"].nunique(dropna=True) <= 1 else "不一致",
        "涉及Product_ID": " ".join(map(str, sorted(sub["Product_ID"].unique()))),
        "涉及产品名称": " ；".join(str(x)[:24] for x in sub["产品名称"].unique()[:6]),
        "有投票": "是" if sub["_vote"].notna().any() else "否",
    })

res = pd.DataFrame(rows).sort_values(
    ["横跨产品数", "重复行数"], ascending=False).reset_index(drop=True)

print(f"原始行数        : {len(df):,}")
print(f"重复组数        : {len(res):,}")
print(f"涉及行数        : {len(dup):,}  ({100*len(dup)/len(df):.1f}%)")
print(f"其中横跨多产品  : {int((res['横跨产品数'] > 1).sum()):,} 组")
print(f"有投票的重复行  : {int((dup['_vote'].notna()).sum()):,}")
res.to_csv(OUT, index=False, encoding="utf-8-sig")
print(f"\n已保存: {OUT}")
print("\n重复最严重的前 8 组:")
print(res.head(8)[["评论者", "重复行数", "横跨产品数",
                    "有用票数是否一致", "评价正文"]].to_string(index=False))
