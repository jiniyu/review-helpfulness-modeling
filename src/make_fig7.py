# -*- coding: utf-8 -*-
"""
生成 PPT 第 8 页使用的黑白消融柱状图（figures/fig7_消融柱状图.png）

数据来源：robustness.json 的 A_分组消融（正文去重后，双算法累计 AUC）
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

plt.rcParams["font.sans-serif"] = ["PingFang SC", "Heiti TC", "Arial Unicode MS"]
plt.rcParams["axes.unicode_minus"] = False

labels = ["仅文本\n详实度", "+内容\n相关性", "+情感", "+评分\n行为", "+产品\n上下文", "+时间\n曝光代理"]
lgb = [0.5522, 0.5505, 0.5704, 0.6316, 0.7838, 0.8192]
rf = [0.5495, 0.5582, 0.5703, 0.6228, 0.7621, 0.8062]

x = np.arange(6)
w = 0.34
fig, ax = plt.subplots(figsize=(9, 4.6), dpi=200)
ax.bar(x - w / 2, lgb, w, color="#1A1A1A", label="LightGBM")
ax.bar(x + w / 2, rf, w, color="#B0B0B0", label="RandomForest",
       edgecolor="#1A1A1A", linewidth=0.5)
for i, (a, b) in enumerate(zip(lgb, rf)):
    ax.text(i - w / 2, a + 0.012, f"{a:.3f}", ha="center", fontsize=8.5,
            color="#1A1A1A", fontweight="bold")
    ax.text(i + w / 2, b + 0.012, f"{b:.3f}", ha="center", fontsize=8.5,
            color="#555555")

ax.annotate("", xy=(4.5, 0.7838), xytext=(3.5, 0.6316),
            arrowprops=dict(arrowstyle="->", color="#8B2E2E", lw=1.8))
ax.text(4.05, 0.70, "+0.152", fontsize=10, color="#8B2E2E", fontweight="bold")

ax.set_xticks(x)
ax.set_xticklabels(labels, fontsize=9.5)
ax.set_ylim(0.5, 0.90)
ax.set_ylabel("累计 AUC", fontsize=10)
ax.legend(frameon=False, fontsize=9.5, loc="upper left")
ax.spines[["top", "right"]].set_visible(False)
ax.grid(alpha=.20, axis="y")
ax.axhline(0.5, color="#999999", lw=0.8, ls=":")
ax.text(5.55, 0.507, "随机基线", fontsize=8, color="#777777", ha="right")

plt.tight_layout()
plt.savefig("figures/fig7_消融柱状图.png")
plt.close()
print("已生成 figures/fig7_消融柱状图.png")
