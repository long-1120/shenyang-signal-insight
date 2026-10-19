# -*- coding: utf-8 -*-
"""make_report_figs.py —— 报告专用图：图1-1 分层流转、图2-1 质量维度汇总。"""
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import taxi_common as tc

tc.apply_theme()
IMG = tc.IMAGE_DIR

# ============ 图1-1 数据分层流转
fig, ax = plt.subplots(figsize=(10, 4.6))
ax.set_xlim(0, 10); ax.set_ylim(0, 6); ax.axis("off")

def box(x, y, w, h, text, fc, ec, tc_color="#1F2937", fs=9.5):
    b = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.08",
                       facecolor=fc, edgecolor=ec, linewidth=1.2)
    ax.add_patch(b)
    ax.text(x+w/2, y+h/2, text, ha="center", va="center", fontsize=fs, color=tc_color)

def arrow(x1, y1, x2, y2):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>",
                 mutation_scale=13, color="#8A929E", linewidth=1.3))

# 四层列
box(0.2, 3.2, 1.9, 1.1, "ODS 原始层\ntrain_100k.csv\n100,000 趟 / 9 列", "#F4F6F8", tc.GRAY_DARK)
box(2.5, 3.2, 1.9, 1.1, "清洗与校验\n空轨迹 367 / 越界 15\n重复 0", "#FFFFFF", tc.AMBER)
box(4.8, 3.9, 1.9, 0.9, "DWD 明细层\ndwd_trip 99,618 趟", tc.MAIN_LIGHT, tc.MAIN)
box(4.8, 2.6, 1.9, 0.9, "DIM 维度层\ndim_stand 62 站台", tc.MAIN_LIGHT, tc.MAIN)
box(7.1, 3.2, 2.6, 1.1, "ADS 应用层\n网格 / 区域 / 潮汐\n停留结果（非个人粒度）", tc.MAIN_LIGHT, tc.MAIN)
arrow(2.1, 3.75, 2.5, 3.75)
arrow(4.4, 3.9, 4.8, 4.35)
arrow(4.4, 3.6, 4.8, 3.05)
arrow(6.7, 4.35, 7.1, 4.0)
arrow(6.7, 3.05, 7.1, 3.6)
# 弃用输入
box(2.5, 1.3, 1.9, 0.8, "剔除：空轨迹 / 越界首点\n（0.38%，不进入明细）", "#FBEDED", tc.RED, tc_color=tc.RED, fs=8.5)
arrow(3.45, 3.2, 3.45, 2.1)
# 底部稽核条
box(0.2, 0.2, 9.5, 0.7, "贯穿全流程：稽核表 dq_check_result（16 项，9 通过 / 6 警告 / 1 不通过）　+　运行日志与缓存",
    "#1F2937", "#1F2937", tc_color="white", fs=9.5)
ax.set_title("数据分层流转与质量控制节点", fontsize=12, fontweight="bold", color=tc.INK, pad=10)
fig.savefig(IMG / "R_图1-1_分层流转.png", dpi=200)
plt.close(fig)

# ============ 图2-1 质量维度汇总（堆叠横向条）
dims = ["完整性", "规范性", "唯一性", "一致性", "准确性", "时效性", "代表性"]
pas = [1, 2, 1, 2, 2, 0, 1]
warn = [1, 1, 1, 0, 0, 1, 2]
fail = [1, 0, 0, 0, 0, 0, 0]
# 排序：按问题项数
order = sorted(range(len(dims)), key=lambda i: (fail[i], warn[i]), reverse=True)
dims = [dims[i] for i in order]; pas = [pas[i] for i in order]
warn = [warn[i] for i in order]; fail = [fail[i] for i in order]

fig, ax = plt.subplots(figsize=(9.5, 4.2))
y = range(len(dims))[::-1]
yp = list(y)
c_pass, c_warn, c_fail = tc.GRAY_DARK, tc.AMBER, tc.RED
left = [0]*len(dims)
for vals, color, lab in [(fail, c_fail, "不通过"), (warn, c_warn, "警告"), (pas, c_pass, "通过")]:
    ax.barh(list(y), vals, left=left, color=color, label=lab, edgecolor="white", height=0.62)
    for i, v in enumerate(vals):
        if v > 0:
            ax.text(left[i]+v/2, list(y)[i], str(v), ha="center", va="center",
                    color="white", fontsize=10, fontweight="bold")
    left = [left[i]+vals[i] for i in range(len(vals))]
ax.set_yticks(list(y)); ax.set_yticklabels(dims, fontsize=11)
ax.set_xlabel("检查项数")
ax.set_xticks(range(0, 4))
ax.legend(loc="lower right", ncol=3, frameon=False)
ax.grid(axis="y", visible=False)
ax.set_title("16 项检查：通过 9、警告 6、不通过 1", fontsize=12, fontweight="bold", color=tc.INK, pad=10)
fig.tight_layout()
fig.savefig(IMG / "R_图2-1_质量维度汇总.png", dpi=200)
plt.close(fig)
print("报告专用图已生成：R_图1-1、R_图2-1")
