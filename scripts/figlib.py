# -*- coding: utf-8 -*-
# 论文图表工具箱：可复用的 matplotlib 绘图函数，统一学术配色/字号/线宽。
# 设计目标：结构性示意图（流程框图/分类树/管线图）与规范数据图一站式产出，
#           图内文字强制禁括号与破折号，数据图禁止无刻度的"示意"假图。
# 运行环境：D:\Anaconda\python.exe，python-docx 无关；需 matplotlib。
# 用法：在外部写一个 make_figures.py，import 本模块后调用各函数；不要 print 中文到终端。
#
# 重要约束（与 references/figures.md 一致）：
#   1) 图内禁标题（无 set_title/suptitle），标题信息由 docx 图注承载；
#   2) 结构图禁图例，用颜色/位置自解释；
#   3) 图内文字禁中文括号（）与破折号——，需要解释另起正文；
#   4) 数据图必须传入真实数值，禁止造无刻度示意柱状图；
#   5) 中文字体用 SimHei，避免 Unicode 上下标（写 CO2 不写 CO₂）。

import os
import matplotlib
matplotlib.use("Agg")  # 无界面后端，纯文件输出
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

# ---- 全局样式常量（统一观感，避免各图风格漂移）----
plt.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei"]  # 中文字体
plt.rcParams["axes.unicode_minus"] = False                        # 负号正常显示
plt.rcParams["font.size"] = 14

# 学术柔和配色：每项为 (填充色, 描边色)；循环取用，保证多框/多列一致协调
PALETTE = [
    ("#dbe5f1", "#4a6fa5"),  # 蓝
    ("#dce9d8", "#5a8a5a"),  # 绿
    ("#f3e3cc", "#c08a3e"),  # 橙
    ("#e8e8e8", "#7a7a7a"),  # 灰
    ("#e6dcea", "#8a6aa0"),  # 紫
]
GREY_FILL, GREY_EDGE = "#e8e8e8", "#7a7a7a"
ARROW_COLOR = "#7a7a7a"
TEXT_COLOR = "#1a1a1a"

# 禁用字符：图内任何文本不得出现，违反即抛错（在源头杜绝括号/破折号渗入图）
_FORBIDDEN = ["（", "）", "——", "—"]


def _check_text(*texts):
    # 功能：校验图内文本不含禁用字符（中文括号、破折号）
    # 参数：texts-若干字符串（含 None 自动跳过）
    # 返回：无；发现禁用字符抛 ValueError，提示改为正文叙述
    for t in texts:
        if t is None:
            continue
        for bad in _FORBIDDEN:
            if bad in str(t):
                raise ValueError(
                    f"图内文本禁止使用 '{bad}'：『{t}』。"
                    f"括号/破折号解释请删除或移入正文。"
                )


def _save(fig, path, dpi=200):
    # 功能：按论文要求保存图片（≥150DPI、白底、紧边距），并确保目录存在
    # 参数：fig-Figure；path-输出路径（用正斜杠）；dpi-分辨率
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    fig.savefig(path, dpi=dpi, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def _draw_box(ax, cx, cy, w, h, text, fill, edge, fontsize=15):
    # 功能：在 ax 上以 (cx,cy) 为中心画一个圆角文本框
    # 参数：cx,cy-中心坐标；w,h-宽高；text-框内文字；fill/edge-填充/描边色；fontsize-字号
    box = FancyBboxPatch(
        (cx - w / 2, cy - h / 2), w, h,
        boxstyle="round,pad=0.02,rounding_size=0.08",
        linewidth=1.6, facecolor=fill, edgecolor=edge,
    )
    ax.add_patch(box)
    ax.text(cx, cy, text, ha="center", va="center",
            fontsize=fontsize, color=TEXT_COLOR, wrap=True)


def _arrow(ax, x1, y1, x2, y2):
    # 功能：画一条带箭头的连接线（用于流程/层级指向）
    ar = FancyArrowPatch((x1, y1), (x2, y2),
                         arrowstyle="-|>", mutation_scale=16,
                         linewidth=1.6, color=ARROW_COLOR)
    ax.add_patch(ar)


# ============ 公开绘图函数 ============

def flow_chart(steps, path, orientation="h", colored=False, figsize=None):
    """流程框图：一串步骤用箭头顺序连接（如检测流程、生产线工位）。
    参数：
      steps - 步骤文本列表，如 ["光谱采集", "预处理\n散射校正", "回归建模"]；可用 \\n 换行
      path  - 输出路径（正斜杠）
      orientation - "h" 横向 / "v" 纵向
      colored - False 全灰统一；True 按 PALETTE 循环着色（强调阶段差异时用）
      figsize - 可选 (宽,高) 英寸；不传按步数自适应
    返回：无（写出 PNG）
    """
    for s in steps:
        _check_text(s)
    n = len(steps)
    if n == 0:
        raise ValueError("flow_chart: steps 不能为空")
    if orientation == "h":
        fig, ax = plt.subplots(figsize=figsize or (max(6, 2.6 * n), 2.6))
        ax.set_xlim(0, n); ax.set_ylim(0, 1)
        bw, bh = 0.84, 0.5
        for i, s in enumerate(steps):
            fill, edge = (PALETTE[i % len(PALETTE)] if colored else (GREY_FILL, GREY_EDGE))
            cx = i + 0.5
            _draw_box(ax, cx, 0.5, bw, bh, s, fill, edge)
            if i < n - 1:
                _arrow(ax, cx + bw / 2, 0.5, (i + 1) + 0.5 - bw / 2, 0.5)
    else:
        fig, ax = plt.subplots(figsize=figsize or (4.2, max(5, 1.5 * n)))
        ax.set_xlim(0, 1); ax.set_ylim(0, n)
        bw, bh = 0.7, 0.62
        for i, s in enumerate(steps):
            fill, edge = (PALETTE[i % len(PALETTE)] if colored else (GREY_FILL, GREY_EDGE))
            cy = n - i - 0.5
            _draw_box(ax, 0.5, cy, bw, bh, s, fill, edge)
            if i < n - 1:
                _arrow(ax, 0.5, cy - bh / 2, 0.5, (n - (i + 1) - 0.5) + bh / 2)
    ax.axis("off")
    _save(fig, path)


def tree_chart(root, branches, path, figsize=None):
    """分类树/层级图：一个根节点分出若干分支，每个分支下挂子项（如技术分类体系）。
    参数：
      root     - 根节点文本，如 "农产品品质检测技术"
      branches - 列表，每项 (分支名, [子项1, 子项2, ...])
      path     - 输出路径
      figsize  - 可选 (宽,高)
    返回：无（写出 PNG）
    """
    _check_text(root)
    for name, kids in branches:
        _check_text(name, *kids)
    nb = len(branches)
    if nb == 0:
        raise ValueError("tree_chart: branches 不能为空")
    max_kids = max(len(k) for _, k in branches)
    fig, ax = plt.subplots(figsize=figsize or (max(7, 3.2 * nb), 2.0 + 1.0 * max_kids))
    ax.set_xlim(0, nb); ax.set_ylim(0, 2 + max_kids)
    top = 2 + max_kids
    # 根节点居中置顶
    root_cx = nb / 2
    _draw_box(ax, root_cx, top - 0.55, min(0.9 * nb, 2.4), 0.6, root,
              PALETTE[0][0], PALETTE[0][1], fontsize=16)
    for bi, (name, kids) in enumerate(branches):
        col = PALETTE[(bi + 1) % len(PALETTE)]
        bx = bi + 0.5
        by = top - 1.7
        _draw_box(ax, bx, by, 0.86, 0.55, name, col[0], col[1])
        _arrow(ax, root_cx, top - 0.55 - 0.3, bx, by + 0.3)
        for ki, kid in enumerate(kids):
            ky = by - 0.95 * (ki + 1)
            _draw_box(ax, bx, ky, 0.86, 0.5, kid, "white", col[1], fontsize=13)
            y_from = (by - 0.275) if ki == 0 else (by - 0.95 * ki + 0.25)
            _arrow(ax, bx, y_from, bx, ky + 0.25)
    ax.axis("off")
    _save(fig, path)


def comparison_bar(categories, series, path, ylabel="", figsize=None):
    """分组对比柱状图：用于真实数值对比（如不同方法的准确率）。
    ⚠ 必须传入真实、有出处的数值，禁止造无刻度的"示意"假图。
    参数：
      categories - 横轴类别列表，如 ["检测速度", "判定一致性"]
      series     - 字典 {系列名: [各类别数值]}，如 {"传统方法":[88,90], "本文方法":[95,96]}
      path       - 输出路径
      ylabel     - 纵轴标签（含单位，如 "准确率 %"）；禁用括号
      figsize    - 可选 (宽,高)
    返回：无（写出 PNG）
    """
    _check_text(ylabel, *categories, *series.keys())
    nc = len(categories)
    ns = len(series)
    if nc == 0 or ns == 0:
        raise ValueError("comparison_bar: categories/series 不能为空")
    for name, vals in series.items():
        if len(vals) != nc:
            raise ValueError(f"系列『{name}』数值个数({len(vals)})与类别数({nc})不一致")
    fig, ax = plt.subplots(figsize=figsize or (max(6, 1.8 * nc), 4.2))
    total_w = 0.8
    bw = total_w / ns
    import numpy as np
    x = np.arange(nc)
    for si, (name, vals) in enumerate(series.items()):
        fill, edge = PALETTE[si % len(PALETTE)]
        offset = (si - (ns - 1) / 2) * bw
        bars = ax.bar(x + offset, vals, bw, label=name,
                      facecolor=fill, edgecolor=edge, linewidth=1.4)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2, v, f"{v:g}",
                    ha="center", va="bottom", fontsize=12, color=TEXT_COLOR)
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=14)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=14)
    # 系列区分用图例（数据图允许图例，结构图不允许）
    ax.legend(frameon=False, fontsize=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    _save(fig, path)


def line_trend(x, series, path, xlabel="", ylabel="", figsize=None):
    """折线趋势图：真实数据随某变量变化（如准确率随数据量增长）。
    参数：
      x       - 横轴数值序列
      series  - 字典 {曲线名: y值序列}，曲线用颜色与线型区分
      path    - 输出路径
      xlabel/ylabel - 轴标签（含单位）；禁用括号
      figsize - 可选 (宽,高)
    返回：无（写出 PNG）
    """
    _check_text(xlabel, ylabel, *series.keys())
    if len(series) == 0:
        raise ValueError("line_trend: series 不能为空")
    styles = ["-", "--", "-.", ":"]
    fig, ax = plt.subplots(figsize=figsize or (6.4, 4.2))
    for i, (name, ys) in enumerate(series.items()):
        if len(ys) != len(x):
            raise ValueError(f"曲线『{name}』点数与 x 长度不一致")
        color = PALETTE[i % len(PALETTE)][1]
        ax.plot(x, ys, styles[i % len(styles)], color=color,
                linewidth=2.0, marker="o", markersize=4, label=name)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=14)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=14)
    ax.legend(frameon=False, fontsize=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(True, linestyle=":", linewidth=0.6, alpha=0.6)
    _save(fig, path)


if __name__ == "__main__":
    # 自测：生成 4 张样例图到临时目录，验证字体与各函数可用
    out = os.environ.get("FIGLIB_TEST_DIR", "./_figlib_test")
    flow_chart(["光谱采集", "预处理\n散射校正", "波长选择", "回归建模", "糖度预测"],
               f"{out}/test_flow.png", colored=True)
    tree_chart("农产品品质检测技术",
               [("外部品质", ["尺寸形状", "色泽分级", "表面缺陷"]),
                ("内部品质", ["糖度预测", "成熟度", "隐藏缺陷"]),
                ("分级装备", ["成像光源", "检测决策", "分道执行"])],
               f"{out}/test_tree.png")
    comparison_bar(["检测速度", "判定一致性", "全检比例"],
                   {"传统方法": [70, 82, 60], "本文方法": [95, 96, 99]},
                   f"{out}/test_bar.png", ylabel="相对水平 %")
    line_trend([100, 300, 500, 1000, 2000],
               {"传统分类器": [62, 71, 78, 82, 84], "卷积网络": [70, 83, 90, 93, 95]},
               f"{out}/test_line.png", xlabel="训练样本量 张", ylabel="准确率 %")
    # 不 print 中文，仅写一行 ASCII 状态
    with open(f"{out}/_ok.txt", "w", encoding="utf-8") as f:
        f.write("figlib self-test passed: 4 figures written\n")
