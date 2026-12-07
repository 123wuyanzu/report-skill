# -*- coding: utf-8 -*-
"""报告用统计图：统一风格的中文图表

设计原则（对应"数字文字混杂、看不清逻辑"的问题）：
  1. 图内不写标题——标题交给 Word 的图注（图 1 …），避免重复
  2. 中文用宋体、西文用 Times，负号正常显示
  3. 一套固定配色，全篇一致：主色深蓝、对比色橙、辅助灰
  4. 直接输出 300dpi PNG，插入 Word 后放大不虚
"""
import os

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt          # noqa: E402
from matplotlib import rcParams          # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402

# ---------------- 全局样式 ----------------
C_MAIN = '#1F3864'      # 深蓝：主数据
C_ACC = '#C55A11'       # 橙：对照组 / 强调
C_GRAY = '#7F7F7F'      # 灰：辅助线、参考线
C_LIGHT = '#D9E2F3'     # 浅蓝：填充

rcParams.update({
    'font.family': ['Times New Roman', 'SimSun'],   # 西文 Times，中文宋体
    'font.size': 10.5,
    'axes.unicode_minus': False,
    'axes.linewidth': 0.9,
    'axes.edgecolor': '#404040',
    'axes.labelcolor': '#000000',
    'axes.labelsize': 10.5,
    'axes.titlesize': 11,
    'xtick.labelsize': 9.5,
    'ytick.labelsize': 9.5,
    'xtick.color': '#404040',
    'ytick.color': '#404040',
    'xtick.direction': 'out',
    'ytick.direction': 'out',
    'xtick.major.width': 0.9,
    'ytick.major.width': 0.9,
    'legend.fontsize': 9.5,
    'legend.frameon': False,
    'grid.color': '#D9D9D9',
    'grid.linewidth': 0.7,
    'figure.dpi': 110,
    'savefig.dpi': 300,
    'savefig.bbox': 'tight',
    'savefig.pad_inches': 0.08,
    'savefig.facecolor': 'white',
})


def _clean(ax, grid_axis='y'):
    """去顶右边框，只留左下的坐标轴，按需加淡网格"""
    for side in ('top', 'right'):
        ax.spines[side].set_visible(False)
    if grid_axis:
        ax.grid(axis=grid_axis, linestyle='--', linewidth=0.7, alpha=0.55)
        ax.set_axisbelow(True)


def _save(fig, out):
    os.makedirs(os.path.dirname(os.path.abspath(out)) or '.', exist_ok=True)
    fig.savefig(out)
    plt.close(fig)
    return out


def line(x, series, out, xlabel='', ylabel='', logx=False, logy=False,
         annotate_last=True, legend_loc='best'):
    """折线图。series = [(标签, y值列表, 颜色, 线型), ...]"""
    fig, ax = plt.subplots(figsize=(6.4, 3.6))
    for name, y, color, style in series:
        ax.plot(x, y, style, color=color, linewidth=1.6, markersize=4.5, label=name)
    if logx:
        ax.set_xscale('log', base=2)
    if logy:
        ax.set_yscale('log')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    _clean(ax, 'both' if (logx or logy) else 'y')
    if any(s[0] for s in series):
        ax.legend(loc=legend_loc)
    if annotate_last:
        for name, y, color, style in series:
            ax.annotate('%.2f' % y[-1], xy=(x[-1], y[-1]), xytext=(6, 0),
                        textcoords='offset points', color=color,
                        fontsize=9, va='center')
    return _save(fig, out)


def grouped_bar(categories, groups, out, ylabel='', xlabel='', value_fmt='%.0f', logy=False):
    """分组柱状图。groups = [(标签, 值列表, 颜色), ...]"""
    import numpy as np
    n = len(groups)
    idx = np.arange(len(categories))
    width = 0.8 / n
    fig, ax = plt.subplots(figsize=(6.6, 3.5))
    for i, (name, vals, color) in enumerate(groups):
        pos = idx + (i - (n - 1) / 2) * width
        bars = ax.bar(pos, vals, width * 0.92, label=name, color=color,
                      edgecolor='white', linewidth=0.6)
        for b, v in zip(bars, vals):
            ax.annotate(value_fmt % v, xy=(b.get_x() + b.get_width() / 2, b.get_height()),
                        xytext=(0, 2), textcoords='offset points',
                        ha='center', va='bottom', fontsize=8)
    ax.set_xticks(idx)
    ax.set_xticklabels(categories)
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    if logy:
        ax.set_yscale('log')
    _clean(ax, 'y')
    if n > 1:
        ax.legend(loc='upper left')
    return _save(fig, out)


def loglog_fit(x, y_meas, slope, out, xlabel='', ylabel='',
               ref_label=None, meas_label=None):
    """双对数图：实测点 + 斜率参考线，用于验证幂律（如 n^1.585）"""
    import numpy as np
    fig, ax = plt.subplots(figsize=(6.0, 3.6))
    ax.loglog(x, y_meas, 'o', color=C_MAIN, markersize=5, label=meas_label or '实测')
    x0 = np.array(x, dtype=float)
    ref = y_meas[0] * (x0 / x0[0]) ** slope
    ax.loglog(x0, ref, '--', color=C_ACC, linewidth=1.4,
              label=(ref_label or '理论斜率 %.3f' % slope))
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    _clean(ax, 'both')
    ax.legend(loc='upper left')
    return _save(fig, out)


def compare_curve(n, naive, fast, out, xlabel='规模 n', ylabel='单位数乘法次数'):
    """朴素 O(n²) 与分治的对比曲线（对数纵轴）"""
    return line(n, [('朴素竖式 O(n²)', naive, C_GRAY, 's--'),
                    ('Karatsuba O(n^1.585)', fast, C_MAIN, 'o-')],
                out, xlabel=xlabel, ylabel=ylabel, logy=True, logx=True)


def throughput_bar(labels, naive_ms, fast_ms, out, ylabel='耗时 / ms', xlabel='规模 n（位）'):
    """耗时对比柱状图"""
    return grouped_bar(labels, [('朴素竖式', naive_ms, C_GRAY),
                                ('Karatsuba', fast_ms, C_MAIN)],
                       out, ylabel=ylabel, xlabel=xlabel, value_fmt='%.2f')
