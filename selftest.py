# -*- coding: utf-8 -*-
"""自检：用真实的 Karatsuba 实验数据跑通 图 → 表 → 图注 → 交叉引用 → 域刷新"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import charts
import diagrams
import docx_kit as K
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'demo')
os.makedirs(OUT, exist_ok=True)

N = [64, 128, 256, 512, 1024]
NAIVE_MUL = [3584, 14976, 57856, 233984, 931840]
FAST_MUL = [2043, 6193, 18495, 54960, 165571]
NAIVE_MS = [0.45, 1.74, 7.52, 29.17, 118.80]
FAST_MS = [0.45, 1.42, 4.40, 13.58, 42.32]

f1 = charts.compare_curve(N, NAIVE_MUL, FAST_MUL, os.path.join(OUT, 'fig1_complexity.png'))
f2 = charts.throughput_bar([str(n) for n in N], NAIVE_MS, FAST_MS,
                           os.path.join(OUT, 'fig2_time.png'))
f3 = charts.loglog_fit(N, FAST_MUL, 1.585, os.path.join(OUT, 'fig3_loglog.png'),
                       xlabel='规模 n（位）', ylabel='分治法乘法次数',
                       meas_label='实测', ref_label='理论斜率 1.585')
f4 = diagrams.flow([
    ('分解', 'A = A₁·10ʰ + A₀，B = B₁·10ʰ + B₀'),
    ('治理', '递归求 3 个 n/2 规模的子乘积'),
    ('合并', 'z₂·10²ʰ + z₁·10ʰ + z₀'),
], os.path.join(OUT, 'fig4_flow.png'))
f5 = diagrams.compare_tree(os.path.join(OUT, 'fig5_tree.png'))
print('figures:', [os.path.basename(x) for x in (f1, f2, f3, f4, f5)])

# ---------------- 组装 docx ----------------
doc = Document()
sec = doc.sections[0]
K.heading(doc, '一、算法复杂度实测', 1)
K.rich(doc, ['为验证分治策略的收益，本文在 64~1024 位规模下分别运行朴素竖式与 '
             'Karatsuba 两种实现，统计单位数乘法次数与耗时。规模与耗时的增长关系见',
             ('ref', 'fig', 'fig_time'),
             '，两种算法在 1024 位时的差距已超过 2.8 倍。'])
K.figure(doc, f2, '两种算法在不同规模下的耗时对比', 'fig_time', width_cm=13.5)

K.heading(doc, '二、乘法次数的幂律验证', 2)
K.rich(doc, ['若分治确实把复杂度降到 Θ(n^1.585)，则分治法的乘法次数在双对数坐标下'
             '应呈斜率为 1.585 的直线。',
             ('ref', 'fig', 'fig_loglog'),
             '给出了实测点与理论直线的对照，两者高度重合。'])
K.figure(doc, f3, '分治法乘法次数的双对数拟合', 'fig_loglog', width_cm=12.0)

K.table_caption(doc, '两种算法的实测对比（时间单位：ms）', 'tab_perf')
K.triple_table(doc,
               ['n（位）', '朴素次数', '分治次数', '次数倍数', '朴素耗时', '分治耗时'],
               [[n, a, b, '%.2f×' % (a / b), '%.2f' % c, '%.2f' % d]
                for n, a, b, c, d in zip(N, NAIVE_MUL, FAST_MUL, NAIVE_MS, FAST_MS)],
               widths=[2.0, 2.6, 2.6, 2.4, 2.5, 2.5])
K.rich(doc, ['如', ('ref', 'tab', 'tab_perf'),
             '所示，1024 位时次数降为 1/5.63、耗时降为 1/2.81。'], indent=0)

K.heading(doc, '三、关键代码', 1)
K.body(doc, '核心只有三行：分解、三次递归、合并。')
K.code_block(doc, [
    'h = n // 2',
    'z2 = karatsuba(a1, b1)',
    'z0 = karatsuba(a0, b0)',
    'z1 = sub(sub(karatsuba(add(a1, a0), add(b1, b0)), z2), z0)',
    'return add(add(shift(z2, 2 * h), shift(z1, h)), z0)',
])

demo = os.path.join(OUT, 'demo.docx')
doc.save(demo)
ok, msg = K.update_fields(demo)
print('update_fields:', ok, msg)
print('saved:', demo)
