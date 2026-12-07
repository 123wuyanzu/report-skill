# -*- coding: utf-8 -*-
"""报告用示意图：Graphviz 流程图 / 结构图 / 分解树

用于把"文字说不清的结构"画出来，例如：
  - 分治的 分解—治理—合并 三阶段
  - 递归调用树（4 个子问题 vs 3 个子问题）
  - 系统结构 / 模块关系
"""
import os
import subprocess

DOT_CANDIDATES = [
    r'C:\Program Files\Graphviz\bin\dot.exe',
    r'C:\Program Files (x86)\Graphviz\bin\dot.exe',
]
FONT = 'Microsoft YaHei'
C_MAIN = '#1F3864'
C_ACC = '#C55A11'
C_FILL = '#EAF0F8'


def _dot():
    for p in DOT_CANDIDATES:
        if os.path.exists(p):
            return p
    # 退回到 PATH
    return 'dot'


def render(src, out, fmt='png', dpi=300):
    """把 DOT 源码渲染成图片"""
    os.makedirs(os.path.dirname(os.path.abspath(out)) or '.', exist_ok=True)
    proc = subprocess.run(
        [_dot(), '-T' + fmt, '-Gdpi=%d' % dpi, '-o', out],
        input=src.encode('utf-8'), capture_output=True)
    if proc.returncode != 0:
        raise RuntimeError('graphviz 失败: ' + proc.stderr.decode('utf-8', 'ignore')[:400])
    return out


def flow(steps, out, rankdir='TB'):
    """纵向流程图。steps = [(标题, 说明或 None), ...]，最后一个自动反白"""
    lines = [
        'digraph flow {',
        '  graph [rankdir=%s, bgcolor="white", pad="0.15", nodesep="0.30", ranksep="0.34"];' % rankdir,
        '  node [shape=box, style="rounded,filled", fillcolor="%s", color="%s", '
        'fontname="%s", fontsize=11, penwidth=1.0, margin="0.24,0.12"];' % (C_FILL, C_MAIN, FONT),
        '  edge [color="%s", arrowsize=0.7, penwidth=1.0];' % C_MAIN,
    ]
    ids = []
    for i, item in enumerate(steps):
        title, note = (item if isinstance(item, tuple) else (item, None))
        nid = 's%d' % i
        ids.append(nid)
        # 用 HTML-like label，避免引号转义问题
        note_color = '#C9D6EA' if i == len(steps) - 1 else '#555555'
        if note:
            label = ('<<b>%s</b><br/><font point-size="9.5" color="%s">%s</font>>'
                     % (title, note_color, note))
        else:
            label = '<<b>%s</b>>' % title
        extra = ''
        if i == len(steps) - 1:
            extra = ', fillcolor="%s", fontcolor="white", color="%s"' % (C_MAIN, C_MAIN)
        lines.append('  %s [label=%s%s];' % (nid, label, extra))
    for a, b in zip(ids, ids[1:]):
        lines.append('  %s -> %s;' % (a, b))
    lines.append('}')
    return render(chr(10).join(lines), out)


def tree(root, children, out, child_note=None):
    """一层分解示意图：父节点 -> 若干子节点（子节点数体现分治的子问题个数）"""
    lines = [
        'digraph t {',
        '  graph [bgcolor="white", pad="0.12", nodesep="0.22", ranksep="0.45"];',
        '  node [shape=box, style="rounded,filled", fontname="%s", fontsize=10.5, '
        'penwidth=1.0, margin="0.16,0.09"];' % FONT,
        '  edge [color="%s", arrowsize=0.65];' % C_MAIN,
        '  r [label="%s", fillcolor="%s", fontcolor="white", color="%s"];'
        % (root, C_MAIN, C_MAIN),
    ]
    for i, c in enumerate(children):
        fill = C_FILL if i % 2 == 0 else '#F2F2F2'
        lines.append('  c%d [label="%s", fillcolor="%s", color="%s"];' % (i, c, fill, C_MAIN))
        lines.append('  r -> c%d;' % i)
    if child_note:
        lines.append('  note [shape=plaintext, fontname="%s", fontsize=9.5, '
                     'fontcolor="#555555", label="%s"];' % (FONT, child_note))
        lines.append('  {rank=same; c0; note;}')
        lines.append('  c0 -> note [style=invis];')
    lines.append('}')
    return render('\n'.join(lines), out)


def compare_tree(out, left_label='4 次子乘法 → T(n)=Θ(n²)',
                 right_label='3 次子乘法 → T(n)=Θ(n^1.585)'):
    """左右对比：4 子问题 vs 3 子问题（Karatsuba 的核心洞察）"""
    src = '''
digraph g {
  graph [rankdir=TB, bgcolor="white", pad="0.15", nodesep="0.30", ranksep="0.40"];
  node [shape=box, style="rounded,filled", fontname="%s", fontsize=10.5, penwidth=1.0];
  edge [color="#9E9E9E", arrowsize=0.6];

  subgraph cluster_0 {
    label="分 4 个子问题"; fontname="%s"; fontsize=10; fontcolor="#C55A11"; color="#E8E8E8";
    a [label="A·B", fillcolor="#1F3864", fontcolor="white", color="#1F3864"];
    b1 [label="A₁B₁", fillcolor="#F2F2F2"];
    b2 [label="A₁B₀", fillcolor="#F2F2F2"];
    b3 [label="A₀B₁", fillcolor="#F2F2F2"];
    b4 [label="A₀B₀", fillcolor="#F2F2F2"];
    a -> {b1 b2 b3 b4};
  }

  subgraph cluster_1 {
    label="分 3 个子问题"; fontname="%s"; fontsize=10; fontcolor="#1F3864"; color="#E8E8E8";
    c [label="A·B", fillcolor="#1F3864", fontcolor="white", color="#1F3864"];
    d1 [label="A₁B₁", fillcolor="#EAF0F8"];
    d2 [label="(A₁+A₀)(B₁+B₀)", fillcolor="#EAF0F8"];
    d3 [label="A₀B₀", fillcolor="#EAF0F8"];
    c -> {d1 d2 d3};
  }
}
''' % (FONT, FONT, FONT)
    return render(src, out)
