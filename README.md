# 报告生产线（report-kit）

把「一次实验」变成「一份看得下去的报告」。

这是一套面向个人与 AI 的 Python 工具集，专门解决实验报告、技术报告最常见的四类毛病：**图表缺失、编号混乱、代码与正文割裂、版式靠手调**。它既是给人直接调用的工具包，也是给 AI 用的技能（`SKILL.md` 定义了完整成稿规程）。

> 本仓库是 [「自动化学习通作业」](https://github.com/123wuyanzu/chaoxing-homework-skill) 的配套 —— 页面操作归页面技能，文档生产归本技能，两边各自升级、互不侵入。

## 它解决什么问题

| 毛病 | 本工具的做法 |
|---|---|
| 通篇文字没有图 | `charts.py` / `diagrams.py` 一条调用出统计图、流程图、结构图 |
| 图注编号错乱、正文「见图 N」对不上 | `docx_kit.py` 用 Word 域（SEQ / REF）自动编号与交叉引用 |
| 代码与正文割裂 | `code_block()` 等宽字体 + 浅灰底，三层呈现（思路 → 关键片段 → 附录） |
| 版式靠手调 | 统一黑体标题体系、三线表、表题在上图注在下 |

## 目录

| 文件 | 作用 |
|---|---|
| `charts.py` | 统计图：折线 / 柱状 / 双对数 / 幂律拟合（matplotlib） |
| `diagrams.py` | 示意图：流程图 / 分解树 / 结构图（Graphviz） |
| `docx_kit.py` | 版式与编号：标题体系、三线表、图注表注、SEQ / REF 域、代码块 |
| `selftest.py` | 一键自检，跑通「图 → 表 → 图注 → 交叉引用 → 域刷新」全链路 |
| `update_fields.ps1` | PowerShell 版刷域脚本（不想装 python-docx 时用） |
| `SKILL.md` | 技能定义：给 AI 读的成稿规程与边界 |

## 依赖

```bash
py -m pip install matplotlib python-docx latex2mathml lxml pymupdf
winget install Graphviz.Graphviz
```

| 组件 | 用途 |
|---|---|
| matplotlib | 折线 / 柱状 / 双对数统计图 |
| Graphviz | 流程图、分解树、结构图 |
| python-docx | 文档组装、三线表、域 |
| latex2mathml | 数学公式转 Word 原生 OMML |
| Word（Office） | 刷新 TOC / SEQ / REF 域 |
| PyMuPDF（fitz） | 渲染 PDF 逐页质检（可选） |

## 快速开始

```bash
# 1. 装依赖
py -m pip install matplotlib python-docx latex2mathml lxml pymupdf

# 2. 一键自检：生成 demo/ 下的示例图与 docx，验证全链路可用
py selftest.py
```

自检通过即说明环境就绪，可以开写。

## 三个模块速览

```python
import sys
sys.path.insert(0, r'<本仓库目录>')   # 三个 .py 与本 README 同目录
import charts, diagrams
import docx_kit as K

# —— 图 ——
charts.compare_curve(N, naive, fast, 'fig1.png')        # 双对数对比
charts.throughput_bar(labels, a_ms, b_ms, 'fig2.png')   # 分组柱状
charts.loglog_fit(N, vals, 1.585, 'fig3.png')           # 幂律验证
diagrams.flow([('分解', 'A = A₁·10ʰ + A₀'), ('治理', None), ('合并', None)], 'fig4.png')
diagrams.compare_tree('fig5.png')

# —— 文 ——
K.heading(doc, '一、算法复杂度实测', 1)                  # 内置 Heading，目录可抓
K.rich(doc, ['增长关系见', ('ref', 'fig', 'fig_time'), '，差距 2.8 倍。'])
K.figure(doc, 'fig2.png', '两种算法耗时对比', 'fig_time')
K.table_caption(doc, '实测对比（ms）', 'tab_perf')
K.triple_table(doc, header, rows, widths=[...])
K.code_block(doc, ['h = n // 2', 'z2 = karatsuba(a1, b1)'])
K.update_fields('report.docx')                          # 最后必跑
```

要点：

- `figure()` 的编号是 **SEQ 域**，`ref()` 是 **REF 域** —— 增删图后调一次 `update_fields()`，全文编号与「见图 N」同步更新，不会出现「图 3」写着「图 2」。
- `triple_table()` 三线表：顶 / 底线 1.5 pt、表头下线 0.75 pt，无竖线。
- `code_block()` 左侧竖线 + 浅灰底，与正文形成视觉分层。
- 图内不写标题（标题交给 Word 图注，避免重复）；统一配色深蓝 `#1F3864` 主、橙 `#C55A11` 对照、灰 `#7F7F7F` 辅助。

## 编排约定（比代码更重要）

1. **结论先行**：每节第一句给判断，后面才是证据。
2. **一图一表一结论**：连续三段纯文字即为不合格。
3. **代码三层**：思路 → 关键 5~10 行（正文）→ 完整源码进附录。
4. **表题在上、图注在下**（中文惯例，与英文相反）。
5. 每页最多一个图表块，避免视觉过载。

## 与「自动化学习通作业」怎么配合

一次完整的作业通常要两个技能各管一段：

| 环节 | 交给谁 |
|---|---|
| 打开页面、读题、填客观题 / 主观题 | 「自动化学习通作业」 |
| 下载模板、解析结构 | 「自动化学习通作业」 |
| 跑实验流程、真实截图留证 | 「自动化学习通作业」 |
| 把结果写成有图有表、编号正确的报告 | 本技能 |
| 上传、提交 | 「自动化学习通作业」 |

两者通过「报告文件」交接：页面技能负责拿到证据（截图、命令输出），本技能负责把证据组织成报告。**别把报告工具塞进页面技能目录，也别让页面技能去排版**——两边各自升级、互不影响。

## 已知坑

| 现象 | 原因与处理 |
|---|---|
| 图里中文变方块 | 未设 `font.family` 回退链；本 kit 已设 `['Times New Roman','SimSun']` |
| `\n` 换行导致 DOT 语法错误 | 改用 HTML-like label `<...><br/>...</...>` |
| 图注编号不更新 | 没跑 `update_fields()`；Word 无 GUI 时域不会自动算 |
| 标题是蓝色 | Word 内置 Heading 样式自带主题色，`heading()` 已强制黑色 |
| 插入图片后段落被撑高 | 图片段落必须单倍行距，否则 1.5 倍行距会把图高放大 1.5 倍 |

## 许可

[MIT](./LICENSE)
