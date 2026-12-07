---
name: 报告生产线
description: 写实验报告、技术报告、课程论文等 Word 文档时使用。提供成稿规程（结论先行、每节配图、代码分层）、统一版式（黑体标题体系、三线表、图注/表注、图表自动编号与交叉引用）、统计图与示意图生成（matplotlib / Graphviz）、Word 原生公式（LaTeX→OMML）与目录域。用户说「写报告」「做实验报告」「排版」「加目录」「图表编号」「画个图」时使用。只负责文档生产；页面操作（学习通作答、上传、提交）不在本技能范围。
---

# 报告生产线

把「一次实验」变成「一份看得下去的报告」。工具脚本（`charts.py` / `diagrams.py` / `docx_kit.py`）与本 SKILL.md 同目录，与任何页面自动化技能相互独立。

## 一、边界

| 谁做 | 做什么 |
|---|---|
| 本技能 | 出文档：结构、图、表、公式、编号、版式、校验 |
| 页面自动化技能（如「自动化学习通作业」） | 开页面、读题、上传、提交 |

一份作业通常两个都用：页面归页面，文档归文档。**不要把报告工具塞进页面技能目录**，两边各自升级互不影响。

## 二、成稿规程（比工具重要）

1. **先给大纲**：动笔前输出「每节一句话结论 + 配哪张图哪个表」，等用户点头。
2. **每节四拍**：结论句 → 证据（图/表）→ 解释 → 过渡句。连续三段纯文字即不合格。
3. **代码三层**：思路/伪码 → 关键 5~10 行（正文，说明"为什么这么写"）→ 完整源码进附录。
4. **一图一表一结论**，每页最多一个图表块。
5. 表题在**上**、图注在**下**（中文惯例，与英文相反）。

## 三、工具速查

```python
import sys; sys.path.insert(0, r'<本技能目录>')   # charts.py 等与本 SKILL.md 同目录
import charts, diagrams
import docx_kit as K

# 图
charts.compare_curve(N, naive, fast, 'fig1.png')        # 双对数对比
charts.throughput_bar(labels, a_ms, b_ms, 'fig2.png')   # 分组柱状
charts.loglog_fit(N, vals, 1.585, 'fig3.png')           # 幂律验证
diagrams.flow([('分解', '说明'), ('治理', None), ('合并', None)], 'fig4.png')
diagrams.compare_tree('fig5.png')

# 文
K.heading(doc, '一、算法复杂度实测', 1)                  # 内置 Heading，目录可抓
K.rich(doc, ['增长关系见', ('ref', 'fig', 'fig_time'), '，差距 2.8 倍。'])
K.figure(doc, 'fig2.png', '两种算法耗时对比', 'fig_time')
K.table_caption(doc, '实测对比（ms）', 'tab_perf')
K.triple_table(doc, header, rows, widths=[...])
K.code_block(doc, ['h = n // 2', 'z2 = karatsuba(a1, b1)'])
K.update_fields('report.docx')                          # 最后必跑
```

学校固定模板（如学院实验报告册）仍以模板为骨架，只用本工具包补图、表、公式与编号。

## 四、版式基线

| 层级 | 字体字号 | 说明 |
|---|---|---|
| 一级标题 | 黑体 三号(16pt) 加粗 | 段前 14pt、段后 6pt，可加浅灰下边框 |
| 二级标题 | 黑体 四号(14pt) 加粗 | 段前 10pt、段后 4pt |
| 三级标题 | 宋体 小四(12pt) 加粗 | 段前 8pt |
| 正文 | 宋体 小四，固定行距 22pt | 首行缩进 2 字符，两端对齐 |
| 图注/表注 | 宋体 五号(10.5pt)，居中 | 表题在上、图注在下 |
| 代码 | Consolas 9pt，浅灰底 + 左竖线 | 行距 11.5pt |

配色只用三色：深蓝 `#1F3864`（主）、橙 `#C55A11`（对照）、灰 `#7F7F7F`（辅助）。

## 五、必修的坑

| 现象 | 原因与处理 |
|---|---|
| 图注编号不更新 | 域不会自动算，必须 `K.update_fields()`（走 Word COM） |
| 目录页码错位 | 同上，刷新后 Repaginate |
| 插图后页面出现大片空白 | 图片段落必须单倍行距，1.5 倍会把图高放大一半 |
| 求和号上下限跑到右侧 | 公式必须是独立公式段落（oMathPara），行内公式会退化成 subSup |
| `\qquad` 转换后消失 | 转 OMML 时 mspace 被丢弃，改用公式内 `\text{，　　}` 承载间隔 |
| DOT 语法错误 | 标签用 HTML-like `<...>`，别在 `label="..."` 里塞双引号或 `\n` |
| 标题变蓝 | Word 内置 Heading 样式带主题色，统一强制黑色 |
| 中文变方块 | matplotlib 需设 `font.family=['Times New Roman','SimSun']` |

## 六、交付前质检

目录页码与正文一致 · 图表编号连续且正文有引用 · 无孤行标题 · 每页留白不超过 1/3 · 公式为 Word 对象而非图片 · 代码块不跨页断裂 · 正文无 `^`/`_{` 残留 · 渲染成 PDF 逐页看过。

## 七、环境依赖（换机需重装）

`py -m pip install matplotlib python-docx latex2mathml lxml pymupdf` · `winget install Graphviz.Graphviz` · 需装 Word（刷域用）。
