---
name: docx-thesis-formatting
description: 中文论文/课程设计报告类 Word 排版：从 .doc 模板提取封面（校徽/下划线信息栏）并复刻、生成带实测页码的可更新目录域、按学校或课程规范设置字体/行距/页边距/页码与参考文献。覆盖两套规范：说明书模板（宋体+Times New Roman 小四、1.5 倍行距、页边距 3.17/2.54cm）与课程设计报告模板（A4 四边 2.5cm、小四宋体单倍行距、两级目录、7 章结构、参考文献五号）。适用于课程设计说明书、结课说明书、实验报告、结课设计报告等套用模板的 docx 生成/改排任务。
---

# docx-thesis-formatting

把「学校/课程模板 .doc → 合规论文或报告 docx」的全流程固化为脚本与规范。
核心交付四件事：**模板族判定**、**封面复刻（说明书模板）**、
**目录（域 + 实测页码）**、**字体/页码/参考文献规范**。

> 模板族判定：
> - **说明书模板**（结课作品说明书 / 课程设计说明书）：有封面校徽 + 信息栏，
>   小四 1.5 倍行距 → 用 `references/font-spec.md`、`cover-layout.md`，走下方第 1–5 步。
> - **课程设计报告模板**（报告规范）：A4 四边 2.5cm、小四宋体单倍行距、
>   两级目录（一级黑体 / 二级宋体 1.5 倍）、7 章正文结构、参考文献著录格式
>   → 用 `references/report-spec.md`，走下方「B. 课程设计报告模板」。
> 封面页面与目录样例页含个人 / 课程敏感信息，**不内置**，只保留通用格式参数；
> 生成时也不要复制模板里的样例封面与目录内容。

## 前置环境（一次性）

```bash
pip install aspose-words olefile python-docx
# aspose 的 .NET 需要 libssl 1.1（Ubuntu 22.04+ 系统只有 3.x）：
wget http://archive.ubuntu.com/ubuntu/pool/main/o/openssl/libssl1.1_1.1.1f-1ubuntu2.24_amd64.deb
ar x libssl1.1_*.deb && tar xf data.tar.*        # 得到 usr/lib/x86_64-linux-gnu/libssl.so.1.1
export LD_LIBRARY_PATH=$PWD/usr/lib/x86_64-linux-gnu
export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1   # 免 ICU
```

## A. 说明书模板（封面复刻 + 1.5 倍行距）

### 1. 提取模板封面（`scripts/extract_template_cover.py`）

```bash
python3 scripts/extract_template_cover.py 模板.doc out_dir 2
```

产出：`cover_p*.png`（封面渲染图，最直观的排版参照）、`images/`（校徽横幅等内嵌图）、
`cover_format.txt`（字号/加粗/下划线/缩进/对齐/图片尺寸清单）。
结合 `references/cover-layout.md` 与渲染图逐项比对，确定要复刻的元素。

### 2. 复刻封面（`scripts/dochelp.py` 的 `cover_jieke` / `cover_keshe`）

- 校徽横幅放 `assets/logo.png`（宽约 10.65 cm，居中）；
- 标题宋体 32 加粗；信息栏宋体 16、行距 1.6、标签等宽 5 em（`题　　目：`）；
- **填空横线用 NBSP（U+00A0）+ 下划线**，值居中放在线上（普通/全角空格在段尾不出线）；
- 封面结束加显式分页符；课设类两页封面（编号+校徽+标题 / 信息栏+日期）中间也加分页符；
- 样例题目替换为真实题目；姓名/学号/成员/指导老师留空，提醒用户填写。

### 3. 论文字体（`references/font-spec.md`）

正文 宋体+Times New Roman 12 pt、1.5 倍行距、首行缩进 2 字符（`w:firstLineChars="200"`）；
标题黑体；代码 Consolas 灰底。**必须用 rFonts 三槽写法**（ascii/hAnsi/eastAsia），
`run.font.name` 只写两个槽，中文会回退。

### 4. 目录与页码（`references/toc-paging.md`）

- `toc(doc, ENTRIES)`：写 `TOC \o "1-2" \h \z \u` 域 + 缓存条目，页码先写 `'000'` 占位；
- `start_body_section(doc)`：分节——封面+目录无页码，正文 `pgNumType start=1` + PAGE 页脚；
- 每章 `page_break_before`；
- 生成 `<docx>.entries.json`（与正文 h1/h2 逐字一致）后运行
  `python3 scripts/finalize_docx.py 论文.docx`：分章切片、aspose 测页、拼接、回填目录页码。

### 5. 验收

- 渲染封面/目录页 PNG 与模板渲染图并排比对（aspose ImageSaveOptions，见提取脚本）；
- 检查：2 个 section、封面/目录无页脚、正文 PAGE 从 1、目录页码连续且末条正确、
  图片内嵌数量正确、无 `'000'` 残留。
- aspose 评估版仅用于测页/渲染，**不得**用它保存成品（会加水印并截断）。

## B. 课程设计报告模板（`references/report-spec.md`）

适用于模板含「报告规范」的课程设计 / 结课设计报告；**规范全文与原文条款见
`references/report-spec.md`**，以下为生成要点。

### 1. 版式（与 A 的关键差异）

- 页面：A4，**上下左右页边距各 2.5 cm**（`new_report_doc()`），页脚居中 PAGE 页码；
- 题目：**3 号黑体（16 pt）居中**（`report_title`）；
- 一级大标题：宋体小四（12 pt），靠左，**加粗**（`report_h1`）；
  二级大标题：宋体小四，靠左，**不加粗**（`report_h2`）；
- 正文：宋体 + Times New Roman 小四 12 pt，**单倍行距**，首行缩进 2 字符
  （`body(doc, text, line=1.0)`）；
- 目录：“目录”黑体三号（16 pt）居中；**两级目录**——一级黑体小四、二级宋体小四，
  **1.5 倍行距**：
  `toc(doc, ENTRIES, title='目    录', title_size=16, title_font='黑体', level_fonts={1: ('黑体', 12), 2: ('宋体', 12)}, line_spacing=1.5)`；
- 参考文献（`refs`）：标题黑体小四加粗、**段前空 1 行段后空 0 行**；
  条目**五号 10.5 pt**，汉字宋体 / 英文 Times New Roman，单倍行距。

### 2. 内容结构（7 章 + 参考文献）

按 `report-spec.md` 第 5 节逐章落实，缺项会被扣分：

1. 概述（项目背景、编写目的、软件定义、开发环境）
2. 需求分析（问题陈述、功能；可用 DD / DFD 描述）
3. 总体设计（**程序总体框架结构图**）
4. 详细设计（**模块结构图**、各功能任务说明、**主要模块程序流程图**）
5. 软件界面设计
6. 软件测试（**测试用例及测试结果**）
7. 总结（心得、通信原理与开发实践关系、收获、改进方向）

### 3. 参考文献

- **至少 5 篇，且为最近 5 年内文献**；
- 按 `report-spec.md` 第 4 节给出的五类著录格式（连续出版物 / 专（译）著 /
  论文集 / 学位论文 / 网上资料）逐条编号 `[序号]`；
- 生成后可用第 6 节评分维度自查（格式 10、选题与可行性 20、实施步骤 40、
  运行结果 10、总结与创新 20）。

### 4. 目录页码与验收

目录域、分节页码与实测回填流程同 A-4（`start_body_section` +
`finalize_docx.py`）；验收同样检查页码连续、无 `'000'` 残留、字体三槽齐全。
`new_doc()` 默认仍为 A 模板的 3.17 / 2.54 cm；B 模板务必用 `new_report_doc()`。

## 文件索引

| 路径 | 内容 |
| --- | --- |
| `scripts/extract_template_cover.py` | .doc/.docx 封面提取（渲染+图片导出+格式清单） |
| `scripts/dochelp.py` | python-docx 版式库：两套模板的字体/标题/正文/图表/公式/代码/封面/目录/参考文献/分节 |
| `scripts/finalize_docx.py` | 分章测页 + 目录页码回填 |
| `references/font-spec.md` | 说明书模板（A）：论文字体与版式要求 |
| `references/cover-layout.md` | 说明书模板（A）：模板封面版式精确参数 |
| `references/toc-paging.md` | 目录域、页码分节、实测页码原理 |
| `references/report-spec.md` | **课程设计报告模板（B）**：报告规范、页面/字体/目录/参考文献/7 章结构/评分自查 |
| `references/templates/*.doc` | 脱敏后的说明书模板原件（参考，可选） |
| `references/renders/*.png` | 说明书模板封面渲染图（排版参照，可选） |

> 脱敏说明：本仓库不保存报告模板的封面页、目录样例页与任何教师/学生/课程标识；
> 规范文档中的课程名、专业、指导教师、样例项目题目均已剔除或泛化为占位表述。
