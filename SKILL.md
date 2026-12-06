---
name: docx-thesis-formatting
description: 中文论文类 Word 文档排版：从 .doc 模板提取封面（校徽/下划线信息栏）并复刻、生成带实测页码的可更新目录域、按论文要求设置中英文字体（中文宋体/西文 Times New Roman/标题黑体）与页码分节（封面目录不编号、正文从 1 起）。适用于课程设计说明书、结课说明书、实验报告等需套用学校模板的 docx 生成/改排任务。
---

# docx-thesis-formatting

把"学校模板 .doc → 合规论文 docx"的全流程固化为脚本与规范。核心交付三件事：
**封面复刻**、**目录（域 + 实测页码）**、**论文字体/页码规范**。

## 前置环境（一次性）

```bash
pip install aspose-words olefile python-docx
# aspose 的 .NET 需要 libssl 1.1（Ubuntu 22.04+ 系统只有 3.x）：
wget http://archive.ubuntu.com/ubuntu/pool/main/o/openssl/libssl1.1_1.1.1f-1ubuntu2.24_amd64.deb
ar x libssl1.1_*.deb && tar xf data.tar.*        # 得到 usr/lib/x86_64-linux-gnu/libssl.so.1.1
export LD_LIBRARY_PATH=$PWD/usr/lib/x86_64-linux-gnu
export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1   # 免 ICU
```

## 工作流程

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

## 文件索引

| 路径 | 内容 |
| --- | --- |
| `scripts/extract_template_cover.py` | .doc/.docx 封面提取（渲染+图片导出+格式清单） |
| `scripts/dochelp.py` | python-docx 版式库：字体/标题/正文/图表/公式/代码/封面/目录/分节 |
| `scripts/finalize_docx.py` | 分章测页 + 目录页码回填 |
| `references/cover-layout.md` | 模板封面版式精确参数 |
| `references/font-spec.md` | 论文字体与版式要求 |
| `references/toc-paging.md` | 目录域、页码分节、实测页码原理 |
| `references/templates/*.doc` | 脱敏后的模板原件（参考） |
| `references/renders/*.png` | 模板封面渲染图（排版参照） |
