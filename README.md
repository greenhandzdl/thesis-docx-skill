# docx-thesis-skill —— 中文论文 Word 排版技能包

把「学校模板 .doc → 合规论文 docx」的完整流程（**封面提取复刻 / 目录页码 / 论文字体**）
打包成一个可复用的 skill。给 AI agent 用的流程说明在 `SKILL.md`，本文给人看。

## 能做什么

1. **提取模板封面**：把 .doc 模板的封面渲染成图片、导出校徽等内嵌素材、
   输出字号/下划线/缩进等精确格式清单（`scripts/extract_template_cover.py`）。
2. **复刻封面**：校徽横幅 + 宋体 32 标题 + 下划线填空信息栏 + 日期，
   支持单页（结课类）与两页（课设类：编号/校徽/标题 + 信息栏/日期）两种版式。
3. **目录**：生成 Word 目录域（可右键「更新域」），并回填**实测页码**（点线引导、右对齐）。
4. **论文字体**：中文宋体 / 西文 Times New Roman / 标题黑体，小四 12 pt、1.5 倍行距、
   首行缩进 2 字符，A4 页边距 3.17/2.54 cm。
5. **页码分节**：封面和目录不编页码，正文从第 1 页起；每章另起一页。

## 目录结构

```
thesis-docx-skill/
├── SKILL.md                     # agent 流程说明（含完整操作步骤）
├── README.md                    # 本文
├── scripts/
│   ├── extract_template_cover.py  # 模板封面提取
│   ├── dochelp.py                 # python-docx 版式库（字体/封面/目录/分节）
│   └── finalize_docx.py           # 目录实测页码回填
├── references/
│   ├── cover-layout.md            # 模板封面精确版式参数
│   ├── font-spec.md               # 论文字体与版式要求
│   ├── toc-paging.md              # 目录域 + 页码方案（含已知坑）
│   ├── templates/                 # 脱敏后的模板 .doc 原件（参考）
│   └── renders/                   # 模板封面渲染图（排版参照）
└── assets/
    └── logo.png                   # （需自备）本校校徽横幅，封面用
```

## 环境准备

```bash
pip install aspose-words olefile python-docx
```

aspose-words 的 .NET 运行时需要 **libssl 1.1**（Ubuntu 22.04+ 系统只有 3.x，会报
"No usable version of libssl"）：

```bash
wget http://archive.ubuntu.com/ubuntu/pool/main/o/openssl/libssl1.1_1.1.1f-1ubuntu2.24_amd64.deb
ar x libssl1.1_*.deb && tar xf data.tar.*
export LD_LIBRARY_PATH=$PWD/usr/lib/x86_64-linux-gnu   # 解压出的 libssl.so.1.1 所在目录
export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1          # 免 ICU 依赖
```

无 root 也能用（全部本地解压）。仅 Windows/Mac 本机装有 Word 时也可以跳过 aspose，
但它承担了"精确测页 + 渲染校对"两件事，建议保留。

## 快速上手

```bash
# 1) 看模板长什么样、拿到校徽图和格式参数
python3 scripts/extract_template_cover.py references/templates/结课作品说明书-模板参考.doc out 2

# 2) 生成文档：用 scripts/dochelp.py 的 cover_jieke/cover_keshe + toc + start_body_section
#    （组稿逻辑随任务而变，版式部分全部由 dochelp.py 提供）

# 3) 回填目录实测页码（需 <docx>.entries.json）
python3 scripts/finalize_docx.py 你的文档.docx
```

`finalize_docx.py` 的原理（aspose 评估版会截断长文档，所以分章切片测页再拼接）
写在 `references/toc-paging.md`，改脚本前建议先读。

## 注意事项 / 已知坑

- **aspose 评估版**会给加载的文档注入水印、超过约 200 段会截断——只用于测页和渲染，
  **成品必须用 python-docx 保存**。
- 填空横线用 **NBSP（U+00A0）+ 下划线**；普通空格/全角空格在段尾会被吞掉、画不出线。
- `run.font.name` 只写 ascii/hAnsi 两个字体槽，中文必须显式写 `w:eastAsia`（宋体/黑体）。
- 目录条目文本要与正文标题逐字一致（含全角空格），否则实测匹配不上。
- 题目请替换模板里的占样例（「戈壁冒险」等是乱填的占位）；姓名/学号/小组成员/指导老师
  留空，交稿前自行填写。

## 脱敏说明

`references/templates/` 内的两份模板原件已做脱敏处理：

- 文件名去除了学号与姓名（原名含个人标识）；
- 文档属性（最后保存者 `last_saved_by`，属性流与 1Table 中的痕迹）已替换为 `public`；
- 模板正文经全流扫描不含姓名/学号字符串，封面信息栏为空白待填项；
- 封面样例题目（「戈壁冒险」「《月光科技》」等）为模板自带占位内容，无个人信息，保留供版式参照。

若需对外分发，可再删除 `references/templates/` 与 `references/renders/`（校徽含学校标识），
其余脚本与规范文档不含任何个人/设备信息。
