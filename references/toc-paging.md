# 目录与页码：可更新目录域 + 实测页码 + 分节编号

> 实现见 `scripts/dochelp.py`（`toc` / `start_body_section`）与
> `scripts/finalize_docx.py`（实测页码回填）。
> 课程设计报告模板的目录字体/行距不同（“目录”黑体 16 pt、一级黑体 12 pt、
> 二级宋体 12 pt、1.5 倍行距），见 `report-spec.md`；`toc()` 已支持
> `title_font` / `level_fonts` / `line_spacing` 参数，分节与测页流程不变。

## 1. 页码规则

- **封面 + 目录不编页码**；**正文从第 1 页重新编号**（目录里的页码 = 正文页码）。
- python-docx 用两个 section 实现：
  - section 0 = 封面 + 目录：不加页脚；
  - section 1 = 正文：`doc.add_section(WD_SECTION.NEW_PAGE)`，sectPr 写
    `<w:pgNumType w:start="1"/>`，页脚 `is_linked_to_previous = False`，
    加居中 PAGE 域（fldChar begin / instrText " PAGE " / separate / 文本 / end）。
- 每章 `paragraph_format.page_break_before = True`（每章另起一页）——既是论文惯例，
  也让下面的分章测页严格精确。

## 2. 目录 = Word TOC 域 + 缓存结果

直接写域代码并把"上次的结果"缓存进去（用户右键「更新域」即可按新页码重排）：

```
段落0: [fldChar begin dirty=true][instrText ' TOC \o "1-2" \h \z \u '][fldChar separate]
        条目文本 \t 页码          ← 每条一个段落，tab 右对齐 15.2cm + 点线引导
段落n: 条目文本 \t 页码 [fldChar end]
```

- 条目宋体 10.5 pt，二级左缩进 0.74 cm；tab stop：`WD_TAB_ALIGNMENT.RIGHT` +
  `WD_TAB_LEADER.DOTS`。
- 页码先写占位符 `'000'`（PAGE_SLOT），待 finalize 用实测页码替换。
- `w:dirty="true"` 让 Word 打开时可一键更新域。

## 3. 实测页码（finalize_docx.py 的工作原理）

问题：目录页码需要每章的真实起始页；用 aspose-words 的 LayoutCollector 可以精确测页，
但**评估版会把长文档截断到约 200 段**，整篇测量不可行。

解法——**分章切片测页再拼接**（前提：每章另起一页）：

1. 以一级标题为界，把正文切成逐章的临时 docx（保留 sectPr，其余段落删除；
   图/表资源仍在包内不受影响）；
2. 每章 < 200 段，aspose 不截断：`doc.update_page_layout()` 后
   `LayoutCollector(doc).get_start_page_index(段落)` 得到**章内页号**，
   `doc.page_count` 得到该章占几页；
3. 拼接：`章起始页 = 1 + Σ 前面各章页数`，`标题正文页 = 章起始页 + 章内页号 - 1`；
4. 按目录条目顺序把 `'000'` 占位 run 替换为实测页码。

```bash
export DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1
export LD_LIBRARY_PATH=<libssl1.1 目录>
python3 finalize_docx.py 论文.docx      # 需同名 <docx>.entries.json（[[级别, 文本], ...]）
```

验证点：切片测量结果必须无 `truncated` 字样（脚本会断言）；替换数量必须等于目录条目数。

## 4. 完整流水线

```python
# build_*.py 中：
ENTRIES = [(1, '1　引言'), (2, '2.1　……'), ...]   # 与正文 h1/h2 文本完全一致
doc = new_doc()
cover_jieke(doc)                    # 或 cover_keshe(doc)
toc(doc, ENTRIES, '目    录', 15)   # 域 + '000' 占位页码
start_body_section(doc)             # 分节，正文页码从 1 起
# ... 正文 ...
doc.save(path)
json.dump(ENTRIES, open(path + '.entries.json', 'w'))
# 然后：
# python3 finalize_docx.py path    → 测页并回填目录页码
```

## 5. 已知坑

- aspose 评估版：加载即注入水印段、>~200 段截断（在截断处插入
  'This document was truncated here because…'）——只可用于切片测量/渲染，**不能**用来保存成品。
- aspose 的 .NET 运行时需要 libssl 1.1（Ubuntu 22.04+ 系统只有 3.x），见 README 环境准备。
- `LayoutCollector.get_start_page_index` 返回 1-based，调用前必须 `doc.update_page_layout()`。
- 目录条目文本必须与正文标题**逐字一致**（含全角空格），否则按文本匹配测页会失败。
