# 论文字体与版式要求（说明书模板）

> 依据学校说明书模板（封面复刻 + 1.5 倍行距）整理，python-docx 实现见 `scripts/dochelp.py`。
> **若使用课程设计报告模板**（A4 四边 2.5 cm、小四宋体单倍行距、两级目录
> 黑体/宋体、参考文献五号），见 `references/report-spec.md`，本文参数不适用。

## 字体总则

| 用途 | 中文 | 西文 / 数字 | 字号 |
| --- | --- | --- | --- |
| 正文 | **宋体** | **Times New Roman** | 小四 12 pt |
| 各级标题 | **黑体** | Times New Roman | 一级 15 pt / 二级 13 pt / 三级 12 pt，加粗 |
| 图表题注 | 宋体 | Times New Roman | 10.5 pt，居中，加粗（"图 N"/"表 N"部分） |
| 表格内容 | 宋体 | Times New Roman | 10.5 pt（密表可 9 pt） |
| 代码块 | Consolas 8.5 pt，行距 1.05，浅灰底 #F5F5F5 | | |
| 公式 | Times New Roman 12 pt，居中，右端括号编号（右 tab） | | |
| 页码 | Times New Roman 10.5 pt，页脚居中 | | |

## 正文段落

- 行距 **1.5 倍**，段前段后 0；
- **首行缩进 2 字符**——用 XML 精确写入 `w:ind w:firstLineChars="200"`（`firstLineChars`
  按字符数缩进，跟随字号；直接写 `first_line_indent` 磅值会随字号漂移）；
- 标题不缩进；一级标题段前 14 pt / 段后 8 pt，二级 10/4，三级 8/2。

## 页面

- A4（21 × 29.7 cm），页边距 **左右 3.17 cm、上下 2.54 cm**；
- 封面与目录不编页码，正文从第 1 页起（见 toc-paging.md）。

## python-docx 写字体的坑

`run.font.name = '宋体'` **只写 w:rFonts 的 ascii / hAnsi 两个槽**，中文字符走的是
`w:eastAsia` 槽。必须补全三个槽位，否则中文会回退到主题字体（等线/Calibri）：

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_run_font(run, east='宋体', latin='Times New Roman', size=12, bold=False):
    run.font.name = latin
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn('w:rFonts'))
    if rf is None:
        rf = OxmlElement('w:rFonts')
        rpr.append(rf)
    rf.set(qn('w:ascii'), latin)
    rf.set(qn('w:hAnsi'), latin)
    rf.set(qn('w:eastAsia'), east)     # 关键：中文槽位
```

即：**中文宋体 = eastAsia 宋体；西文 Times New Roman = ascii/hAnsi Times New Roman**，
一个 run 同时满足"中文宋体、西文 TNR"的论文要求（数字自动走 TNR）。
标题同理，eastAsia 写 `黑体`。

## 常量速查

```
正文 12 pt 宋体/TNR，行距 1.5，首行缩进 firstLineChars=200
h1 黑体 15 pt B，段前后 14/8；h2 黑体 13 pt B，10/4；h3 黑体 12 pt B，8/2
题注 10.5 pt，居中；表格 10.5 pt 居中，表头加粗，Table Grid
代码 Consolas 8.5 pt，灰底 F5F5F5，行距 1.05
公式 TNR 12 pt 居中 + 右 tab 8504 twips 处 "(编号)"
```
