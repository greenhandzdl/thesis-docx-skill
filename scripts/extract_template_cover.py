# -*- coding: utf-8 -*-
"""提取 Word 模板（.doc/.docx）的封面信息，用于按模板复刻封面：
  1. 将封面页渲染为 PNG（cover_p1.png, cover_p2.png ...）—— 最直观的排版参照；
  2. 导出文档内嵌图片（images/）—— 校徽横幅等素材；
  3. 输出封面段落/字符格式清单（cover_format.txt）—— 字号、加粗、下划线、
     缩进、对齐、图片尺寸等精确参数。

用法: python3 extract_template_cover.py <模板.doc|模板.docx> <输出目录> [封面页数=2]
环境: DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1
      LD_LIBRARY_PATH=<libssl1.1 目录>     # 见 README「环境准备」
      pip install aspose-words olefile
"""
import os
import sys

os.environ.setdefault('DOTNET_SYSTEM_GLOBALIZATION_INVARIANT', '1')
import aspose.words as aw


def main(path, out, npages=2):
    os.makedirs(out, exist_ok=True)
    doc = aw.Document(path)
    doc.update_page_layout()

    # 1) 封面页渲染 PNG
    opts = aw.saving.ImageSaveOptions(aw.SaveFormat.PNG)
    opts.horizontal_resolution = 80
    opts.vertical_resolution = 80
    for p in range(min(npages, int(doc.page_count))):
        opts.page_set = aw.saving.PageSet(p)
        doc.save(os.path.join(out, 'cover_p%d.png' % (p + 1)), opts)

    # 2) 导出内嵌图片（校徽、截图等）
    ho = aw.saving.HtmlSaveOptions(aw.SaveFormat.HTML)
    ho.export_images_as_base64 = False
    ho.images_folder = os.path.join(out, 'images')
    doc.save(os.path.join(out, 'template.html'), ho)

    # 3) 封面格式清单
    coll = aw.layout.LayoutCollector(doc)
    lines = []
    paras = doc.get_child_nodes(aw.NodeType.PARAGRAPH, True)
    for i in range(paras.count):
        p = paras[i].as_paragraph()
        pg = coll.get_start_page_index(p)
        if pg > npages:
            break
        txt = p.get_text().replace('\r', '|').replace('\x0b', '|')
        if not txt.strip(' |'):
            continue
        fmt = p.paragraph_format
        lines.append('p%d ind L%.2f algn=%s | %s' % (pg, fmt.left_indent,
                                                     fmt.alignment, txt[:60]))
        for j in range(p.runs.count):
            r = p.runs[j]
            lines.append('   run %r font=%s sz=%s b=%s ul=%s' % (
                r.get_text()[:40], r.font.name, r.font.size,
                r.font.bold, r.font.underline))
    shapes = doc.get_child_nodes(aw.NodeType.SHAPE, True)
    for i in range(shapes.count):
        s = shapes[i].as_shape()
        pg = coll.get_start_page_index(s)
        if pg <= npages:
            lines.append('SHAPE p%d w=%.2fcm h=%.2fcm has_img=%s' % (
                pg, s.width / 28.35, s.height / 28.35, s.has_image))
    with open(os.path.join(out, 'cover_format.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print('done ->', out)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2],
         int(sys.argv[3]) if len(sys.argv) > 3 else 2)
