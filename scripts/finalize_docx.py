# -*- coding: utf-8 -*-
"""Measure real page numbers per heading via aspose-words (eval版会截断长文档，
故按章切片分别测页，再拼接为正文页码), then patch TOC placeholder '000' runs.

Usage: python3 finalize_docx.py <docx>
       (needs sidecar <docx>.entries.json: [[level, text], ...])
Env:   DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1
       LD_LIBRARY_PATH=/home/user/work_tps/libssl11/usr/lib/x86_64-linux-gnu
"""
import json
import os
import sys

os.environ.setdefault('DOTNET_SYSTEM_GLOBALIZATION_INVARIANT', '1')
from docx import Document
from docx.oxml.ns import qn

import aspose.words as aw

PAGE_SLOT = '000'


def para_text(p_el):
    return ''.join(t.text or '' for t in p_el.iter(qn('w:t')))


def main(path):
    entries = json.load(open(path + '.entries.json', encoding='utf-8'))
    entries = [(int(l), t) for l, t in entries]
    lvl1_idx = [i for i, (l, _) in enumerate(entries) if l == 1]

    doc = Document(path)
    body = doc.element.body
    children = list(body)

    # locate level-1 heading elements (body-level w:p), sequential scan
    h1_pos = []          # index into children
    cursor = 0
    for e in lvl1_idx:
        target = entries[e][1]
        while cursor < len(children):
            el = children[cursor]
            if el.tag == qn('w:p') and para_text(el).strip() == target.strip():
                h1_pos.append(cursor)
                cursor += 1
                break
            cursor += 1
        else:
            raise SystemExit('heading not found: ' + target)

    n_ch = len(h1_pos)
    bounds = h1_pos + [len(children)]   # chapter k = [h1_pos[k], bounds[k+1])

    # chapter -> list of entry indexes belonging to it
    ch_entries = []
    for k in range(n_ch):
        a = lvl1_idx[k]
        b = lvl1_idx[k + 1] if k + 1 < n_ch else len(entries)
        ch_entries.append(list(range(a, b)))

    chapter_pages = []
    entry_page_in_ch = {}
    for k in range(n_ch):
        # ---- build chunk docx: only chapter k's body elements + trailing sectPr
        d2 = Document(path)
        b2 = d2.element.body
        keep = set(range(bounds[k], bounds[k + 1]))
        sectPr = b2.find(qn('w:sectPr'))
        for i, el in enumerate(list(b2)):
            if el is sectPr:
                continue
            if i not in keep:
                b2.remove(el)
        chunk = '/tmp/_chunk_%d.docx' % k
        d2.save(chunk)

        doc2 = aw.Document(chunk)
        full = doc2.get_text().replace('\x0b', '')
        if 'truncated' in full.lower() or 'evaluation copy' not in full.lower():
            # eval copy loads normally AND inserts notices; truncation marker = abort
            if 'truncated' in full.lower():
                raise SystemExit('chunk %d truncated by aspose eval!' % k)
        doc2.update_page_layout()
        coll = aw.layout.LayoutCollector(doc2)
        chapter_pages.append(int(doc2.page_count))

        # heading paragraphs in this chapter (entries order)
        want = {entries[i][1].strip(): i for i in ch_entries[k]}
        paras = doc2.get_child_nodes(aw.NodeType.PARAGRAPH, True)
        for node in paras:
            t = node.get_text().strip()
            if t in want:
                idx = want[t]
                entry_page_in_ch[idx] = int(coll.get_start_page_index(node))
                del want[t]
        if want:
            raise SystemExit('not measured: %r (chunk %d)' % (list(want), k))

    # ---- stitch to body page numbers
    pages = [0] * len(entries)
    start = 1
    for k in range(n_ch):
        for i in ch_entries[k]:
            pages[i] = start + entry_page_in_ch[i] - 1
        start += chapter_pages[k]

    # ---- patch TOC placeholder runs in original docx
    d = Document(path)
    it = iter(pages)
    n_patched = 0
    for p in d.paragraphs:
        for r in p.runs:
            if r.text == PAGE_SLOT:
                r.text = str(next(it))
                n_patched += 1
    if n_patched != len(pages):
        raise SystemExit('patched %d slots, expected %d' % (n_patched, len(pages)))
    d.save(path)

    print('chapters:', chapter_pages, 'body pages:', max(pages))
    for (l, t), pg in zip(entries, pages):
        print('%-4s %3d  %s' % ('  ' * (l - 1), pg, t))


if __name__ == '__main__':
    main(sys.argv[1])
