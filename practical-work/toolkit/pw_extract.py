#!/usr/bin/env python3
"""Извлечение контента docx-отчётов ТОСП в рабочие папки work/ЛБ<N>/.
Выход: extract.md (маркированный контент), original_text.txt (для проверки
перекрытия), facts.md (база чисел для факт-замка), img/NNN.ext (картинки).
"""
import os, re, sys, zipfile
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
}

SRC = '/home/tarouttoo/Projects/tosp-lb'
LABS = {
    1: 'Lb_1_Selivanovna_1vm61.docx',
    2: 'Lb_2_Selivanovna_1vm61.docx',
    3: 'Lb_3_Selivanovna_1vm61.docx',
    4: 'Lb_4_Selivanovna_1vm61.docx',
}

FORMULA_RE = re.compile(r'[αβγδλψρμσʼΔ].{0,40}=|=[^=]{0,40}[αβγδλψρμσΔ]')
NUM_RE = re.compile(r'\d+(?:[.,]\d+)?')


def iter_blocks(doc):
    for child in doc.element.body.iterchildren():
        tag = child.tag.split('}')[1]
        if tag == 'p':
            yield Paragraph(child, doc)
        elif tag == 'tbl':
            yield Table(child, doc)


def table_to_md(t):
    rows = []
    ncol = 0
    for row in t.rows:
        cells = [re.sub(r'\s+', ' ', c.text.strip()) or ' ' for c in row.cells]
        ncol = max(ncol, len(cells))
        rows.append('| ' + ' | '.join(cells) + ' |')
    if rows:
        rows.insert(1, '|' + ' --- |' * ncol)
    return '\n'.join(rows)


def para_images(p, doc, img_dir, counter):
    names = []
    for blip in p._element.findall('.//a:blip', NS):
        rid = blip.get('{%s}embed' % NS['r'])
        if not rid or rid not in doc.part.rels:
            continue
        part = doc.part.rels[rid].target_part
        ext = os.path.splitext(str(part.partname))[1] or '.png'
        counter[0] += 1
        fname = 'img%03d%s' % (counter[0], ext)
        with open(os.path.join(img_dir, fname), 'wb') as f:
            f.write(part.blob)
        names.append(fname)
    return names


def omml_texts(p):
    out = []
    for e in p._element.findall('.//m:oMath', NS):
        txt = ''.join(t.text or '' for t in e.findall('.//m:t', NS))
        out.append(txt.strip())
    return out


def extract(lab_no, fname):
    path = os.path.join(SRC, fname)
    doc = Document(path)
    outdir = os.path.join(SRC, 'work', 'ЛБ%d' % lab_no)
    img_dir = os.path.join(outdir, 'img')
    os.makedirs(img_dir, exist_ok=True)

    lines = []       # extract.md
    plain = []       # original_text.txt
    facts = []       # (число, контекст)
    img_counter = [0]
    body_seen = False  # титульник в факты не попадает

    for block in iter_blocks(doc):
        if isinstance(block, Table):
            md = table_to_md(block)
            # картинки могут лежать в ячейках таблицы
            cell_imgs = []
            for row in block.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        cell_imgs += para_images(p, doc, img_dir, img_counter)
            lines.append(md)
            lines.append('')
            for im in cell_imgs:
                lines.append('![фото-в-таблице](img/%s)' % im)
                lines.append('')
                body_seen = True
            for row in block.rows:
                for c in row.cells:
                    txt = c.text.strip()
                    plain.append(txt)
                    if body_seen:
                        for n in NUM_RE.findall(txt):
                            facts.append((n, 'таблица: ' + txt[:80]))
            continue

        p = block
        style = p.style.name if p.style else 'Normal'
        text = p.text.strip()
        imgs = para_images(p, doc, img_dir, img_counter)
        omml = omml_texts(p)

        if imgs:
            for im in imgs:
                lines.append('![фото](img/%s)' % im)
            lines.append('')
        if not text and not omml:
            continue

        if style.startswith('Heading'):
            lvl = style.replace('Heading ', '')
            lines.append('#' * int(lvl) + ' ' + text)
            body_seen = True
        elif omml:
            for t in omml:
                lines.append('[OMML] ' + t)
            if text:
                lines.append('[P] ' + text)
        elif FORMULA_RE.search(text) and len(text) < 300:
            lines.append('[FORMULA] ' + text)
        else:
            lines.append('[P] ' + text)
        lines.append('')
        plain.append(text)
        if body_seen:
            for n in NUM_RE.findall(text):
                facts.append((n, text[:80]))

    with open(os.path.join(outdir, 'extract.md'), 'w') as f:
        f.write('\n'.join(lines))
    with open(os.path.join(outdir, 'original_text.txt'), 'w') as f:
        f.write('\n'.join(x for x in plain if x))

    # facts.md: уникальные числа с контекстом
    seen = {}
    for n, ctx in facts:
        seen.setdefault(n, ctx)
    with open(os.path.join(outdir, 'facts.md'), 'w') as f:
        f.write('# База чисел ЛБ%d (факт-замок)\n\n' % lab_no)
        for n, ctx in seen.items():
            f.write('- %s — %s\n' % (n, ctx))

    n_imgs = img_counter[0]
    n_tbl = len(doc.tables)
    print('ЛБ%d: extract.md %d строк, картинок %d, таблиц %d, фактов-чисел %d'
          % (lab_no, len(lines), n_imgs, n_tbl, len(seen)))


if __name__ == '__main__':
    import sys
    if len(sys.argv) > 1:
        LABS = {int(a): LABS[int(a)] for a in sys.argv[1:]}
    for lab, fn in LABS.items():
        extract(lab, fn)
