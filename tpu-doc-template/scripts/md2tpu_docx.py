#!/usr/bin/env python3
"""md2tpu_docx.py - конвертер Markdown -> .docx по шаблону ТПУ.

Собирает документ из template.docx скилла tpu-doc-template: титульник
(плейсхолдеры {{KEY}}) + тело по именованным стилям шаблона.

Использование:
    md2tpu_docx.py <input.md> <output.docx> [--pdf] [--title-profile путь] [--pr]
                   [--lab] [--first-page-number N] [--title-only]

    --pr  режим практической/лабораторной работы: без титульного листа
          (титульник пользователь делает сам), разделы сплошным потоком
          (разрыв Heading 1 гасится в стиле, взамен включён keepNext -
          заголовок не повисает внизу страницы), поля титульника не нужны.

    --lab диалект лабораторной tosp-lb (ADR 0001 проекта), включает --pr:
          все H1 без номера, «Ход работы» - по центру (граница нумерации,
          обязательна), H2 после «Ход работы» нумеруются «N.» с рестартом
          в каждом разделе (свежий numId формата «%1.» на раздел), H2 до
          границы - без номера, H3 запрещены.

    --first-page-number N  стартовый номер страницы тела (только с --pr;
          по умолчанию 1, поведение прежнее). При N>1 в sectPr добавляется
          <w:pgNumType w:start="N"/> - тело начинается со страницы N
          (приёмка спеки: тело нумеруется со стр. 2 после титульника).

    --title-only  только титульный лист: копия шаблона без тела и демо-
          галереи, плейсхолдеры заполнены. Для отдельного рендера
          титульника (soffice -> pdf) и мержа с телом в единый PDF.

Зависимости: python-docx. Окружение:
    uv venv .venv && uv pip install --python .venv/bin/python python-docx
    .venv/bin/python scripts/md2tpu_docx.py ...

Диалект md: references/dialect.md скилла tpu-doc-template.
Возвращает 0 при успехе; при ошибках печатает их списком и возвращает 1.
Правки после сборки - всегда в md; docx не редактируется руками.
"""
import os
import re
import shutil
import subprocess
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Inches, Twips

from lxml import etree

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        '..', 'template.docx')

CENTER = WD_ALIGN_PARAGRAPH.CENTER
LEFT = WD_ALIGN_PARAGRAPH.LEFT
JUSTIFY = WD_ALIGN_PARAGRAPH.JUSTIFY

# Правила оформления - один дом tpu_rules.py (копий не держать)
from tpu_rules import (BULLET_NUM_ID, BODY_WIDTH_CM, CAPTION_RE,
                       LETTER_ABSTRACT, NUM_ABSTRACT, SOURCES_NUM_ID,
                       W_NS, lab_numbering_plan, normalize_dashes,
                       pr_numbering_plan)

# LaTeX -> OMML - внутренний seam omml.py: чистая функция, находки-
# предупреждения возвращает вызывающему (раздаёт в warn)
from omml import latex_to_omml

def add_markup_runs(p, text):
    # инлайн-разметка диалекта: **полужирный**, *курсив*
    pos = 0
    for m in re.finditer(r'\*\*([^*]+)\*\*|\*([^*]+)\*', text):
        if m.start() > pos:
            p.add_run(text[pos:m.start()])
        if m.group(1) is not None:
            p.add_run(m.group(1)).font.bold = True
        else:
            p.add_run(m.group(2)).font.italic = True
        pos = m.end()
    if pos < len(text):
        p.add_run(text[pos:])

def add_inline_math(p, text):
    # инлайн-математика диалекта: $...$ -> m:oMath внутри абзаца
    # (встроенная формула в тексте, как у Word)
    pos = 0
    for m in re.finditer(r'\$([^$]+)\$', text):
        if m.start() > pos:
            add_markup_runs(p, text[pos:m.start()])
        latex = m.group(1).strip()
        try:
            xml, fwarns = latex_to_omml(latex)
            for w in fwarns:
                warn(w)
            p._p.append(etree.fromstring(xml))
        except Exception as e:  # noqa: BLE001
            for w in getattr(e, 'warns', ()):
                warn(w)
            err(f'инлайн-формула {latex[:30]!r} не собрана: {e}')
            p.add_run(latex)
        pos = m.end()
    if pos < len(text):
        add_markup_runs(p, text[pos:])

errors = []
warnings = []


def err(msg):
    errors.append(msg)


def warn(msg):
    warnings.append(msg)


# ------------------------------------------------------------------ ввод
def parse_kv_block(lines):
    """Парсер 'key: value' для front-matter md и профиля титул.yaml."""
    fields = {}
    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        if ':' not in line:
            err(f'профиль титульника: строка без «:»: {line!r}')
            continue
        key, value = line.split(':', 1)
        fields[key.strip()] = value.strip()
    return fields


def read_md(path):
    with open(path, encoding='utf-8') as fh:
        text = fh.read()
    fields = {}
    if text.startswith('---'):
        end = text.find('\n---', 3)
        if end == -1:
            err('front-matter не закрыт (---)')
        else:
            fields = parse_kv_block(text[3:end].splitlines())
            text = text[end + 4:].lstrip('\n')
    # html-комментарии (в т.ч. <!-- allow:NN -->) в docx не переносятся
    text = re.sub(r'<!--.*?-->', '', text, flags=re.S)
    return text, fields


def load_title_profile(md_path, explicit):
    if explicit:
        paths = [explicit]
    else:
        paths = [os.path.join(os.path.dirname(os.path.abspath(md_path)),
                              'титул.yaml')]
    for p in paths:
        if os.path.exists(p):
            with open(p, encoding='utf-8') as fh:
                return parse_kv_block(fh.read().splitlines())
    return {}


# ------------------------------------------------------------------ md-парсер
# Блоки: ('h1'|'h1x'|'h1n'|'h2'|'h2n'|'h3'|'h3n', text) | ('p', text) |
#        ('bullets'|'num'|'let'|'sources', [items]) |
#        ('table', caption|None, rows) | ('img', alt, path) |
#        ('code', caption|None, [lines]) | ('formula', latex, tag|None)
def parse_md(text):
    lines = text.splitlines()
    blocks = []
    i, n = 0, len(lines)
    src_mode = False

    def flush(buf):
        if buf:
            blocks.append(('p', ' '.join(buf)))

    buf = []
    while i < n:
        stripped = lines[i].strip()

        if not stripped:
            flush(buf)
            buf = []
            i += 1
            continue

        m = re.match(r'^(#{1,3})\s+(.*)$', stripped)
        if m:
            flush(buf)
            buf = []
            level, title = len(m.group(1)), m.group(2).strip()
            nonum = title.endswith('{-}')
            if nonum:
                title = title[:-3].strip()
            kind = {1: 'h1', 2: 'h2', 3: 'h3'}[level]
            if nonum and kind in ('h1', 'h2', 'h3'):
                kind += 'n'  # маркер {-}: заголовок без автономера
            elif kind == 'h1' and title == title.upper() \
                    and re.search(r'[А-ЯЁ]', title):
                kind = 'h1x'
            if 'ИСТОЧНИК' in title.upper():  # регистронезависимо: и «ИСТОЧНИКОВ», и «источников»
                src_mode = kind in ('h1', 'h1x')
            elif kind in ('h1', 'h1x'):
                src_mode = False
            blocks.append((kind, title))
            i += 1
            continue

        if stripped.startswith('$$'):
            flush(buf)
            buf = []
            formula = stripped[2:]
            if formula.endswith('$$'):
                formula = formula[:-2]
            else:
                err(f'формула не закрыта $$: {stripped[:60]}')
            tag = None
            tm = re.search(r'\\tag\{([^}]+)\}', formula)
            if tm:
                tag = tm.group(1).strip()
                formula = formula[:tm.start()] + formula[tm.end():]
            blocks.append(('formula', formula.strip(), tag))
            i += 1
            continue

        if stripped.startswith('```'):
            flush(buf)
            buf = []
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith('```'):
                code_lines.append(lines[i])
                i += 1
            if i >= n:
                err('блок кода не закрыт ```')
            else:
                i += 1
            caption = None
            if blocks and blocks[-1][0] == 'p' \
                    and blocks[-1][1].startswith('Листинг'):
                caption = blocks.pop()[1]
            blocks.append(('code', caption, code_lines))
            continue

        mimg = re.match(r'^!\[([^\]]*)\]\(([^)]+)\)\s*$', stripped)
        if mimg:
            flush(buf)
            buf = []
            blocks.append(('img', mimg.group(1).strip(),
                           mimg.group(2).strip()))
            i += 1
            continue

        if stripped.startswith('|'):
            flush(buf)
            buf = []
            rows = []
            while i < n and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|')
                         .split('|')]
                if not all(re.fullmatch(r':?-{3,}:?', c) for c in cells):
                    rows.append(cells)
                i += 1
            caption = None
            if blocks and blocks[-1][0] == 'p' \
                    and blocks[-1][1].startswith('Таблица'):
                caption = blocks.pop()[1]
            blocks.append(('table', caption, rows))
            continue

        mb = re.match(r'^[-*]\s+(.*)$', stripped)
        mn = re.match(r'^(\d+)[.)]\s+(.*)$', stripped)
        ml = re.match(r'^([а-яёa-z])\)\s+(.*)$', stripped)
        if mb or mn or ml:
            flush(buf)
            buf = []
            kind = 'bullets' if mb else ('num' if mn else 'let')
            items = []
            while i < n:
                s = lines[i].strip()
                if kind == 'bullets':
                    m2 = re.match(r'^[-*]\s+(.*)$', s)
                elif kind == 'num':
                    m2 = re.match(r'^\d+[.)]\s+(.*)$', s)
                else:
                    m2 = re.match(r'^[а-яёa-z]\)\s+(.*)$', s)
                if not m2:
                    break
                items.append(m2.group(1))
                i += 1
            if kind == 'num' and src_mode:
                kind = 'sources'
            blocks.append((kind, items))
            continue

        buf.append(stripped)
        i += 1

    flush(buf)
    return blocks


# ------------------------------------------------------------------ docx
def set_num_pr(paragraph, num_id, ilvl=0):
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    ilvl_el = num_pr.find(qn('w:ilvl'))
    if ilvl_el is None:
        ilvl_el = OxmlElement('w:ilvl')
        num_pr.insert(0, ilvl_el)
    ilvl_el.set(qn('w:val'), str(ilvl))
    num_id_el = OxmlElement('w:numId')
    num_id_el.set(qn('w:val'), str(num_id))
    num_pr.append(num_id_el)


def set_indents(paragraph, left=0, first_line=709):
    pf = paragraph.paragraph_format
    pf.left_indent = Twips(left)
    pf.first_line_indent = Twips(first_line)


def set_table_full_width(table):
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn('w:tblW'))
    if tbl_w is None:
        tbl_w = OxmlElement('w:tblW')
        tbl_pr.append(tbl_w)
    tbl_w.set(qn('w:w'), '5000')
    tbl_w.set(qn('w:type'), 'pct')
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tbl_pr.append(layout)


def fresh_num_id(doc, abstract_id):
    """Новый w:num с startOverride=1 - каждое перечисление «1)»/«а)»
    начинается с единицы."""
    numbering = None
    for part in doc.part.package.iter_parts():
        if part.partname == '/word/numbering.xml':
            numbering = part
            break
    if numbering is None:
        err('numbering.xml не найден в пакете')
        return BULLET_NUM_ID
    root = getattr(numbering, '_element', None)
    if root is None:
        root = etree.fromstring(numbering.blob)
    max_id = max(int(n.get(qn('w:numId')))
                 for n in root.findall(f'{{{W_NS}}}num'))
    new_id = max_id + 1
    num_el = root.makeelement(qn('w:num'), {qn('w:numId'): str(new_id)})
    num_el.append(root.makeelement(qn('w:abstractNumId'),
                                   {qn('w:val'): str(abstract_id)}))
    lvl_ovr = root.makeelement(qn('w:lvlOverride'), {qn('w:ilvl'): '0'})
    lvl_ovr.append(root.makeelement(qn('w:startOverride'),
                                    {qn('w:val'): '1'}))
    num_el.append(lvl_ovr)
    root.append(num_el)
    if getattr(numbering, '_element', None) is None:
        numbering._blob = etree.tostring(root, xml_declaration=True,
                                         encoding='UTF-8', standalone=True)
    return new_id


def abstract_of_num(doc, num_id):
    """abstractNumId числового numId из numbering.xml. Для свежих numId
    H2 «N.» в --lab наследуется формат источников «%1.» (numId 93 ->
    abstract 93 в template.docx)."""
    numbering = None
    for part in doc.part.package.iter_parts():
        if part.partname == '/word/numbering.xml':
            numbering = part
            break
    if numbering is None:
        err('numbering.xml не найден в пакете')
        return None
    root = getattr(numbering, '_element', None)
    if root is None:
        root = etree.fromstring(numbering.blob)
    for n in root.findall(f'{{{W_NS}}}num'):
        if n.get(qn('w:numId')) == str(num_id):
            ab = n.find(f'{{{W_NS}}}abstractNumId')
            if ab is None:
                err(f'у numId {num_id} нет abstractNumId')
                return None
            return ab.get(qn('w:val'))
    err(f'numId {num_id} не найден в numbering.xml')
    return None


def fix_dash(text, ctx):
    text, has_em = normalize_dashes(text)
    if has_em:
        err(f'{ctx}: длинное тире U+2014 запрещено: {text[:50]!r}')
    return text


def image_width(path):
    from docx.image.image import Image
    image = Image.from_file(path)
    width_in = image.px_width / float(image.horz_dpi)
    max_in = BODY_WIDTH_CM / 2.54
    if width_in > max_in:
        return Cm(BODY_WIDTH_CM)
    return Emu(int(width_in * 914400))


# ------------------------------------------------------------------ сборка


def build(md_path, out_path, fields, pr=False, first_page_number=1,
          lab=False):
    shutil.copy(TEMPLATE, out_path)
    doc = Document(out_path)

    body = doc.element.body
    if pr:
        # ПР/ЛБ: убрать и титульник, и демо-галерею - тело пишется с нуля
        # (python-docx вставляет новые абзацы перед sectPr, порядок сохранится).
        for node in list(body):
            if node.tag != qn('w:sectPr'):
                body.remove(node)
        # без титульной страницы номер нужен и на первой: titlePg долой
        doc.sections[0].different_first_page_header_footer = False
        # тело начинается со страницы N: стартовый номер в sectPr; после
        # снятия titlePg в sectPr остаются только footerReference/pgSz/pgMar,
        # append сохраняет порядок схемы (pgNumType идёт после pgMar)
        if first_page_number > 1:
            sect_pr = doc.sections[0]._sectPr
            pg_num_type = OxmlElement('w:pgNumType')
            pg_num_type.set(qn('w:start'), str(first_page_number))
            sect_pr.append(pg_num_type)
        # разделы сплошным потоком: разрыв гасится в стиле Heading 1
        doc.styles['Heading 1'].paragraph_format.page_break_before = False
        # разрыв снят - заголовок обязан липнуть к следующему абзацу,
        # иначе «Вывод»/«Цель» повисают одни внизу страницы (зеркало
        # правила - page_break_findings в tpu_rules)
        doc.styles['Heading 1'].paragraph_format.keep_with_next = True
        text, _ = read_md(md_path)
        blocks = parse_md(text)
        if lab:
            unnumbered, khod_idx, numbered_h2, plan_errors = \
                lab_numbering_plan(blocks)
            h2_state = {'num_id': None,
                        'abstract': abstract_of_num(doc, SOURCES_NUM_ID)}
        else:
            khod_idx, numbered_h2, h2_state = -1, frozenset(), None
            unnumbered, plan_errors = pr_numbering_plan(blocks)
        for problem in plan_errors:
            err(problem)
        md_dir = os.path.dirname(os.path.abspath(md_path))
        sec = doc.sections[0]
        text_width = (sec.page_width.twips - sec.left_margin.twips
                      - sec.right_margin.twips)
        for idx, block in enumerate(blocks):
            if block[0] == 'consumed':
                continue
            emit_block(doc, block, None, -(-text_width // 2), text_width,
                       md_dir, idx, blocks, pr=True, unnumbered=unnumbered,
                       lab=lab, khod_idx=khod_idx, numbered_h2=numbered_h2,
                       h2_state=h2_state)
        return doc

    bookmark_par = None
    for bs in body.iter(qn('w:bookmarkStart')):
        if bs.get(qn('w:name')) == 'TPU_BODY_START':
            bookmark_par = bs.getparent()
            break
    if bookmark_par is None:
        err('в template.docx нет закладки TPU_BODY_START')
        return doc

    node = bookmark_par.getnext()
    while node is not None and node.tag != qn('w:sectPr'):
        nxt = node.getnext()
        body.remove(node)
        node = nxt

    fill_title(doc, fields)

    sec = doc.sections[0]
    text_width = (sec.page_width.twips - sec.left_margin.twips
                  - sec.right_margin.twips)
    tab_center = -(-text_width // 2)
    tab_right = text_width

    text, _ = read_md(md_path)
    blocks = parse_md(text)

    md_dir = os.path.dirname(os.path.abspath(md_path))
    if blocks and blocks[0][0] in ('h1', 'h1x'):
        anchor = bookmark_par
    else:
        brk = doc.add_paragraph(style='Normal')
        set_indents(brk)
        run = brk.add_run()
        run.add_break(WD_BREAK.PAGE)
        anchor = move_after(brk._p, bookmark_par)

    for idx, block in enumerate(blocks):
        if block[0] == 'consumed':
            continue
        anchor = emit_block(doc, block, anchor, tab_center, tab_right,
                            md_dir, idx, blocks)

    if not fields and not pr:
        err('титульник: нет полей заполнения (front-matter или титул.yaml)')
    return doc


def build_title_only(out_path, fields):
    """Только титульный лист (--title-only, ADR 0001 tosp-lb): копия
    шаблона, всё после закладки TPU_BODY_START удалено, плейсхолдеры
    заполнены. Титульник рендерится отдельно (soffice -> pdf) и мержится
    с телом в единый PDF."""
    shutil.copy(TEMPLATE, out_path)
    doc = Document(out_path)
    body = doc.element.body
    bookmark_par = None
    for bs in body.iter(qn('w:bookmarkStart')):
        if bs.get(qn('w:name')) == 'TPU_BODY_START':
            bookmark_par = bs.getparent()
            break
    if bookmark_par is None:
        err('в template.docx нет закладки TPU_BODY_START')
        return doc
    node = bookmark_par.getnext()
    while node is not None and node.tag != qn('w:sectPr'):
        nxt = node.getnext()
        body.remove(node)
        node = nxt
    fill_title(doc, fields)
    return doc


def move_after(element, anchor):
    anchor.addnext(element)
    return element


def caption_paragraph(doc, text, style, first_line=709):
    p = doc.add_paragraph(text, style=style)
    set_indents(p, 0, first_line)
    p.paragraph_format.keep_with_next = True
    return p


def emit_block(doc, block, anchor, tab_center, tab_right, md_dir, idx,
               blocks, pr=False, unnumbered=frozenset(), lab=False,
               khod_idx=-1, numbered_h2=frozenset(), h2_state=None):
    def place(par):
        # anchor None (режим --pr): абзац уже добавлен в конец тела, не двигаем
        return move_after(par._p, anchor) if anchor is not None else par._p

    def mv(el, prev):
        if anchor is None or prev is None:
            return el
        prev.addnext(el)
        return el

    kind = block[0]

    if kind in ('h1', 'h1x', 'h1n', 'h2', 'h2n', 'h3', 'h3n'):
        style = ('Heading 1' if kind in ('h1', 'h1x', 'h1n')
                 else 'Heading 2' if kind in ('h2', 'h2n')
                 else 'Heading 3')
        text = fix_dash(block[1], 'заголовок')
        p = doc.add_paragraph(style=style)
        is_sources = pr and kind == 'h1' \
            and 'ИСТОЧНИК' in block[1].upper()
        if is_sources:
            # владелец (2026-12-29): список источников - с новой страницы
            p.paragraph_format.page_break_before = True
        if pr and kind != 'h1x':
            # ЛБ/ПР: прямой абзацный отступ 1,25 см всем заголовкам (ADR 0003):
            # нумерация заголовков (left=432, hanging=432) перекрывает отступ
            # стиля, и заголовки липнут к левому полю
            set_indents(p)
        if lab and kind != 'h1x':
            # ЛБ (--lab, ADR 0001 tosp-lb): все H1 без номера; «Ход работы»
            # - граница нумерации, по центру; H2 после границы - «N.» со
            # свежим numId на раздел (рестарт с 1), до границы - без номера;
            # H3 запрещены (план пометил ошибкой)
            if kind in ('h1', 'h1n'):
                h2_state['num_id'] = None  # новый раздел - рестарт H2
                set_num_pr(p, 0)
                if text.strip() == 'Ход работы':
                    set_indents(p, 0, 0)
                    p.alignment = CENTER
                else:
                    set_indents(p, 0, 709)
            elif kind in ('h2', 'h2n'):
                if idx in numbered_h2:
                    if h2_state['num_id'] is None:
                        h2_state['num_id'] = fresh_num_id(
                            doc, h2_state['abstract'])
                    set_num_pr(p, h2_state['num_id'])
                else:
                    set_num_pr(p, 0)
                set_indents(p, 0, 709)
            else:  # h3/h3n: запрещены планом, выпускаем без номера
                set_num_pr(p, 0)
                set_indents(p, 0, 709)
            p.add_run(text)
            return place(p)
        if kind == 'h1x':
            set_num_pr(p, 0)
            set_indents(p, 0, 0)
            p.alignment = CENTER
            run = p.add_run(text)
            run.font.all_caps = True
        elif kind in ('h1n', 'h2n', 'h3n') \
                or (pr and idx in unnumbered) or is_sources:
            # Заголовок без автономера: маркер {-} (h1n/h2n/h3n) или, в
            # ЛБ/ПР, позиционный план (все H1 до «Ход работы» включительно
            # и «Вывод»); вид нумерованного заголовка (по ширине, с
            # абзацного отступа) сохраняется. Отступ задаётся явно:
            # LibreOffice при numId=0 сбрасывает ind стиля, заголовок
            # прилипает к левому полю.
            set_num_pr(p, 0)
            set_indents(p, 0, 709)
            p.add_run(text)
        else:
            if CAPTION_RE.match(text) or re.match(r'^\d', text):
                warn(f'заголовок начинается с номера/подписи - автонумерация '
                     f'добавит номер сама: {text[:40]!r}')
            p.add_run(text)
        return place(p)

    if kind == 'p':
        text = fix_dash(block[1], 'абзац')
        if CAPTION_RE.match(text) and not text.startswith('Таблица'):
            # подпись рисунка должна идти сразу за картинкой
            warn(f'подпись {text[:30]!r} оторвана от объекта (рисунок - '
                 f'подпись сразу за ![](…); таблица/листинг - перед объектом)')
        p = doc.add_paragraph(style='Normal')
        # инлайн-диалект: **полужирный**, *курсив*, $формула$ (OMML в тексте)
        add_inline_math(p, text)
        return place(p)

    if kind == 'bullets':
        prev = anchor
        for item in block[1]:
            p = doc.add_paragraph(fix_dash(item, 'перечисление'),
                                  style='Normal')
            set_num_pr(p, BULLET_NUM_ID)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind in ('num', 'let'):
        num_id = fresh_num_id(doc, NUM_ABSTRACT if kind == 'num'
                              else LETTER_ABSTRACT)
        prev = anchor
        for item in block[1]:
            p = doc.add_paragraph(fix_dash(item, 'перечисление'),
                                  style='Normal')
            set_num_pr(p, num_id)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind == 'sources':
        prev = anchor
        for item in block[1]:
            if re.match(r'^\d+[.)]\s+', item):
                err(f'источник набран с номером текстом (номер даёт '
                    f'нумерация numId {SOURCES_NUM_ID}): {item[:40]!r}')
                item = re.sub(r'^\d+[.)]\s+', '', item)
            p = doc.add_paragraph(fix_dash(item, 'источник'),
                                  style='Normal')
            set_num_pr(p, SOURCES_NUM_ID)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind == 'table':
        _, caption, rows = block
        prev = anchor
        if caption:
            # подпись таблицы — вплотную к левому полю, без красной строки
            # (решение владельца 2026-12-24)
            cp = caption_paragraph(doc, fix_dash(caption, 'подпись'),
                                   'Таблицы', first_line=0)
            prev = mv(cp._p, prev)
        else:
            warn('таблица без подписи «Таблица N.M – Название» над ней')
        if not rows:
            err('пустая таблица')
            return prev
        table = doc.add_table(rows=len(rows), cols=len(rows[0]),
                              style='Table Grid')
        set_table_full_width(table)
        for r, row in enumerate(rows):
            for c, cell_text in enumerate(row):
                p = table.cell(r, c).paragraphs[0]
                p.style = doc.styles['Таблицы']
                add_inline_math(p, fix_dash(cell_text, 'ячейка таблицы'))
                # 12 pt для текстовых прогонов; инлайн-формулы остаются
                # в шрифте математики документа
                for run in p.runs:
                    run.font.size = Twips(240)  # 12 pt
                    if r == 0:
                        run.font.bold = True
                p.alignment = CENTER if r == 0 else LEFT
        return mv(table._tbl, prev)

    if kind == 'img':
        _, _alt, path = block
        full = path if os.path.isabs(path) else os.path.join(md_dir, path)
        p = doc.add_paragraph(style='Normal')
        set_indents(p, 0, 0)
        p.alignment = CENTER
        p.paragraph_format.keep_with_next = True
        if os.path.exists(full):
            try:
                p.add_run().add_picture(full, width=image_width(full))
            except Exception as e:  # noqa: BLE001
                err(f'картинка {path!r} не вставлена: {e}')
                p.add_run('Место для фото')
        else:
            warn(f'картинка не найдена, оставлено «Место для фото»: {path}')
            p.add_run('Место для фото')
        prev = place(p)
        # подпись рисунка - следующая строка «Рисунок …» в md
        if idx + 1 < len(blocks) and blocks[idx + 1][0] == 'p' \
                and blocks[idx + 1][1].startswith('Рисунок'):
            cap = blocks[idx + 1]
            blocks[idx + 1] = ('consumed', None)
            cp = doc.add_paragraph(fix_dash(cap[1], 'подпись'),
                                   style='Рисунок')
            set_indents(cp)
            prev = move_after(cp._p, prev)
        return prev

    if kind == 'code':
        _, caption, code_lines = block
        prev = anchor
        if caption:
            cp = caption_paragraph(doc, fix_dash(caption, 'подпись'),
                                   'Таблицы', first_line=0)
            prev = mv(cp._p, prev)
        else:
            warn('листинг без подписи «Листинг N.M – Название» над ним')
        table = doc.add_table(rows=1, cols=1, style='Table Grid')
        set_table_full_width(table)
        cell = table.cell(0, 0)
        first = cell.paragraphs[0]
        first.style = doc.styles['Код']
        if code_lines:
            first.add_run(code_lines[0])
            for line in code_lines[1:]:
                cell.add_paragraph(line, style='Код')
        return mv(table._tbl, prev)

    if kind == 'formula':
        _, latex, tag = block
        p = doc.add_paragraph(style='Normal')
        set_indents(p, 0, 0)
        p.paragraph_format.tab_stops.add_tab_stop(
            Twips(tab_center), WD_TAB_ALIGNMENT.CENTER)
        p.paragraph_format.tab_stops.add_tab_stop(
            Twips(tab_right), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run().add_tab()
        try:
            xml, fwarns = latex_to_omml(latex)
            for w in fwarns:
                warn(w)
            p._p.append(etree.fromstring(xml))
        except Exception as e:  # noqa: BLE001
            # обрыв синтаксиса: LatexSyntaxError несёт накопленные
            # предупреждения - раздаём, как вёл себя глобальный warn
            for w in getattr(e, 'warns', ()):
                warn(w)
            err(f'формула {latex[:30]!r} не собрана: {e}')
        tail = p.add_run()
        tail.add_tab()
        tail.add_text(f'({tag})' if tag else '')
        if not tag:
            warn('формула без номера \\tag{...}')
        return place(p)

    err(f'неизвестный блок: {kind}')
    return anchor


def fill_title(doc, fields):
    for p in doc.paragraphs:
        for run in p.runs:
            if '{{' in run.text:
                run.text = re.sub(
                    r'\{\{(\w+)\}\}',
                    lambda mo: fields.get(mo.group(1), mo.group(0)),
                    run.text)
    leftover = sorted({mo.group(1) for p in doc.paragraphs
                       for r in p.runs
                       for mo in re.finditer(r'\{\{(\w+)\}\}', r.text)})
    if leftover:
        err('титульник: не заполнены плейсхолдеры '
            + ', '.join('{{%s}}' % k for k in leftover)
            + ' - добавь поля в front-matter или титул.yaml')


# ------------------------------------------------------------------ main
def main():
    args = sys.argv[1:]
    if not args or args[0] in ('-h', '--help'):
        print(__doc__)
        return 2
    md_path, out_path = args[0], args[1]
    pdf = '--pdf' in args
    profile = None
    if '--title-profile' in args:
        profile = args[args.index('--title-profile') + 1]

    pr = '--pr' in args
    lab = '--lab' in args
    if lab:
        pr = True  # --lab включает жанр --pr целиком
    title_only = '--title-only' in args
    first_page_number = 1
    if '--first-page-number' in args:
        first_page_number = int(args[args.index('--first-page-number') + 1])
    _, front = read_md(md_path)
    fields = {} if (pr and not title_only) else \
        dict(load_title_profile(md_path, profile))
    fields.update(front or {})

    if title_only:
        doc = build_title_only(out_path, fields)
    else:
        doc = build(md_path, out_path, fields, pr=pr,
                    first_page_number=first_page_number, lab=lab)
    doc.save(out_path)

    if pdf:
        out_dir = os.path.dirname(os.path.abspath(out_path)) or '.'
        subprocess.run(
            ['soffice', '--headless', '--convert-to', 'pdf',
             '--outdir', out_dir, os.path.abspath(out_path)],
            check=False, capture_output=True)

    for w in warnings:
        print(f'ПРЕДУПРЕЖДЕНИЕ: {w}', file=sys.stderr)
    for e in errors:
        print(f'ОШИБКА: {e}', file=sys.stderr)
    if errors:
        print(f'\nитого {len(errors)} ошибок: правь md и пересобирай',
              file=sys.stderr)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
