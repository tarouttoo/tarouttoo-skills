#!/usr/bin/env python3
"""validate_docx.py - программная проверка чек-листа аудита tpu-doc-template.

Читает собранный .docx и проверяет оформление по чек-листу скилла:
страница, титульник, стили, перечисления (объекты списков), подписи
«Таблица/Рисунок/Листинг N.M – …», таблицы, листинги, формулы, источники
(numId 93) и ссылки [N]. Не смотрит содержание - только оформление.

Использование:
    validate_docx.py <document.docx> [--pr] [--no-page-breaks]

    --pr  сборка практической/лабораторной (md2tpu_docx.py --pr): тела без
          титульника. Не требуются закладка TPU_BODY_START и titlePg,
          проверки титульных полей пропускаются; проверки тела действуют
          без изменений; плюс жанровые правила (ADR 0002): сквозные
          номера подписей/формул, граница нумерации «Ход работы».
          Без флага - прежнее строгое поведение целиком.

    --lab диалект лабораторной tosp-lb (ADR 0001 проекта), включает --pr:
          граница «Ход работы» проверяется по зеркалу lab_boundary_findings
          (все H1 без номера, «Ход работы» по центру, H2 после границы -
          numId формата «%1.» уникальный на раздел, H2 до - без номера,
          H3 запрещены).

    --no-page-breaks  жанр ЛБ/ПР: включённый pageBreakBefore - нарушение
          (прямой prop абзаца перебивает стиль; у стиля - цепочка basedOn);
          у Heading 1 обязан быть включён keepNext (разрыв снят - заголовок
          липнет к тексту, иначе повисает внизу страницы).
          Без флага проверка пропускается (ВКР: разрывы у H1 нужны).

Жанровые проверки (плейсхолдеры EQ/SUB, allow-маркеры, подписи, формулы,
граница нумерации, разрывы) - общие с гейтом практикума docx_check.py:
правила живут в tpu_rules.py, скрипты - два adapter'а факт-экстракции
(python-docx здесь, stdlib zipfile+ET там).

Возвращает 0, если чек-лист пройден; иначе печатает нарушения и
возвращает 1. ПРЕДУПРЕЖДЕНИЕ не ломает сборку, ОШИБКА - ломает.
"""
import re
import sys

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# Правила оформления - один дом tpu_rules.py (копий не держать)
from tpu_rules import (A4_TWIPS, BOOKMARK, CAPTION_MAX_LEN,
                       CAPTION_PREFIX_RE, CAPTION_RE_POS, CAPTION_RE_SEQ,
                       H1_IDS, H2_IDS, H3_IDS, HEADING_IDS, INDENT_TWIPS,
                       KNOWN_NUM_IDS, M_NS, MARGINS_TWIPS, SOURCES_NUM_ID,
                       STYLE_CAPTION_FIGURE, STYLE_CAPTION_TABLE,
                       caption_order_findings, caption_text_findings,
                       formula_number_findings, khod_boundary_findings,
                       lab_boundary_findings, onoff, page_break_findings,
                       text_findings, EM_DASH)

CENTER = WD_ALIGN_PARAGRAPH.CENTER

errors = []
warnings = []


def err(msg):
    errors.append(msg)


def warn(msg):
    warnings.append(msg)


STYLE_NAMES = {}  # style_id -> name, заполняется при validate()


def style_name_by_id(doc, style_id):
    if not STYLE_NAMES:
        for s in doc.styles:
            STYLE_NAMES[s.style_id] = s.name
    return STYLE_NAMES.get(style_id, style_id)


def iter_body_between(body, start_el):
    """Элементы тела после start_el до sectPr."""
    node = start_el.getnext()
    while node is not None and node.tag != qn('w:sectPr'):
        yield node
        node = node.getnext()


def validate(path, pr=False, no_pb=False, lab=False):
    doc = Document(path)
    body = doc.element.body

    start_el = None
    for bs in body.iter(qn('w:bookmarkStart')):
        if bs.get(qn('w:name')) == BOOKMARK:
            start_el = bs.getparent()
            break
    if start_el is None:
        if not pr:
            err(f'нет закладки {BOOKMARK} - это не сборка от template.docx ТПУ')
            return
        # pr-сборка: тело собрано с нуля без титульника и закладки,
        # тело - все элементы body до sectPr
        body_els = [n for n in body if n.tag != qn('w:sectPr')]
        title_paras = []
    else:
        title_paras = []
        node = body[0]
        while node is not start_el:
            if node.tag == qn('w:p'):
                title_paras.append(node)
            node = node.getnext()
        body_els = list(iter_body_between(body, start_el))

    # --- 1. страница ---
    sec = doc.sections[0]
    margins = (sec.left_margin.twips, sec.right_margin.twips,
               sec.top_margin.twips, sec.bottom_margin.twips)
    if margins != MARGINS_TWIPS:
        err(f'поля страницы {margins} - требуются 3/1,5/2/2 см')
    if (sec.page_width.twips, sec.page_height.twips) != A4_TWIPS:
        err('страница не A4 книжная')
    if not pr and sec._sectPr.find(qn('w:titlePg')) is None:
        err('нет titlePg - номер страницы попал на титульник')

    # --- 2. плейсхолдеры и демо-галерея ---
    all_text = '\n'.join(p.text for p in doc.paragraphs)
    if '{{' in all_text:
        leftovers = sorted(set(re.findall(r'\{\{(\w+)\}\}', all_text)))
        err('титульник не заполнен: ' + ', '.join('{{%s}}' % k
                                                  for k in leftovers))
    if 'Демо-' in all_text:
        err('в документе осталась демо-галерея шаблона')

    # --- жанровые проверки: общие с docx_check правила (tpu_rules) ---
    # Плейсхолдеры формул EQ/SUB и allow-маркеры: остатки ручной сборки,
    # нарушение в любом жанре
    body_full = '\n'.join(
        ''.join(t.text or '' for t in el.iter(qn('w:t')))
        for el in body_els)
    for kind, _part, frag in text_findings([('document.xml', body_full)]):
        err(f'{kind}: остаток ручной сборки в тексте: {frag!r}')
    # Граница нумерации «Ход работы» (позиционная нумерация, ADR 0002) -
    # только в pr-жанре: в обычной сборке «Ход работы» не обязателен
    if pr:
        headings = []
        for el in body_els:
            if el.tag != qn('w:p'):
                continue
            pstyle = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
            sid = pstyle.get(qn('w:val')) if pstyle is not None else ''
            lvl = (1 if sid in H1_IDS else 2 if sid in H2_IDS
                   else 3 if sid in H3_IDS else None)
            if lvl:
                jc_el = el.find(qn('w:pPr') + '/' + qn('w:jc'))
                jc = jc_el.get(qn('w:val')) if jc_el is not None else None
                headings.append(
                    (lvl, para_num_id_from_el(el),
                     ''.join(t.text or '' for t in el.iter(qn('w:t'))),
                     jc))
        if lab:
            for finding in lab_boundary_findings(headings,
                                                 numbering_formats(doc)):
                err(f'заголовки: {finding}')
        else:
            for finding in khod_boundary_findings(
                    [(l, n, t) for l, n, t, _jc in headings]):
                err(f'заголовки: {finding}')
    # Эффективный pageBreakBefore: жанр ЛБ/ПР, только с --no-page-breaks
    if no_pb:
        styles_facts = {}
        for s in doc.styles:
            if s.type != WD_STYLE_TYPE.PARAGRAPH:
                continue
            styles_facts[s.style_id] = {
                'name': s.name,
                'pbb': s.paragraph_format.page_break_before,
                'keep': s.paragraph_format.keep_with_next,
                'basedOn': s.base_style.style_id
                if s.base_style is not None else None,
            }
        para_records = []
        for el in body_els:
            if el.tag != qn('w:p'):
                continue
            pstyle = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
            sid = pstyle.get(qn('w:val')) if pstyle is not None else ''
            pb = el.find(qn('w:pPr') + '/' + qn('w:pageBreakBefore'))
            direct = onoff(pb.get(qn('w:val'))) if pb is not None else None
            kn = el.find(qn('w:pPr') + '/' + qn('w:keepNext'))
            direct_keep = (onoff(kn.get(qn('w:val')))
                           if kn is not None else None)
            para_records.append(
                (sid, direct, direct_keep,
                 ''.join(t.text or '' for t in el.iter(qn('w:t')))))
        for finding in page_break_findings(styles_facts, para_records):
            err(f'page-breaks: {finding}')

    # --- 3. титульник: ключевые строки заполнены (в pr-сборке его нет) ---
    if not pr:
        title_text = '\n'.join(p.text for p in title_paras)
        for pattern, what in (
                (r'ПО ЛАБОРАТОРНОЙ РАБОТЕ №\{\{', 'номер работы'),
                (r'ПО ЛАБОРАТОРНОЙ РАБОТЕ №\s*$', 'номер работы'),
                (r'дисциплина "\s*"', 'дисциплина'),
                (r'Студент группы\s*_+', 'группа/студент'),
        ):
            if re.search(pattern, title_text):
                err(f'титульник: не заполнено {what}')
        if 'ОТЧЕТ' not in title_text:
            warn('титульник: нет слова ОТЧЕТ')

    # --- 4. длинное тире и плейсхолдеры в теле ---
    for el in body_els:
        if el.tag == qn('w:p'):
            texts = [t.text or '' for t in el.iter(qn('w:t'))]
            joined = ''.join(texts)
            if EM_DASH in joined:
                err(f'длинное тире U+2014 в тексте: {joined[:50]!r}')
        elif el.tag == qn('w:tbl'):
            for t in el.iter(qn('w:t')):
                if EM_DASH in (t.text or ''):
                    err(f'длинное тире U+2014 в таблице: {t.text[:40]!r}')

    # --- 5. заголовки ---
    h1_count = 0
    section_of = {}  # номер раздела (по счёту нумерованных H1)
    for el in body_els:
        if el.tag != qn('w:p'):
            continue
        style = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        style_id = style.get(qn('w:val')) if style is not None else ''
        text = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
        if style_id in H1_IDS and text \
                and para_num_id_from_el(el) != '0':
            h1_count += 1
        # Ручной номер в заголовке запрещён только при живой автонумерации
        # (задвоение). При numId=0 (маркер {-}, «Вывод»; решение владельца
        # 2026-12-24) номер в тексте — и есть номер, ошибки нет.
        if re.match(r'^\d+(\.\d+)*[.\s]', text) and style_id in HEADING_IDS \
                and para_num_id_from_el(el) != '0':
            err(f'заголовок с номером, набранным текстом: {text[:40]!r}')

    # --- 6. перечисления: объекты списков с правильными отступами ---
    num_ids_used = {}
    list_block_order = []
    prev_num = None
    for el in body_els:
        if el.tag != qn('w:p'):
            continue
        # заголовки с numPr (ЛБ --lab: H2 «N.») - не перечисления, их ведёт
        # граница нумерации (lab_boundary_findings)
        style_el = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        if style_el is not None \
                and style_el.get(qn('w:val')) in HEADING_IDS:
            prev_num = None
            continue
        num_id = para_num_id_from_el(el)
        if num_id in (None, '0'):
            prev_num = None
            continue
        num_ids_used.setdefault(num_id, 0)
        num_ids_used[num_id] += 1
        if num_id != prev_num:
            list_block_order.append(num_id)
            prev_num = num_id
        ind = el.find(qn('w:pPr') + '/' + qn('w:ind'))
        left = ind.get(qn('w:left')) if ind is not None else None
        first = ind.get(qn('w:firstLine')) if ind is not None else None
        if left != '0' or first != str(INDENT_TWIPS):
            err(f'пункт перечисления с отступами left={left}, '
                f'firstLine={first} - требуются 0 и {INDENT_TWIPS} (1,25 см)')
        text = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
        if num_id in KNOWN_NUM_IDS and re.match(r'^[-–]\s|\d+[.)]\s', text):
            err(f'маркер набран текстом в пункте списка: {text[:30]!r}')

    # нумерованные/буквенные перечисления - каждый блок со своим numId
    repeated = [n for n in set(list_block_order)
                if list_block_order.count(n) > 1 and n not in KNOWN_NUM_IDS]
    if repeated:
        err('один numId используется в нескольких перечислениях '
            f'({", ".join(sorted(repeated))}) - счётчик продолжится, '
            'а не начнётся с 1')

    # --- 7. подписи и нумерация объектов ---
    seen_numbers = {'Таблица': [], 'Рисунок': [], 'Листинг': []}
    caption_records = []  # (word, n1, n2) - для общей проверки порядка
    els_p = [e for e in body_els]
    for pos, el in enumerate(els_p):
        if el.tag != qn('w:p'):
            continue
        text = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
        m = CAPTION_RE_POS.match(text)
        m_seq = CAPTION_RE_SEQ.match(text) if (m is None and pr) else None
        if m is None and m_seq is None:
            if CAPTION_PREFIX_RE.match(text) and pr \
                    and len(text) <= CAPTION_MAX_LEN:
                # pr: кандидат-«подпись» без формата - разделитель/полярность
                # разбирает общее правило (строго en dash, сквозной N)
                for finding in caption_text_findings(text, pr=True):
                    err(f'подписи: {finding}')
            elif re.match(r'^(Таблица|Рисунок|Листинг)\s', text):
                err(f'подпись не в формате «{text.split()[0]} N.M – Название»'
                    f' (или сквозной «N – Название»): {text[:50]!r}')
            continue
        if m is not None:
            word, n1, n2, _ = (m.group(1), int(m.group(2)),
                               int(m.group(3)), m.group(4))
            full = f'{n1}.{n2}'
            if pr:
                # в ПР/ЛБ полярность номера - сквозная; N.M-подпись -
                # нарушение общего правила, в порядок номер не идёт
                for finding in caption_text_findings(text, pr=True):
                    err(f'подписи: {finding}')
                continue
        else:
            # сквозная: храним как (1, N) — дубли и последовательность
            # проверяются теми же проверками ниже
            word, n1, n2 = m_seq.group(1), 1, int(m_seq.group(2))
            full = str(n2)
        seen_numbers[word].append((n1, n2))
        caption_records.append((word, n1, n2))
        # Якорная проверка «N.M -> нумерованный раздел N»: в pr-сборке
        # нумерация позиционная (ADR 0002, проект tosp), у сквозных «N»
        # якоря нет - проверяются только дубли и последовательность.
        if n1 > h1_count and not (pr and m is None):
            err(f'{word} {full}: раздела {n1} нет (нумерованных H1 '
                f'{h1_count})')
        expected_style = STYLE_CAPTION_TABLE \
            if word in ('Таблица', 'Листинг') else STYLE_CAPTION_FIGURE
        style = el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
        style_id = style.get(qn('w:val')) if style is not None else ''
        style_name = style_name_by_id(doc, style_id)
        if style_name != expected_style:
            err(f'подпись {word} {full}: стиль {style_name!r}, требуется '
                f'{expected_style!r}')
        nxt = next_el(els_p, pos)
        prv = prev_el(els_p, pos)
        if word in ('Таблица', 'Листинг'):
            if nxt is None or nxt.tag != qn('w:tbl'):
                err(f'подпись {word} {full} не примыкает к таблице сверху')
        else:  # Рисунок - подпись ПОД картинкой
            if prv is None or prv.tag != qn('w:p') or not has_drawing(prv) \
                    and not is_placeholder(prv):
                err(f'подпись Рисунок {full} не под картинкой/плейсхолдером')
    # Дубли и последовательность номеров - общее правило дома
    for finding in caption_order_findings(caption_records, pr):
        err(f'подписи: {finding}')

    # --- 8. ссылки на объекты в тексте ---
    body_text = ' '.join(
        ''.join(t.text or '' for t in el.iter(qn('w:t')))
        for el in body_els if el.tag == qn('w:p'))
    # при сквозной нумерации (ЛБ/ПР) ссылки бывают и просто «N», без раздела
    ref_num = r'(\d+(?:\.\d+)?)' if pr else r'(\d+\.\d+)'
    for word, stem in (('Таблица', r'таблиц[аеыу]'),
                       ('Рисунок', r'рисун\w*'),
                       ('Листинг', r'листинг\w*')):
        for ref in re.findall(stem + r'\s+' + ref_num, body_text, re.I):
            if '.' in ref:
                a, b = ref.split('.')
                key = (int(a), int(b))
            else:
                key = (1, int(ref))
            if key not in seen_numbers.get(word, []) \
                    and word != 'Листинг':
                # pr: сквозную ссылку от ссылки на таблицу методички
                # («таблица 3 методички») не отличить (dialect: «сверяйте
                # глазами»), поэтому подозрение - предупреждение
                msg = (f'ссылка «{ref}» на {word.lower()}, которого нет')
                (warn if pr else err)(msg)

    # --- 9. таблицы: стиль, ширина, ячейки ---
    for pos, el in enumerate(els_p):
        if el.tag != qn('w:tbl'):
            continue
        tbl_w = el.find(qn('w:tblPr') + '/' + qn('w:tblW'))
        if tbl_w is None or tbl_w.get(qn('w:type')) != 'pct' \
                or tbl_w.get(qn('w:w')) != '5000':
            warn('таблица не на всю ширину текстового поля (pct 5000)')
        style = el.find(qn('w:tblPr') + '/' + qn('w:tblStyle'))
        style_id = style.get(qn('w:val')) if style is not None else ''
        if style_name_by_id(doc, style_id) != 'Table Grid':
            err('таблица не Table Grid')
        rows = el.findall(qn('w:tr'))
        cell_style_names = set()
        for p_el in el.iter(qn('w:p')):
            pstyle = p_el.find(qn('w:pPr') + '/' + qn('w:pStyle'))
            sid = pstyle.get(qn('w:val')) if pstyle is not None else ''
            cell_style_names.add(style_name_by_id(doc, sid))
        is_listing = cell_style_names <= {'Код'} and 'Код' in cell_style_names
        for r, tr in enumerate(rows):
            for tc in tr.findall(qn('w:tc')):
                for p in tc.findall(qn('w:p')):
                    pstyle = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
                    sid = pstyle.get(qn('w:val')) if pstyle is not None \
                        else ''
                    name = style_name_by_id(doc, sid)
                    if is_listing:
                        if name != 'Код':
                            err('листинг: абзац не стилем Код')
                    elif name != 'Таблицы':
                        err(f'ячейка таблицы: абзац не стилем Таблицы '
                            f'({name!r})')
                    for run_el in p.findall(qn('w:r')):
                        sz = run_el.find(qn('w:rPr') + '/' + qn('w:sz'))
                        if sz is not None and sz.get(qn('w:val')) != '24' \
                                and not is_listing:
                            err('в ячейке таблицы текст не 12 pt')

    # --- 10. формулы: табуляции и номер (номер - общее правило дома) ---
    sec = doc.sections[0]
    math_texts = []
    for el in body_els:
        if el.tag != qn('w:p') \
                or el.find(f'{{{M_NS}}}oMath') is None:
            continue
        # блочная формула несёт только номер «(N)» кроме табов; абзац со
        # встроенной формулой ($...$ в md) имеет обычный текст с абзацным
        # отступом - проверка отступа на него не распространяется
        visible = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
        is_block = visible == '' or re.fullmatch(r'\(\d+\)', visible)
        if is_block:
            ind = el.find(qn('w:pPr') + '/' + qn('w:ind'))
            first = ind.get(qn('w:firstLine')) if ind is not None else '709'
            if first not in ('0', None):
                err('формула: не снят отступ первой строки')
            math_texts.append(visible)
    for is_err, msg in formula_number_findings(math_texts, pr):
        (err if is_err else warn)(msg)

    # --- 11. картинки: по центру, без отступа ---
    for el in body_els:
        if el.tag != qn('w:p') or not has_drawing(el):
            continue
        jc = el.find(qn('w:pPr') + '/' + qn('w:jc'))
        if jc is None or jc.get(qn('w:val')) != 'center':
            err('картинка не по центру')
        ind = el.find(qn('w:pPr') + '/' + qn('w:ind'))
        first = ind.get(qn('w:firstLine')) if ind is not None else None
        if first not in ('0', None):
            err('картинка: не снят отступ первой строки')

    # --- 12. источники и ссылки [N] ---
    src_paras = [el for el in body_els if el.tag == qn('w:p')
                 and para_num_id_from_el(el) == str(SOURCES_NUM_ID)]
    if src_paras:
        for el in src_paras:
            text = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
            if re.match(r'^\d+[.)]\s', text):
                err(f'источник с номером, набранным текстом: {text[:40]!r}')
    cited = [int(n) for n in re.findall(r'\[(\d+)\]', body_text)]
    n_src = len(src_paras)
    if n_src:
        if cited and max(cited) > n_src:
            err(f'ссылки [N] дальше списка источников: max [{max(cited)}], '
                f'источников {n_src}')
        first_seen = []
        for n in cited:
            if n not in first_seen:
                first_seen.append(n)
        if first_seen != sorted(first_seen):
            warn(f'источники должны идти в порядке первого упоминания; '
                 f'сейчас: {first_seen}')
        uncited = [n for n in range(1, n_src + 1) if n not in cited]
        if uncited:
            warn(f'источники без ссылок в тексте: {uncited}')
    elif cited:
        err('есть ссылки [N], но списка источников нет')

    # --- 13. нижний колонтитул с номером страницы ---
    footer = sec.footer
    footer_xml = footer._element.xml if footer._element is not None else ''
    if 'PAGE' not in footer_xml and footer.is_linked_to_previous:
        warn('в нижнем колонтитуле нет поля PAGE (номер страницы)')

    return len(errors)


def numbering_formats(doc):
    """{numId: lvlText ilvl 0} из numbering.xml - проверка формата номера
    H2 в --lab (живой numId должен нести формат «%1.»)."""
    fmts = {}
    for part in doc.part.package.iter_parts():
        if part.partname != '/word/numbering.xml':
            continue
        root = getattr(part, '_element', None)
        if root is None:
            from lxml import etree
            root = etree.fromstring(part.blob)
        abstract_lvl0 = {}
        for ab in root.findall(qn('w:abstractNum')):
            for lvl in ab.findall(qn('w:lvl')):
                if lvl.get(qn('w:ilvl')) != '0':
                    continue
                lt = lvl.find(qn('w:lvlText'))
                if lt is not None:
                    abstract_lvl0[ab.get(qn('w:abstractNumId'))] = \
                        lt.get(qn('w:val'))
                break
        for num in root.findall(qn('w:num')):
            ab = num.find(qn('w:abstractNumId'))
            if ab is None:
                continue
            fmt = abstract_lvl0.get(ab.get(qn('w:val')))
            if fmt is not None:
                fmts[num.get(qn('w:numId'))] = fmt
        break
    return fmts


def para_num_id_from_el(el):
    num_id = el.find(qn('w:pPr') + '/' + qn('w:numPr') + '/' + qn('w:numId'))
    return num_id.get(qn('w:val')) if num_id is not None else None


def next_el(els, pos):
    return els[pos + 1] if pos + 1 < len(els) else None


def prev_el(els, pos):
    return els[pos - 1] if pos > 0 else None


def has_drawing(p_el):
    return p_el.find('.//' + qn('w:drawing')) is not None


def is_placeholder(p_el):
    text = ''.join(t.text or '' for t in p_el.iter(qn('w:t')))
    return 'Место для фото' in text


if __name__ == '__main__':
    if not sys.argv[1:]:
        print(__doc__)
        sys.exit(2)
    lab = '--lab' in sys.argv
    result = validate(sys.argv[1], '--pr' in sys.argv or lab,
                      '--no-page-breaks' in sys.argv, lab=lab)
    for w in warnings:
        print(f'ПРЕДУПРЕЖДЕНИЕ: {w}', file=sys.stderr)
    for e in errors:
        print(f'ОШИБКА: {e}', file=sys.stderr)
    if errors:
        print(f'\nчек-лист не пройден: {len(errors)} ошибок',
              file=sys.stderr)
    else:
        print('чек-лист пройден: оформление соответствует шаблону ТПУ',
              file=sys.stderr)
    sys.exit(1 if errors else 0)
