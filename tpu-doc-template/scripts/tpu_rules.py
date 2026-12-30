#!/usr/bin/env python3
"""tpu_rules.py - единственный дом правил оформления ТПУ.

Константы и нормы шаблона в одном module: numId перечислений, styleId
заголовков, закладка тела, страница (поля/A4/отступ), подписи объектов
(regexes N.M и сквозной N), правило тире, план позиционной нумерации
ЛБ/ПР (ADR 0002, проект tosp), keepNext заголовков жанра (разрыв снят -
заголовок липнет к тексту).

Копий не держать: конвертер (md2tpu_docx.py), валидатор (validate_docx.py)
и жанровые гейты (practical-work/scripts/docx_check.py - кросс-скилл import
через соседний tpu-doc-template/scripts) импортируют отсюда. Правка правила
делается один раз здесь.

Правила - чистые функции «вход -> находки», без побочных эффектов:
вызывающий скрипт кладёт находки в свои списки ошибок/предупреждений.
Только stdlib (re) - module импортируется и там, где python-docx нет.
"""
import re

# ------------------------------------------------------- перечисления
# numId объектов списков в template.docx (см. SKILL.md «Файлы»)
BULLET_NUM_ID = 90      # «–» (маркер, без счётчика - общий на документ)
NUM_ABSTRACT = 91       # «1)»
LETTER_ABSTRACT = 92    # «а)»
SOURCES_NUM_ID = 93     # «1.» списка использованных источников
# numId, которые не «свежие» на каждый блок: маркер общий на документ,
# источники - один список (перезапуск счётчика им не нужен)
KNOWN_NUM_IDS = frozenset({'90', '93'})

# ------------------------------------------------------- стили
# styleId заголовков: числовые - у стилей шаблона, имена без пробела -
# как их пишет python-docx/Word для built-in стилей чужих документов
H1_IDS = ('1', 'Heading1')
H2_IDS = ('20', 'Heading2')
H3_IDS = ('3', 'Heading3')
HEADING_IDS = H1_IDS + H2_IDS + H3_IDS

# имена стилей подписей и кода (в шаблоне - русские имена Word)
STYLE_CAPTION_TABLE = 'Таблицы'   # подпись НАД таблицей/листингом, ячейки
STYLE_CAPTION_FIGURE = 'Рисунок'  # подпись ПОД рисунком
STYLE_CODE = 'Код'                # строки листинга

# ------------------------------------------------------- страница и тело
BOOKMARK = 'TPU_BODY_START'  # граница титульника и тела в template.docx
MARGINS_TWIPS = (1701, 850, 1134, 1134)  # левое 3, правое 1,5, верх/низ 2 см
A4_TWIPS = (11906, 16838)    # книжная
INDENT_TWIPS = 709           # абзацный отступ 1,25 см
BODY_WIDTH_CM = 16.5         # A4 минус поля - ширина текстового поля
CAPTION_MAX_LEN = 140        # подпись коротка; защита от ложных «подписей»
                             # - ссылок вида «Таблица 5.1 показывает…»

EN_DASH = '\u2013'
EM_DASH = '\u2014'

# ------------------------------------------------------- OOXML namespaces
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

# ------------------------------------------------------- regexes
# Подписи объектов. Полярность номеров (dialect.md):
#   N.M - по разделам, обычная сборка; N - сквозная, ЛБ/ПР (--pr).
# Разделитель - строго en dash (решение владельца 2026-12-27): дефис и
# em dash в подписи - нарушение, конвертер сам нормализует « - ».
CAPTION_RE = re.compile(
    r'^(Таблица|Рисунок|Листинг)\s+(\d+)(?:\.(\d+))?\s*–\s*(.+)$')
CAPTION_RE_POS = re.compile(
    r'^(Таблица|Рисунок|Листинг)\s+(\d+)\.(\d+)\s*–\s*(\S.*)$')
CAPTION_RE_SEQ = re.compile(
    r'^(Таблица|Рисунок|Листинг)\s+(\d+)\s*–\s*(\S.*)$')
# Начало подписи без разделителя - для проверки самого разделителя
# и защиты от ложных «подписей» (CAPTION_MAX_LEN)
CAPTION_PREFIX_RE = re.compile(
    r'^\s*(Таблица|Рисунок|Листинг)\s+(\d+(?:\.\d+)?)')
# Остатки плейсхолдеров формул WordCraft-сборки. Без хвостовой границы:
# в джойне текстов EQ99 склеивается с кириллицей следующего абзаца
# (EQ99Цель), а \b её не пропускает. Начальный guard отсекает PREQ31.
PLACEHOLDER_RE = re.compile(r'(?<![A-Za-z])(?:EQ|SUB)\d+')
# Жанровые исключения, утёкшие из md в docx (контракт с read_md, который
# вырезает html-комментарии: утёкший маркер - признак ручной сборки)
ALLOW_MARKER_RE = re.compile(r'<!--\s*allow|allow:\d')
# Части docx, где ищем текстовые находки (плейсхолдеры, маркеры)
TEXT_PARTS_RE = re.compile(
    r'word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml')


# Имена стилей заголовков (lower) -> уровень: для adapter'ов, читающих
# имена стилей из docx (stdlib-гейт практикума)
HEADING_NAME_LEVELS = {'heading 1': 1, 'heading 2': 2, 'heading 3': 3}


def normalize_dashes(text):
    """Правило тире (dialect.md): em dash запрещён (« - » нормализуется в
    « – »). Возвращает (текст, есть_em_dash) - находку сообщает вызывающий."""
    has_em = EM_DASH in text
    return text.replace(' - ', f' {EN_DASH} '), has_em


def pr_numbering_plan(blocks):
    """ЛБ/ПР: план гашения нумерации H1 (позиционная нумерация, ADR 0002).
    Без номера - все H1 до «Ход работы» включительно (позиция, не имя: он -
    граница, обязателен) плюс «Вывод». H2/H3 в ненумерованной части
    запрещены: автономер «N.M» там повисает без номера родителя.

    Чистая функция: возвращает (unnumbered - set индексов H1 без номера,
    problems - список текстов ошибок; пуст, если план сходится)."""
    khod_idx = None
    for j, b in enumerate(blocks):
        if b[0] == 'h1' and b[1].strip() == 'Ход работы':
            khod_idx = j
            break
    problems = []
    if khod_idx is None:
        problems.append('ЛБ/ПР: нет раздела «# Ход работы» - граница '
                        'нумерации не найдена')
        khod_idx = -1
    unnumbered = set()
    for j, b in enumerate(blocks):
        if b[0] == 'h1':
            if j <= khod_idx or b[1].strip() == 'Вывод' \
                    or 'ИСТОЧНИК' in b[1].upper():
                unnumbered.add(j)
        elif b[0] in ('h2', 'h3') and j < khod_idx:
            problems.append('ЛБ/ПР: H2/H3 внутри ненумерованного раздела '
                            f'(до «Ход работы»): {b[1][:40]!r}')
    return unnumbered, problems


# --------------------------------------------- жанровые проверки ПР/ЛБ
# Чистые функции «факты -> находки»: факт-экстракция - у adapter'ов
# (validate_docx на python-docx, docx_check на stdlib zipfile+ET),
# правило - одно здесь. Находка - строка нарушения; возвращает только
# ошибки (warnings вызывающий добавляет сам).


def onoff(val):
    """Значение w:on/off-атрибута: None (val нет) -> True; false/0/off ->
    False; иначе True (ECMA-376: отсутствие val = true)."""
    if val is None:
        return True
    return val.strip().lower() not in ('false', '0', 'off')


def text_findings(parts):
    """Текстовые остатки сборки: плейсхолдеры формул EQ/SUB (след
    WordCraft-ветки) и allow-маркеры <!-- allow:NN -->, утёкшие из md
    (контракт с read_md: конвертер вырезает комментарии). Список кортежей
    (род, имя_части, фрагмент)."""
    findings = []
    for name, full in parts:
        for m in PLACEHOLDER_RE.finditer(full):
            findings.append(('плейсхолдеры', name, m.group(0)))
        for m in ALLOW_MARKER_RE.finditer(full):
            findings.append(('маркеры', name, m.group(0)))
    return findings


def caption_text_findings(text, pr):
    """Нарушения текста подписи: разделитель (строго en dash), полярность
    номера (ПР/ЛБ - сквозной N без точки; обычная сборка - N.M). Вход -
    кандидат: текст, совпавший с CAPTION_PREFIX_RE и не длиннее
    CAPTION_MAX_LEN (длинный текст, начинающийся с «Таблица N…», - ссылка
    или проза, не подпись: dialect - «сверяйте глазами»). Список строк
    нарушений; [] - текст корректен."""
    m = CAPTION_PREFIX_RE.match(text)
    if m is None or len(text.strip()) > CAPTION_MAX_LEN:
        return []
    word, num = m.group(1), m.group(2)
    findings = []
    rest = text[m.end():].lstrip()
    if not rest:
        findings.append(f'{word} {num}: нет разделителя после номера')
    elif rest[0] != EN_DASH:
        findings.append(f'{word} {num}: разделитель {rest[0]!r} '
                        f'вместо en dash «{EN_DASH}» | {text.strip()[:60]!r}')
    if pr and '.' in num:
        findings.append(f'{word} {num}: в ПР/ЛБ нумерация сквозная - '
                        f'«{word} N – …» без точки и без номера раздела')
    return findings


def caption_order_findings(records, pr):
    """Дубли и последовательность номеров подписей. records - [(word, n1,
    n2)] в порядке появления: по разделам n1 = раздел, n2 = номер в нём;
    сквозные n1 = 1, n2 = номер. Сквозная нумерация - 1..K по типу объекта
    на весь документ; по разделам - 1..K внутри каждого раздела."""
    findings = []
    by_word = {}
    for word, n1, n2 in records:
        by_word.setdefault(word, []).append((n1, n2))
    for word, nums in sorted(by_word.items()):
        if len(set(nums)) != len(nums):
            dupes = sorted(n for n in nums if nums.count(n) > 1)
            shown = ', '.join(f'{a}.{b}' if not pr else str(b)
                              for a, b in dupes)
            findings.append(f'{word}: повторяющиеся номера {shown}')
        if pr:
            seq = [b for _, b in nums]
            if seq != list(range(1, len(seq) + 1)):
                findings.append(f'{word}: сквозная нумерация не по порядку: '
                                f'{seq}')
        else:
            by_section = {}
            for a, b in nums:
                by_section.setdefault(a, []).append(b)
            for a, seq in sorted(by_section.items()):
                if seq != list(range(1, len(seq) + 1)):
                    findings.append(f'{word}: нумерация в разделе {a} '
                                    f'не последовательна: {sorted(seq)}')
    return findings


def formula_number_findings(math_texts, pr):
    """Номера формул у правого края. math_texts - тексты абзацев с m:oMath
    в порядке документа. Возвращает [(ошибка?, сообщение)]: ПР/ЛБ - сквозной
    (N), (N.M) - нарушение, последовательность 1..K; обычная сборка - (N.M),
    без номера - предупреждение (ошибка=False)."""
    findings = []
    seq = []
    for text in math_texts:
        m_pos = re.search(r'\((\d+)\.(\d+)\)\s*$', text)
        m_seq = re.search(r'\((\d+)\)\s*$', text)
        if m_pos:
            if pr:
                findings.append((True, f'формулы: номер {m_pos.group(0).strip()} '
                                       f'вместо сквозного N: '
                                       f'...{text.strip()[-14:]!r}'))
            else:
                seq.append((int(m_pos.group(1)), int(m_pos.group(2))))
        elif m_seq:
            if not pr:
                findings.append((False, f'формулы: сквозной номер '
                                        f'{m_seq.group(0).strip()} вместо N.M'))
            seq.append((1, int(m_seq.group(1))))
        else:
            findings.append((False, 'формула без номера у правого края'))
    if pr and seq:
        nums = [b for _, b in seq]
        if nums != list(range(1, len(nums) + 1)):
            findings.append((True, f'формулы: сквозная нумерация не по '
                                   f'порядку: {nums}'))
    return findings


def page_break_findings(styles, para_records):
    """Жанр ЛБ/ПР: разрывы запрещены (разделы сплошным потоком), а раз
    разрыв у Heading 1 снят - заголовок обязан липнуть к следующему
    абзацу (keepNext), иначе «Вывод» повисает один внизу страницы.
    styles - {styleId: {'name', 'pbb', 'keep', 'basedOn'}} (pbb/keep -
    True/False/None); para_records - [(styleId, прямой_pbb, прямой_keep,
    текст)]. Прямой prop перебивает стиль, у стиля цепочка basedOn.
    H1 опознаётся по styleId (H1_IDS) или имени стиля (built-in чужих
    документов)."""
    findings = []
    for style_id, direct_pb, direct_keep, text in para_records:
        name = styles.get(style_id, {}).get('name') or style_id or 'Normal'
        eff_pb = (direct_pb if direct_pb is not None
                  else _style_flag(styles, style_id, 'pbb'))
        # исключение владельца (2026-12-29): прямой разрыв страницы перед
        # заголовком «Список использованных источников» разрешён; стиль-
        # уровень остаётся нарушением (кейс ПР1)
        if eff_pb and not (direct_pb and 'ИСТОЧНИК' in text.upper()):
            findings.append(f'абзац стиля {name} ({text.strip()[:40]!r}): '
                            f'pageBreakBefore включён')
        if _is_h1(style_id, name):
            eff_keep = (direct_keep if direct_keep is not None
                        else _style_flag(styles, style_id, 'keep'))
            if not eff_keep:
                findings.append(f'заголовок стиля {name} '
                                f'({text.strip()[:40]!r}): keepNext '
                                f'выключен - оторвётся от текста')
    return findings


def _is_h1(style_id, name):
    """Heading 1: styleId шаблона/чужих Word-документов или имя стиля."""
    return style_id in H1_IDS or (name or '').strip().lower() == 'heading 1'


def _style_flag(styles, style_id, key):
    """Эффективный pbb/keep стиля по цепочке basedOn; конец цепочки без
    значения -> выключен (OOXML: отсутствие элемента = false)."""
    seen = set()
    while style_id and style_id in styles and style_id not in seen:
        seen.add(style_id)
        s = styles[style_id]
        if s.get(key) is not None:
            return s[key]
        style_id = s['basedOn']
    return False


def lab_numbering_plan(blocks):
    """ЛБ (--lab, ADR 0001 проекта tosp-lb): план нумерации заголовков.

    Все H1 без номера; H2 нумеруются «N.» с рестартом в каждом разделе,
    но только ПОСЛЕ «Ход работы» (обязателен - граница); H2 до него
    («Задачи» и пр.) - без номера; H3 запрещены. Зеркало для docx-слоя -
    lab_boundary_findings.

    Возвращает (unnumbered - set индексов блоков без номера (все H1 +
    H2 до «Ход работы»), khod_idx - индекс H1 «Ход работы»,
    numbered_h2 - set индексов H2 с номером «N.», problems - список
    текстов ошибок; пуст, если план сходится)."""
    khod_idx = None
    for j, b in enumerate(blocks):
        if b[0] in ('h1', 'h1x', 'h1n') and b[1].strip() == 'Ход работы':
            khod_idx = j
            break
    problems = []
    if khod_idx is None:
        problems.append('ЛБ (--lab): нет раздела «# Ход работы» - '
                        'граница нумерации не найдена')
        khod_idx = -1
    unnumbered = set()
    numbered_h2 = set()
    for j, b in enumerate(blocks):
        kind = b[0]
        if kind in ('h1', 'h1x', 'h1n'):
            unnumbered.add(j)
        elif kind in ('h2', 'h2n'):
            if kind == 'h2n' or j < khod_idx:
                unnumbered.add(j)
            else:
                numbered_h2.add(j)
        elif kind in ('h3', 'h3n'):
            problems.append('ЛБ (--lab): H3 запрещены (подразделы глубже '
                            f'второго уровня): {b[1][:40]!r}')
    return unnumbered, khod_idx, numbered_h2, problems


def lab_boundary_findings(headings, num_fmt):
    """Докслой-зеркало плана lab_numbering_plan (ADR 0001 tosp-lb).

    headings - [(уровень 1/2/3, numId, текст, jc)] в порядке документа
    (jc - значение w:jc или None); num_fmt - {numId: lvlText ilvl 0} из
    numbering.xml (для проверки формата номера H2). Список строк
    нарушений; [] - граница сходится.

    Правила: все H1 - numId 0; «Ход работы» - по центру (jc center);
    H2 до «Ход работы» - numId 0; H2 после - живой numId формата «%1.»,
    один numId на раздел и уникальный между разделами (startOverride
    даёт рестарт с 1); H3 запрещены."""
    findings = []
    khod = next((i for i, (lvl, num, text, _jc) in enumerate(headings)
                 if lvl == 1 and text.strip() == 'Ход работы'), None)
    if khod is None:
        findings.append("нет H1 «Ход работы» - границы нумерации нет")
        return findings
    for lvl, num, text, jc in headings[:khod]:
        t = text.strip()
        if lvl == 1 and num != '0':
            findings.append(f'H1 до «Ход работы» должен быть без номера: '
                            f'{t[:40]!r}')
        if lvl == 2 and num != '0':
            findings.append(f'H2 до «Ход работы» должен быть без номера: '
                            f'{t[:40]!r}')
        if lvl == 3:
            findings.append(f'H3 запрещены: {t[:40]!r}')
    if headings[khod][3] != 'center':
        findings.append('«Ход работы» должен быть по центру '
                        f'(jc={headings[khod][3]!r})')
    seen_num_ids = set()
    cur_section_ids = []
    for lvl, num, text, _jc in headings[khod + 1:]:
        t = text.strip()
        if lvl == 1:
            if len(set(cur_section_ids)) > 1:
                findings.append(f'в разделе несколько разных numId H2 '
                                f'({", ".join(cur_section_ids)}) - '
                                'счётчик не начнётся с 1')
            if cur_section_ids and cur_section_ids[0] in seen_num_ids:
                findings.append(f'numId H2 {cur_section_ids[0]} '
                                'переиспользован между разделами - '
                                'рестарта с 1 не будет')
            seen_num_ids.update(cur_section_ids)
            cur_section_ids = []
        elif lvl == 2:
            if num == '0':
                findings.append(f'H2 после «Ход работы» должен быть '
                                f'нумерованным «N.»: {t[:40]!r}')
            elif num_fmt.get(num) != '%1.':
                findings.append(f'H2 нумеруется не форматом «N.» '
                                f'(numId {num}, формат '
                                f'{num_fmt.get(num)!r}): {t[:40]!r}')
            else:
                cur_section_ids.append(num)
        elif lvl == 3:
            findings.append(f'H3 запрещены: {t[:40]!r}')
    if len(set(cur_section_ids)) > 1:
        findings.append(f'в разделе несколько разных numId H2 '
                        f'({", ".join(cur_section_ids)}) - '
                        'счётчик не начнётся с 1')
    if cur_section_ids and cur_section_ids[0] in seen_num_ids:
        findings.append(f'numId H2 {cur_section_ids[0]} '
                        'переиспользован между разделами - '
                        'рестарта с 1 не будет')
    return findings


def khod_boundary_findings(headings):
    """Докслой-зеркало плана позиционной нумерации (ADR 0002, см.
    pr_numbering_plan): до «Ход работы» включительно все H1 без номера
    (numId 0) и без H2/H3; после - H1 нумерованные, кроме «Вывод».
    headings - [(уровень 1/2/3, numId, текст)] в порядке документа.
    Список строк нарушений; [] - граница сходится."""
    findings = []
    khod = next((i for i, (lvl, num, text) in enumerate(headings)
                 if lvl == 1 and text.strip() == 'Ход работы'), None)
    if khod is None:
        findings.append("нет H1 «Ход работы» - границы нумерации нет")
        return findings
    for lvl, num, text in headings[:khod]:
        t = text.strip()
        if lvl == 1 and num != '0':
            findings.append(f'H1 до «Ход работы» должен быть без номера: '
                            f'{t[:40]!r}')
        if lvl in (2, 3):
            findings.append(f'H2/H3 в ненумерованной части (до «Ход '
                            f'работы»): {t[:40]!r}')
    for lvl, num, text in headings[khod + 1:]:
        if lvl != 1:
            continue
        t = text.strip()
        if t == 'Вывод':
            if num != '0':
                findings.append('«Вывод» должен быть без номера (numId 0)')
        elif 'ИСТОЧНИК' in t.upper():
            # список источников — служебный раздел: CAPS-заголовок h1x
            # (dialect.md «Источники»), без номера; он же включает режим
            # источников (numId 93) — без него валидация ссылок [N]
            # падает с «есть ссылки [N], но списка источников нет»
            if num != '0':
                findings.append('заголовок источников должен быть без '
                                f'номера (CAPS, numId 0): {t[:40]!r}')
        elif num == '0':
            findings.append(f'H1 после «Ход работы» без номера: {t[:40]!r}')
    return findings
