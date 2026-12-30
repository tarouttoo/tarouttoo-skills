#!/usr/bin/env python3
"""renumber.py - переход от нумерации объектов N.M (по разделам) к
сквозной N (ADR 0001 tosp-lb).

Читает draft.md, строит карту (тип, N.M) -> N по порядку появления
объектов и переписывает:
  - подписи «Рисунок/Таблица/Листинг N.M – ...» -> «... N – ...»;
  - теги формул \tag{N.M} -> \tag{N};
  - ссылки в тексте: стем + список номеров («рисунке 2.1»,
    «формулам 3.1–3.3, 3.5–3.7», «таблицах 5.1 и 5.2», «(рисунок 2.3)»,
    «формуле (3.6)», диапазоны «(3.1)–(3.6)»), голые «(N.M)» - только
    если номер есть в карте формул.

Факт-слой не трогается: правятся только номера объектов и ссылки на них.
Результат пишется в Lb_<N>_Kalaganskiy.md (финальный md по AGENTS.md),
draft.md остаётся исходником до правки.

Использование:
    renumber.py <draft.md> <out.md>
"""
import re
import sys

CAPTION_RE = re.compile(r'^(Рисунок|Таблица|Листинг)\s+(\d+)\.(\d+)\s*–')
TAG_RE = re.compile(r'\\tag\{(\d+)\.(\d+)\}')
STEM_RE = re.compile(
    r'([Рр]исун\w*|[Тт]аблиц\w*|[Фф]ормул\w*|[Лл]истинг\w*)'
    r'(\s+)(\(?\d+\.\d+\)?)'
    r'((?:\s*(?:–|,|и)\s*\(?\d+\.\d+\)?)*)')
BARE_PAREN_RE = re.compile(r'\((\d+)\.(\d+)\)')

TYPE_OF_STEM = (('рисун', 'Рисунок'), ('таблиц', 'Таблица'),
                ('листинг', 'Листинг'), ('формул', 'формула'))


def stem_type(stem):
    low = stem.lower()
    for prefix, typ in TYPE_OF_STEM:
        if low.startswith(prefix):
            return typ
    return None


def build_map(text):
    """Карта номеров по порядку появления: {'Рисунок': {'2.1': 1, ...},
    ...}; счётчик отдельный на тип."""
    mapping = {'Рисунок': {}, 'Таблица': {}, 'Листинг': {}, 'формула': {}}
    counters = {'Рисунок': 0, 'Таблица': 0, 'Листинг': 0, 'формула': 0}
    order = []  # (тип, старый, новый) - для отчёта
    for line in text.splitlines():
        m = CAPTION_RE.match(line.strip())
        if m:
            typ = m.group(1)
            old = f'{m.group(2)}.{m.group(3)}'
            if old in mapping[typ]:
                print(f'ОШИБКА: повтор номера {typ} {old} в исходнике',
                      file=sys.stderr)
                sys.exit(1)
            counters[typ] += 1
            mapping[typ][old] = counters[typ]
            order.append((typ, old, counters[typ]))
    for m in TAG_RE.finditer(text):
        old = f'{m.group(1)}.{m.group(2)}'
        if old in mapping['формула']:
            print(f'ОШИБКА: повтор номера формулы {old}', file=sys.stderr)
            sys.exit(1)
        counters['формула'] += 1
        mapping['формула'][old] = counters['формула']
        order.append(('формула', old, counters['формула']))
    return mapping, order


def map_num(typ, n1, n2, mapping, misses):
    old = f'{n1}.{n2}'
    new = mapping[typ].get(old)
    if new is None:
        misses.add(f'{typ} {old}')
        return f'{n1}.{n2}'
    return str(new)


def renum_item(item, typ, mapping, misses):
    """Элемент ссылки с сохранением обрамления: «(3.6)» -> «(5)»,
    «2.7)» -> «N)» (закрывающая скобка внешней обёртки), «3.6» -> «5»."""
    m = re.fullmatch(r'(\(?)\s*(\d+)\.(\d+)\s*(\)?)', item)
    if m is None:
        misses.add(f'{typ}: нераспознанный элемент {item!r}')
        return item
    new = map_num(typ, m.group(2), m.group(3), mapping, misses)
    return f'{m.group(1)}{new}{m.group(4)}'


def rewrite(text, mapping, misses):
    def repl_stem(m):
        typ = stem_type(m.group(1))
        if typ is None:
            return m.group(0)
        head = (m.group(1) + m.group(2)
                + renum_item(m.group(3), typ, mapping, misses))
        tail = m.group(4) or ''
        # элементы списка/диапазона: обрамление сохраняется
        tail = re.sub(
            r'(\s*(?:–|,|и)\s*)(\(?\d+\.\d+\)?)',
            lambda im: im.group(1) + renum_item(im.group(2), typ, mapping,
                                                misses),
            tail)
        return head + tail

    text = STEM_RE.sub(repl_stem, text)
    text = TAG_RE.sub(
        lambda m: '\\tag{' + map_num('формула', m.group(1), m.group(2),
                                     mapping, misses) + '}', text)

    def repl_bare(m):
        old = f'{m.group(1)}.{m.group(2)}'
        new = mapping['формула'].get(old)
        if new is None:
            misses.add(f'голая ссылка ({old}) - не в карте формул')
            return m.group(0)
        return f'({new})'
    text = BARE_PAREN_RE.sub(repl_bare, text)
    return text


def check_sequences(text):
    """Подписи после правки: сквозные 1..K по типу в порядке появления."""
    seq = {'Рисунок': [], 'Таблица': [], 'Листинг': []}
    for line in text.splitlines():
        m = re.match(r'^(Рисунок|Таблица|Листинг)\s+(\d+)\s*–', line.strip())
        if m:
            seq[m.group(1)].append(int(m.group(2)))
    problems = []
    for typ, nums in seq.items():
        if nums != list(range(1, len(nums) + 1)):
            problems.append(f'{typ}: сквозные номера не 1..K: {nums}')
    return problems


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        return 2
    src, dst = sys.argv[1], sys.argv[2]
    with open(src, encoding='utf-8') as fh:
        text = fh.read()
    mapping, order = build_map(text)
    misses = set()
    out = rewrite(text, mapping, misses)
    problems = check_sequences(out)
    if misses or problems:
        for m in sorted(misses):
            print(f'ОШИБКА: нераспознанный номер: {m}', file=sys.stderr)
        for p in problems:
            print(f'ОШИБКА: {p}', file=sys.stderr)
        return 1
    with open(dst, 'w', encoding='utf-8') as fh:
        fh.write(out)
    for typ, old, new in order:
        print(f'{typ}: {old} -> {new}')
    n = len(order)
    print(f'итого: перенумеровано {n} объектов -> {dst}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
