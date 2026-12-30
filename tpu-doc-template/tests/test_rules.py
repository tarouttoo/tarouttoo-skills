#!/usr/bin/env python3
"""test_rules.py - юнит-тесты чистых функций правил tpu_rules.py.

Правила - функции «вход -> находки» без побочных эффектов; тесты
проверяют семантику правил (полярность номеров, en dash строго,
последовательность, цепочка basedOn) на маленьких синтетических входах.
Тексты сообщений сравниваются по устойчивым подстрокам, не целиком.

Использование (из tpu-doc-template):
    .venv/bin/python tests/test_rules.py

Exit: 0 - все случаи зелёные; 1 - есть расхождения; 2 - запуск сломан
(нет tpu_rules.py).
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), 'scripts'))

try:
    from tpu_rules import (caption_order_findings, caption_text_findings,
                           formula_number_findings, khod_boundary_findings,
                           lab_boundary_findings, lab_numbering_plan,
                           normalize_dashes, onoff, page_break_findings,
                           text_findings)
except ImportError as e:
    print('tpu_rules недоступен (запуск из tpu-doc-template?): %s' % e,
          file=sys.stderr)
    sys.exit(2)

fails = []


def eq(name, fact, expect):
    """Полное равенство (для коротких детерминированных выходов)."""
    if fact != expect:
        fails.append('%s:\n  ожидалось: %r\n  факт:      %r'
                     % (name, expect, fact))


def finds(name, fact, expect):
    """Находки: [(ошибка?|None, подстрока)] - длина, флаги и устойчивые
    подстроки сообщений (формулировки целиком не фиксируются)."""
    got = [(f[0], f[1]) if isinstance(f, tuple) else (None, f) for f in fact]
    if (len(got) != len(expect)
            or any(g[0] != w[0] or w[1] not in g[1]
                   for g, w in zip(got, expect))):
        fails.append('%s:\n  ожидалось: %r\n  факт:      %r'
                     % (name, expect, got))


# ------------------------------------------------------------ правило тире
eq('тире: « - » -> en dash', normalize_dashes('Ввод - вывод данных'),
   ('Ввод \u2013 вывод данных', False))
eq('тире: em dash не трогается, но помечается', normalize_dashes('а \u2014 б'),
   ('а \u2014 б', True))
eq('тире: без тире без изменений', normalize_dashes('просто текст'),
   ('просто текст', False))

# ------------------------------------------------------- w:on/off-атрибут
for val, expect in [(None, True), ('true', True), ('1', True), ('on', True),
                    ('false', False), ('0', False), ('off', False),
                    (' OFF ', False)]:
    eq('onoff(%r)' % val, onoff(val), expect)

# ---------------------------------------------- текстовые остатки сборки
eq('плейсхолдеры EQ/SUB',
   text_findings([('word/document.xml', 'цель EQ99 и SUB3 конец')]),
   [('плейсхолдеры', 'word/document.xml', 'EQ99'),
    ('плейсхолдеры', 'word/document.xml', 'SUB3')])
eq('утёкший allow-маркер',
   text_findings([('word/footnotes.xml', '<!-- allow:2 -->')]),
   [('маркеры', 'word/footnotes.xml', '<!-- allow')])
eq('guard: PREQ31 не плейсхолдер',
   text_findings([('word/document.xml', 'PREQ31')]), [])

# --------------------------------------------------- текст подписи: тире,
# полярность номера (N.M - обычная, сквозной N - ПР/ЛБ)
finds('подпись: en dash корректна',
      caption_text_findings('Таблица 2.1 \u2013 Исходные данные', False), [])
finds('подпись: дефис вместо en dash - нарушение',
      caption_text_findings('Таблица 2.1 - Исходные данные', False),
      [(None, 'вместо en dash')])
finds('подпись: em dash вместо en dash - нарушение',
      caption_text_findings('Рисунок 1 \u2014 Схема', False),
      [(None, 'вместо en dash')])
finds('подпись: нет разделителя',
      caption_text_findings('Таблица 2.1', False),
      [(None, 'нет разделителя')])
finds('подпись: N.M в ПР - нарушение (сквозная нумерация)',
      caption_text_findings('Таблица 2.1 \u2013 Исходные данные', True),
      [(None, 'сквозная')])
finds('подпись: длинный текст - не подпись, не проверяется',
      caption_text_findings('Таблица 5.1 показывает, что ' + 'x' * 140,
                            False),
      [])

# ---------------------------------------------- порядок и дубли подписей
finds('порядок: по разделам 1..K корректен',
      caption_order_findings([('Таблица', 1, 1), ('Таблица', 1, 2),
                              ('Таблица', 2, 1)], False), [])
finds('порядок: разрыв в разделе',
      caption_order_findings([('Таблица', 1, 1), ('Таблица', 1, 3)], False),
      [(None, 'не последовательна')])
finds('порядок: повтор номера (плюс следствие - не последовательна)',
      caption_order_findings([('Таблица', 1, 1), ('Таблица', 1, 1)], False),
      [(None, 'повторяющиеся'), (None, 'не последовательна')])
finds('порядок: сквозная 1..K корректна',
      caption_order_findings([('Рисунок', 1, 1), ('Рисунок', 1, 2)], True),
      [])
finds('порядок: сквозная не по порядку',
      caption_order_findings([('Рисунок', 1, 2), ('Рисунок', 1, 1)], True),
      [(None, 'не по порядку')])
finds('порядок: счётчики у Таблица и Рисунок независимы',
      caption_order_findings([('Таблица', 1, 1), ('Рисунок', 1, 1)], True),
      [])

# -------------------------------------------------- номера формул (N)/(N.M)
finds('формулы ПР: сквозные (N) по порядку',
      formula_number_findings(['F = S (1)', 'G = T (2)'], True), [])
finds('формулы ПР: (N.M) вместо сквозного - ошибка',
      formula_number_findings(['F = S (1.2)'], True),
      [(True, 'вместо сквозного')])
finds('формулы ПР: не по порядку - ошибка',
      formula_number_findings(['F (2)', 'G (1)'], True),
      [(True, 'не по порядку')])
finds('формулы ПР: без номера - предупреждение',
      formula_number_findings(['F = S'], True),
      [(False, 'без номера')])
finds('формулы: (N.M) по разделам корректны',
      formula_number_findings(['F (1.1)', 'G (2.1)'], False), [])
finds('формулы: сквозной (N) в обычной сборке - предупреждение',
      formula_number_findings(['F (1)'], False),
      [(False, 'сквозной')])
finds('формулы: без номера в обычной сборке - предупреждение',
      formula_number_findings(['F = S'], False),
      [(False, 'без номера')])

# ---------------------------------------------- pageBreakBefore/keepNext
# в ЛБ/ПР: разрывы запрещены; у Heading 1 без разрыва обязан быть
# keepNext (иначе заголовок повисает внизу страницы). Записи абзацев -
# (styleId, прямой_pbb, прямой_keep, текст), стили - {id: {name, pbb,
# keep, basedOn}}.
finds('pbb: прямой prop у абзаца - нарушение',
      page_break_findings({}, [('Normal', True, None, 'Введение')]),
      [(None, 'pageBreakBefore')])
finds('pbb: прямой False перебивает стиль',
      page_break_findings({'5': {'name': 'А', 'pbb': True,
                                 'keep': None, 'basedOn': None}},
                          [('5', False, None, 'Введение')]), [])
finds('pbb: у стиля включён (H1 - плюс следствие keepNext выключен)',
      page_break_findings({'1': {'name': 'Заголовок 1', 'pbb': True,
                                 'keep': None, 'basedOn': None}},
                          [('1', None, None, 'Введение')]),
      [(None, 'Заголовок 1'), (None, 'keepNext выключен')])
finds('pbb: цепочка basedOn наследует включённый',
      page_break_findings({'1': {'name': 'А', 'pbb': True, 'keep': None,
                                 'basedOn': None},
                           '20': {'name': 'Б', 'pbb': None, 'keep': None,
                                  'basedOn': '1'}},
                          [('20', None, None, 'x')]),
      [(None, 'pageBreakBefore')])
finds('pbb: False по цепочке глушит',
      page_break_findings({'1': {'name': 'А', 'pbb': False, 'keep': None,
                                 'basedOn': None},
                           '20': {'name': 'Б', 'pbb': None, 'keep': None,
                                  'basedOn': '1'}},
                          [('20', None, None, 'x')]), [])
finds('pbb: неизвестный стиль без прямого prop - выключен',
      page_break_findings({}, [('9', None, None, 'x')]), [])

finds('keep: H1 без keepNext (стиль) - нарушение',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': None, 'basedOn': None}},
                          [('1', None, None, 'Вывод')]),
      [(None, 'keepNext выключен')])
finds('keep: H1 с keepNext в стиле - чисто',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': True, 'basedOn': None}},
                          [('1', None, None, 'Вывод')]), [])
finds('keep: прямой keep перебивает выключенный стиль',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': False, 'basedOn': None}},
                          [('1', None, True, 'Вывод')]), [])
finds('keep: прямой keep false у H1 - нарушение',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': True, 'basedOn': None}},
                          [('1', None, False, 'Вывод')]),
      [(None, 'keepNext выключен')])
finds('keep: keep наследуется по цепочке basedOn',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': True, 'basedOn': None},
                           '30': {'name': 'Раздел', 'pbb': None,
                                  'keep': None, 'basedOn': '1'}},
                          [('30', None, None, 'Цель')]), [])
finds('keep: цепочка без keep в конце - нарушение (H1 по styleId)',
      page_break_findings({'b0': {'name': 'База', 'pbb': None,
                                  'keep': None, 'basedOn': None},
                           '1': {'name': 'Мой раздел', 'pbb': None,
                                 'keep': None, 'basedOn': 'b0'}},
                          [('1', None, None, 'Цель')]),
      [(None, 'keepNext выключен')])
finds('keep: не-H1 без keepNext - не нарушение (правило только для H1)',
      page_break_findings({'20': {'name': 'Heading 2', 'pbb': None,
                                  'keep': None, 'basedOn': None}},
                          [('20', None, None, 'Подготовка')]), [])
finds('keep: H1 по имени стиля (styleId не из H1_IDS) - нарушение',
      page_break_findings({'h1a': {'name': 'heading 1', 'pbb': False,
                                   'keep': None, 'basedOn': None}},
                          [('h1a', None, None, 'Вывод')]),
      [(None, 'keepNext выключен')])
finds('keep: явный off-атрибут у стиля читается как выключенный',
      page_break_findings({'1': {'name': 'Heading 1', 'pbb': False,
                                 'keep': False, 'basedOn': None}},
                          [('1', None, None, 'Вывод')]),
      [(None, 'keepNext выключен')])

# --------------------------------- план ЛБ --lab (ADR 0001 tosp-lb)
LAB_BLOCKS = [
    ('h1', 'Цель работы'), ('h2', 'Задачи'), ('p', 'текст задач'),
    ('h1', 'Оборудование и материалы'), ('h1', 'Краткие теоретические сведения'),
    ('h1', 'Ход работы'), ('h2', 'Подготовка опытов'), ('h2', 'Обработка'),
    ('h1', 'Анализ результатов'), ('h2', 'Разбор кейса'),
    ('h1', 'Вывод'),
]
eq('lab-план: наборы', lab_numbering_plan(LAB_BLOCKS)[:3],
   ({0, 1, 3, 4, 5, 8, 10}, 5, {6, 7, 9}))
eq('lab-план: ошибок нет', lab_numbering_plan(LAB_BLOCKS)[3], [])
eq('lab-план: нет «Ход работы» - ошибка границы',
   lab_numbering_plan([('h1', 'Цель работы'), ('h1', 'Вывод')])[3],
   ['ЛБ (--lab): нет раздела «# Ход работы» - граница нумерации не найдена'])
finds('lab-план: H3 запрещён',
      lab_numbering_plan([('h1', 'Ход работы'), ('h3', 'мелкий')])[3],
      [(None, 'H3 запрещены')])
finds('lab-план: h3n тоже запрещён',
      lab_numbering_plan([('h3n', 'мелкий')])[3],
      [(None, 'граница нумерации не найдена'), (None, 'H3 запрещены')])

# --------------------------------- зеркало ЛБ --lab (docx-слой)
# записи (lvl, numId, текст, jc); num_fmt - формат ilvl 0 numId
NUM_FMT = {'0': None, '38': '%1.', '39': '%1.', '91': '%1)', '93': '%1.'}
finds('lab-зеркало: корректный документ',
      lab_boundary_findings([
          (1, '0', 'Цель работы', None), (2, '0', 'Задачи', None),
          (1, '0', 'Ход работы', 'center'), (2, '38', 'Подготовка', None),
          (2, '38', 'Обработка', None), (1, '0', 'Анализ результатов', None),
          (1, '0', 'Вывод', None)], NUM_FMT), [])
finds('lab-зеркало: нет «Ход работы»',
      lab_boundary_findings([(1, '0', 'Цель работы', None)], NUM_FMT),
      [(None, 'границы нумерации нет')])
finds('lab-зеркало: H1 с номером',
      lab_boundary_findings([
          (1, '91', 'Цель работы', None), (1, '0', 'Ход работы', 'center'),
          (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'H1 до «Ход работы» должен быть без номера')])
finds('lab-зеркало: «Ход работы» не по центру',
      lab_boundary_findings([
          (1, '0', 'Ход работы', None), (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'должен быть по центру')])
finds('lab-зеркало: H2 до границы с номером',
      lab_boundary_findings([
          (1, '0', 'Цель работы', None), (2, '38', 'Задачи', None),
          (1, '0', 'Ход работы', 'center'), (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'H2 до «Ход работы» должен быть без номера')])
finds('lab-зеркало: H2 после границы без номера',
      lab_boundary_findings([
          (1, '0', 'Ход работы', 'center'), (2, '0', 'Опыт 1', None),
          (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'должен быть нумерованным «N.»')])
finds('lab-зеркало: H2 с чужим форматом (не «%1.»)',
      lab_boundary_findings([
          (1, '0', 'Ход работы', 'center'), (2, '91', 'Опыт 1', None),
          (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'не форматом «N.»')])
finds('lab-зеркало: numId H2 переиспользован между разделами',
      lab_boundary_findings([
          (1, '0', 'Ход работы', 'center'), (2, '38', 'Опыт 1', None),
          (1, '0', 'Анализ результатов', None), (2, '38', 'Кейс', None),
          (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'переиспользован между разделами')])
finds('lab-зеркало: два numId в одном разделе',
      lab_boundary_findings([
          (1, '0', 'Ход работы', 'center'), (2, '38', 'Опыт 1', None),
          (2, '39', 'Опыт 2', None), (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'несколько разных numId H2')])
finds('lab-зеркало: H3 запрещён',
      lab_boundary_findings([
          (1, '0', 'Ход работы', 'center'), (3, '0', 'мелкий', None),
          (1, '0', 'Вывод', None)], NUM_FMT),
      [(None, 'H3 запрещены')])

if fails:
    print('РАСХОЖДЕНИЯ (%d):' % len(fails), file=sys.stderr)
    for f in fails:
        print('- ' + f, file=sys.stderr)
    sys.exit(1)
print('OK: правила tpu_rules')
sys.exit(0)
