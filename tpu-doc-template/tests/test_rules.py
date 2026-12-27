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
                           formula_number_findings, normalize_dashes, onoff,
                           page_break_findings, text_findings)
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

# ---------------------------------------------- pageBreakBefore в ЛБ/ПР
finds('pbb: прямой prop у абзаца - нарушение',
      page_break_findings({}, [('Normal', True, 'Введение')]),
      [(None, 'pageBreakBefore')])
finds('pbb: прямой False перебивает стиль',
      page_break_findings({'1': {'name': 'А', 'pbb': True,
                                 'basedOn': None}},
                          [('1', False, 'Введение')]), [])
finds('pbb: у стиля включён',
      page_break_findings({'1': {'name': 'Заголовок 1', 'pbb': True,
                                 'basedOn': None}},
                          [('1', None, 'Введение')]),
      [(None, 'Заголовок 1')])
finds('pbb: цепочка basedOn наследует включённый',
      page_break_findings({'1': {'name': 'А', 'pbb': True, 'basedOn': None},
                           '20': {'name': 'Б', 'pbb': None,
                                  'basedOn': '1'}},
                          [('20', None, 'x')]),
      [(None, 'pageBreakBefore')])
finds('pbb: False по цепочке глушит',
      page_break_findings({'1': {'name': 'А', 'pbb': False,
                                 'basedOn': None},
                           '20': {'name': 'Б', 'pbb': None,
                                  'basedOn': '1'}},
                          [('20', None, 'x')]), [])
finds('pbb: неизвестный стиль без прямого prop - выключен',
      page_break_findings({}, [('9', None, 'x')]), [])

if fails:
    print('РАСХОЖДЕНИЯ (%d):' % len(fails), file=sys.stderr)
    for f in fails:
        print('- ' + f, file=sys.stderr)
    sys.exit(1)
print('OK: правила tpu_rules')
sys.exit(0)
