#!/usr/bin/env python3
"""test_omml.py - characterization-тесты OMML-слоя.

Поверхность - interface latex_to_omml (omml.py): вход строка LaTeX,
выход (xml, warnings); обрыв синтаксиса - LatexSyntaxError с накопленными
предупреждениями. XML разбирается lxml: структурная проекция shape()
(элементы и тексты, без rPr) - не string-match по serialization.
Точечные проверки формы рун (m:nor кириллицы, m:sty функций, m:degHide
корня) - отдельными утверждениями на разобранном дереве. Формулы fixture
regression_pr2.md - живой characterization-набор: каждая разбирается
lxml (well-formedness serialization).

Использование (из tpu-doc-template):
    .venv/bin/python tests/test_omml.py

Exit: 0 - все случаи зелёные; 1 - есть расхождения (печатается diff);
2 - запуск сломан (нет omml.py/fixture).
"""
import os
import re
import sys

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(HERE), 'scripts')
FIXTURE = os.path.join(HERE, 'regression_pr2.md')

sys.path.insert(0, SCRIPTS)

# ------------------------------------------------------------------ seam
# SEAM: единственная тестируемая точка OMML-слоя - интерфейс
# latex_to_omml; internals LatexParser не трогаем.
try:
    import omml
except ImportError as e:
    print('omml.py недоступен (запуск из tpu-doc-template?): %s' % e,
          file=sys.stderr)
    sys.exit(2)


def to_omml(latex):
    return omml.latex_to_omml(latex)


# ------------------------------------------------------------- проекция
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
MT = '{%s}t' % M_NS


def shape(xml):
    """Структурная проекция: элементы дерева и тексты рун, rPr/*Pr
    (форматирование) пропускаются. Пример: oMath[r('2+1'),
    sSup[e r('8'), sup r('2')]]."""
    def desc(el):
        tag = etree.QName(el).localname
        if tag == 'rPr' or tag.endswith('Pr'):
            return None
        if tag == 'r':
            t = el.find(MT)
            return 'r(%r)' % (t.text if t is not None else '')
        kids = [k for k in (desc(c) for c in el) if k is not None]
        return '%s[%s]' % (tag, ', '.join(kids)) if kids else tag
    return desc(etree.fromstring(xml))


def runs_with_text(root, text):
    """Все run'ы с данным текстом (в порядке документа)."""
    return [r for r in root.iter('{%s}r' % M_NS)
            if (r.find(MT) is not None and r.find(MT).text == text)]


def run_with_text(root, text):
    """Единственный run с данным текстом (AssertionError, если не один)."""
    hits = runs_with_text(root, text)
    assert len(hits) == 1, 'ожидается один run %r, найдено %d' % (
        text, len(hits))
    return hits[0]


def has_nor(run):
    return run.find('{%s}rPr/{%s}nor' % (M_NS, M_NS)) is not None


def sty_p(run):
    st = run.find('{%s}rPr/{%s}sty' % (M_NS, M_NS))
    return st is not None and st.get('{%s}val' % M_NS) == 'p'


def assert_nor(root, warns, text):
    assert has_nor(run_with_text(root, text)), 'run %r: ожидался m:nor' % text


def assert_nor_count(root, warns, text, count):
    """Все count run'ов с данным текстом - с m:nor (напр., голова и база
    'м' в мм^2)."""
    hits = runs_with_text(root, text)
    assert len(hits) == count and all(has_nor(h) for h in hits), \
        'ожидалось %d run(ов) %r с m:nor, найдено %d' % (
            count, text, len(hits))


def assert_no_nor(root, warns, text):
    assert not has_nor(run_with_text(root, text)), \
        'run %r: m:nor не ожидался' % text


def assert_func_upright(root, warns, text):
    run = run_with_text(root, text)
    assert sty_p(run) and not has_nor(run), \
        'run %r: ожидался m:sty p без m:nor' % text


def assert_deg_hide(root, warns):
    deg = root.find('.//{%s}degHide' % M_NS)
    assert deg is not None and deg.get('{%s}val' % M_NS) == '1', \
        'm:degHide m:val="1" не найден'


def assert_warn(root, warns, prefix):
    assert len(warns) == 1 and warns[0].startswith(prefix), \
        'одно предупреждение на %r, факт: %r' % (prefix, warns)


# ---------------------------------------------------------------- случаи
# Ожидания - ручная проекция правил из docstring'ов секции OMML
# (база ^/_ - один предыдущий токен; структуры целиком; кириллица прямым;
# функции прямым; literal-пробелы схлопываются; esc по разбору lxml).
CASES = [
    ('база ^ - последний символ предыдущего run: 2+18 -> 2+1 и 8²',
     r'2 + 18^2',
     "oMath[r('2+1'), sSup[e[r('8')], sup[r('2')]]]", None),

    ('дробь \\frac{F}{S}',
     r'\frac{F}{S}',
     "oMath[f[num[r('F')], den[r('S')]]]", None),

    ('структура целиком - база _: \\frac{F}{S}_0',
     r'\frac{F}{S}_0',
     "oMath[sSub[e[f[num[r('F')], den[r('S')]]], sub[r('0')]]]", None),

    ('корень с degHide',
     r'\sqrt{x}',
     "oMath[rad[deg, e[r('x')]]]", assert_deg_hide),

    ('греческие и операторы, literal-пробелы схлопываются',
     r'\alpha+\beta \cdot \gamma',
     "oMath[r('α'), r('+'), r('β'), r('⋅'), r('γ')]", None),

    ('\\le не зацепляет leq (порядок длин в нормализации)',
     r'\alpha \le 5',
     "oMath[r('α'), r('≤'), r('5')]", None),

    ('\\leq',
     r'\beta \leq 6',
     "oMath[r('β'), r('≤'), r('6')]", None),

    ('функция прямым начертанием (m:sty p, без m:nor)',
     r'\sin x',
     "oMath[r('sin'), r('x')]",
     lambda root, warns: assert_func_upright(root, warns, 'sin')),

    ('tg из FUNCS, греческий аргумент не кириллица - без nor',
     r'\tg α',
     "oMath[r('tg'), r('α')]",
     lambda root, warns: assert_no_nor(root, warns, 'α')),

    ('кириллица в индексе прямым начертанием',
     r'F_{ус}',
     "oMath[sSub[e[r('F')], sub[r('ус')]]]",
     lambda root, warns: (assert_nor(root, warns, 'ус'),
                          assert_no_nor(root, warns, 'F'))),

    ('греческая σ курсивом, кириллический индекс прямым',
     r'\sigma_{пр}',
     "oMath[sSub[e[r('σ')], sub[r('пр')]]]",
     lambda root, warns: (assert_no_nor(root, warns, 'σ'),
                          assert_nor(root, warns, 'пр'))),

    ('кириллическое руно в степени прямым: мм^2 (два run м: голова и база)',
     r'мм^2',
     "oMath[r('м'), sSup[e[r('м')], sup[r('2')]]]",
     lambda root, warns: (assert_nor_count(root, warns, 'м', 2),
                          assert_no_nor(root, warns, '2'))),

    ('\\left( \\right) - скобки как runs',
     r'\left( x \right)',
     "oMath[r('('), r('x'), r(')')]", None),

    ('\\text: пробел внутри группы сохраняется, начертание прямое',
     r'\text{a b}',
     "oMath[r('a b')]",
     lambda root, warns: assert_nor(root, warns, 'a b')),

    ('esc < > & по разбору lxml (круговой); literal-пробелы схлопываются',
     'x<y & z>0',
     "oMath[r('x<y&z>0')]", None),

    ('esc & внутри \\text',
     r'\text{a&b}',
     "oMath[r('a&b')]", None),

    ('нормализация операторов: пробел после команды не склеивает имена',
     r'\cdot b',
     "oMath[r('⋅'), r('b')]", None),

    ('пустые {} отбрасываются',
     '{x}',
     "oMath[r('x')]", None),

    ('база ^ при пустом выходе - пустой run (m:t без текста = None)',
     '^2',
     "oMath[sSup[e[r(None)], sup[r('2')]]]", None),

    ('неподдержанная команда - как текст + предупреждение',
     r'\nabla x',
     # '\\\\nabla' - repr бэкслеша в проекции shape()
     "oMath[r('\\\\nabla'), r('x')]",
     lambda root, warns: assert_warn(root, warns, 'LaTeX: \\nabla')),
]


# Случаи обрыва синтаксиса: парсер поднимает LatexSyntaxError, несущую
# накопленные предупреждения (ветка err в emit_block раздаёт их - так же
# вёл себя глобальный warn до переноса).
FAIL_CASES = [
    ('обрыв: \\frac без второго аргумента - без предупреждений',
     r'\frac{a}',
     'string index out of range',
     []),

    ('обрыв: предупреждение до падения не теряется',
     r'\nabla x^',
     'string index out of range',
     ['LaTeX: \\nabla не поддержана, вставлена как текст']),
]


def fail_sweep(fails):
    for name, latex, msg, warns in FAIL_CASES:
        try:
            to_omml(latex)
        except omml.LatexSyntaxError as e:
            if str(e) != msg or list(e.warns) != warns:
                fails.append('%s:\n  ожидалось: str=%r warns=%r\n'
                             '  факт:      str=%r warns=%r'
                             % (name, msg, warns, str(e), list(e.warns)))
        except Exception as e:  # noqa: BLE001
            fails.append('%s: поднял %s вместо LatexSyntaxError'
                         % (name, e))
        else:
            fails.append('%s: не поднял LatexSyntaxError' % name)


def fixture_sweep(fails):
    """Живой characterization-набор: каждая формула fixture конвертируется
    и разбирается lxml (well-formedness serialization). Вырезание \\tag
    зеркалит read_md конвертера."""
    with open(FIXTURE, encoding='utf-8') as f:
        lines = f.readlines()
    latexes = []
    for raw in lines:
        stripped = raw.strip()
        if not (stripped.startswith('$$') and stripped.endswith('$$')
                and len(stripped) > 4):
            continue
        formula = stripped[2:-2]
        tm = re.search(r'\\tag\{([^}]+)\}', formula)
        if tm:
            formula = formula[:tm.start()] + formula[tm.end():]
        latexes.append(formula.strip())
    if len(latexes) < 25:
        fails.append('fixture_sweep: ожидалось >= 25 формул, найдено %d'
                     % len(latexes))
        return
    for k, latex in enumerate(latexes):
        try:
            xml, warns = to_omml(latex)
            etree.fromstring(xml)
            if not all(isinstance(w, str) and w for w in warns):
                fails.append('fixture_sweep[%d] %r: пустые находки %r'
                             % (k, latex[:40], warns))
        except Exception as e:  # noqa: BLE001
            fails.append('fixture_sweep[%d] %r: %s' % (k, latex[:40], e))
    print('fixture_sweep: %d формул fixture разобраны lxml' % len(latexes))


def main():
    fails = []
    for name, latex, expect, extra in CASES:
        try:
            xml, warns = to_omml(latex)
        except Exception as e:  # noqa: BLE001
            fails.append('%s: %r поднял %s' % (name, latex, e))
            continue
        got = shape(xml)
        if got != expect:
            fails.append('%s\n  latex: %r\n  ожидалось: %s\n  факт:      %s'
                         % (name, latex, expect, got))
        if extra is not None:
            try:
                extra(etree.fromstring(xml), warns)
            except AssertionError as e:
                fails.append('%s: %s' % (name, e))
    fail_sweep(fails)

    try:
        fixture_sweep(fails)
    except OSError as e:
        print('fixture недоступна: %s' % e, file=sys.stderr)
        return 2

    if fails:
        print('РАСХОЖДЕНИЯ (%d):' % len(fails), file=sys.stderr)
        for f in fails:
            print('- ' + f, file=sys.stderr)
        return 1
    print('OK: %d случаев + %d обрывов + fixture'
          % (len(CASES), len(FAIL_CASES)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
