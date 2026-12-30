#!/usr/bin/env python3
"""regression_check.py - исполняемая регрессия конвертера md2tpu_docx.

Собирает fixture tests/regression_pr2.md (режим --pr --lab: fixture -
копия текущего ПР2 проекта tosp, диалект ADR 0001 - так же, как собирает
проект) и сравнивает результат с эталоном
regression_pr2_expected.docx. Сравнение - блоки тела в порядке
документа: тексты абзацев, счёт OMML-формул в абзаце, тексты ячеек
таблиц (стилевые правки конвертера компаратор не видит).

Использование (из tpu-doc-template, python'ом с python-docx):
    .venv/bin/python tests/regression_check.py
    .venv/bin/python tests/regression_check.py --rebuild-expected

    --rebuild-expected  пересобрать expected той же командой сборки.
                        Явное решение, не молча: если правка конвертера
                        осознанно меняет вывод - fixture и expected
                        пересобираются вместе, расхождение фиксируется
                        в описании правки.

Exit: 0 - совпало; 1 - расхождения (номер блока и diff в выводе);
2 - ошибка запуска (нет fixture/expected/скрипта, сборка упала).
"""
import os
import subprocess
import sys
import tempfile

from docx import Document
from docx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(HERE), 'scripts')
CONVERTER = os.path.join(SCRIPTS, 'md2tpu_docx.py')
FIXTURE_MD = os.path.join(HERE, 'regression_pr2.md')
EXPECTED = os.path.join(HERE, 'regression_pr2_expected.docx')

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def body_blocks(path):
    """Блоки тела в порядке документа: ('p', текст, счёт_формул) или
    ('tbl', (строка, ...)), где строка - кортеж текстов ячеек."""
    doc = Document(path)
    blocks = []
    for el in doc.element.body:
        if el.tag == qn('w:p'):
            text = ''.join(t.text or '' for t in el.iter(qn('w:t')))
            math = len(el.findall(f'{{{M_NS}}}oMath'))
            blocks.append(('p', text, math))
        elif el.tag == qn('w:tbl'):
            rows = []
            for tr in el.findall(f'{W}tr'):
                cells = []
                for tc in tr.findall(f'{W}tc'):
                    cells.append(''.join(t.text or ''
                                         for t in tc.iter(qn('w:t'))))
                rows.append(tuple(cells))
            blocks.append(('tbl', tuple(rows)))
    return blocks


def show(block):
    if block is None:
        return '(блока нет)'
    kind = block[0]
    if kind == 'p':
        return f'p[{block[2]} ф.]: {block[1][:90]!r}'
    return f'tbl {len(block[1])}x{len(block[1][0]) if block[1] else 0}: ' \
        f'{block[1][:1]!r}...'


def compare(base, expected):
    """[(номер блока, сборка, expected)] по всем расхождениям."""
    problems = []
    for i in range(max(len(base), len(expected))):
        b = base[i] if i < len(base) else None
        e = expected[i] if i < len(expected) else None
        if b != e:
            problems.append((i + 1, b, e))
    return problems


def convert(out_path):
    r = subprocess.run(
        [sys.executable, CONVERTER, FIXTURE_MD, out_path, '--pr', '--lab'],
        capture_output=True, text=True)
    if r.returncode:
        print(r.stderr, end='', file=sys.stderr)
        print('регрессия: сборка fixture не удалась', file=sys.stderr)
        return False
    return True


def main(argv):
    if '--rebuild-expected' in argv:
        for path in (FIXTURE_MD, CONVERTER):
            if not os.path.exists(path):
                print(f'rebuild: не найден {path}', file=sys.stderr)
                return 2
        print(f'rebuild: пересобираю expected: {" ".join([CONVERTER, FIXTURE_MD, EXPECTED, "--pr", "--lab"])}')
        r = subprocess.run(
            [sys.executable, CONVERTER, FIXTURE_MD, EXPECTED,
             '--pr', '--lab'])
        if r.returncode:
            print('rebuild: сборка не удалась, expected не тронут' if
                  os.path.exists(EXPECTED) else
                  'rebuild: сборка не удалась', file=sys.stderr)
            return 2
        print('rebuild: expected пересобран')
        return 0

    for path in (FIXTURE_MD, EXPECTED, CONVERTER):
        if not os.path.exists(path):
            print(f'регрессия: не найден {path}', file=sys.stderr)
            return 2

    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, 'regression_pr2.docx')
        if not convert(out):
            return 2
        base = body_blocks(out)
    expected = body_blocks(EXPECTED)

    print(f'регрессия: {len(base)} блоков собрано, {len(expected)} в expected')
    problems = compare(base, expected)
    for num, b, e in problems[:10]:
        print(f'  блок {num}:')
        print(f'    сборка:   {show(b)}')
        print(f'    expected: {show(e)}')
    if len(problems) > 10:
        print(f'  ... ещё {len(problems) - 10} расхождений')
    if problems:
        print('регрессия НЕ пройдена: вывод конвертера разошёлся с expected',
              file=sys.stderr)
        print('(осознанное изменение конвертера? тогда --rebuild-expected '
              'и fixture+expected вместе)', file=sys.stderr)
        return 1
    print('регрессия пройдена: сборка совпала с expected')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
