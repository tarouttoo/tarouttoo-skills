#!/usr/bin/env python3
"""Гейт стиля отчёта ПР/ЛБ: сканер humanizer-ru в жанре academic + правило владельца о тире.

Использование:
  style_gate.py <файл.md> [--before исходник.md]

Гейт: exit 0 - чисто; exit 1 - нарушения; exit 2 - сканер недоступен.

Проверки:
- scan.py --genre academic: ноль HARD BANS. Канцелярит, кальки, «данный»,
  «является», тире в реквизитах - норма жанра, сканер их в academic не банит;
  эталон ПР1/ПР2 в этом жанре даёт 85/100 и exit 0.
- ноль длинных тире «—» вне код-блоков и inline-кода: правило владельца
  (edit-log humanizer-ru, 2026-12-20, область «все») сильнее жанровой матрицы,
  в academic бан тире глушится - поэтому проверяется отдельно.
- с --before: факт-замок сканера - правка не потеряла и не добавила числа,
  даты, оговорки (exit 2 сканера валит гейт).
"""
import os
import re
import shutil
import subprocess
import sys

SCAN_PY = os.path.expanduser(
    '~/.agents/skills/humanizer-ru/scripts/scan.py')
VENV_PY = os.path.expanduser('~/.venvs/humanizer/bin/python')


def run_scan(md, before):
    args = [md, '--genre', 'academic']
    if before:
        args += ['--before', before]
    if os.path.exists(VENV_PY):
        cmd = [VENV_PY, SCAN_PY] + args
    elif shutil.which('uvx'):
        cmd = ['uvx', 'ru-humanizer'] + args
    else:
        print('[гейт] сканер недоступен: нет ~/.venvs/humanizer и uvx.\n'
              'Один раз: python3 -m venv ~/.venvs/humanizer && '
              '~/.venvs/humanizer/bin/pip install razdel pymorphy3',
              file=sys.stderr)
        return None
    return subprocess.run(cmd, capture_output=True, text=True)


def em_dash_lines(text):
    """Строки с «—» вне fenced-блоков и inline-кода."""
    found = []
    in_fence = False
    for i, line in enumerate(text.splitlines(), 1):
        s = line.strip()
        if s.startswith('```'):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        cleaned = re.sub(r'`[^`]*`', '', line)
        if '\u2014' in cleaned:
            found.append(i)
    return found


def main(argv):
    if not argv or argv[0] in ('-h', '--help'):
        print(__doc__)
        return 2
    md = argv[0]
    before = None
    if '--before' in argv:
        before = argv[argv.index('--before') + 1]

    r = run_scan(md, before)
    if r is None:
        return 2
    if 'не хватает зависимостей' in r.stderr:
        print(r.stderr, file=sys.stderr)
        print('[гейт] сканер не запустился: поставь зависимости '
              '(см. сообщение выше) и повтори.', file=sys.stderr)
        return 2
    print(r.stdout, end='')
    if r.stderr:
        print(r.stderr, end='', file=sys.stderr)

    violations = bool(r.returncode)
    if r.returncode:
        kind = ('факт-замок: правка потеряла/добавила факты'
                if r.returncode == 2 else 'HARD BANS сканера')
        print(f'[гейт] нарушение: {kind} (scan exit {r.returncode})')

    with open(md, encoding='utf-8') as fh:
        text = fh.read()
    dash = em_dash_lines(text)
    if dash:
        shown = ', '.join(map(str, dash[:5]))
        more = f', +{len(dash) - 5}' if len(dash) > 5 else ''
        print(f'[гейт] нарушение: длинное тире «—» в прозе ×{len(dash)} '
              f'(стр. {shown}{more}) - правило владельца, жанр его не снимает')
        violations = True

    print('=== style_gate:', md, '->',
          'ПРОШЛО' if not violations else 'НЕ ПРОШЛО', '===')
    return 0 if not violations else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
