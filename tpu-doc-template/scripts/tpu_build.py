#!/usr/bin/env python3
"""tpu_build.py - один вход конвейера сборки docx по шаблону ТПУ.

Конвертация + проверки одной командой; caller держит один факт вместо
~9 (venv, пути трёх скриптов, мэппинг флагов, три exit-семантики).

Использование (python'ом канонического venv tpu-doc-template/.venv):
    tpu_build.py <input.md> [output.docx] [--pr] [--lab] [--style-gate]
                 [--before COPY] [--pdf]
                 [--stages convert,validate,docx_check,style_gate]

    <input.md>    исходник по dialect.md; правки после сборки - только в md
    [output.docx] по умолчанию <input>.docx рядом
    --pr          жанр ПР/ЛБ: сам ставит --pr конвертеру и валидатору,
                  --no-page-breaks гейту docx_check; без --pr стадия
                  docx_check выключена (жанровый гейт ПР/ЛБ: его проверка
                  границы «Ход работы» вне жанра бессмысленна)
    --lab         диалект лабораторной tosp-lb (ADR 0001 проекта),
                  включает --pr и дополнительно ставит --lab конвертеру
                  и обоим гейтам (заголовки: H1 без номеров, «Ход работы»
                  по центру, H2 «N.» с рестартом, сквозные объекты)
    --style-gate  опциональная md-стадия (сканер humanizer-ru + правило
                  тире); по умолчанию выключена - дефолтная сборка не
                  зависит от внешнего сканера
    --before COPY факт-замок style_gate; без него копия снимается сама
                  (во временный файл, до любых стадий); без --style-gate -
                  ошибка запуска
    --first-page-number N  стартовый номер страницы тела (в конвертер,
                  только с --pr/--lab); без флага - 1
    --pdf         попутный PDF (конвертер, soffice)
    --stages      редкий путь (регрессия, диагностика): переопределить
                  стадии и порядок из известного списка

Стадии: convert -> validate -> docx_check (только с --pr) -> style_gate
(только с --style-gate). Fail-fast: первая стадия с ошибками останавливает
конвейер. Отчёт: JSON в stdout (единственный вывод в stdout), весь
человекочитаемый вывод стадий - в stderr. Схема:
    {"input", "output", "pr", "ok", "exit_code",
     "stages": [{"name", "exit", "errors": [...], "warnings": [...]}]}
Пустой отчёт на упавшей стадии невозможен: нераспарсенный вывод идёт в
errors сырым хвостом.

Exit: 0 - все стадии без ошибок (warnings не валят); 1 - есть ошибки
проверок; 2 - ошибка запуска (плохие аргументы, нет md, не найден скрипт
стадии, сканер недоступен при включённом --style-gate).

Правила оформления - tpu_rules.py; стадии - sibling-скрипты этого же
каталога и practical-work/scripts (шаг ../.., скиллы - соседи).
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SIBLINGS = {
    'convert': os.path.join(HERE, 'md2tpu_docx.py'),
    'validate': os.path.join(HERE, 'validate_docx.py'),
    'docx_check': os.path.join(HERE, '..', '..', 'practical-work',
                               'scripts', 'docx_check.py'),
    'style_gate': os.path.join(HERE, '..', '..', 'practical-work',
                               'scripts', 'style_gate.py'),
}
DEFAULT_STAGES = ('convert', 'validate', 'docx_check', 'style_gate')

WARN_PREFIX = 'ПРЕДУПРЕЖДЕНИЕ: '
ERR_PREFIX = 'ОШИБКА: '
# служебные итоговые строки стадий - в находки не идут
_SUMMARY_RE = re.compile(r'^(итого|чек-лист|docx_check |гейт пройден|'
                         r'\[гейт\]|=== style_gate)')


def parse_findings(name, exit_code, stdout, stderr):
    """Вывод стадии -> (errors, warnings). Контракт парсинга - один здесь:
    строки «ПРЕДУПРЕЖДЕНИЕ: ...» / «ОШИБКА: ...» (convert, validate),
    violations «  [kind] ...» (docx_check), вывод style_gate - сырыми
    строками при нарушении. На нераспарсенном - сырой хвост (отчёт не
    пуст на упавшей стадии)."""
    errors, warnings = [], []
    if name in ('convert', 'validate'):
        for line in (stderr or '').splitlines():
            line = line.strip()
            if not line or _SUMMARY_RE.match(line):
                continue
            if line.startswith(WARN_PREFIX):
                warnings.append(line[len(WARN_PREFIX):])
            elif line.startswith(ERR_PREFIX):
                errors.append(line[len(ERR_PREFIX):])
            else:
                errors.append(line)
    elif name == 'docx_check':
        for line in (stdout or '').splitlines():
            stripped = line.strip()
            if not stripped or _SUMMARY_RE.match(stripped):
                continue
            errors.append(stripped)
    elif name == 'style_gate':
        if exit_code:
            errors = [ln for ln in (stdout or '').splitlines()
                      + (stderr or '').splitlines() if ln.strip()]
    if exit_code and not errors:
        errors = [f'стадия завершилась с exit {exit_code} без вывода']
    return errors, warnings


def run_stage(name, argv):
    """Стадия: subprocess с каноническим venv (sys.executable), находки
    из вывода, человекочитаемый вывод - в наш stderr. Возвращает
    (exit, errors, warnings); 2 - стадия не запустилась."""
    try:
        r = subprocess.run([sys.executable] + argv, capture_output=True,
                           text=True)
    except OSError as e:
        print(f'[{name}] не запустилась: {e}', file=sys.stderr)
        return 2, [f'стадия не запустилась: {e}'], []
    if r.stderr:
        print(r.stderr, end='', file=sys.stderr)
    if r.stdout:
        print(r.stdout, end='', file=sys.stderr)  # stdout - только JSON
    errors, warnings = parse_findings(name, r.returncode, r.stdout, r.stderr)
    return r.returncode, errors, warnings


def build(input_md, output_docx, pr=False, style_gate=False, before=None,
          pdf=False, stages=None, before_auto=None, lab=False,
          first_page_number=None):
    """Конвейер; возвращает отчёт (dict). Программная точка для тестов:
    interface - тестовая поверхность, тесты не лезут внутрь стадий."""
    md_dir = os.path.dirname(os.path.abspath(input_md)) or '.'
    if stages is None:
        stages = [s for s in ('convert', 'validate')
                  + (('docx_check',) if pr else ())
                  + (('style_gate',) if style_gate else ())]
        # docx_check - жанровый гейт ПР/ЛБ: без --pr из дефолта исключён
    missing = [s for s in stages if s not in DEFAULT_STAGES]
    if missing:
        return {'input': input_md, 'output': output_docx, 'pr': pr,
                'lab': lab, 'ok': False, 'exit_code': 2, 'stages': [],
                'error': f'неизвестные стадии: {", ".join(missing)} '
                         f'(известны: {", ".join(DEFAULT_STAGES)})'}

    # факт-замок style_gate: копия md до любых стадий (своя или временная)
    tmp_before = None
    if 'style_gate' in stages:
        if before:
            before_path = before
        else:
            fd, tmp_before = tempfile.mkstemp(suffix='.md')
            os.close(fd)
            shutil.copy(input_md, tmp_before)
            before_path = tmp_before
            print(f'[style_gate] факт-замок: копия исходника '
                  f'{tmp_before}', file=sys.stderr)
    else:
        before_path = None

    report_stages = []
    exit_code = 0
    try:
        for name in stages:
            if name == 'convert':
                argv = [SIBLINGS['convert'], input_md, output_docx]
                if pr:
                    argv.append('--pr')
                if lab:
                    argv.append('--lab')
                if first_page_number is not None:
                    argv += ['--first-page-number', str(first_page_number)]
                if pdf:
                    argv.append('--pdf')
            elif name == 'validate':
                argv = [SIBLINGS['validate'], output_docx]
                if pr:
                    argv.append('--pr')
                if lab:
                    argv.append('--lab')
            elif name == 'docx_check':
                argv = [SIBLINGS['docx_check'], output_docx,
                        '--no-page-breaks']
                if lab:
                    argv.append('--lab')
            elif name == 'style_gate':
                argv = [SIBLINGS['style_gate'], input_md,
                        '--before', before_path]
            print(f'[{name}] запуск...', file=sys.stderr)
            code, errors, warnings = run_stage(name, argv)
            report_stages.append({'name': name, 'exit': code,
                                  'errors': errors, 'warnings': warnings})
            if code:
                exit_code = 2 if code == 2 else 1
                print(f'[{name}] останов конвейера (exit {code})',
                      file=sys.stderr)
                break
            print(f'[{name}] чисто' if not warnings
                  else f'[{name}] прошло, warnings: {len(warnings)}',
                  file=sys.stderr)
    finally:
        if tmp_before:
            os.unlink(tmp_before)

    return {'input': input_md, 'output': output_docx, 'pr': pr,
            'lab': lab, 'ok': exit_code == 0, 'exit_code': exit_code,
            'stages': report_stages}


def main(argv):
    args = argv[1:]
    if not args or '-h' in args or '--help' in args:
        print(__doc__)
        return 2
    # флаги с значениями разбираем ДО позиционных: значение флага - не позиция
    boolean = {'--pr': False, '--lab': False, '--style-gate': False,
               '--pdf': False}
    valued = {'--before': None, '--stages': None,
              '--first-page-number': None}
    positional = []
    i = 0
    while i < len(args):
        a = args[i]
        if a in valued:
            if i + 1 >= len(args):
                print(f'tpu_build: {a} требует значение', file=sys.stderr)
                return 2
            valued[a] = args[i + 1]
            i += 2
            continue
        if a in boolean:
            boolean[a] = True
            i += 1
            continue
        if a.startswith('-'):
            print(f'tpu_build: неизвестный флаг {a}', file=sys.stderr)
            return 2
        positional.append(a)
        i += 1
    if not positional or len(positional) > 2:
        print(__doc__)
        return 2
    input_md = positional[0]
    output_docx = positional[1] if len(positional) > 1 else \
        os.path.splitext(input_md)[0] + '.docx'

    lab = boolean['--lab']
    pr = boolean['--pr'] or lab  # --lab включает жанр --pr целиком
    style_gate = boolean['--style-gate']
    pdf = boolean['--pdf']
    before = valued['--before']
    stages = None
    if valued['--stages'] is not None:
        stages = [s.strip() for s in valued['--stages'].split(',') if s.strip()]
        unknown = [s for s in stages if s not in DEFAULT_STAGES]
        if unknown:
            print(f'tpu_build: неизвестные стадии: {", ".join(unknown)} '
                  f'(известны: {", ".join(DEFAULT_STAGES)})', file=sys.stderr)
            return 2

    # ошибки запуска: exit 2 до конвейера
    if not os.path.exists(input_md):
        print(f'tpu_build: нет исходника {input_md}', file=sys.stderr)
        return 2
    if before and not style_gate:
        print('--before имеет смысл только с --style-gate', file=sys.stderr)
        return 2
    if before and not os.path.exists(before):
        print(f'tpu_build: нет копии для факт-замока {before}',
              file=sys.stderr)
        return 2
    for name in (stages or DEFAULT_STAGES):
        if not os.path.exists(SIBLINGS[name]):
            print(f'tpu_build: не найден скрипт стадии {name}: '
                  f'{SIBLINGS[name]} (скиллы должны стоять соседями)',
                  file=sys.stderr)
            return 2

    report = build(input_md, output_docx, pr=pr, style_gate=style_gate,
                   before=before, pdf=pdf, stages=stages, lab=lab,
                   first_page_number=(int(valued['--first-page-number'])
                                      if valued['--first-page-number']
                                      else None))
    if 'error' in report:
        print(report['error'], file=sys.stderr)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 2
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return report['exit_code']


if __name__ == '__main__':
    sys.exit(main(sys.argv))
