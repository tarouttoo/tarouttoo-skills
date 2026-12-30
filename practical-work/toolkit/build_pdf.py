#!/usr/bin/env python3
"""build_pdf.py - сборка сдаточного PDF лабораторной (ADR 0001 tosp-lb).

Титульник рендерится отдельно, тело - отдельно, мерж в единый PDF:

  1. тело: Lb_<N>_Kalaganskiy_1vm61.docx (корень) - уже собран tpu_build
     (--pr --lab, гейты зелёные);
  2. титульник: если work/ЛБ<N>/титульник.pdf лежит рядом (ручной файл) -
     берётся он; иначе конвертер --title-only из того же md (титул.yaml +
     front-matter) -> docx -> soffice -> pdf;
  3. мерж: титульник + тело -> Lb_<N>_Kalaganskiy_1vm61.pdf (корень).

Проверки: в теле pgNumType start=2 (нумерация со стр. 2), титульник
содержит «ОТЧЕТ», первая страница тела - «Цель работы», последняя -
«Вывод». Временные файлы (титульник_tmp.*, pdf тела) удаляются.

Использование:
    build_pdf.py <N>          # N - номер лабы (1..4)
"""
import os
import subprocess
import sys
import zipfile

import fitz  # pymupdf, venv tpu-doc-template

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__))))
SKILL = '/home/tarouttoo/.agents/skills/tpu-doc-template'
PY = os.path.join(SKILL, '.venv', 'bin', 'python')
CONVERTER = os.path.join(SKILL, 'scripts', 'md2tpu_docx.py')


def sh(argv):
    r = subprocess.run(argv, capture_output=True, text=True)
    return r.returncode, r.stdout, r.stderr


def main():
    if len(sys.argv) != 2 or not sys.argv[1].isdigit():
        print(__doc__)
        return 2
    n = sys.argv[1]
    lab_dir = os.path.join(ROOT, 'work', f'ЛБ{n}')
    body_docx = os.path.join(ROOT, f'Lb_{n}_Kalaganskiy_1vm61.docx')
    out_pdf = os.path.join(ROOT, f'Lb_{n}_Kalaganskiy_1vm61.pdf')
    problems = []

    if not os.path.exists(body_docx):
        print(f'ОШИБКА: нет тела {body_docx} - сначала tpu_build',
              file=sys.stderr)
        return 1

    # нумерация тела со стр. 2 (pgNumType в sectPr)
    with zipfile.ZipFile(body_docx) as z:
        doc_xml = z.read('word/document.xml').decode('utf-8')
    if 'w:pgNumType' not in doc_xml or 'w:start="2"' not in doc_xml:
        problems.append('в теле нет pgNumType start=2 - нумерация не со 2-й')

    # титульник: ручной файл или рендер --title-only
    manual = os.path.join(lab_dir, 'титульник.pdf')
    if os.path.exists(manual):
        title_pdf = manual
        title_src = 'ручной титульник.pdf'
    else:
        md = os.path.join(lab_dir, f'Lb_{n}_Kalaganskiy.md')
        tmp_docx = os.path.join(lab_dir, 'титульник_tmp.docx')
        code, _, err = sh([PY, CONVERTER, md, tmp_docx, '--title-only',
                           '--pdf'])
        if code:
            problems.append(f'титульник --title-only упал (exit {code}): '
                            + err.strip()[-300:])
            return finish(None, problems, out_pdf, [])
        title_pdf = os.path.join(lab_dir, 'титульник_tmp.pdf')
        title_src = 'рендер --title-only из md'

    # pdf тела
    code, _, err = sh(['soffice', '--headless', '--convert-to', 'pdf',
                       '--outdir', lab_dir, body_docx])
    body_pdf = os.path.join(lab_dir, f'Lb_{n}_Kalaganskiy_1vm61.pdf')
    if code or not os.path.exists(body_pdf):
        problems.append(f'soffice не собрал pdf тела: {err.strip()[-200:]}')
        return finish(None, problems, out_pdf, [])

    # мерж + проверки содержимого
    title = fitz.open(title_pdf)
    body = fitz.open(body_pdf)
    merged = fitz.open()
    merged.insert_pdf(title)
    merged.insert_pdf(body)
    p1 = merged[0].get_text()
    p2 = merged[1].get_text() if len(merged) > 1 else ''
    body_text = '\n'.join(merged[i].get_text() for i in
                          range(1, len(merged)))
    if 'ОТЧЕТ' not in p1.upper():
        problems.append('стр. 1 не похожа на титульник (нет «ОТЧЕТ»)')
    if 'Цель работы' not in p2:
        problems.append('стр. 2 не содержит «Цель работы»')
    if 'Вывод' not in body_text:
        problems.append('в теле нет раздела «Вывод»')
    merged.save(out_pdf)
    n_pages = len(merged)
    title.close()
    body.close()
    merged.close()
    if os.path.exists(body_pdf):
        os.unlink(body_pdf)  # промежуточный pdf тела больше не нужен
    return finish(title_pdf if title_src.startswith('рендер') else None,
                  problems, out_pdf, [f'{n_pages} стр.', title_src])


def finish(tmp_title_pdf, problems, out_pdf, notes):
    # временные файлы: титульник_tmp и pdf тела рядом с md
    lab_dir = os.path.dirname(tmp_title_pdf) if tmp_title_pdf else None
    for name in ('титульник_tmp.docx', 'титульник_tmp.pdf'):
        if lab_dir:
            p = os.path.join(lab_dir, name)
            if os.path.exists(p):
                os.unlink(p)
    if problems:
        for p in problems:
            print(f'ОШИБКА: {p}', file=sys.stderr)
        return 1
    print('сборка PDF: ' + '; '.join(notes))
    print('готово: ' + out_pdf)
    return 0


if __name__ == '__main__':
    sys.exit(main())
