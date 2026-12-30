#!/usr/bin/env python3
"""build_pdf_odt.py - сборка сдаточного PDF с титульником из эталонного odt.

Ветка скилла: титульник не рендерится по шаблону, а собирается из
эталонного odt (копия готового титула, константы курса в тексте);
переменные поля (номер, тема) подставляются в копию из front-matter md.
Рецепт и гейты - references/titlepage-from-reference-odt.md; рабочая
реализация - scripts/build_pdf.py проекта tosp (ADR 0003).

Порядок:

  1. тело: <префикс><N>_*.docx в папке работы - уже собран tpu_build
     (--pr --lab --style-gate --first-page-number 2, гейты зелёные);
  2. титульник: временная копия эталона odt, в content.xml маркер «№1»
     заменяется на «№N», маркер «Тема работы» в отдельной строке - на
     тему (front-matter md) -> soffice -> pdf;
  3. мерж: титульник + тело -> <префикс><N>_*.pdf в папке работы.

Проверки: в теле pgNumType start=2 (нумерация со стр. 2); на титуле -
«ОТЧЕТ», тип работы, «№N», тема, маркер эталона (город-год); стр. 2 -
«Цель работы»; в теле - «Вывод». Временные файлы (копия odt, pdf
титульника, pdf тела) удаляются.

Использование (python'ом venv tpu-doc-template - нужен pymupdf):
    .venv/bin/python build_pdf_odt.py <N>      # N - номер работы

Что адаптировать под проект (см. README toolkit'а):
    ROOT        - от расположения скрипта (у tosp - уровень проекта);
    TITUL_SRC   - путь к эталону odt с константами курса;
    DIR/MD/DOCX - шаблоны папки и имён md/docx работы;
    EXPECT_TITLE, PLACE_MARKER - тип работы и маркер номера;
    THEME_MARKER - маркер темы в отдельной строке эталона;
    CITY_MARKER - маркер footer эталона (проверка, что footer жив).
"""
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

import fitz  # pymupdf, venv tpu-doc-template

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__))))  # три уровня вверх: скрипт копируется в
                                  # <project>/work/scripts/ (см. README)
TITUL_SRC = os.path.join(ROOT, 'Титульный лист практические.odt')
DIR_PATTERN = os.path.join(ROOT, 'ПР {n}')
MD_PATTERN = 'ПР{n}_*.md'
DOCX_PATTERN = 'ПР{n}_*.docx'
EXPECT_TITLE = 'ПРАКТИЧЕСКОЙРАБОТЕ'   # тип работы, без пробелов
PLACE_MARKER = '№1'                   # маркер номера в эталоне
THEME_MARKER = 'Тема работы'          # маркер темы в отдельной строке
CITY_MARKER = 'Томск'                 # footer эталона (styles.xml)


def sh(argv):
    r = subprocess.run(argv, capture_output=True, text=True)
    return r.returncode, r.stdout, r.stderr


def read_lab_no(md_path):
    """front-matter md: «LAB_NO: N «Тема»» -> (N, тема без «»)."""
    with open(md_path, encoding='utf-8') as fh:
        text = fh.read()
    m = re.match(r'^---\n(.*?)\n---', text, re.S)
    if m:
        line = re.search(r'^LAB_NO:\s*(.+)$', m.group(1), re.M)
        if line:
            mm = re.match(r'(\d+)\s*(.*)', line.group(1).strip())
            if mm:
                return mm.group(1), mm.group(2).strip().strip('«»').strip()
    return None, None


def make_title_odt(tmp_odt, work_no, theme):
    """Копия эталона odt с заменой маркера номера и маркера темы."""
    with zipfile.ZipFile(TITUL_SRC) as z:
        entries = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    data = dict(entries)
    xml = data['content.xml'].decode('utf-8')
    for marker in (PLACE_MARKER, THEME_MARKER):
        if xml.count(marker) != 1:
            raise ValueError(f'в эталоне {xml.count(marker)} вхождений '
                             f'«{marker}» (нужно ровно 1)')
    xml = xml.replace(PLACE_MARKER, escape(f'№{work_no}'))
    xml = xml.replace(THEME_MARKER, escape(theme))
    data['content.xml'] = xml.encode('utf-8')
    with zipfile.ZipFile(tmp_odt, 'w') as out:
        for name, _ in entries:  # mimetype первым, без сжатия (требование ODF)
            comp = zipfile.ZIP_STORED if name == 'mimetype' \
                else zipfile.ZIP_DEFLATED
            out.writestr(name, data[name], compress_type=comp)


def norm(s):
    """Текст без пробелов: экстрактор PDF рвёт строки переносами."""
    return ''.join(s.split())


def finish(tmp_dir, problems, out_pdf, notes):
    if tmp_dir and os.path.isdir(tmp_dir):
        shutil.rmtree(tmp_dir)
    if problems:
        for p in problems:
            print(f'ОШИБКА: {p}', file=sys.stderr)
        return 1
    print('сборка PDF: ' + '; '.join(notes))
    print('готово: ' + out_pdf)
    return 0


def main():
    if len(sys.argv) != 2 or not sys.argv[1].isdigit():
        print(__doc__)
        return 2
    n = sys.argv[1]
    pr_dir = DIR_PATTERN.format(n=n)
    problems = []

    md_list = sorted(glob.glob(os.path.join(pr_dir, MD_PATTERN.format(n=n))))
    docx_list = sorted(glob.glob(os.path.join(pr_dir,
                                              DOCX_PATTERN.format(n=n))))
    if not md_list or not docx_list:
        print(f'ОШИБКА: в {pr_dir} нет {MD_PATTERN.format(n=n)} или '
              f'{DOCX_PATTERN.format(n=n)} - сначала tpu_build',
              file=sys.stderr)
        return 1
    md = md_list[0]
    body_docx = docx_list[0]
    out_pdf = body_docx[:-5] + '.pdf'

    # нумерация тела со стр. 2 (pgNumType в sectPr)
    with zipfile.ZipFile(body_docx) as z:
        doc_xml = z.read('word/document.xml').decode('utf-8')
    if 'w:pgNumType' not in doc_xml or 'w:start="2"' not in doc_xml:
        problems.append('в теле нет pgNumType start=2 - нумерация не со 2-й')

    # номер и тема работы - из front-matter md
    work_no, theme = read_lab_no(md)
    if work_no is None:
        problems.append(f'в {md} нет front-matter LAB_NO: N «Тема»')
        return finish(None, problems, out_pdf, [])
    if not os.path.exists(TITUL_SRC):
        problems.append(f'нет эталона титульника {TITUL_SRC}')
        return finish(None, problems, out_pdf, [])

    tmp_dir = tempfile.mkdtemp(prefix='pr_title_')
    try:
        # титульник: копия эталона + подстановка «№N «Тема»» -> soffice -> pdf
        tmp_odt = os.path.join(tmp_dir, 'титульник_tmp.odt')
        try:
            make_title_odt(tmp_odt, work_no, theme)
        except ValueError as e:
            problems.append(str(e))
            return finish(tmp_dir, problems, out_pdf, [])
        code, _, err = sh(['soffice', '--headless', '--convert-to', 'pdf',
                           '--outdir', tmp_dir, tmp_odt])
        title_pdf = tmp_odt[:-4] + '.pdf'
        if code or not os.path.exists(title_pdf):
            problems.append(f'soffice не собрал титульник: {err.strip()[-200:]}')
            return finish(tmp_dir, problems, out_pdf, [])

        # pdf тела - туда же, во временный каталог
        code, _, err = sh(['soffice', '--headless', '--convert-to', 'pdf',
                           '--outdir', tmp_dir, body_docx])
        body_pdf = os.path.join(tmp_dir, os.path.basename(body_docx)[:-5]
                                + '.pdf')
        if code or not os.path.exists(body_pdf):
            problems.append(f'soffice не собрал pdf тела: {err.strip()[-200:]}')
            return finish(tmp_dir, problems, out_pdf, [])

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
        expect_no = f'№{work_no}'
        if 'ОТЧЕТ' not in p1.upper():
            problems.append('стр. 1 не похожа на титульник (нет «ОТЧЕТ»)')
        if EXPECT_TITLE not in norm(p1):
            problems.append(f'на титуле нет «{EXPECT_TITLE}»')
        if norm(expect_no) not in norm(p1):
            problems.append(f'на титуле нет «{expect_no}»')
        if norm(theme) not in norm(p1):
            problems.append(f'на титуле нет темы «{theme}»')
        if CITY_MARKER not in p1:
            problems.append(f'на титуле нет «{CITY_MARKER}» '
                            '(footer эталона потерян)')
        if 'Цель работы' not in p2:
            problems.append('стр. 2 не содержит «Цель работы»')
        if 'Вывод' not in body_text:
            problems.append('в теле нет раздела «Вывод»')
        merged.save(out_pdf)
        n_pages = len(merged)
        title.close()
        body.close()
        merged.close()
        return finish(tmp_dir, problems, out_pdf,
                      [f'{n_pages} стр.', 'титульник из odt-эталона: '
                       f'«№{work_no}», тема отдельной строкой'])
    except BaseException:
        finish(tmp_dir, [], out_pdf, [])
        raise


if __name__ == '__main__':
    sys.exit(main())
