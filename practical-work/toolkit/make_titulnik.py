#!/usr/bin/env python3
"""make_titulnik.py - ручной титульник ЛБ из первого листа исходного docx.

Зафиксированный воркфлоу (ЛБ1-4, Селиванов -> Калаганский):

  1. копия исходного docx во временный каталог с заменой выполняющего
     в word/document.xml: zip переписывается целиком из исходника
     (правка в распакованном виде теряет остальную структуру); фамилия в
     исходниках лежит одним run - замена строки в <w:t> сохраняет
     форматирование (Times New Roman, размер);
  2. soffice --headless --convert-to pdf (одной пачкой);
  3. из конвертированного PDF берётся стр. 1 -> work/ЛБ<N>/титульник.pdf:
     ручной файл, build_pdf.py берёт его с приоритетом над рендером
     --title-only из md;
  4. проверки текста стр. 1: новый выполняющий присутствует, старый
     отсутствует, «ОТЧЕТ» и номер работы на месте.

Запуск (pymupdf - в venv tpu-doc-template):
    ~/.agents/skills/tpu-doc-template/.venv/bin/python \\
        work/scripts/make_titulnik.py [--labs 1 2 3 4]

Критерий - exit 0; имена и паттерны источников/выходов переопределяются
флагами (см. argparse). Обобщённый рецепт с граблями:
скилл tpu-lab-report, references/titlepage-from-original-docx.md.
"""
import argparse
import os
import subprocess
import sys
import tempfile
import zipfile

import fitz  # pymupdf, venv tpu-doc-template

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__))))

SRC_PATTERN = 'Lb_{n}_Selivanovna_1vm61.docx'
OUT_PATTERN = os.path.join('work', 'ЛБ{n}', 'титульник.pdf')
OLD_NAME = 'Селиванов Н.А.'
NEW_NAME = 'Калаганский М.С.'
DOC_XML = 'word/document.xml'


def sh(cmd):
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode:
        raise RuntimeError(f"{' '.join(cmd)} -> exit {r.returncode}: "
                           f"{r.stderr.strip()[:300]}")
    return r


def make_docx_copy(src, dst, old, new):
    """Копия docx с заменой текста в word/document.xml.

    Возвращает (сколько замен сделано, сколько старого осталось):
    остаток старого > 0 означает, что текст разбит по нескольким run -
    скрипт это пометит как проблему, лить замену через XML-склейку нельзя.
    """
    with zipfile.ZipFile(src) as zin, \
            zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == DOC_XML:
                data = data.replace(old.encode('utf-8'), new.encode('utf-8'))
            zout.writestr(item, data)
    with zipfile.ZipFile(dst) as z:
        xml = z.read(DOC_XML).decode('utf-8')
    return xml.count(new), xml.count(old)


def extract_first_page(pdf, out):
    src_doc = fitz.open(pdf)
    single = fitz.open()
    single.insert_pdf(src_doc, from_page=0, to_page=0)
    text = src_doc[0].get_text()
    src_doc.close()
    os.makedirs(os.path.dirname(out), exist_ok=True)
    single.save(out)
    single.close()
    return text


def main():
    ap = argparse.ArgumentParser(
        description='Ручной титульник ЛБ из первого листа исходного docx')
    ap.add_argument('--labs', nargs='+', type=int, default=[1, 2, 3, 4],
                    help='номера лаб (по умолчанию 1 2 3 4)')
    ap.add_argument('--src-dir', default=ROOT,
                    help='каталог с исходными docx (по умолчанию корень)')
    ap.add_argument('--src-pattern', default=SRC_PATTERN,
                    help="паттерн с {n}: 'Lb_{n}_Selivanovna_1vm61.docx'")
    ap.add_argument('--old', default=OLD_NAME,
                    help='текст в титульнике, который заменяется')
    ap.add_argument('--new', default=NEW_NAME, help='замена')
    ap.add_argument('--out-pattern', default=OUT_PATTERN,
                    help='паттерн выхода с {n}, относительно ROOT')
    ap.add_argument('--keep-tmp', action='store_true',
                    help='не удалять временные docx/pdf')
    args = ap.parse_args()

    tmp = tempfile.mkdtemp(prefix='titulniki_')
    failures = []
    try:
        made = []
        for n in args.labs:
            src = os.path.join(args.src_dir, args.src_pattern.format(n=n))
            if not os.path.isfile(src):
                failures.append(f'ЛБ{n}: нет исходника {src}')
                continue
            dst = os.path.join(tmp, f'title_lb{n}.docx')
            hits_new, hits_old = make_docx_copy(src, dst, args.old, args.new)
            if hits_old:
                failures.append(
                    f'ЛБ{n}: в document.xml осталось {hits_old} вхождений '
                    f'«{args.old}» - фамилия разбита по нескольким run, '
                    'менять руками в XML')
            made.append((n, dst, hits_new))

        if made:
            sh(['soffice', '--headless', '--convert-to', 'pdf',
                '--outdir', tmp] + [d for _, d, _ in made])

        for n, _, _ in made:
            pdf = os.path.join(tmp, f'title_lb{n}.pdf')
            out = os.path.join(ROOT, args.out_pattern.format(n=n))
            text = extract_first_page(pdf, out)
            checks = {
                f'«{args.new}» на стр. 1': args.new in text,
                f'«{args.old}» отсутствует': args.old not in text,
                '«ОТЧЕТ» на стр. 1': 'ОТЧЕТ' in text,
                f'номер работы №{n}': f'№{n}' in text.replace(' ', ''),
            }
            bad = [k for k, ok in checks.items() if not ok]
            if bad:
                failures.append(f'ЛБ{n}: проверки не прошли: {bad}')
            status = 'OK' if not bad else f'ПРОБЛЕМЫ: {bad}'
            print(f'ЛБ{n}: {out} - {status}')

        if not made and not failures:
            failures.append('ни один исходник не обработан')
    finally:
        if args.keep_tmp:
            print(f'временные файлы: {tmp}')
        else:
            subprocess.run(['rm', '-rf', tmp])

    if failures:
        print('\nОШИБКИ:')
        for f in failures:
            print(f'  - {f}')
        return 1
    print('\nвсе титульники собраны')
    return 0


if __name__ == '__main__':
    sys.exit(main())
