#!/usr/bin/env python3
"""Жанровый гейт docx учебного отчёта (ПР/ЛБ) - тонкий adapter.

Использование:
  docx_check.py ОТЧЁТ.docx [--no-page-breaks]

  --no-page-breaks  режим ЛБ/ПР: включённый pageBreakBefore - нарушение.
                    Проверяется эффективный разрыв: прямой prop абзаца
                    перебивает стиль (у ПР1 разрыв жил в стиле Heading 1,
                    а styles.manage его не показывал). Без флага проверка
                    пропускается (ВКР: разрывы у H1 нужны).

Гейт: exit 0 - ноль нарушений, exit 1 - есть нарушения, 2 - ошибка запуска
(в т.ч. не найден tpu_rules - единственный дом правил, копий не держим).

Роль adapter'а: весь OOXML-слой - stdlib zipfile+ET (без python-docx и
venv - реальное условие практикума), все правила - tpu_rules.py. Этот
скрипт только извлекает факты (тексты частей, стили, абзацы, заголовки,
формулы, подписи) и зовёт общие правила; полная версия того же чек-листа
на python-docx - validate_docx.py tpu-doc-template.

Проверки (правила общие с validate_docx, дом tpu_rules.py):
- text_findings: остатки плейсхолдеров формул EQ<цифры>/SUB<цифры>;
  allow-маркеры <!-- allow:NN -->, утёкшие из .md;
- caption_text_findings / caption_order_findings: разделитель подписи -
  строго en dash; в ПР/ЛБ сквозная нумерация «N – …» без точки, 1..K по
  каждому типу; дубли;
- page_break_findings: эффективный pageBreakBefore (с --no-page-breaks);
- khod_boundary_findings: граница нумерации «Ход работы» - до него все H1
  без номера и без H2/H3, после - нумерованные (кроме «Вывод»);
- formula_number_findings: сквозные номера «(N)» у правого края, (N.M) -
  нарушение, последовательность 1..K.
"""
import os
import sys
import zipfile
from xml.etree import ElementTree as ET

# Правила - один дом tpu_rules.py в соседнем скилле tpu-doc-template:
# копий не держим (правило «копий нет, только import»). Скиллы стоят
# symlink'ами рядом и в репо, и в ~/.agents/skills - шаг «../..» стабилен.
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'tpu-doc-template', 'scripts'))
try:
    from tpu_rules import (CAPTION_MAX_LEN, CAPTION_PREFIX_RE,
                           HEADING_NAME_LEVELS, TEXT_PARTS_RE,
                           caption_order_findings, caption_text_findings,
                           formula_number_findings, khod_boundary_findings,
                           onoff, page_break_findings, text_findings)
except ImportError as e:
    print(f'docx_check: не найти tpu_rules (ожидался соседний скилл '
          f'tpu-doc-template/scripts/tpu_rules.py): {e}', file=sys.stderr)
    sys.exit(2)

W_NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
M_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'


def load_styles(zf):
    """styleId -> {name, pbb (True/False/None), basedOn} для стилей абзацев."""
    styles = {}
    try:
        root = ET.fromstring(zf.read("word/styles.xml"))
    except KeyError:
        return styles
    for st in root.iter(W_NS + "style"):
        if st.get(W_NS + "type") != "paragraph":
            continue
        name_el = st.find(W_NS + "name")
        based_el = st.find(W_NS + "basedOn")
        pbb_el = st.find(W_NS + "pPr/" + W_NS + "pageBreakBefore")
        styles[st.get(W_NS + "styleId")] = {
            "name": name_el.get(W_NS + "val", "") if name_el is not None else "",
            "pbb": onoff(pbb_el.get(W_NS + "val"))
            if pbb_el is not None else None,
            "basedOn": based_el.get(W_NS + "val")
            if based_el is not None else None,
        }
    return styles


def para_facts(p, styles):
    """(styleId, прямой pageBreakBefore, numId, текст) абзаца."""
    ppr = p.find(W_NS + "pPr")
    style, direct, num = None, None, None
    if ppr is not None:
        ps = ppr.find(W_NS + "pStyle")
        if ps is not None:
            style = ps.get(W_NS + "val")
        pb = ppr.find(W_NS + "pageBreakBefore")
        if pb is not None:
            direct = onoff(pb.get(W_NS + "val"))
        nm = ppr.find(W_NS + "numPr/" + W_NS + "numId")
        if nm is not None:
            num = nm.get(W_NS + "val")
    text = "".join(t.text or "" for t in p.iter(W_NS + "t"))
    return style, direct, num, text


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("-")]
    no_pb = "--no-page-breaks" in argv
    if len(args) != 1:
        print(__doc__)
        return 2
    path = args[0]
    try:
        zf = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as e:
        print(f"docx_check: не открыть {path}: {e}")
        return 2

    styles = load_styles(zf)
    violations = []

    # Текст всех частей: плейсхолдеры формул и allow-маркеры (общее правило)
    parts = []
    for name in sorted(zf.namelist()):
        if not TEXT_PARTS_RE.fullmatch(name):
            continue
        full = "".join(t.text or ""
                       for t in ET.fromstring(zf.read(name)).iter(W_NS + "t"))
        parts.append((name, full))
    for kind, name, frag in text_findings(parts):
        violations.append(f"[{kind}] {name}: {frag}")

    # Один обход document.xml: факты для подписей, разрывов, заголовков, формул
    root = ET.fromstring(zf.read("word/document.xml"))
    caption_records = []
    para_records = []
    heading_records = []
    math_texts = []
    for p in root.iter(W_NS + "p"):
        style, direct, num, text = para_facts(p, styles)
        para_records.append((style, direct, text))
        sname = styles.get(style, {}).get("name") or ""
        lvl = HEADING_NAME_LEVELS.get(sname.lower())
        if lvl:
            heading_records.append((lvl, num, text))
        if p.find(".//" + M_NS + "oMath") is not None:
            math_texts.append(text)
        m = CAPTION_PREFIX_RE.match(text)
        if not m or len(text.strip()) > CAPTION_MAX_LEN:
            continue
        for finding in caption_text_findings(text, pr=True):
            violations.append(f"[подписи] {finding}")
        num_str = m.group(2)
        if "." not in num_str:
            # сквозной номер: в порядок; N.M - уже нарушение выше
            caption_records.append((m.group(1), 1, int(num_str)))
    for finding in caption_order_findings(caption_records, pr=True):
        violations.append(f"[подписи] {finding}")

    if no_pb:
        for finding in page_break_findings(styles, para_records):
            violations.append(f"[page-breaks] {finding}")

    for finding in khod_boundary_findings(heading_records):
        violations.append(f"[заголовки] {finding}")

    for is_err, msg in formula_number_findings(math_texts, pr=True):
        if is_err:
            violations.append(f"[формулы] {msg}")

    print(f"docx_check {path}: {len(violations)} нарушен.")
    for v in violations:
        print("  " + v)
    if not violations:
        print("гейт пройден: чисто.")
    return 1 if violations else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
