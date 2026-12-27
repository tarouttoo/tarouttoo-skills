#!/usr/bin/env python3
"""Механический гейт docx учебного отчёта (ПР/ЛБ).

Использование:
  docx_check.py ОТЧЁТ.docx [--no-page-breaks]

  --no-page-breaks  режим ЛБ/ПР: включённый pageBreakBefore - нарушение.
                    Проверяется эффективный разрыв: прямой prop абзаца
                    перебивает стиль (у ПР1 разрыв жил в стиле Heading 1,
                    а styles.manage его не показывал). Без флага проверка
                    пропускается (ВКР: разрывы у H1 нужны).

Гейт: exit 0 - ноль нарушений, exit 1 - есть нарушения, 2 - ошибка запуска
(в т.ч. не найден tpu_rules - единственный дом правил, копий не держим).

Проверки:
- остатки плейсхолдеров формул EQ<цифры>/SUB<цифры> в тексте;
- маркеры жанровых исключений <!-- allow:NN -->, утёкшие из .md в docx;
- эффективный pageBreakBefore (с --no-page-breaks);
- в подписях «Таблица/Рисунок/Листинг N …» разделитель - en dash «–»
  (не дефис «-», не em dash «—», не пропуск);
- нумерация сквозная и по порядку: подписи «N – …» (без точки, не N.M)
  по каждому типу и номера формул «(N)» у правого края;
- граница нумерации «Ход работы»: до него все H1 без номера и без H2/H3,
  после - нумерованные H1 (кроме «Вывод» - он без номера).
"""
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

# Правила - один дом tpu_rules.py в соседнем скилле tpu-doc-template:
# копий не держим (правило «копий нет, только import»). Скиллы стоят
# symlink'ами рядом и в репо, и в ~/.agents/skills - шаг «../..» стабилен.
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'tpu-doc-template', 'scripts'))
try:
    from tpu_rules import (ALLOW_MARKER_RE, CAPTION_MAX_LEN,
                           CAPTION_PREFIX_RE, M_NS, PLACEHOLDER_RE,
                           TEXT_PARTS_RE, W_NS)
except ImportError as e:
    print(f'docx_check: не найти tpu_rules (ожидался соседний скилл '
          f'tpu-doc-template/scripts/tpu_rules.py): {e}', file=sys.stderr)
    sys.exit(2)

W = "{" + W_NS + "}"
M = "{" + M_NS + "}"


def onoff(el):
    """w:pageBreakBefore: без val или val=true/1 -> True; val=false/0/off -> False."""
    val = el.get(W + "val")
    if val is None:
        return True
    return val.strip().lower() not in ("false", "0", "off")


def load_styles(zf):
    """styleId -> {name, pbb (True/False/None), basedOn} для стилей абзацев."""
    styles = {}
    try:
        root = ET.fromstring(zf.read("word/styles.xml"))
    except KeyError:
        return styles
    for st in root.iter(W + "style"):
        if st.get(W + "type") != "paragraph":
            continue
        name_el = st.find(W + "name")
        based_el = st.find(W + "basedOn")
        pbb_el = st.find(W + "pPr/" + W + "pageBreakBefore")
        styles[st.get(W + "styleId")] = {
            "name": name_el.get(W + "val", "") if name_el is not None else "",
            "pbb": onoff(pbb_el) if pbb_el is not None else None,
            "basedOn": based_el.get(W + "val") if based_el is not None else None,
        }
    return styles


def style_pbb(styles, sid):
    """Эффективный pageBreakBefore стиля по цепочке basedOn; None -> выключен."""
    seen = set()
    while sid and sid in styles and sid not in seen:
        seen.add(sid)
        s = styles[sid]
        if s["pbb"] is not None:
            return s["pbb"]
        sid = s["basedOn"]
    return False


def paragraphs(zf):
    """(styleId, прямой pageBreakBefore, numId абзаца, текст) по document.xml."""
    root = ET.fromstring(zf.read("word/document.xml"))
    for p in root.iter(W + "p"):
        ppr = p.find(W + "pPr")
        style, pbb, num = None, None, None
        if ppr is not None:
            ps = ppr.find(W + "pStyle")
            if ps is not None:
                style = ps.get(W + "val")
            pb = ppr.find(W + "pageBreakBefore")
            if pb is not None:
                pbb = onoff(pb)
            nm = ppr.find(W + "numPr/" + W + "numId")
            if nm is not None:
                num = nm.get(W + "val")
        text = "".join(t.text or "" for t in p.iter(W + "t"))
        yield style, pbb, num, text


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

    # Текст всех частей: плейсхолдеры и allow-маркеры
    for name in sorted(zf.namelist()):
        if not TEXT_PARTS_RE.fullmatch(name):
            continue
        root = ET.fromstring(zf.read(name))
        full = "".join(t.text or "" for t in root.iter(W + "t"))
        for m in PLACEHOLDER_RE.finditer(full):
            violations.append(f"[плейсхолдеры] {name}: остался {m.group(0)}")
        for m in ALLOW_MARKER_RE.finditer(full):
            violations.append(f"[маркеры] {name}: allow-маркер из .md: {m.group(0)!r}")

    # Подписи, pageBreakBefore, граница нумерации: по абзацам document.xml
    caption_nums = {}
    paras = []
    for style, pbb, num, text in paragraphs(zf):
        paras.append((styles.get(style, {}).get("name") or "", num, text))
        m = CAPTION_PREFIX_RE.match(text)
        if m and len(text.strip()) <= CAPTION_MAX_LEN:
            rest = text[m.end():].lstrip()
            if not rest:
                violations.append(f"[подписи] {m.group(1)} {m.group(2)}: нет разделителя после номера")
            elif rest[0] != "–":
                violations.append(
                    f"[подписи] {m.group(1)} {m.group(2)}: разделитель {rest[0]!r} вместо en dash «–» "
                    f"| {text.strip()[:60]!r}")
            if "." in m.group(2):
                violations.append(
                    f"[подписи] {m.group(1)} {m.group(2)}: в ПР/ЛБ нумерация сквозная - "
                    f"«{m.group(1)} N – …» без точки и без номера раздела")
            else:
                caption_nums.setdefault(m.group(1), []).append(int(m.group(2)))
        if no_pb:
            eff = pbb if pbb is not None else style_pbb(styles, style)
            if eff:
                sname = styles.get(style, {}).get("name") or style or "Normal"
                violations.append(
                    f"[page-breaks] абзац стиля {sname} ({text.strip()[:40]!r}): pageBreakBefore включён")

    # Сквозная нумерация подписей: 1, 2, 3... по каждому типу объекта
    for word, nums in sorted(caption_nums.items()):
        if nums != list(range(1, len(nums) + 1)):
            violations.append(
                f"[подписи] {word}: сквозная нумерация не по порядку: {nums}")

    # Граница нумерации: «Ход работы» - последний ненумерованный H1
    khod = next((i for i, (sname, _num, text) in enumerate(paras)
                 if sname.lower() == "heading 1" and text.strip() == "Ход работы"),
                None)
    if khod is None:
        violations.append(
            "[заголовки] нет H1 «Ход работы» - границы нумерации нет")
    else:
        for sname, num, text in paras[:khod]:
            t = text.strip()
            if sname.lower() == "heading 1" and num not in ("0",):
                violations.append(
                    f"[заголовки] H1 до «Ход работы» должен быть без номера: {t[:40]!r}")
            if sname.lower() in ("heading 2", "heading 3"):
                violations.append(
                    f"[заголовки] H2/H3 в ненумерованной части (до «Ход работы»): {t[:40]!r}")
        for sname, num, text in paras[khod + 1:]:
            t = text.strip()
            if sname.lower() != "heading 1":
                continue
            if t == "Вывод":
                if num not in ("0",):
                    violations.append(
                        "[заголовки] «Вывод» должен быть без номера (numId 0)")
            elif num == "0":
                violations.append(
                    f"[заголовки] H1 после «Ход работы» без номера: {t[:40]!r}")

    # Формулы: сквозные номера (N) у правого края, по порядку 1..K
    fnums = []
    for p in ET.fromstring(zf.read("word/document.xml")).iter(W + "p"):
        if p.find(".//" + M + "oMath") is None:
            continue
        text = "".join(t.text or "" for t in p.iter(W + "t"))
        mnum = re.search(r"\((\d+)\)\s*$", text)
        if mnum:
            fnums.append(int(mnum.group(1)))
        elif re.search(r"\(\d+\.\d+\)\s*$", text):
            violations.append(
                f"[формулы] номер N.M вместо сквозного N: ...{text.strip()[-14:]!r}")
    if fnums and fnums != list(range(1, len(fnums) + 1)):
        violations.append(
            f"[формулы] сквозная нумерация не по порядку: {fnums}")

    print(f"docx_check {path}: {len(violations)} нарушен.")
    for v in violations:
        print("  " + v)
    if not violations:
        print("гейт пройден: чисто.")
    return 1 if violations else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
