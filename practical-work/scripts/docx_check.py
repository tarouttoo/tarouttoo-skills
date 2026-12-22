#!/usr/bin/env python3
"""Механический гейт docx учебного отчёта (ПР/ЛБ).

Использование:
  docx_check.py ОТЧЁТ.docx [--no-page-breaks]

  --no-page-breaks  режим ЛБ/ПР: включённый pageBreakBefore - нарушение.
                    Проверяется эффективный разрыв: прямой prop абзаца
                    перебивает стиль (у ПР1 разрыв жил в стиле Heading 1,
                    а styles.manage его не показывал). Без флага проверка
                    пропускается (ВКР: разрывы у H1 нужны).

Гейт: exit 0 - ноль нарушений, exit 1 - есть нарушения, 2 - ошибка запуска.

Проверки:
- остатки плейсхолдеров формул EQ<цифры>/SUB<цифры> в тексте;
- маркеры жанровых исключений <!-- allow:NN -->, утёкшие из .md в docx;
- эффективный pageBreakBefore (с --no-page-breaks);
- в подписях «Таблица/Рисунок/Листинг N.M …» разделитель - en dash «–»
  (не дефис «-», не em dash «—», не пропуск).
"""
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TEXT_PARTS = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml")
# Без хвостовой границы: в джойне текстов EQ99 склеивается с кириллицей следующего
# абзаца (EQ99Цель), а \b её не пропускает. Начальный guard отсекает PREQ31 и т.п.
PLACEHOLDER = re.compile(r"(?<![A-Za-z])(?:EQ|SUB)\d+")
ALLOW_MARKER = re.compile(r"<!--\s*allow|allow:\d")
CAPTION = re.compile(r"^\s*(Таблица|Рисунок|Листинг)\s+(\d+(?:\.\d+)?)")
CAPTION_MAX_LEN = 140  # подпись коротка; защита от ссылок «Таблица 5.1 показывает…»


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
    """(styleId, прямой pageBreakBefore True/False/None, текст) по document.xml."""
    root = ET.fromstring(zf.read("word/document.xml"))
    for p in root.iter(W + "p"):
        ppr = p.find(W + "pPr")
        style, pbb = None, None
        if ppr is not None:
            ps = ppr.find(W + "pStyle")
            if ps is not None:
                style = ps.get(W + "val")
            pb = ppr.find(W + "pageBreakBefore")
            if pb is not None:
                pbb = onoff(pb)
        text = "".join(t.text or "" for t in p.iter(W + "t"))
        yield style, pbb, text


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
        if not TEXT_PARTS.fullmatch(name):
            continue
        root = ET.fromstring(zf.read(name))
        full = "".join(t.text or "" for t in root.iter(W + "t"))
        for m in PLACEHOLDER.finditer(full):
            violations.append(f"[плейсхолдеры] {name}: остался {m.group(0)}")
        for m in ALLOW_MARKER.finditer(full):
            violations.append(f"[маркеры] {name}: allow-маркер из .md: {m.group(0)!r}")

    # Подписи и pageBreakBefore: по абзацам document.xml
    for style, pbb, text in paragraphs(zf):
        m = CAPTION.match(text)
        if m and len(text.strip()) <= CAPTION_MAX_LEN:
            rest = text[m.end():].lstrip()
            if not rest:
                violations.append(f"[подписи] {m.group(1)} {m.group(2)}: нет разделителя после номера")
            elif rest[0] != "–":
                violations.append(
                    f"[подписи] {m.group(1)} {m.group(2)}: разделитель {rest[0]!r} вместо en dash «–» "
                    f"| {text.strip()[:60]!r}")
        if no_pb:
            eff = pbb if pbb is not None else style_pbb(styles, style)
            if eff:
                sname = styles.get(style, {}).get("name") or style or "Normal"
                violations.append(
                    f"[page-breaks] абзац стиля {sname} ({text.strip()[:40]!r}): pageBreakBefore включён")

    print(f"docx_check {path}: {len(violations)} нарушен.")
    for v in violations:
        print("  " + v)
    if not violations:
        print("гейт пройден: чисто.")
    return 1 if violations else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
