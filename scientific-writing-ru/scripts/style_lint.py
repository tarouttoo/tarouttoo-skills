#!/usr/bin/env python3
"""Проверка русского научного текста на запрещённые обороты.

Использование:
    python3 style_lint.py <файл.md> [ещё файлы]

Код возврата 1 при жёстких нарушениях, 0 при чистом тексте.
Мягкие флаги и стилевые замечания печатаются, но код возврата не меняют.
"""

import re
import sys

EM_DASH = "\u2014"

# Жёсткие запреты: (название, регулярное выражение)
HARD_PATTERNS = [
    ("противопоставление: не только ... но и", r"не\s+только[^.!?]{0,80}?но\s+и"),
    ("противопоставление: это не ..., это ...", r"это\s+не\s[^.!?]{0,80}?,\s*это\s"),
    ("противопоставление: не ..., а ...", r"\bне\s+[^.,;:!?]{1,60},\s*а\s+"),
    ("противопоставление: не столько ... сколько", r"не\s+столько[^.!?]{0,80}?сколько"),
    ("противопоставление: дело не в ..., дело в ...", r"дело\s+не\s+в\b"),
    ("связка: однако при этом", r"(однако|но)\s+при\s+этом"),
    ("длинное тире", EM_DASH),
    ("вводная связка", r"(следует|стоит|необходимо|важно)\s+(отметить|подчеркнуть)"),
    ("вводная связка: нельзя не отметить", r"нельзя\s+не\s+(отметить|сказать)"),
    ("пустой зачин", r"(в\s+современном\s+мире|на\s+сегодняшний\s+день|в\s+наши\s+дни|в\s+условиях\s+современности)"),
    ("оценка вместо факта", r"играет?\s+(важную|ключевую|значимую|огромную)\s+роль"),
    ("оценка вместо факта", r"являет(ся|ются)\s+неотъемлемой\s+частью"),
    ("апелляция к очевидности", r"(не\s+секрет,\s+что|очевидно,\s+что|каждый\s+знает)"),
    ("первое лицо", r"\b(я|мне|меня|мной)\b|на\s+мой\s+взгляд|по\s+моему\s+мнению|мне\s+кажется"),
    ("риторический вопрос", r"[^\s]\?\s*$"),
    ("восклицание", r"!"),
]

# Мягкие флаги: (название, регулярное выражение, допустимое число вхождений)
SOFT_PATTERNS = [
    ("канцелярит: данный", r"\bданн(ый|ая|ое|ые|ого|ой|ых|ым|ыми|ому)\b", 2),
    ("канцелярит: является", r"\bявля(ется|ются)\b", 2),
    ("канцелярит: представляет собой", r"представля(ет|ют)\s+собой", 1),
    ("канцелярит: осуществляется", r"\bосуществля(ется|ются)\b", 0),
    ("канцелярит: производится", r"\bпроизводи(тся|тся)\b", 0),
    ("канцелярит: в рамках", r"в\s+рамках", 1),
    ("оценочное прилагательное", r"\b(уникальн\w+|впечатляющ\w+|огромн\w+|колоссальн\w+|ключев\w+|комплексн\w+|эффективн\w+)\b", 1),
]

# Строки, где двоеточие законно: заголовки, таблицы, цитаты, списки, подписи
COLON_OK_START = ("#", "|", ">", "- ", "* ", "Таблица", "Рис.")
ENUM_AFTER_COLON = re.compile(r"(^|\s)([абвг]\)|\d\)|\d\.)", re.UNICODE)


def check(path):
    with open(path, encoding="utf-8") as handle:
        lines = handle.read().splitlines()

    # front-matter (--- key: value ---) не прозем: там двоеточия легальны
    body_lines = []
    in_front = False
    for index, line in enumerate(lines):
        if index == 0 and line.strip() == "---":
            in_front = True
            continue
        if in_front:
            if line.strip() == "---":
                in_front = False
            continue
        body_lines.append(line)

    hard = []
    soft = []
    counts = {}
    style = []

    for index, line in enumerate(body_lines):
        number = index + 1
        stripped = line.strip()

        for name, pattern in HARD_PATTERNS:
            for match in re.finditer(pattern, line, flags=re.IGNORECASE | re.UNICODE):
                hard.append((number, name, match.group(0)[:70].strip()))

        for name, pattern, allowed in SOFT_PATTERNS:
            hits = re.findall(pattern, line, flags=re.IGNORECASE | re.UNICODE)
            if hits:
                counts[name] = counts.get(name, 0) + len(hits)
                soft.append((number, name, stripped[:70]))

        # Двоеточие в прозе: допустимо при перечислении (в т.ч. на
        # следующей строке), в библиографии (нумерованные записи по ГОСТ)
        # и в md-синтаксисе
        if ":" in line and not stripped.startswith(COLON_OK_START) \
                and "___" not in line \
                and not re.match(r"^\d+[.)]\s", stripped):
            after = line.split(":", 1)[1]
            nxt = ""
            for row in body_lines[index + 1:]:
                if row.strip():
                    nxt = row.strip()
                    break
            if not ENUM_AFTER_COLON.search(after) \
                    and not re.match(r"^([а-яёa-z]|\d)[.)]\s", nxt):
                style.append((number, "двоеточие вне перечисления", stripped[:70]))

        # Выключная формула без ссылки: две и более ведущих пробелов, знак =,
        # нет десятичных чисел (десятичные означают расчёт, а не формулу)
        if re.match(r"^\s{2,}\S", line) and "=" in line and not re.search(r"\d,\d", line):
            window = [row for row in lines[max(0, index - 3):index] if row.strip()]
            if not any("формул" in row.lower() for row in window):
                style.append((number, "формула без ссылки", stripped[:70]))

    return hard, soft, counts, style


def main(argv):
    if len(argv) < 2:
        print("использование: style_lint.py <файл.md> [ещё файлы]", file=sys.stderr)
        return 2

    hard_total = 0
    for path in argv[1:]:
        hard, soft, counts, style = check(path)
        print(f"=== {path}")
        if hard:
            print(f"жёсткие нарушения: {len(hard)}")
            for number, name, fragment in hard:
                print(f"  строка {number}: {name} -> {fragment!r}")
            hard_total += len(hard)
        else:
            print("жёсткие нарушения: нет")

        allowed_map = {name: allowed for name, _, allowed in SOFT_PATTERNS}
        over = {name: value for name, value in counts.items() if value > allowed_map[name]}
        if soft:
            print(f"мягкие флаги: {len(soft)} (порог превышен: {len(over)})")
            for number, name, fragment in soft:
                mark = "ПРЕВЫШЕН" if name in over else "ок"
                print(f"  строка {number}: {name} [{mark}] -> {fragment!r}")
            if over:
                print("  всего по видам: " + ", ".join(f"{k}={v}" for k, v in over.items()))

        if style:
            print(f"стилевые замечания: {len(style)}")
            for number, name, fragment in style:
                print(f"  строка {number}: {name} -> {fragment!r}")
        print()

    return 1 if hard_total else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
