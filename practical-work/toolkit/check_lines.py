#!/usr/bin/env python3
"""Анализ строк draft.md против original_text.txt.

Строит 3-граммы исходника, для каждой строки черновика ищет максимальные
связки подряд идущих слов, все 3-граммы которых есть в исходнике.
Связка из 5+ слов (3+ перекрывающихся 3-грамм) в прозаическом слое — мишень.

Разрешённый слой (не считается мишенью):
  - front-matter (--- ... ---)
  - заголовки раздела «Цель работы»/«Задачи» (до следующего H1) — дословный слой
  - строки-подписи: начинаются с «Рисунок N.M –» / «Таблица N.M –»
  - строки таблиц (| ...)
  - формулы ($$)
  - «где»-пояснения (строка после формулы, начинается с «где» / «здесь» / содержит « – »
    и начинается с одиночного обозначения) — эвристика: строка начинается с «где»
  - H1/H2/H3 заголовки (шаблонные)
Выход: мишени (файл, строка, связка, длина) + счёт по строкам с >=2 хитами.
"""
import re
import sys
from pathlib import Path

WORD = re.compile(r"[0-9a-zа-яё]+(?:[-][0-9a-zа-яё]+)?")


def toks(s: str) -> list[str]:
    return WORD.findall(s.lower())


def ngrams(t: list[str], n: int = 3) -> set[tuple[str, ...]]:
    return {tuple(t[i:i + n]) for i in range(len(t) - n + 1)}


def main() -> int:
    draft = Path(sys.argv[1])
    orig = Path(sys.argv[2])
    src = ngrams(toks(orig.read_text(encoding="utf-8")))
    lines = draft.read_text(encoding="utf-8").splitlines()

    in_front = False
    front_done = False
    in_goal = False
    targets: list[tuple[int, str, list[str]]] = []
    hit_lines = 0

    for i, line in enumerate(lines, 1):
        s = line.strip()
        if not front_done:
            if s == "---":
                if not in_front:
                    in_front = True
                else:
                    in_front = False
                    front_done = True
                continue
            if in_front:
                continue
        if s.startswith("#"):
            h = s.lstrip("#").strip().lower()
            in_goal = h in ("цель работы", "задачи")
            continue
        if s.startswith("!["):
            continue
        if s.startswith("|"):
            continue
        if s.startswith("$$"):
            continue
        if re.match(r"^(рисунок|таблица)\s+\d+[.\d]*\s*–", s.lower()):
            continue
        if s.lower().startswith(("где ", "здесь ")):
            continue
        if in_goal:
            continue
        t = toks(s)
        runs: list[list[str]] = []
        cur: list[str] = []
        for j in range(len(t) - 2):
            g = tuple(t[j:j + 3])
            if g in src:
                if not cur:
                    cur = list(t[j:j + 3])
                else:
                    cur.append(t[j + 2])
            else:
                if len(cur) >= 5:
                    runs.append(cur)
                cur = []
        if len(cur) >= 5:
            runs.append(cur)
        if runs:
            hit_lines += 1
            targets.append((i, s, [" ".join(r) for r in runs]))

    if not targets:
        print("OK: прозаических связок 5+ слов вне разрешённого слоя нет")
        return 0
    print(f"МИШЕНЕЙ: {len(targets)} строк с связками 5+ слов (строк с хитами: {hit_lines})")
    for i, s, runs in targets:
        print(f"\n[строка {i}] {s[:120]}")
        for r in runs:
            print(f"  связка ({len(toks(r))} слов): «{r}»")
    return 1


if __name__ == "__main__":
    sys.exit(main())
