#!/usr/bin/env python3
"""Доля слов по разделам md-отчёта с проверкой лимита объёма.

Кафедра ограничивает теорию третью отчёта; измерять по заголовкам -
единственный надёжный способ, на глаз литературные разделы всегда
недооцениваются. Разделы считаются по заголовкам 1-го уровня («# Название»,
как в диалекте tpu-doc-template); front-matter исключается.

Использование:
    section_share.py Отчет_ЛР1.md
    section_share.py report.md --limit 0.333 --match 'теоретич'

Код возврата 1, если совпавший раздел превысил лимит (гейт перед сборкой).
"""

import argparse
import re
import sys

HEAD = re.compile(r"(?m)^#\s+")
WORD = re.compile(r"\w+", re.UNICODE)


def split_sections(text):
    if text.startswith("---"):
        end = text.find("\n---", 3)
        if end != -1:
            text = text[end + 4:]
    parts = HEAD.split(text)
    out = []
    for part in parts[1:]:
        lines = part.split("\n", 1)
        name = lines[0].strip()
        body = lines[1] if len(lines) > 1 else ""
        out.append((name, body))
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path", help="markdown report to measure")
    ap.add_argument("--limit", type=float, default=1.0 / 3.0,
                    help="max share for matched sections (default 1/3)")
    ap.add_argument("--match", default="теоретич",
                    help="case-insensitive substring of limited sections")
    args = ap.parse_args(argv)

    with open(args.path, encoding="utf-8") as fh:
        text = fh.read()

    sections = split_sections(text)
    if not sections:
        print("no level-1 (# ) headings found - nothing to measure",
              file=sys.stderr)
        return 2

    counts = [(name, len(WORD.findall(body))) for name, body in sections]
    total = sum(n for _, n in counts) or 1

    over = []
    width = max(len(name) for name, _ in counts)
    print("%-*s  words   share" % (width, "section"))
    for name, n in counts:
        share = n / total
        flag = ""
        if args.match.lower() in name.lower():
            if share > args.limit:
                flag = "   <-- OVER %.0f%% LIMIT" % (args.limit * 100)
                over.append(name)
            else:
                flag = "   (limit %.0f%%)" % (args.limit * 100)
        print("%-*s  %5d  %6.1f%%%s" % (width, name, n, share * 100, flag))
    print("%-*s  %5d" % (width, "TOTAL", total))

    if over:
        print("\nFAIL: over the volume limit: " + "; ".join(over),
              file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
