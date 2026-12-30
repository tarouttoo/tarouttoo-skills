#!/usr/bin/env python3
"""Факт-замок: все числа из facts.md присутствуют в черновике.
Использование: check_facts.py draft.md facts.md [extract.md]
Exit 0 — все числа на месте; 1 — есть потерянные.
Структурные числа черновика (номера разделов N.M в подписях, \\tag{N.M},
заголовки «Задачи» и т.п.) игнорируются проверкой «новых чисел», но
потерянные числа из базы — ошибка.
"""
import re
import sys

NUM = re.compile(r'\d+(?:[.,]\d+)?')


def structurally_ignorable(line):
    s = line.lstrip()
    return (s.startswith('#') or s.startswith('Таблица') or
            s.startswith('Рисунок') or '\\tag{' in s or
            s.startswith('|') and False)


def main(draft_path, facts_path):
    draft = open(draft_path, encoding='utf-8').read()
    draft_flat = re.sub(r'\s+', ' ', draft)
    facts = open(facts_path, encoding='utf-8').read()
    nums = []
    for line in facts.splitlines():
        m = re.match(r'- (\S+) —', line)
        if m:
            nums.append(m.group(1))
    lost = []
    for n in nums:
        # числа из базы ищем как подстроку (запятая сохраняется)
        if n not in draft_flat:
            lost.append(n)
    if lost:
        uniq = sorted(set(lost))
        print('Потеряны числа из факт-базы (%d из %d):' % (len(uniq), len(nums)))
        for n in uniq:
            print('  -', n)
        return 1
    print('Факт-замок: все %d чисел базы на месте' % len(nums))
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1], sys.argv[2]))
