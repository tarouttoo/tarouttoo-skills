#!/usr/bin/env python3
"""Проверка уникальности: пересечение текстовых связок черновика с исходником.
Использование: check_unique.py draft.md original_text.txt
Находит общие последовательности из 3+ слов (после нормализации и выкидывания
стоп-чисел/единиц). Разрешённые совпадения: числа с единицами, обозначения,
цель/задачи — отфильтровываются эвристикой, остаток выводится списком.
Exit 0 — чисто (или только разрешённое), 1 — есть подозрительные совпадения.
"""
import re
import sys

# слова-разрешёнки: термины, единицы, приборы, предлоги-связки в терминах
WHITELIST = {
    'сварки', 'сварка', 'сварочном', 'сварочного', 'дуговой', 'дуговая',
    'электрода', 'электрод', 'электродов', 'металла', 'металл', 'шва', 'шов',
    'таблице', 'таблица', 'рисунке', 'рисунок', 'формуле', 'формула',
    'стали', 'сталь', 'проволока', 'проволоки', 'флюс', 'флюса',
    'г/(а·ч)', 'кг/ч', 'дж/см', 'вт', 'а', 'в', 'с', 'мм', 'см', 'г', 'кг',
    'мин', 'мпа', 'дж/см²', '%', '°c',
}

TOK = re.compile(r'[а-яёa-z0-9]+(?:[.,][0-9]+)?', re.IGNORECASE)


def norm_tokens(text):
    toks = []
    for m in TOK.finditer(text.lower().replace('ё', 'е')):
        t = m.group(0)
        # числа (включая десятичные) — разрешённый слой, не считаем
        if re.fullmatch(r'\d+(?:[.,]\d+)?', t):
            continue
        toks.append(t)
    return toks


def shingles(toks, n):
    return set(tuple(toks[i:i + n]) for i in range(len(toks) - n + 1))


def main(draft_path, orig_path):
    draft = open(draft_path, encoding='utf-8').read()
    orig = open(orig_path, encoding='utf-8').read()
    d = norm_tokens(draft)
    o = norm_tokens(orig)
    n = 3
    o_sh = shingles(o, n)
    hits = []
    for i in range(len(d) - n + 1):
        sh = tuple(d[i:i + n])
        if sh in o_sh:
            hits.append((i, sh))
    # склеиваем соседние совпадения в более длинные связки
    runs = []
    used = set()
    for i, sh in sorted(hits):
        if i in used:
            # продолжение предыдущей связки
            if runs and i == runs[-1][1]:
                runs[-1] = (runs[-1][0], i + n, runs[-1][2])
                continue
        runs.append((i, i + n, sh))
        used.add(i)
    # фильтр: связки, где все знаменательные слова из разрешёнки/служебные
    STOP = {'и', 'в', 'на', 'по', 'для', 'с', 'от', 'до', 'при', 'из', 'что',
            'которые', 'который', 'это', 'как', 'не', 'то', 'же', 'бы', 'об',
            'о', 'за', 'их', 'его', 'ее', 'её', 'так', 'также', 'или', 'у'}
    out = []
    for start, end, sh in runs:
        words = d[start:end]
        contentful = [w for w in words if w not in STOP and w not in WHITELIST]
        # связка значима, если >=2 содержательных слова вне разрешёнки
        if len(contentful) >= 2 and len(set(contentful)) >= 2:
            out.append(' '.join(words))
    if not out:
        print('Уникальность: чисто (только разрешённые совпадения)')
        return 0
    seen = set()
    print('Подозрительные совпадения с исходником (%d):' % len(out))
    for s in out:
        if s not in seen:
            print('  -', s)
            seen.add(s)
    return 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1], sys.argv[2]))
