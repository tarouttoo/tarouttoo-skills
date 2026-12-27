#!/usr/bin/env python3
"""md2tpu_docx.py - конвертер Markdown -> .docx по шаблону ТПУ.

Собирает документ из template.docx скилла tpu-doc-template: титульник
(плейсхолдеры {{KEY}}) + тело по именованным стилям шаблона.

Использование:
    md2tpu_docx.py <input.md> <output.docx> [--pdf] [--title-profile путь] [--pr]
                   [--first-page-number N]

    --pr  режим практической/лабораторной работы: без титульного листа
          (титульник пользователь делает сам), разделы сплошным потоком
          (разрыв Heading 1 гасится в стиле), поля титульника не нужны.

    --first-page-number N  стартовый номер страницы тела (только с --pr;
          по умолчанию 1, поведение прежнее). При N>1 в sectPr добавляется
          <w:pgNumType w:start="N"/> - тело начинается со страницы N
          (приёмка спеки: тело нумеруется со стр. 2 после титульника).

Зависимости: python-docx. Окружение:
    uv venv .venv && uv pip install --python .venv/bin/python python-docx
    .venv/bin/python scripts/md2tpu_docx.py ...

Диалект md: references/dialect.md скилла tpu-doc-template.
Возвращает 0 при успехе; при ошибках печатает их списком и возвращает 1.
Правки после сборки - всегда в md; docx не редактируется руками.
"""
import os
import re
import shutil
import subprocess
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Inches, Twips

from lxml import etree

TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        '..', 'template.docx')

CENTER = WD_ALIGN_PARAGRAPH.CENTER
LEFT = WD_ALIGN_PARAGRAPH.LEFT

BULLET_NUM_ID = 90      # «–» (маркер, без счётчика - общий на документ)
NUM_ABSTRACT = 91       # «1)»
LETTER_ABSTRACT = 92    # «а)»
SOURCES_NUM_ID = 93     # «1.» списка использованных источников

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

EN_DASH = '\u2013'
EM_DASH = '\u2014'

errors = []
warnings = []


def err(msg):
    errors.append(msg)


def warn(msg):
    warnings.append(msg)


# ------------------------------------------------------------------ ввод
def parse_kv_block(lines):
    """Парсер 'key: value' для front-matter md и профиля титул.yaml."""
    fields = {}
    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        if ':' not in line:
            err(f'профиль титульника: строка без «:»: {line!r}')
            continue
        key, value = line.split(':', 1)
        fields[key.strip()] = value.strip()
    return fields


def read_md(path):
    with open(path, encoding='utf-8') as fh:
        text = fh.read()
    fields = {}
    if text.startswith('---'):
        end = text.find('\n---', 3)
        if end == -1:
            err('front-matter не закрыт (---)')
        else:
            fields = parse_kv_block(text[3:end].splitlines())
            text = text[end + 4:].lstrip('\n')
    # html-комментарии (в т.ч. <!-- allow:NN -->) в docx не переносятся
    text = re.sub(r'<!--.*?-->', '', text, flags=re.S)
    return text, fields


def load_title_profile(md_path, explicit):
    if explicit:
        paths = [explicit]
    else:
        paths = [os.path.join(os.path.dirname(os.path.abspath(md_path)),
                              'титул.yaml')]
    for p in paths:
        if os.path.exists(p):
            with open(p, encoding='utf-8') as fh:
                return parse_kv_block(fh.read().splitlines())
    return {}


# ------------------------------------------------------------------ md-парсер
# Блоки: ('h1'|'h1x'|'h1n'|'h2'|'h2n'|'h3'|'h3n', text) | ('p', text) |
#        ('bullets'|'num'|'let'|'sources', [items]) |
#        ('table', caption|None, rows) | ('img', alt, path) |
#        ('code', caption|None, [lines]) | ('formula', latex, tag|None)
def parse_md(text):
    lines = text.splitlines()
    blocks = []
    i, n = 0, len(lines)
    src_mode = False

    def flush(buf):
        if buf:
            blocks.append(('p', ' '.join(buf)))

    buf = []
    while i < n:
        stripped = lines[i].strip()

        if not stripped:
            flush(buf)
            buf = []
            i += 1
            continue

        m = re.match(r'^(#{1,3})\s+(.*)$', stripped)
        if m:
            flush(buf)
            buf = []
            level, title = len(m.group(1)), m.group(2).strip()
            nonum = title.endswith('{-}')
            if nonum:
                title = title[:-3].strip()
            kind = {1: 'h1', 2: 'h2', 3: 'h3'}[level]
            if nonum and kind in ('h1', 'h2', 'h3'):
                kind += 'n'  # маркер {-}: заголовок без автономера
            elif kind == 'h1' and title == title.upper() \
                    and re.search(r'[А-ЯЁ]', title):
                kind = 'h1x'
            if 'ИСТОЧНИК' in title:
                src_mode = kind in ('h1', 'h1x')
            elif kind in ('h1', 'h1x'):
                src_mode = False
            blocks.append((kind, title))
            i += 1
            continue

        if stripped.startswith('$$'):
            flush(buf)
            buf = []
            formula = stripped[2:]
            if formula.endswith('$$'):
                formula = formula[:-2]
            else:
                err(f'формула не закрыта $$: {stripped[:60]}')
            tag = None
            tm = re.search(r'\\tag\{([^}]+)\}', formula)
            if tm:
                tag = tm.group(1).strip()
                formula = formula[:tm.start()] + formula[tm.end():]
            blocks.append(('formula', formula.strip(), tag))
            i += 1
            continue

        if stripped.startswith('```'):
            flush(buf)
            buf = []
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith('```'):
                code_lines.append(lines[i])
                i += 1
            if i >= n:
                err('блок кода не закрыт ```')
            else:
                i += 1
            caption = None
            if blocks and blocks[-1][0] == 'p' \
                    and blocks[-1][1].startswith('Листинг'):
                caption = blocks.pop()[1]
            blocks.append(('code', caption, code_lines))
            continue

        mimg = re.match(r'^!\[([^\]]*)\]\(([^)]+)\)\s*$', stripped)
        if mimg:
            flush(buf)
            buf = []
            blocks.append(('img', mimg.group(1).strip(),
                           mimg.group(2).strip()))
            i += 1
            continue

        if stripped.startswith('|'):
            flush(buf)
            buf = []
            rows = []
            while i < n and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|')
                         .split('|')]
                if not all(re.fullmatch(r':?-{3,}:?', c) for c in cells):
                    rows.append(cells)
                i += 1
            caption = None
            if blocks and blocks[-1][0] == 'p' \
                    and blocks[-1][1].startswith('Таблица'):
                caption = blocks.pop()[1]
            blocks.append(('table', caption, rows))
            continue

        mb = re.match(r'^[-*]\s+(.*)$', stripped)
        mn = re.match(r'^(\d+)[.)]\s+(.*)$', stripped)
        ml = re.match(r'^([а-яёa-z])\)\s+(.*)$', stripped)
        if mb or mn or ml:
            flush(buf)
            buf = []
            kind = 'bullets' if mb else ('num' if mn else 'let')
            items = []
            while i < n:
                s = lines[i].strip()
                if kind == 'bullets':
                    m2 = re.match(r'^[-*]\s+(.*)$', s)
                elif kind == 'num':
                    m2 = re.match(r'^\d+[.)]\s+(.*)$', s)
                else:
                    m2 = re.match(r'^[а-яёa-z]\)\s+(.*)$', s)
                if not m2:
                    break
                items.append(m2.group(1))
                i += 1
            if kind == 'num' and src_mode:
                kind = 'sources'
            blocks.append((kind, items))
            continue

        buf.append(stripped)
        i += 1

    flush(buf)
    return blocks


# ------------------------------------------------------------------ OMML
GREEK = {'alpha': 'α', 'beta': 'β', 'gamma': 'γ', 'delta': 'δ',
         'Delta': 'Δ', 'epsilon': 'ε', 'varepsilon': 'ε', 'zeta': 'ζ',
         'eta': 'η', 'theta': 'θ', 'iota': 'ι', 'kappa': 'κ',
         'lambda': 'λ', 'Lambda': 'Λ', 'mu': 'μ', 'nu': 'ν', 'xi': 'ξ',
         'pi': 'π', 'Pi': 'Π', 'rho': 'ρ', 'sigma': 'σ', 'Sigma': 'Σ',
         'tau': 'τ', 'upsilon': 'υ', 'phi': 'φ', 'varphi': 'φ',
         'Phi': 'Φ', 'chi': 'χ', 'psi': 'ψ', 'omega': 'ω', 'Omega': 'Ω',
         'Gamma': 'Γ', 'Theta': 'Θ'}
OPS = {'cdot': '⋅', 'times': '×', 'pm': '±', 'mp': '∓', 'leq': '≤',
       'le': '≤', 'geq': '≥', 'ge': '≥', 'neq': '≠', 'ne': '≠',
       'approx': '≈', 'equiv': '≡', 'partial': '∂', 'infty': '∞',
       'to': '→', 'rightarrow': '→', 'leftarrow': '←', 'circ': '∘',
       'propto': '∝', 'perp': '⊥', 'angle': '∠', 'degree': '°',
       'ldots': '…', 'cdots': '⋯'}
FUNCS = {'sin': 'sin', 'cos': 'cos', 'tan': 'tg', 'tg': 'tg', 'ctg': 'ctg',
         'ln': 'ln', 'lg': 'lg', 'exp': 'exp', 'lim': 'lim', 'max': 'max',
         'min': 'min'}

# Нормализация пробелов вокруг бинарных операторов: node() эмиссирует
# голый символ, а единый одиночный пробел с каждой стороны обеспечивается
# схлопыванием пробелов источника — иначе между элементами формулы
# получается двойной отступ ('(D - S)  ⋅  S' вместо '(D - S) ⋅ S').
# Имена отсортированы по длине (leq раньше le), (?![a-zA-Z]) не даёт
# зацепить \left/\rightarrow; пробел после команды сохраняется — иначе
# парсер склеит имя с следующим словом ('\cdot b' → 'cdotb').
_OPS_NORM_RE = re.compile(
    r'[ \t]*\\(' + '|'.join(sorted(OPS, key=len, reverse=True))
    + r')(?![a-zA-Z])[ \t]*')


def esc(t):
    return (t.replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;'))


# Рендер OMML как у Word: Cambria Math на каждом run, ctrlPr со шрифтом
# и курсивом на структурах, кириллица прямым начертанием (ADR 0003).
MATH_RPR = ('<w:rPr><w:rFonts w:ascii="Cambria Math" '
            'w:hAnsi="Cambria Math"/></w:rPr>')
MATH_CTRLPR = ('<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" '
               'w:hAnsi="Cambria Math"/><w:i/></w:rPr></m:ctrlPr>')
UPRIGHT = '<m:rPr><m:nor/><m:sty m:val="p"/></m:rPr>'
FUNC_UPRIGHT = '<m:rPr><m:sty m:val="p"/></m:rPr>'
CYR = re.compile(r'[а-яА-ЯёЁ]')


class LatexParser:
    r"""Подмножество LaTeX -> OMML: \frac \sqrt ^ _ греческие, операторы."""

    def __init__(self, src):
        self.s = src
        self.i = 0

    def eof(self):
        return self.i >= len(self.s)

    def peek(self):
        return self.s[self.i] if self.i < len(self.s) else ''

    def take(self):
        c = self.s[self.i]
        self.i += 1
        return c

    def group(self):
        """Аргумент: {...} или один токен."""
        if self.peek() == '{':
            self.take()
            depth, out = 1, []
            while not self.eof() and depth:
                c = self.take()
                if c == '{':
                    depth += 1
                elif c == '}':
                    depth -= 1
                    if not depth:
                        break
                out.append(c)
            return ''.join(out)
        if self.peek() == '\\':
            return self.command()
        return self.take()

    def command(self):
        self.take()  # '\'
        name = ''
        while not self.eof() and self.peek().isalpha():
            name += self.take()
        if not name and not self.eof():
            return '\\' + self.take()
        return '\\' + name

    def parse_group(self, inner):
        r"""Содержимое {...} разбирается как полный LaTeX: индексы и степени
        внутри аргументов \frac/\sqrt - тоже структуры OMML, а не текст."""
        return LatexParser(inner).parse()

    def parse(self):
        self.s = _OPS_NORM_RE.sub(r' \\\1 ', self.s)
        out = []
        while not self.eof():
            c = self.peek()
            if c in '^_':
                tok = self.take()
                base = self.base_token(out)
                arg = self.parse_group(self.group())
                if tok == '^':
                    # ECMA-376: sSup = (sSupPr?, e, sup)
                    out.append(f'<m:sSup><m:sSupPr>{MATH_CTRLPR}</m:sSupPr>'
                               f'<m:e>{base}</m:e>'
                               f'<m:sup>{arg}</m:sup></m:sSup>')
                else:
                    # ECMA-376: sSub = (sSubPr?, e, sub)
                    out.append(f'<m:sSub><m:sSubPr>{MATH_CTRLPR}</m:sSubPr>'
                               f'<m:e>{base}</m:e>'
                               f'<m:sub>{arg}</m:sub></m:sSub>')
            elif c == '\\':
                out.append(self.node(self.command()))
            elif c in '{}':
                self.take()
            else:
                j = self.i
                while not self.eof() and self.peek() not in '^_\\{}':
                    self.take()
                # без literal-пробелов: Word сам расставляет математические
                # интервалы, пробелы из md дают двойной зазор (ADR 0003)
                out.append(self.run(''.join(self.s[j:self.i].split())))
        return ''.join(out)

    def base_token(self, out):
        """База ^/_ как в LaTeX - один предыдущий токен: у последнего run в
        base уходит только последний символ, остальной текст остаётся строкой
        («2 + 18^2» - это 2+18², «мм^2» - мм с надстрочной 2 у последней м).
        Структура (sSub, frac…) целиком становится базой, как один токен."""
        if not out:
            return '<m:r><m:t></m:t></m:r>'
        m = re.match(r'<m:r>(<m:rPr>.*?</m:rPr>)?(<w:rPr>.*?</w:rPr>)?'
                     r'<m:t xml:space="preserve">(.*)</m:t></m:r>',
                     out[-1], re.S)
        if not m or len(m.group(3)) <= 1:
            return out.pop()
        head, tail = m.group(3)[:-1], m.group(3)[-1]
        prs = (m.group(1) or '') + (m.group(2) or '')
        out[-1] = (f'<m:r>{prs}<m:t xml:space="preserve">{head}</m:t></m:r>')
        return f'<m:r>{prs}<m:t xml:space="preserve">{tail}</m:t></m:r>'

    @staticmethod
    def run(text, upright=''):
        if not text:
            return ''
        return (f'<m:r>{upright}{MATH_RPR}'
                f'<m:t xml:space="preserve">{esc(text)}</m:t></m:r>')

    def node(self, tok):
        if not tok:
            return ''
        if not tok.startswith('\\'):
            return self.run(tok)
        name = tok[1:]
        if name in GREEK:
            return self.run(GREEK[name])
        if name in OPS:
            return self.run(OPS[name])
        if name in ('frac', 'dfrac', 'tfrac'):
            num = self.parse_group(self.group())
            den = self.parse_group(self.group())
            return (f'<m:f><m:fPr>{MATH_CTRLPR}</m:fPr>'
                    f'<m:num>{num}</m:num><m:den>{den}</m:den></m:f>')
        if name == 'sqrt':
            arg = self.parse_group(self.group())
            return ('<m:rad><m:radPr><m:degHide m:val="1"/>' + MATH_CTRLPR
                    + '</m:radPr><m:deg/><m:e>' + arg + '</m:e></m:rad>')
        if name in ('vec', 'bar', 'hat', 'dot'):
            arg = self.parse_group(self.group())
            acc = {'vec': '\u20d7', 'bar': '\u0305', 'hat': '\u0302',
                   'dot': '\u0307'}[name]
            return ('<m:acc><m:accPr><m:chr m:val="' + acc + '"/>'
                    + MATH_CTRLPR + '</m:accPr>'
                    '<m:e>' + arg + '</m:e></m:acc>')
        if name in ('left', 'right'):
            if self.peek() and self.peek() != '\\':
                return self.run(self.take())
            return ''
        if name == 'text' or name == 'mathrm':
            return self.run(self.group(), upright=UPRIGHT)
        if name in FUNCS:
            return self.run(FUNCS[name], upright=FUNC_UPRIGHT)
        if name in (',', ';', ':', ' ', 'quad', 'qquad'):
            return self.run(' ')
        warn(f'LaTeX: \\{name} не поддержана, вставлена как текст')
        return self.run(tok)


def upright_cyrillic(omml):
    """Кириллица в формуле - прямым начертанием (m:nor + m:sty p): латинские
    переменные остаются курсивом, кириллические индексы и единицы - прямые
    (ГОСТ 2.105; так было в бэкапе)."""
    run_re = re.compile(r'<m:r>(<w:rPr><w:rFonts w:ascii="Cambria Math" '
                        r'w:hAnsi="Cambria Math"/></w:rPr>)'
                        r'<m:t xml:space="preserve">([^<]*)</m:t></m:r>')

    def repl(m):
        if not CYR.search(m.group(2)):
            return m.group(0)
        return (f'<m:r>{UPRIGHT}{m.group(1)}'
                f'<m:t xml:space="preserve">{m.group(2)}</m:t></m:r>')
    return run_re.sub(repl, omml)


def latex_to_omml(latex):
    inner = LatexParser(latex).parse()
    return (f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
            f'{upright_cyrillic(inner)}</m:oMath>')


# ------------------------------------------------------------------ docx
def set_num_pr(paragraph, num_id, ilvl=0):
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    ilvl_el = num_pr.find(qn('w:ilvl'))
    if ilvl_el is None:
        ilvl_el = OxmlElement('w:ilvl')
        num_pr.insert(0, ilvl_el)
    ilvl_el.set(qn('w:val'), str(ilvl))
    num_id_el = OxmlElement('w:numId')
    num_id_el.set(qn('w:val'), str(num_id))
    num_pr.append(num_id_el)


def set_indents(paragraph, left=0, first_line=709):
    pf = paragraph.paragraph_format
    pf.left_indent = Twips(left)
    pf.first_line_indent = Twips(first_line)


def set_table_full_width(table):
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn('w:tblW'))
    if tbl_w is None:
        tbl_w = OxmlElement('w:tblW')
        tbl_pr.append(tbl_w)
    tbl_w.set(qn('w:w'), '5000')
    tbl_w.set(qn('w:type'), 'pct')
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tbl_pr.append(layout)


def fresh_num_id(doc, abstract_id):
    """Новый w:num с startOverride=1 - каждое перечисление «1)»/«а)»
    начинается с единицы."""
    numbering = None
    for part in doc.part.package.iter_parts():
        if part.partname == '/word/numbering.xml':
            numbering = part
            break
    if numbering is None:
        err('numbering.xml не найден в пакете')
        return BULLET_NUM_ID
    root = getattr(numbering, '_element', None)
    if root is None:
        root = etree.fromstring(numbering.blob)
    max_id = max(int(n.get(qn('w:numId')))
                 for n in root.findall(f'{{{W_NS}}}num'))
    new_id = max_id + 1
    num_el = root.makeelement(qn('w:num'), {qn('w:numId'): str(new_id)})
    num_el.append(root.makeelement(qn('w:abstractNumId'),
                                   {qn('w:val'): str(abstract_id)}))
    lvl_ovr = root.makeelement(qn('w:lvlOverride'), {qn('w:ilvl'): '0'})
    lvl_ovr.append(root.makeelement(qn('w:startOverride'),
                                    {qn('w:val'): '1'}))
    num_el.append(lvl_ovr)
    root.append(num_el)
    if getattr(numbering, '_element', None) is None:
        numbering._blob = etree.tostring(root, xml_declaration=True,
                                         encoding='UTF-8', standalone=True)
    return new_id


def fix_dash(text, ctx):
    if EM_DASH in text:
        err(f'{ctx}: длинное тире U+2014 запрещено: {text[:50]!r}')
    return text.replace(' - ', f' {EN_DASH} ')


# N.M - обычные работы (номер по разделу); N - ЛБ/ПР (--pr): сквозной
CAPTION_RE = re.compile(
    r'^(Таблица|Рисунок|Листинг)\s+(\d+)(?:\.(\d+))?\s*[–-]\s*(.+)$')


def image_width(path):
    from docx.image.image import Image
    image = Image.from_file(path)
    width_in = image.px_width / float(image.horz_dpi)
    max_in = 16.5 / 2.54
    if width_in > max_in:
        return Cm(16.5)
    return Emu(int(width_in * 914400))


# ------------------------------------------------------------------ сборка
def pr_numbering_plan(blocks):
    """ЛБ/ПР: план гашения нумерации H1. Без номера - все H1 до «Ход
    работы» включительно (позиция, не имя: он - граница, обязателен) плюс
    «Вывод». H2/H3 в ненумерованной части запрещены: автономер «N.M» там
    повисает без номера родителя."""
    khod_idx = None
    for j, b in enumerate(blocks):
        if b[0] == 'h1' and b[1].strip() == 'Ход работы':
            khod_idx = j
            break
    if khod_idx is None:
        err('ЛБ/ПР: нет раздела «# Ход работы» - граница нумерации '
            'не найдена')
        khod_idx = -1
    unnumbered = set()
    for j, b in enumerate(blocks):
        if b[0] == 'h1':
            if j <= khod_idx or b[1].strip() == 'Вывод':
                unnumbered.add(j)
        elif b[0] in ('h2', 'h3') and j < khod_idx:
            err('ЛБ/ПР: H2/H3 внутри ненумерованного раздела '
                f'(до «Ход работы»): {b[1][:40]!r}')
    return unnumbered


def build(md_path, out_path, fields, pr=False, first_page_number=1):
    shutil.copy(TEMPLATE, out_path)
    doc = Document(out_path)

    body = doc.element.body
    if pr:
        # ПР/ЛБ: убрать и титульник, и демо-галерею - тело пишется с нуля
        # (python-docx вставляет новые абзацы перед sectPr, порядок сохранится).
        for node in list(body):
            if node.tag != qn('w:sectPr'):
                body.remove(node)
        # без титульной страницы номер нужен и на первой: titlePg долой
        doc.sections[0].different_first_page_header_footer = False
        # тело начинается со страницы N: стартовый номер в sectPr; после
        # снятия titlePg в sectPr остаются только footerReference/pgSz/pgMar,
        # append сохраняет порядок схемы (pgNumType идёт после pgMar)
        if first_page_number > 1:
            sect_pr = doc.sections[0]._sectPr
            pg_num_type = OxmlElement('w:pgNumType')
            pg_num_type.set(qn('w:start'), str(first_page_number))
            sect_pr.append(pg_num_type)
        # разделы сплошным потоком: разрыв гасится в стиле Heading 1
        doc.styles['Heading 1'].paragraph_format.page_break_before = False
        text, _ = read_md(md_path)
        blocks = parse_md(text)
        unnumbered = pr_numbering_plan(blocks)
        md_dir = os.path.dirname(os.path.abspath(md_path))
        sec = doc.sections[0]
        text_width = (sec.page_width.twips - sec.left_margin.twips
                      - sec.right_margin.twips)
        for idx, block in enumerate(blocks):
            if block[0] == 'consumed':
                continue
            emit_block(doc, block, None, -(-text_width // 2), text_width,
                       md_dir, idx, blocks, pr=True, unnumbered=unnumbered)
        return doc

    bookmark_par = None
    for bs in body.iter(qn('w:bookmarkStart')):
        if bs.get(qn('w:name')) == 'TPU_BODY_START':
            bookmark_par = bs.getparent()
            break
    if bookmark_par is None:
        err('в template.docx нет закладки TPU_BODY_START')
        return doc

    node = bookmark_par.getnext()
    while node is not None and node.tag != qn('w:sectPr'):
        nxt = node.getnext()
        body.remove(node)
        node = nxt

    fill_title(doc, fields)

    sec = doc.sections[0]
    text_width = (sec.page_width.twips - sec.left_margin.twips
                  - sec.right_margin.twips)
    tab_center = -(-text_width // 2)
    tab_right = text_width

    text, _ = read_md(md_path)
    blocks = parse_md(text)

    md_dir = os.path.dirname(os.path.abspath(md_path))
    if blocks and blocks[0][0] in ('h1', 'h1x'):
        anchor = bookmark_par
    else:
        brk = doc.add_paragraph(style='Normal')
        set_indents(brk)
        run = brk.add_run()
        run.add_break(WD_BREAK.PAGE)
        anchor = move_after(brk._p, bookmark_par)

    for idx, block in enumerate(blocks):
        if block[0] == 'consumed':
            continue
        anchor = emit_block(doc, block, anchor, tab_center, tab_right,
                            md_dir, idx, blocks)

    if not fields and not pr:
        err('титульник: нет полей заполнения (front-matter или титул.yaml)')
    return doc


def move_after(element, anchor):
    anchor.addnext(element)
    return element


def caption_paragraph(doc, text, style, first_line=709):
    p = doc.add_paragraph(text, style=style)
    set_indents(p, 0, first_line)
    p.paragraph_format.keep_with_next = True
    return p


def emit_block(doc, block, anchor, tab_center, tab_right, md_dir, idx,
               blocks, pr=False, unnumbered=frozenset()):
    def place(par):
        # anchor None (режим --pr): абзац уже добавлен в конец тела, не двигаем
        return move_after(par._p, anchor) if anchor is not None else par._p

    def mv(el, prev):
        if anchor is None or prev is None:
            return el
        prev.addnext(el)
        return el

    kind = block[0]

    if kind in ('h1', 'h1x', 'h1n', 'h2', 'h2n', 'h3', 'h3n'):
        style = ('Heading 1' if kind in ('h1', 'h1x', 'h1n')
                 else 'Heading 2' if kind in ('h2', 'h2n')
                 else 'Heading 3')
        text = fix_dash(block[1], 'заголовок')
        p = doc.add_paragraph(style=style)
        if pr and kind != 'h1x':
            # ЛБ/ПР: прямой абзацный отступ 1,25 см всем заголовкам (ADR 0003):
            # нумерация заголовков (left=432, hanging=432) перекрывает отступ
            # стиля, и заголовки липнут к левому полю
            set_indents(p)
        if kind == 'h1x':
            set_num_pr(p, 0)
            set_indents(p, 0, 0)
            p.alignment = CENTER
            run = p.add_run(text)
            run.font.all_caps = True
        elif kind in ('h1n', 'h2n', 'h3n') \
                or (pr and idx in unnumbered):
            # Заголовок без автономера: маркер {-} (h1n/h2n/h3n) или, в
            # ЛБ/ПР, позиционный план (все H1 до «Ход работы» включительно
            # и «Вывод»); вид нумерованного заголовка (по ширине, с
            # абзацного отступа) сохраняется. Отступ задаётся явно:
            # LibreOffice при numId=0 сбрасывает ind стиля, заголовок
            # прилипает к левому полю.
            set_num_pr(p, 0)
            set_indents(p, 0, 709)
            p.add_run(text)
        else:
            if CAPTION_RE.match(text) or re.match(r'^\d', text):
                warn(f'заголовок начинается с номера/подписи - автонумерация '
                     f'добавит номер сама: {text[:40]!r}')
            p.add_run(text)
        return place(p)

    if kind == 'p':
        text = fix_dash(block[1], 'абзац')
        if CAPTION_RE.match(text) and not text.startswith('Таблица'):
            # подпись рисунка должна идти сразу за картинкой
            warn(f'подпись {text[:30]!r} оторвана от объекта (рисунок - '
                 f'подпись сразу за ![](…); таблица/листинг - перед объектом)')
        p = doc.add_paragraph(style='Normal')
        # инлайн-разметка диалекта: **полужирный**, *курсив*
        pos = 0
        for m in re.finditer(r'\*\*([^*]+)\*\*|\*([^*]+)\*', text):
            if m.start() > pos:
                p.add_run(text[pos:m.start()])
            if m.group(1) is not None:
                p.add_run(m.group(1)).font.bold = True
            else:
                p.add_run(m.group(2)).font.italic = True
            pos = m.end()
        if pos < len(text):
            p.add_run(text[pos:])
        return place(p)

    if kind == 'bullets':
        prev = anchor
        for item in block[1]:
            p = doc.add_paragraph(fix_dash(item, 'перечисление'),
                                  style='Normal')
            set_num_pr(p, BULLET_NUM_ID)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind in ('num', 'let'):
        num_id = fresh_num_id(doc, NUM_ABSTRACT if kind == 'num'
                              else LETTER_ABSTRACT)
        prev = anchor
        for item in block[1]:
            p = doc.add_paragraph(fix_dash(item, 'перечисление'),
                                  style='Normal')
            set_num_pr(p, num_id)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind == 'sources':
        prev = anchor
        for item in block[1]:
            if re.match(r'^\d+[.)]\s+', item):
                err(f'источник набран с номером текстом (номер даёт '
                    f'нумерация numId {SOURCES_NUM_ID}): {item[:40]!r}')
                item = re.sub(r'^\d+[.)]\s+', '', item)
            p = doc.add_paragraph(fix_dash(item, 'источник'),
                                  style='Normal')
            set_num_pr(p, SOURCES_NUM_ID)
            set_indents(p)
            prev = mv(p._p, prev)
        return prev

    if kind == 'table':
        _, caption, rows = block
        prev = anchor
        if caption:
            # подпись таблицы — вплотную к левому полю, без красной строки
            # (решение владельца 2026-12-24)
            cp = caption_paragraph(doc, fix_dash(caption, 'подпись'),
                                   'Таблицы', first_line=0)
            prev = mv(cp._p, prev)
        else:
            warn('таблица без подписи «Таблица N.M – Название» над ней')
        if not rows:
            err('пустая таблица')
            return prev
        table = doc.add_table(rows=len(rows), cols=len(rows[0]),
                              style='Table Grid')
        set_table_full_width(table)
        for r, row in enumerate(rows):
            for c, cell_text in enumerate(row):
                p = table.cell(r, c).paragraphs[0]
                p.style = doc.styles['Таблицы']
                run = p.add_run(fix_dash(cell_text, 'ячейка таблицы'))
                run.font.size = Twips(240)  # 12 pt
                if r == 0:
                    run.font.bold = True
                    p.alignment = CENTER
                else:
                    p.alignment = LEFT
        return mv(table._tbl, prev)

    if kind == 'img':
        _, _alt, path = block
        full = path if os.path.isabs(path) else os.path.join(md_dir, path)
        p = doc.add_paragraph(style='Normal')
        set_indents(p, 0, 0)
        p.alignment = CENTER
        p.paragraph_format.keep_with_next = True
        if os.path.exists(full):
            try:
                p.add_run().add_picture(full, width=image_width(full))
            except Exception as e:  # noqa: BLE001
                err(f'картинка {path!r} не вставлена: {e}')
                p.add_run('Место для фото')
        else:
            warn(f'картинка не найдена, оставлено «Место для фото»: {path}')
            p.add_run('Место для фото')
        prev = place(p)
        # подпись рисунка - следующая строка «Рисунок …» в md
        if idx + 1 < len(blocks) and blocks[idx + 1][0] == 'p' \
                and blocks[idx + 1][1].startswith('Рисунок'):
            cap = blocks[idx + 1]
            blocks[idx + 1] = ('consumed', None)
            cp = doc.add_paragraph(fix_dash(cap[1], 'подпись'),
                                   style='Рисунок')
            set_indents(cp)
            prev = move_after(cp._p, prev)
        return prev

    if kind == 'code':
        _, caption, code_lines = block
        prev = anchor
        if caption:
            cp = caption_paragraph(doc, fix_dash(caption, 'подпись'),
                                   'Таблицы', first_line=0)
            prev = mv(cp._p, prev)
        else:
            warn('листинг без подписи «Листинг N.M – Название» над ним')
        table = doc.add_table(rows=1, cols=1, style='Table Grid')
        set_table_full_width(table)
        cell = table.cell(0, 0)
        first = cell.paragraphs[0]
        first.style = doc.styles['Код']
        if code_lines:
            first.add_run(code_lines[0])
            for line in code_lines[1:]:
                cell.add_paragraph(line, style='Код')
        return mv(table._tbl, prev)

    if kind == 'formula':
        _, latex, tag = block
        p = doc.add_paragraph(style='Normal')
        set_indents(p, 0, 0)
        p.paragraph_format.tab_stops.add_tab_stop(
            Twips(tab_center), WD_TAB_ALIGNMENT.CENTER)
        p.paragraph_format.tab_stops.add_tab_stop(
            Twips(tab_right), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run().add_tab()
        try:
            p._p.append(etree.fromstring(latex_to_omml(latex)))
        except Exception as e:  # noqa: BLE001
            err(f'формула {latex[:30]!r} не собрана: {e}')
        tail = p.add_run()
        tail.add_tab()
        tail.add_text(f'({tag})' if tag else '')
        if not tag:
            warn('формула без номера \\tag{...}')
        return place(p)

    err(f'неизвестный блок: {kind}')
    return anchor


def fill_title(doc, fields):
    for p in doc.paragraphs:
        for run in p.runs:
            if '{{' in run.text:
                run.text = re.sub(
                    r'\{\{(\w+)\}\}',
                    lambda mo: fields.get(mo.group(1), mo.group(0)),
                    run.text)
    leftover = sorted({mo.group(1) for p in doc.paragraphs
                       for r in p.runs
                       for mo in re.finditer(r'\{\{(\w+)\}\}', r.text)})
    if leftover:
        err('титульник: не заполнены плейсхолдеры '
            + ', '.join('{{%s}}' % k for k in leftover)
            + ' - добавь поля в front-matter или титул.yaml')


# ------------------------------------------------------------------ main
def main():
    args = sys.argv[1:]
    if not args or args[0] in ('-h', '--help'):
        print(__doc__)
        return 2
    md_path, out_path = args[0], args[1]
    pdf = '--pdf' in args
    profile = None
    if '--title-profile' in args:
        profile = args[args.index('--title-profile') + 1]

    pr = '--pr' in args
    first_page_number = 1
    if '--first-page-number' in args:
        first_page_number = int(args[args.index('--first-page-number') + 1])
    _, front = read_md(md_path)
    fields = {} if pr else dict(load_title_profile(md_path, profile))
    fields.update(front or {})

    doc = build(md_path, out_path, fields, pr=pr,
                first_page_number=first_page_number)
    doc.save(out_path)

    if pdf:
        out_dir = os.path.dirname(os.path.abspath(out_path)) or '.'
        subprocess.run(
            ['soffice', '--headless', '--convert-to', 'pdf',
             '--outdir', out_dir, os.path.abspath(out_path)],
            check=False, capture_output=True)

    for w in warnings:
        print(f'ПРЕДУПРЕЖДЕНИЕ: {w}', file=sys.stderr)
    for e in errors:
        print(f'ОШИБКА: {e}', file=sys.stderr)
    if errors:
        print(f'\nитого {len(errors)} ошибок: правь md и пересобирай',
              file=sys.stderr)
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
