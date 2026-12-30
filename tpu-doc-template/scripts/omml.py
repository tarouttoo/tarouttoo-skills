#!/usr/bin/env python3
"""omml.py - LaTeX -> OMML: внутренний seam конвертера.

Подмножество LaTeX, нужное учебным отчётам: \\frac \\sqrt ^ _ acc,
греческие, операторы, функции, \\text. Вывод - XML m:oMath как у Word:
Cambria Math на каждом run, ctrlPr со шрифтом и курсивом на структурах,
кириллица прямым начертанием (ГОСТ 2.105, ADR 0003).

Контракт чистоты: вход - строка LaTeX, выход - (xml, warnings) -
находки раздаёт вызывающий (паттерн tpu_rules: чистые функции,
предупреждения не оседают в глобальных списках). Обрыв синтаксиса
(аргумент ^ _ \\frac оборван концом строки) - LatexSyntaxError, несущая
накопленные предупреждения: вызывающий раздаёт и их, и ошибку.
Namespace'ы - из tpu_rules, копий не держать. Единственный потребитель -
md2tpu_docx.py (ветка formula в emit_block).

Хрупкое место (не менять без регрессии): base_token и upright_cyrillic -
string-munging по serialization-формату, который этот module сам только
что произвёл; смена MATH_RPR/формы руна ломает их молча. Тесты -
tests/test_omml.py (characterization), регрессия -
tests/regression_check.py.
"""
import re

from tpu_rules import M_NS, W_NS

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
# w:sz 28 (14 pt) закреплён явно: без него Word наследует docDefaults
# (в шаблоне sz нет — размер математики недетерминирован), а LibreOffice
# подставляет свой дефолт Math 12 pt — формулы плывут относительно тела.
MATH_RPR = ('<w:rPr><w:rFonts w:ascii="Cambria Math" '
            'w:hAnsi="Cambria Math"/><w:sz w:val="28"/>'
            '<w:szCs w:val="28"/></w:rPr>')
MATH_CTRLPR = ('<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" '
               'w:hAnsi="Cambria Math"/><w:i/><w:sz w:val="28"/>'
               '<w:szCs w:val="28"/></w:rPr></m:ctrlPr>')
UPRIGHT = '<m:rPr><m:nor/><m:sty m:val="p"/></m:rPr>'
FUNC_UPRIGHT = '<m:rPr><m:sty m:val="p"/></m:rPr>'
CYR = re.compile(r'[а-яА-ЯёЁ]')


class LatexSyntaxError(Exception):
    """Обрыв синтаксиса LaTeX: аргумент ^ _ \\frac не дочитан (взятие
    символа за концом строки). Несёт предупреждения, накопленные до
    падения, - вызывающий раздаёт их вместе с ошибкой, диагностика не
    теряется (так вёл себя глобальный warn конвертера до переноса).
    str(e) - текст исходной ошибки: текст err в emit_block не меняется."""

    def __init__(self, msg, warns):
        super().__init__(msg)
        self.warns = warns


class LatexParser:
    r"""Подмножество LaTeX -> OMML: \frac \sqrt ^ _ греческие, операторы."""

    def __init__(self, src, warns):
        self.s = src
        self.i = 0
        self.warns = warns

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
        return LatexParser(inner, self.warns).parse()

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
            return ('<m:rad><m:radPr><m:degHide m:val="1"/>'
                    + MATH_CTRLPR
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
        self.warns.append(f'LaTeX: \\{name} не поддержана, '
                          f'вставлена как текст')
        return self.run(tok)


def upright_cyrillic(omml):
    """Кириллица в формуле - прямым начертанием (m:nor + m:sty p): латинские
    переменные остаются курсивом, кириллические индексы и единицы - прямые
    (ГОСТ 2.105; так было в бэкапе). Pattern собирается из MATH_RPR, а не
    копией формы: смена константы (напр., w:sz для LibreOffice) больше не
    ломает апгрейд молча - тесты test_omml/regression_check держат seam."""
    run_re = re.compile(
        r'<m:r>(' + re.escape(MATH_RPR) + r')'
        r'<m:t xml:space="preserve">([^<]*)</m:t></m:r>')

    def repl(m):
        if not CYR.search(m.group(2)):
            return m.group(0)
        return (f'<m:r>{UPRIGHT}{m.group(1)}'
                f'<m:t xml:space="preserve">{m.group(2)}</m:t></m:r>')
    return run_re.sub(repl, omml)


def latex_to_omml(latex):
    """Строка LaTeX -> (xml m:oMath, [предупреждения]). Предупреждения -
    неподдержанные команды, вставленные как текст; вызывающий раздаёт их
    своему каналу сообщений. Обрыв синтаксиса - LatexSyntaxError с
    накопленными предупреждениями."""
    warns = []
    try:
        inner = LatexParser(latex, warns).parse()
    except LatexSyntaxError:
        raise
    except Exception as e:  # noqa: BLE001
        raise LatexSyntaxError(str(e), warns) from e
    xml = (f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
           f'{upright_cyrillic(inner)}</m:oMath>')
    return xml, warns
