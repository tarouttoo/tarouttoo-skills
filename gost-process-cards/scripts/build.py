#!/usr/bin/env python3
"""Сборка МК и ОК (ГОСТ 3.1118-82) из JSON на xls-шаблонах: xlsx + pdf + отчёт проверки.
Запуск: python build.py data.json OUT_DIR"""
import json, subprocess, sys, tempfile, shutil
from pathlib import Path
import openpyxl, pdfplumber, pikepdf
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import column_index_from_string as ci
from openpyxl.worksheet.properties import PageSetupProperties
from PIL import ImageFont

ASSETS = Path(__file__).resolve().parent.parent / 'assets'
THIN = Side(style='thin', color='000000')
FACE = 'Times New Roman'

# тип строки -> [(поле JSON, первый столбец, последний столбец)]
A = [('Цех','F','I'),('Уч','J','M'),('РМ','N','Q'),('Опер','R','V'),('Операция','W','AY'),('Документ','AZ','DF')]
B = [('Оборудование','F','AY'),('СМ','AZ','BC'),('Проф','BD','BJ'),('Р','BK','BN'),('УТ','BO','BS'),('КР','BT','BW'),
     ('КОИД','BX','CB'),('ЕН','CC','CG'),('ОП','CH','CL'),('Кшт','CM','CQ'),('Тпз','CR','CX'),('Тшт','CY','DF')]
KM = [('Наименование','F','AY'),('Обозначение','AZ','CB'),('ОПП','CC','CG'),('ЕВ','CH','CL'),('ЕН','CM','CQ'),('КИ','CR','CX'),('Нрасх','CY','DF')]
RS_SPANS = 'F:J K:N O:R S:W X:AA AB:AH AI:AP AQ:AX AY:BE BF:BK BL:BQ BR:BW BX:CC CD:CJ CK:CQ CR:DF'.split()
RS = [(n, *s.split(':')) for n, s in zip('ПС НП DС lс lэ Пл U I Vc Vп qоз qдз qк Ти Тп _'.split(), RS_SPANS)]
TEXT = [('Текст','F','DF')]
ROWS = {'А':A, 'Б':B, 'М':KM, 'К':KM, 'РС':RS, 'О':TEXT, 'Т':TEXT, '=':TEXT, '':TEXT}
LABEL = {'М':'К/М', 'К':'К/М'}

# обрывки вертикальных рамок в шаблонах: (строка, столбец, справа от которого стоит линия)
STRAY = {'first_MK': [(6,'BE'), (11,'AP')], 'next_MK': [(6,'BK')], 'first_OK': [], 'next_OK': [(6,'BK')]}
LAYOUT = {'MK': dict(first=(16,29), next=(14,28), footer=(31,30)),
          'OK': dict(first=(17,30), next=(15,29), footer=(32,31))}

def font_file():
    r = subprocess.run(['fc-match','-f','%{file}','Liberation Serif:italic'], capture_output=True, text=True)
    return r.stdout

FONT_FILE = font_file()

def fit(text, ncols, size=12, floor=9):
    """Наибольший кегль, при котором text помещается в одну строку поля."""
    while size > floor and ImageFont.truetype(FONT_FILE, size * 10).getlength(text) / 10 > ncols * 7.0 - 6:
        size -= 1
    return size

def box(ws, a, b, r1, r2, value, size=12, h='center'):
    c1, c2 = ci(a), ci(b)
    for m in list(ws.merged_cells.ranges):
        if m.min_row <= r2 and m.max_row >= r1 and m.min_col <= c2 and m.max_col >= c1:
            ws.unmerge_cells(m.coord)
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.border = Border(top=THIN if r == r1 else None, bottom=THIN if r == r2 else None,
                                 left=THIN if c == c1 else None, right=THIN if c == c2 else None)
    cell = ws.cell(r1, c1)
    cell.value = value or None
    cell.font = Font(name=FACE, size=size, italic=True)
    cell.alignment = Alignment(horizontal=h, vertical='center', wrap_text=True, indent=1 if h == 'left' else 0)
    ws.merge_cells(start_row=r1, end_row=r2, start_column=c1, end_column=c2)

def data_row(ws, r, row, number):
    kind = row.get('т', '')
    fields = ROWS[kind]
    unknown = set(row) - {'т'} - {f[0] for f in fields}
    if unknown:
        sys.exit(f'Строка типа «{kind}»: неизвестные поля {sorted(unknown)}; допустимы {[f[0] for f in fields]}')
    label = '' if number is None else f'{LABEL.get(kind, kind)}{number:02d}'
    box(ws, 'A', 'E', r, r, label, 11)
    for name, a, b in fields:
        v = str(row.get(name, ''))
        text = kind in ('О','Т','=')
        box(ws, a, b, r, r, v, fit(v, ci(b)-ci(a)+1) if v else 12, 'left' if text else 'center')

def one_sided(cell, **drop):
    b = cell.border
    cell.border = Border(**{k: Side() if drop.get(k) else getattr(b, k) for k in ('left','right','top','bottom')})

def remove_stray(ws, key):
    for c in range(1, 112):                       # строка 1: одиночная черта над формой
        one_sided(ws.cell(1, c), left=True, right=True)
    for r, col in STRAY[key]:
        one_sided(ws.cell(r, ci(col)), right=True)
        one_sided(ws.cell(r, ci(col)+1), left=True)

def put(ws, addr, value, size=13):
    ws[addr].value = value or None
    ws[addr].font = Font(name=FACE, size=size, italic=True)
    ws[addr].alignment = Alignment(horizontal='center', vertical='center')

def title_first(ws, t):
    box(ws,'CC','CT',6,7,t.get('set'),13); box(ws,'CU','CZ',6,7,'01',13); box(ws,'DA','DF',6,7,'лист',13)
    for r, label, key in ((8,'Разраб.','developer'), (9,'Пров.','checker'), (12,'Н.контр.','ncontrol')):
        box(ws,'A','I',r,r,label,10,'left')
        box(ws,'J','W',r,r,t.get(key),10)
    put(ws,'CO8',t.get('doc')); put(ws,'BB8',t.get('product')); put(ws,'AR11',t.get('name'))

def title_next(ws, t, sheet_no):
    box(ws,'CI','CZ',6,7,t.get('set'),13); box(ws,'DA','DF',6,7,f'{sheet_no:02d}',13)
    put(ws,'CO8',t.get('doc'))

def finish(ws, footer_row):
    for line in ws.iter_rows():
        for cell in line:
            b = cell.border
            cell.border = Border(**{k: THIN if getattr(b,k) is not None and getattr(b,k).style else Side()
                                    for k in ('left','right','top','bottom')})
    for c in range(1, ci('DF')+1):                # сплошная нижняя линия под названием карты
        cell = ws.cell(footer_row, c)
        b = cell.border
        cell.border = Border(left=b.left, right=b.right, top=b.top, bottom=THIN)
    ws.print_area = f'A1:DG{footer_row}'
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    p = ws.page_setup
    p.orientation, p.paperSize, p.fitToWidth, p.fitToHeight = 'landscape', 9, 1, 1
    m = ws.page_margins
    m.left = m.right = m.top = m.bottom = 0.2
    m.header = m.footer = 0
    ws.print_options.horizontalCentered = ws.print_options.verticalCentered = True

def soffice(fmt, src, outdir):
    subprocess.run(['soffice','--headless','--convert-to',fmt,'--outdir',str(outdir),str(src)],
                   check=True, capture_output=True)

def build(card, rows, title, tmp, out):
    soffice('xlsx', ASSETS / f'{card}.xls', tmp)
    wb = openpyxl.load_workbook(tmp / f'{card}.xlsx')
    first, nxt = wb.worksheets[:2]
    for extra in wb.worksheets[2:]:
        wb.remove(extra)
    lay = LAYOUT[card]
    cap1 = lay['first'][1] - lay['first'][0] + 1
    cap2 = lay['next'][1] - lay['next'][0] + 1
    chunks = [rows[:cap1]] + [rows[i:i+cap2] for i in range(cap1, len(rows), cap2)]
    sheets = [first]
    if len(chunks) == 1:
        wb.remove(nxt)
    else:
        sheets.append(nxt)
        for i in range(2, len(chunks)):
            copy = wb.copy_worksheet(nxt)
            copy.title = f'{nxt.title[:25]} {i+1}'
            sheets.append(copy)
    number = 0
    for i, (ws, chunk) in enumerate(zip(sheets, chunks)):
        kind = 'first' if i == 0 else 'next'
        remove_stray(ws, f'{kind}_{card}')
        title_first(ws, title) if i == 0 else title_next(ws, title, i+1)
        lo, hi = lay[kind]
        for j, r in enumerate(range(lo, hi+1)):
            row = chunk[j] if j < len(chunk) else {'т': ''}
            numbered = row.get('т', '') not in ('', '=')
            number += numbered
            data_row(ws, r, row, number if numbered else None)
        finish(ws, lay['footer'][0 if i == 0 else 1])
    name = {'MK':'Маршрутная_карта', 'OK':'Операционная_карта'}[card]
    xlsx = out / f'{name}.xlsx'
    wb.save(xlsx)
    soffice('pdf', xlsx, out)
    pdf = out / f'{name}.pdf'
    with pikepdf.open(pdf, allow_overwriting_input=True) as doc:   # все линии 0,5 pt
        for page in doc.pages:
            ops = pikepdf.parse_content_stream(page)
            ops = [([0.5], op) if str(op) == 'w' and float(a[0]) > 0.5 else (a, op) for a, op in ops]
            page.Contents = doc.make_stream(pikepdf.unparse_content_stream(ops))
        doc.save(pdf)
    check(pdf, len(chunks))

def check(pdf, expected_pages):
    problems = []
    with pdfplumber.open(pdf) as doc:
        if len(doc.pages) != expected_pages:
            problems.append(f'страниц {len(doc.pages)} вместо {expected_pages}')
        for n, page in enumerate(doc.pages, 1):
            H = [l for l in page.lines if abs(l['top']-l['bottom']) < .2]
            V = [l for l in page.lines if abs(l['x0']-l['x1']) < .2]
            def touches(x, y):
                return any(abs(h['top']-y) < 1.2 and h['x0']-1.2 <= x <= h['x1']+1.2 for h in H)
            for v in V:
                if not (touches(v['x0'], v['top']) and touches(v['x0'], v['bottom'])):
                    problems.append(f'стр. {n}: висячая черта x={v["x0"]:.0f} y={v["top"]:.0f}')
    print(f'{pdf.name}: {expected_pages} стр.,', 'OK' if not problems else '; '.join(problems))

def main():
    data = json.loads(Path(sys.argv[1]).read_text(encoding='utf-8'))
    out = Path(sys.argv[2]); out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        for key, card in (('mk','MK'), ('ok','OK')):
            if key in data:
                title = {**data['title'], **data.get(f'title_{key}', {})}
                build(card, data[key], title, Path(tmp), out)

if __name__ == '__main__':
    main()
