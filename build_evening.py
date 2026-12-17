# -*- coding: utf-8 -*-
"""Собирает вечерний вариант тренировки: данные, книгу с бланком, задания и ключ ответов."""
import json, random, sqlite3, datetime as dt
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE = Path('/root/projects/sber-trainer')
EV = BASE / 'evening'
EV.mkdir(parents=True, exist_ok=True)
random.seed(20261126)

# ─────────────────────────── данные задания 4 ───────────────────────────
YEARS = {2018: 40, 2019: 55, 2020: 60, 2021: 95, 2022: 120, 2023: 30}
STATUSES = [('1', 132), ('7', 88), ('36', 70), ('6', 40), ('11', 30),
            ('30', 20), ('3', 12), ('45', 5), ('88', 3)]
OSB_VSP = {
    '0007': ['0001', '0002', '0003', '0004'],
    '0368': ['0101', '0102', '0103'],
    '4335': ['0201', '0202'],
    '6056': ['0301', '0302', '0303', '0304', '0305'],
    '8589': ['0401', '0402', '0403'],
}
TOTAL = 400
assert sum(YEARS.values()) == TOTAL == sum(n for _, n in STATUSES)

# каждому ВСП — хотя бы одна запись, остальное случайно
pairs = [(o, v) for o, vs in OSB_VSP.items() for v in vs]
assert len(pairs) == 17
rows = []
for o, v in pairs:
    y = random.choice(list(YEARS))
    d = dt.date(y, random.randint(1, 12), random.randint(1, 28))
    rows.append([d, o, v])
while len(rows) < TOTAL:
    y = random.choice([y for y, n in YEARS.items() for _ in range(n)])
    d = dt.date(y, random.randint(1, 12), random.randint(1, 28))
    o, v = random.choice(pairs)
    rows.append([d, o, v])
statuses_pool = [s for s, n in STATUSES for _ in range(n)]
random.shuffle(statuses_pool)

# перемешиваем записи, чтобы файл не был сгруппирован
order = list(range(TOTAL))
random.shuffle(order)
data = []
for i, idx in enumerate(order):
    d, o, v = rows[idx]
    data.append((d, o, v, statuses_pool[i]))

data.sort(key=lambda r: r[0])

with open(EV / 'Приложение_вечер.txt', 'w', encoding='cp1251', newline='') as f:
    f.write('Дата записи|ОСБ|ВСП|Статус записи|\r\n')
    for d, o, v, s in data:
        f.write('%s|%s|%s|%s|\r\n' % (d.strftime('%d.%m.%Y'), o, v, s))

# ── ответы задания 4 ──
from collections import Counter
cnt_status = Counter(s for *_, s in data)
cnt_year = Counter(d.year for d, *_ in data)
biennium = {}
for y in (2018, 2020, 2022):
    biennium[f'{y}-{y+1}'] = sum(cnt_year.get(y, 0) + cnt_year.get(y + 1, 0) for _ in [0])
by_osb = {}
for o, vs in OSB_VSP.items():
    by_osb[o] = sum(1 for d, oo, v, s in data if oo == o)
unique_pairs = len({(o, v) for _, o, v, _ in data})

ans4 = {
    'rows': len(data),
    'statuses': len(cnt_status),
    'top_status': cnt_status.most_common(1)[0][0],
    'top_status_n': cnt_status.most_common(1)[0][1],
    'y2021': cnt_year[2021],
    'y2022': cnt_year[2022],
    'biennium': biennium,
    'unique_vsp': unique_pairs,
    'vsp_8589': len(OSB_VSP['8589']),
    'by_osb': by_osb,
    'sum_year': sum(cnt_year.values()),
}

# ─────────────────────────── задание 1: SQL ───────────────────────────
DOCS = [
    (1, 'АК/1001', 'Лицевой счёт', 5, '10', '2022-03-01', 'Зарегистрирован'),
    (2, 'АК/1001', 'Лицевой счёт', 5, '10', '2022-05-02', 'Отправлен на хранение'),
    (3, 'АК/1002', 'Кредитное досье', 10, '10', '2022-04-11', 'Зарегистрирован'),
    (4, 'АК/1002', 'Кредитное досье', 10, '10', '2022-06-01', 'Снят с регистрации'),
    (5, 'АК/1003', 'Лицевой счёт', 3, '20', '2022-04-05', 'Зарегистрирован'),
    (6, 'АК/1004', 'Кредитное досье', 10, '10', '2022-04-20', 'Зарегистрирован'),
    (7, 'АК/1005', 'Договор', 5, '30', '2022-05-05', 'Зарегистрирован'),
    (8, 'АК/1005', 'Договор', 5, '30', '2022-07-07', 'Отправлен на хранение'),
    (9, 'АК/1006', 'Лицевой счёт', 3, '20', '2022-04-15', 'Зарегистрирован'),
    (10, 'АК/1006', 'Лицевой счёт', 3, '20', '2022-08-01', 'Снят с регистрации'),
    (11, 'АК/1007', 'Договор', 10, '30', '2022-04-11', 'Зарегистрирован'),
    (12, 'АК/1008', 'Лицевой счёт', 5, '10', '2022-04-09', 'Зарегистрирован'),
    (13, 'АК/1009', 'Кредитное досье', 3, '40', '2022-04-12', 'Зарегистрирован'),
    (14, 'АК/1001', 'Лицевой счёт', 5, '10', '2022-04-13', 'Зарегистрирован'),
    (15, 'АК/1010', 'Кредитное досье', 10, '20', '2022-04-14', 'Зарегистрирован'),
    (16, 'АК/1011', 'Договор', 5, '40', '2022-04-16', 'Зарегистрирован'),
    (17, 'АК/1012', 'Лицевой счёт', 3, '10', '2022-04-17', 'Зарегистрирован'),
    (18, 'АК/1004', 'Кредитное досье', 10, '10', '2022-09-09', 'Отправлен на хранение'),
    (19, 'АК/1007', 'Договор', 10, '30', '2022-09-10', 'Отправлен на хранение'),
    (20, 'АК/1013', 'Кредитное досье', 10, '10', '2022-04-18', 'Зарегистрирован'),
    (21, 'АК/1008', 'Лицевой счёт', 5, '10', '2022-04-19', 'Зарегистрирован'),
    (22, 'АК/1012', 'Лицевой счёт', 3, '10', '2022-10-01', 'Снят с регистрации'),
]
PLACE = [('10', 'Москва'), ('20', 'Казань'), ('30', 'Самара'), ('40', 'Уфа')]

con = sqlite3.connect(':memory:')
con.execute('CREATE TABLE DOCS (ID int, Code text, Name text, Term int, CodePlace text, Date text, Status text)')
con.executemany('INSERT INTO DOCS VALUES (?,?,?,?,?,?,?)', DOCS)
con.execute('CREATE TABLE Place (CodePlace text, Name text)')
con.executemany('INSERT INTO Place VALUES (?,?)', PLACE)

a = [r[0] for r in con.execute("""SELECT DISTINCT Code FROM DOCS
    WHERE Status='Зарегистрирован' AND Date > '2022-04-10' ORDER BY Code""")]
b = con.execute("""SELECT COUNT(DISTINCT d.Code) FROM DOCS d JOIN Place p ON p.CodePlace=d.CodePlace
    WHERE p.Name='Москва'""").fetchone()[0]
c = con.execute("""SELECT d.Code, p.Name, COUNT(*) FROM DOCS d JOIN Place p ON p.CodePlace=d.CodePlace
    GROUP BY d.Code, p.Name HAVING COUNT(*) < 2 ORDER BY d.Code""").fetchall()
d_ = con.execute("""SELECT COUNT(*) FROM DOCS d JOIN Place p ON p.CodePlace=d.CodePlace
    WHERE p.Name='Москва' AND d.Status='Зарегистрирован'
      AND d.Term=(SELECT MAX(Term) FROM DOCS)""").fetchone()[0]

ans1 = {'a': a, 'b': b, 'c': [(x[0], x[1]) for x in c], 'd': d_}

# ─────────────────────────── задания 2 и 3 ───────────────────────────
p, n = 0.08, 3
ans2 = {'all': p ** n, 'atleast': 1 - (1 - p) ** n}

flow, parts, ver = 1000, (2, 3, 5), 0.40
x = [flow * q / sum(parts) for q in parts]
verified = x[2] * ver
share = verified / flow
target = share + 0.05
need = target * flow
per_day = need - verified
per_week5 = per_day * 5
per_week7 = per_day * 7
x3_share = need / x[2]
ans3 = {'x': x, 'verified': verified, 'share': share, 'target': target, 'need': need,
        'per_day': per_day, 'week5': per_week5, 'week7': per_week7, 'x3_share': x3_share,
        'x2_share': need / x[1] if need <= x[1] else None}

print(json.dumps({'1': ans1, '2': ans2, '3': ans3, '4': ans4}, ensure_ascii=False, indent=1))

# ─────────────────────────── книга для решения ───────────────────────────
wb = openpyxl.Workbook()
thin = Side(style='thin', color='B7B7B7')
box = Border(left=thin, right=thin, top=thin, bottom=thin)
INPUT = PatternFill('solid', fgColor='FFF2CC')
HEAD = PatternFill('solid', fgColor='DDEBF7')
BOLD = Font(bold=True)
BIG = Font(bold=True, size=14)


def sheet_title(ws, text, sub=None):
    ws['A1'] = text
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:H1')
    if sub:
        ws['A2'] = sub
        ws['A2'].font = Font(size=10, color='595959')
        ws.merge_cells('A2:H2')
    ws.sheet_view.showGridLines = False


# 1. Как делать
ws = wb.active
ws.title = 'Как делать'
sheet_title(ws, 'Вечерний вариант: 4 задания Сбера',
            'По мотивам тестового задания. Время — 60–90 минут. Решать самому, без подсказок.')
lines = [
    ('Что в папке', ''),
    ('Приложение_вечер.txt', 'данные для задания 4: разделитель «|», кодировка Windows-1251, 400 строк + заголовок.'),
    ('Вечерний_вариант.docx', 'текст всех заданий (этот же файл можно читать с телефона).'),
    ('Вечерний_вариант.xlsx', 'эта книга: таблицы для SQL, заготовки для заданий 2 и 3, бланк ответов.'),
    ('', ''),
    ('Порядок работы', ''),
    ('1', 'Открой задания в docx и прочитай все четыре — чтобы понимать объём.'),
    ('2', 'Задание 1 (SQL): посмотри таблицы на листе «Задание 1», напиши 4 запроса в столбце E, ответы — в бланк.'),
    ('3', 'Задание 2 (вероятность): впиши формулы в жёлтые ячейки, ответ — в бланк.'),
    ('4', 'Задание 3 (верификация): заполни жёлтые ячейки, ответ — в бланк.'),
    ('5', 'Задание 4 (Excel): импортируй Приложение_вечер.txt (Данные → Из текста/CSV, разделитель |, кодировка 1251),'),
    ('', 'посчитай статусы, годы, двухлетки и уникальные ВСП; ответы — в бланк.'),
    ('6', 'Сверь контрольные суммы: по статусам, по годам и по двухлеткам должно выйти 400.'),
    ('', ''),
    ('Что прислать на проверку', ''),
    ('', 'Эту книгу (Вечерний_вариант.xlsx) — в ней бланк ответов и твои формулы.'),
    ('', 'Если делал SQL в отдельном файле — приложи и его.'),
    ('', 'Не обязательно делать всё идеально: важнее показать ход мысли, я разберу ошибки.'),
]
r = 4
for a_, b_ in lines:
    ws.cell(r, 1, a_).font = BOLD if b_ == '' and a_ else Font()
    ws.cell(r, 2, b_)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    r += 1
ws.column_dimensions['A'].width = 34
ws.column_dimensions['B'].width = 28

# 2. Задание 1 — таблицы
ws = wb.create_sheet('Задание 1')
sheet_title(ws, 'Задание 1. SQL по таблицам DOCS и Place',
            'Ниже — те же таблицы, что в задании, только маленькие (22 строки). Запросы пиши в столбце F.')
ws['A4'] = 'DOCS — операции над документами (одна строка = одна операция)'
ws['A4'].font = BOLD
hdr = ['ID', 'Code', 'Name', 'Term', 'CodePlace', 'Date', 'Status']
for j, h in enumerate(hdr, 1):
    c = ws.cell(5, j, h)
    c.font = BOLD
    c.fill = HEAD
    c.border = box
for i, row in enumerate(DOCS, 6):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v)
        c.border = box
        if j == 6:
            c.number_format = 'yyyy-mm-dd'

start = 6 + len(DOCS) + 2
ws.cell(start, 1, 'Place — справочник территорий').font = BOLD
for j, h in enumerate(['CodePlace', 'Name'], 1):
    c = ws.cell(start + 1, j, h)
    c.font = BOLD
    c.fill = HEAD
    c.border = box
for i, row in enumerate(PLACE, start + 2):
    for j, v in enumerate(row, 1):
        ws.cell(i, j, v).border = box

qs = [
    ('a)', 'Штрих-коды, зарегистрированные после 10 апреля 2022 года. Список кодов через запятую.'),
    ('b)', 'Количество уникальных штрих-кодов в Москве. Одно число.'),
    ('c)', 'Штрих-коды с менее чем двумя операциями и их территории. Формат: код — территория; по одному в строке.'),
    ('d)', 'Количество зарегистрированных документов в Москве с максимальным сроком хранения. Одно число.'),
]
r = start + 2 + len(PLACE) + 2
ws.cell(r, 1, 'Вопросы и место для ответов').font = BIG
r += 1
for q, text in qs:
    ws.cell(r, 1, q).font = BOLD
    c = ws.cell(r, 2, text)
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    ws.row_dimensions[r].height = 46
    r += 1
r += 1
ws.cell(r, 1, 'Твой SQL').font = BIG
r += 1
for q, _ in qs:
    ws.cell(r, 1, q).font = BOLD
    c = ws.cell(r, 2)
    c.fill = INPUT
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(start_row=r, start_column=2, end_row=r + 3, end_column=8)
    ws.row_dimensions[r].height = 18
    r += 4
ws.column_dimensions['A'].width = 6
for col, w in {'B': 26, 'C': 18, 'D': 8, 'E': 12, 'F': 13, 'G': 24}.items():
    ws.column_dimensions[col].width = w

# 3. Задание 2
ws = wb.create_sheet('Задание 2')
sheet_title(ws, 'Задание 2. Вероятность',
            'Доля брака 8%. Берут три случайных досье. Заполни жёлтые ячейки формулами.')
rows2 = [
    ('Доля брака p', 0.08, 'дано'),
    ('Размер выборки n', 3, 'дано'),
    ('Нужно бракованных k', 3, 'дано'),
    ('', '', ''),
    ('Вероятность, что все три брак (доля)', '=B4^B5', 'формула'),
    ('То же в процентах', '=B8*100', 'формула'),
    ('Проверка через BINOM.DIST', '=BINOM.DIST(B6,B5,B4,FALSE)', 'формула'),
    ('Способы совпали?', '=IF(ABS(B8-B10)<0.0000001,"да","нет")', 'формула'),
    ('', '', ''),
    ('Бонус: вероятность, что хотя бы одно из трёх брак', '', 'впиши формулу'),
]
for i, (label, val, note) in enumerate(rows2, 4):
    ws.cell(i, 1, label).font = BOLD if note == 'формула' else Font()
    c = ws.cell(i, 2, val)
    c.border = box
    if note in ('формула', 'впиши формулу'):
        c.fill = INPUT
    ws.cell(i, 3, note).font = Font(size=9, color='808080')
ws.column_dimensions['A'].width = 46
ws.column_dimensions['B'].width = 18

# 4. Задание 3
ws = wb.create_sheet('Задание 3')
sheet_title(ws, 'Задание 3. Верификация документов',
            'Приход 1000 документов в день, типы 2:3:5, верифицируется 40% типа x3. Нужен рост доли на 5 п.п.')
rows3 = [
    ('Приход в день', 1000, 'дано'),
    ('Части типов x1 / x2 / x3', '2 / 3 / 5', 'дано'),
    ('Сумма частей', '=2+3+5', 'формула'),
    ('Документов x1 в день', '=B4*2/B6', 'формула'),
    ('Документов x2 в день', '=B4*3/B6', 'формула'),
    ('Документов x3 в день', '=B4*5/B6', 'формула'),
    ('Доля верификации x3', 0.40, 'дано'),
    ('Верифицировано в день сейчас', '=B9*B10', 'формула'),
    ('Текущая доля от потока', '=B11/B4', 'формула'),
    ('Цель, доля от потока (+5 п.п.)', '=B12+0.05', 'формула'),
    ('Нужно верифицировать в день', '=B13*B4', 'формула'),
    ('Прирост в день', '=B14-B11', 'формула'),
    ('Прирост в неделю (5 дней)', '=B15*5', 'формула'),
    ('Прирост в неделю (7 дней)', '=B15*7', 'формула'),
    ('Какая доля x3 нужна', '=B14/B9', 'формула'),
]
for i, (label, val, note) in enumerate(rows3, 4):
    ws.cell(i, 1, label).font = BOLD if note == 'формула' else Font()
    c = ws.cell(i, 2, val)
    c.border = box
    if note == 'формула':
        c.fill = INPUT
    ws.cell(i, 3, note).font = Font(size=9, color='808080')
for rr in (12, 13, 18):
    ws.cell(rr, 2).number_format = '0.0%'
for rr in (4, 7, 8, 9, 11, 14, 15, 16, 17):
    ws.cell(rr, 2).number_format = '0'
ws.column_dimensions['A'].width = 40
ws.column_dimensions['B'].width = 16

# 5. Бланк ответов
ws = wb.create_sheet('Бланк ответов')
sheet_title(ws, 'Бланк ответов', 'Заполни только жёлтые ячейки. По этому листу я буду проверять.')
form = [
    ('Задание 1. SQL', '', ''),
    ('1a. Коды после 10.04.2022', '', 'список через запятую'),
    ('1b. Уникальных кодов в Москве', '', 'число'),
    ('1c. Коды с <2 операций', '', 'код — территория, по одному в строке'),
    ('1d. Москва + максимальный срок', '', 'число'),
    ('Задание 2. Вероятность', '', ''),
    ('2a. Все три брак, доля', '', 'число (например 0,000512)'),
    ('2b. Все три брак, %', '', 'число'),
    ('2c. Хотя бы одно брак, доля', '', 'бонус, если сделаешь'),
    ('Задание 3. Верификация', '', ''),
    ('3a. Документов x3 в день', '', 'число'),
    ('3b. Верифицировано сейчас, в день', '', 'число'),
    ('3c. Текущая доля', '', 'в процентах'),
    ('3d. Нужно в день для +5 п.п.', '', 'число'),
    ('3e. Прирост в день', '', 'число'),
    ('3f. Прирост в неделю (5 дней)', '', 'число'),
    ('3g. Какая доля x3 нужна', '', 'в процентах'),
    ('Задание 4. Анализ данных', '', ''),
    ('4a. Всего записей', '', 'число'),
    ('4b. Различных статусов', '', 'число'),
    ('4c. Самый частый статус и его количество', '', 'например: 1 — 132'),
    ('4d. Записей за 2021', '', 'число'),
    ('4e. Записей за 2022', '', 'число'),
    ('4f. Записей 2018–2019', '', 'число'),
    ('4g. Записей 2020–2021', '', 'число'),
    ('4h. Записей 2022–2023', '', 'число'),
    ('4i. Уникальных ВСП всего', '', 'число'),
    ('4j. Уникальных ВСП у ГОСБ 8589', '', 'число'),
    ('4k. Контрольная сумма по годам', '', 'должна совпасть с 4a'),
]
r = 3
addr = {}
for a_, b_, note in form:
    if b_ == '' and note == '':
        ws.cell(r, 1, a_).font = Font(bold=True, size=13)
        ws.cell(r, 1).fill = HEAD
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        r += 1
        continue
    ws.cell(r, 1, a_).alignment = Alignment(wrap_text=True, vertical='center')
    c = ws.cell(r, 2)
    c.fill = INPUT
    c.border = box
    ws.cell(r, 3, note).font = Font(size=9, color='808080')
    ws.row_dimensions[r].height = 30 if a_.startswith('1c') else 22
    addr[a_.split('.')[0]] = f'B{r}'
    r += 1
ws.column_dimensions['A'].width = 46
ws.column_dimensions['B'].width = 34
ws.column_dimensions['C'].width = 40

wb.save(EV / 'Вечерний_вариант.xlsx')
print('workbook saved')

# ─────────────────────────── ключ ответов ───────────────────────────
key = {
    'addresses': addr,
    'values': {
        '1a': ', '.join(ans1['a']),
        '1b': ans1['b'],
        '1c': '\n'.join(f'{c} — {t}' for c, t in ans1['c']),
        '1d': ans1['d'],
        '2a': round(ans2['all'], 6),
        '2b': round(ans2['all'] * 100, 4),
        '2c': round(ans2['atleast'], 6),
        '3a': ans3['x'][2],
        '3b': ans3['verified'],
        '3c': round(ans3['share'] * 100, 1),
        '3d': ans3['need'],
        '3e': ans3['per_day'],
        '3f': ans3['week5'],
        '3g': round(ans3['x3_share'] * 100, 1),
        '4a': ans4['rows'],
        '4b': ans4['statuses'],
        '4c': f"{ans4['top_status']} — {ans4['top_status_n']}",
        '4d': ans4['y2021'],
        '4e': ans4['y2022'],
        '4f': ans4['biennium']['2018-2019'],
        '4g': ans4['biennium']['2020-2021'],
        '4h': ans4['biennium']['2022-2023'],
        '4i': ans4['unique_vsp'],
        '4j': ans4['vsp_8589'],
        '4k': ans4['sum_year'],
    },
    'status_counts': dict(cnt_status),
    'year_counts': dict(cnt_year),
    'by_osb': ans4['by_osb'],
    'sql': {'a': ans1['a'], 'b': ans1['b'], 'c': ans1['c'], 'd': ans1['d']},
}
(EV / 'answers_key.json').write_text(json.dumps(key, ensure_ascii=False, indent=1), encoding='utf-8')
print(json.dumps(key['values'], ensure_ascii=False, indent=1))
