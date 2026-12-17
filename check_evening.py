# -*- coding: utf-8 -*-
"""Проверка вечернего варианта: читает бланк ответов и сверяет с ключом.
Запуск: /root/projects/sber-test/.venv/bin/python check_evening.py [путь к книге]
"""
import json, re, sys
from pathlib import Path
import openpyxl

BASE = Path('/root/projects/sber-trainer/evening')
KEY = json.loads((BASE / 'answers_key.json').read_text(encoding='utf-8'))
BOOK = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / 'Вечерний_вариант.xlsx'


def norm_text(v):
    s = str(v or '').replace('ё', 'е').replace('Ё', 'Е').lower()
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def norm_code(s):
    return norm_text(s).replace(' ', '').replace('—', '-').replace('–', '-')


def parse_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace('\u00a0', ' ').strip().replace('%', '').replace(' ', '')
    s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


def compare(item, got, expected):
    if item in ('1a',):
        a = {norm_code(x) for x in re.split(r'[,;]', str(got or '')) if norm_code(x)}
        b = {norm_code(x) for x in expected.split(',') if norm_code(x)}
        return a == b, f'получено {len(a)}, нужно {len(b)}'
    if item == '1c':
        a = {norm_code(x) for x in re.split(r'[\n;]', str(got or '')) if norm_code(x)}
        b = {norm_code(x) for x in expected.split('\n') if norm_code(x)}
        return a == b, f'получено {len(a)}, нужно {len(b)}'
    if item == '4c':
        nums = re.findall(r'\d+', str(got or ''))
        exp = re.findall(r'\d+', expected)
        return nums[:2] == exp[:2], f'получено {nums[:2]}, нужно {exp[:2]}'
    n = parse_num(got)
    if n is None:
        return False, 'не число'
    e = float(expected)
    ok = abs(n - e) <= max(1e-6, abs(e) * 1e-4)
    return ok, f'получено {n:g}, нужно {e:g}'


def main():
    if not BOOK.exists():
        print('Нет файла:', BOOK)
        return 1
    wb = openpyxl.load_workbook(BOOK, data_only=True)
    ws = wb['Бланк ответов']
    ok_all = True
    total = 0
    right = 0
    for item, addr in KEY['addresses'].items():
        expected = KEY['values'][item]
        got = ws[addr].value
        total += 1
        ok, detail = compare(item, got, expected)
        if ok:
            right += 1
        elif item == '2c' and got in (None, ''):
            detail += ' (бонус, можно не делать)'
        else:
            ok_all = False
        mark = '✓' if ok else ('·' if item == '2c' and got in (None, '') else '✗')
        label = ws.cell(ws[addr].row, 1).value
        print(f'{mark} {label}: {detail}')
    print(f'\nИтог: {right} из {total} пунктов совпало.')
    return 0 if ok_all or right >= total - 1 else 2


if __name__ == '__main__':
    sys.exit(main())
