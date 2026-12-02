import msvcrt
import random
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook

FILE = Path(__file__).with_name('journal.xlsx')


def read_name(prompt):
    while True:
        print(prompt, end='', flush=True)
        chars = []
        while True:
            ch = msvcrt.getwch()
            if ch == '\x1b':
                print()
                return None
            if ch in ('\x00', '\xe0'):
                msvcrt.getwch()
                continue
            if ch == '\r':
                print()
                break
            if ch == '\b':
                if chars:
                    chars.pop()
                    print('\b \b', end='', flush=True)
            elif ch.isprintable():
                chars.append(ch)
                print(ch, end='', flush=True)
        name = ''.join(chars).strip()
        if name:
            return name
        print('Поле не может быть пустым.')


def save_record(last, first, ticket):
    while True:
        try:
            wb = load_workbook(FILE) if FILE.exists() else Workbook()
            try:
                ws = wb.active
                if not FILE.exists():
                    ws.append(['Last name', 'First name', 'Номер билета', 'Дата и время'])
                ws.append([last, first, ticket, datetime.now()])
                wb.save(FILE)
            finally:
                wb.close()
            return
        except PermissionError:
            print('Закройте journal.xlsx в Excel и нажмите Enter для повторной попытки.')
            input()


def main():
    print('Для выхода нажмите ESC.')
    while True:
        last = read_name('Last name: ')
        if last is None:
            break
        first = read_name('First name: ')
        if first is None:
            break
        ticket = random.randint(1, 20)
        print(f'Билет № {ticket}')
        save_record(last, first, ticket)
        print('Запись сохранена.\n')


if __name__ == '__main__':
    main()
