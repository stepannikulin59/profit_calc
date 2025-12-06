import getpass
import os
import string
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import messagebox, ttk

import openpyxl


# Динамическое название файла Excel
def get_filename():
    username = getpass.getuser()
    return f'{username}.xlsx'


filename = get_filename()

# Доступные символы для ввода
allowed = string.digits

# Инициализация Excel файла
if not os.path.exists(filename):
    wb = openpyxl.Workbook()
    ws = wb.active

    ws['A1'] = 'date'
    ws['B1'] = 'operation'
    ws['C1'] = 'sum'

    wb.save(filename)


# Фильтр символов в поле ввода
def validate_input_rub(new_value):
    if new_value == '':
        return True

    for char in new_value:
        if char not in allowed:
            return False

    return True


def validate_input_kop(new_value):
    if new_value == '':
        return True

    if len(new_value) > 2:
        return False

    for char in new_value:
        if char not in allowed:
            return False

    return True


# Подсчёт итогов
def calc_total():
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    profit = 0.00
    cost = 0.00

    for row in ws.iter_rows(min_row=2):
        operation_value = row[1].value
        cell_value = row[2].value

        if operation_value == 'profit':
            profit += cell_value
        elif operation_value == 'cost':
            cost += cell_value

    profit_total.set(f'{profit:,.2f}'.replace(',', ' '))
    cost_total.set(f'{-cost:,.2f}'.replace(',', ' '))
    balance_total.set(f'{(profit - cost):,.2f}'.replace(',', ' '))

    # Цвет баланса
    balance = profit - cost
    balance_label.config(bg='green' if balance >= 0 else 'red')


# Кнопка 'Применить'
def on_apply():
    if type_operation.get() == 1:
        operation_value = 'profit'
    else:
        operation_value = 'cost'

    rub_str = input_rub.get()
    kop_str = input_kop.get()

    rub_is_zero = rub_str.strip() == '' or int(rub_str or 0) == 0
    kop_is_zero = kop_str.strip() == '' or int(kop_str or 0) == 0

    if rub_is_zero and kop_is_zero:
        messagebox.showwarning('Ошибка', 'Введите сумму', parent=root)
        return

    rub = int(rub_str) if rub_str != '' else 0
    kop = int(kop_str) if kop_str != '' else 0

    amount = rub + kop / 100.0

    wb = openpyxl.load_workbook(filename)
    ws = wb.active

    half_year = datetime.today() - timedelta(days=182)

    if ws.max_row >= 2:
        first_date_operation = ws['A2'].value

        if first_date_operation < half_year:
            ws.delete_rows(2)

    row = ws.max_row + 1

    ws[f'A{row}'] = datetime.today()
    ws[f'B{row}'] = operation_value
    ws[f'C{row}'] = float(amount)

    wb.save(filename)

    input_rub.delete(0, 'end')
    input_kop.delete(0, 'end')

    calc_total()
    load_operations()


# Удалить операцию по двойному клику
def delete_operation(date_str):
    wb = openpyxl.load_workbook(filename)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        cell_value = ws[f'A{row}'].value

        if isinstance(cell_value, datetime):
            cell_str = cell_value.strftime('%d.%m.%Y %H:%M:%S')
        else:
            cell_str = str(cell_value)

        if cell_str == date_str:
            ws.delete_rows(row)
            break

    wb.save(filename)
    calc_total()


def load_operations():
    for row in operations_tree.get_children():
        operations_tree.delete(row)

    wb = openpyxl.load_workbook(filename)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        date_operation, operation_value, amount = row

        date_str = date_operation.strftime('%d.%m.%Y %H:%M:%S')
        op_str = 'Доход' if operation_value == 'profit' else 'Расход'
        amount_str = f'{amount:,.2f}'.replace(',', ' ')

        operations_tree.insert('',0, values=(date_str, op_str, amount_str), tags=(date_str,))


def on_double_click(event):
    item_id = operations_tree.focus()
    if not item_id:
        return

    tags = operations_tree.item(item_id, 'tags')
    if not tags:
        return

    date_str = tags[0]
    delete_operation(date_str)
    load_operations()


# Запуск Tkinter
root = tk.Tk()
root.title('Учёт доходов и расходов')
root.minsize(550, 250)

profit_total = tk.StringVar(value='0.00')
cost_total = tk.StringVar(value='0.00')
balance_total = tk.StringVar(value='0.00')

frame_total = tk.Frame(root)
frame_total.pack(pady=10)

tk.Label(frame_total, text='Доходы: ').grid(row=0, column=0, padx=5)
tk.Label(frame_total, textvariable=profit_total).grid(row=0, column=1, padx=5)

tk.Label(frame_total, text='Расходы: ').grid(row=0, column=2, padx=5)
tk.Label(frame_total, textvariable=cost_total).grid(row=0, column=3, padx=5)

tk.Label(frame_total, text='Баланс: ').grid(row=0, column=5, padx=5)
balance_label = tk.Label(frame_total, textvariable=balance_total)
balance_label.grid(row=0, column=6, padx=5)

calc_total()

type_operation = tk.IntVar(value=1)

frame_operation = tk.Frame(root)
frame_operation.pack(pady=10)

tk.Label(frame_operation, text='Операция').grid(row=0, column=0, padx=5)
tk.Radiobutton(frame_operation, text='1. Добавить доход', variable=type_operation, value=1).grid(row=0, column=1, padx=5)
tk.Radiobutton(frame_operation, text='2. Добавить расход', variable=type_operation, value=2).grid(row=0, column=2, padx=5)

frame_input = tk.Frame(root)
frame_input.pack(pady=10)

tk.Label(frame_input, text='Сумма: ').grid(row=0, column=0, padx=5)

vcmd_rub = (root.register(validate_input_rub), '%P')
vcmd_kop = (root.register(validate_input_kop), '%P')

input_rub = tk.Entry(frame_input, width=10, validate='key', validatecommand=vcmd_rub)
input_rub.grid(row=0, column=1, padx=5)
tk.Label(frame_input, text='руб.').grid(row=0, column=2, padx=5)

input_kop = tk.Entry(frame_input, width=5, validate='key', validatecommand=vcmd_kop)
input_kop.grid(row=0, column=3, padx=5)
tk.Label(frame_input, text='коп.').grid(row=0, column=4, padx=5)

frame_button = tk.Frame(root)
frame_button.pack(pady=10)

tk.Button(frame_button, text='Применить', command=on_apply).pack()

operations_frame = tk.Frame(root)
operations_frame.pack(pady=10, fill='both', expand=True)

operations_tree = ttk.Treeview(operations_frame, columns=('date', 'op', 'sum'), show='headings', height=8)
operations_tree.heading('date', text='Дата/время')
operations_tree.heading('op', text='Операция')
operations_tree.heading('sum', text='Сумма')

operations_tree.column('date', width=160)
operations_tree.column('op', width=100)
operations_tree.column('sum', width=100)

operations_tree.pack(side='left', fill='both', expand=True)

scrollbar = ttk.Scrollbar(operations_frame, orient='vertical', command=operations_tree.yview)
scrollbar.pack(side='right', fill='y')

operations_tree.configure(yscrollcommand=scrollbar.set)

operations_tree.bind('<Double-1>', on_double_click)

load_operations()

root.mainloop()