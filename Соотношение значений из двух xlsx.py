import openpyxl

file1 = '01.xlsx'
file2 = 'Ревизии.xlsx'
output_file = 'RR.xlsx'

# Читаем значения из первого файла (первый столбец) в список, сохраняя порядок
wb1 = openpyxl.load_workbook(file1)
ws1 = wb1.active

values_from_file1 = []
for row in ws1.iter_rows(min_row=1, max_col=1, values_only=True):
    val = row[0]
    if val is not None:
        values_from_file1.append(str(val).strip())

# Читаем второй файл
wb2 = openpyxl.load_workbook(file2)
ws2 = wb2.active
rows_file2 = list(ws2.iter_rows(values_only=True))
header = rows_file2[0]
data_rows = rows_file2[1:]

# Создаем словарь для быстрого поиска: ключ = значение из первого столбца, значение = вся строка
lookup = {}
for row in data_rows:
    key = str(row[0]).strip() if row[0] is not None else ''
    lookup[key] = row

# Создаем новый файл результата
wb_result = openpyxl.Workbook()
ws_result = wb_result.active
ws_result.append(header)

# По порядку значений из file1 добавляем строки из file2 (если есть)
for val in values_from_file1:
    if val in lookup:
        ws_result.append(lookup[val])

wb_result.save(output_file)
print(f"Результат сохранён в {output_file}")