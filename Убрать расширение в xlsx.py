import openpyxl

# Название файла
filename = 'Ревизии.xlsx'
output_filename = 'modified.xlsx'  # или можете перезаписать исходный файл

# Открываем файл
wb = openpyxl.load_workbook(filename)
ws = wb.active

# Проходим по всем ячейкам первого столбца
for row in ws.iter_rows(min_row=1, max_col=1):
    cell = row[0]
    if cell.value and isinstance(cell.value, str):
        # Удаляем '.py' из строки, если есть
        cell.value = cell.value.replace('.log', '')

# Сохраняем изменения
wb.save(output_filename)
print(f"Изменения сохранены в файл: {output_filename}")