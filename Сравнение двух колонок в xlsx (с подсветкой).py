import openpyxl
from openpyxl.styles import PatternFill

filename = '99.xlsx'
wb = openpyxl.load_workbook(filename)
ws = wb.active  # или wb['Имя листа']

# Цвет подсветки — синий
highlight_fill = PatternFill(start_color='0000FF', end_color='0000FF', fill_type='solid')

# Собираем все значения из первого и второго столбца
col1_values = set()
col2_values = set()

# Предполагаем, что данные начинаются с 2 строки (если есть заголовки)
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2):
    val1 = row[0].value
    val2 = row[1].value
    if val1 is not None:
        col1_values.add(str(val1).strip())
    if val2 is not None:
        col2_values.add(str(val2).strip())

# Находим значения, которые есть в одном столбце, но отсутствуют в другом
missing_in_col2 = col1_values - col2_values
missing_in_col1 = col2_values - col1_values

# Теперь проходим по ячейкам и подсвечиваем те, что отсутствуют или не совпадают
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2):
    cell_col1 = row[0]
    cell_col2 = row[1]
    val1 = str(cell_col1.value).strip() if cell_col1.value is not None else ''
    val2 = str(cell_col2.value).strip() if cell_col2.value is not None else ''
    
    # Если значение в первом столбце отсутствует во втором
    if val1 in missing_in_col2:
        cell_col1.fill = highlight_fill
    # Если значение во втором столбце отсутствует в первом
    if val2 in missing_in_col1:
        cell_col2.fill = highlight_fill

# Сохраняем файл
wb.save('comparison_result_' + filename)