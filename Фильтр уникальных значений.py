import pandas as pd

# Замените на путь к вашему исходному файлу
input_file = '123.xlsx'

# Имя файла для сохранения результатов
output_file = 'Разделено_на_id.xlsx'

# Загрузка таблицы
df = pd.read_excel(input_file)

# Индекс первой колонки (0-based)
first_col_idx = 0

# Собираем все уникальные значения
unique_values = set()

for cell in df.iloc[:, first_col_idx]:
    if pd.notna(cell):
        parts = [part.strip() for part in str(cell).split(',')]
        unique_values.update(parts)

# Создаем DataFrame с уникальными значениями
result_df = pd.DataFrame({'Уникальные значения': sorted(unique_values)})

# Сохраняем в новый Excel-файл (не забудьте установить openpyxl)
result_df.to_excel(output_file, index=False, engine='openpyxl')

print(f'Уникальные значения успешно сохранены в файл: {output_file}')