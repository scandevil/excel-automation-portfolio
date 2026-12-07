import pandas as pd

# 1. Загружаем данные
df = pd.read_csv('dirty_data.csv')

# 2. Чистим пробелы в именах и городах, приводим города к нижнему регистру
df['client_name'] = df['client_name'].str.strip()
df['city'] = df['city'].str.strip().str.lower()

# 3. Чистим телефоны: оставляем только цифры
df['phone'] = df['phone'].str.replace(r'[^\d]', '', regex=True)

# 4. Удаляем дубликаты (после очистки телефона Иван и Иван станут одинаковыми)
df = df.drop_duplicates()

# 5. Заполняем пропуски в колонке sum нулями
df['sum'] = df['sum'].fillna(0)

# 6. Сохраняем результат в новый Excel файл
df.to_excel('clean_data.xlsx', index=False)

print("Готово! Файл clean_data.xlsx создан.")
print(df)