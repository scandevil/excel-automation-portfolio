import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# 1. Загружаем очищенные данные
df = pd.read_excel('clean_data.xlsx')

# 2. Сохраняем их заново (чтобы openpyxl мог с ними работать)
df.to_excel('beautiful_report.xlsx', index=False)

# 3. Открываем файл для форматирования
wb = load_workbook('beautiful_report.xlsx')
ws = wb.active

# 4. Создаем стили
header_font = Font(bold=True, color="FFFFFF")  # Белый жирный шрифт
header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid") # Синий фон
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# 5. Красим заголовки (первая строка)
for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# 6. Рисуем границы для всех данных
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
    for cell in row:
        cell.border = thin_border

# 7. Автоматически подгоняем ширину колонок
for col in ws.columns:
    max_length = 0
    column = col[0].column_letter
    for cell in col:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = (max_length + 2)
    ws.column_dimensions[column].width = adjusted_width

# 8. Добавляем строку "ИТОГО" в самый низ
total_row = ws.max_row + 1
ws.cell(row=total_row, column=1, value="ИТОГО").font = Font(bold=True)

# Считаем сумму по колонке 'sum' (в таблице это колонка E, если считать с A)
# В Excel A=1, B=2, C=3, D=4, E=5. Колонка sum — пятая.
ws.cell(row=total_row, column=5, value=f"=SUM(E2:E{total_row-1})").font = Font(bold=True)

# 9. Сохраняем
wb.save('beautiful_report.xlsx')
print("Готово! Красивый отчет сохранен в beautiful_report.xlsx")