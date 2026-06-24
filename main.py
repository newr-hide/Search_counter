import openpyxl



COUNTER_GIS = r"D:\PROJECTS_GIS\COUNTER_SEARCH\Экспорт сведений о приборах учета от 24.06.2026 06-29.xlsx"
COUNTER_BD = r"D:\PROJECTS_GIS\COUNTER_SEARCH\20260624_10_30_ПУ-РСО_1.xlsx"

# Загружаем оба файла Excel
workbook1 = openpyxl.load_workbook(COUNTER_BD)
workbook2 = openpyxl.load_workbook(COUNTER_GIS)

# Получаем листы (предполагаем, что данные на первом листе)
sheet1 = workbook1.active
sheet2 = workbook2.active

accounts_doc2 = set()
for row in sheet2.iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):# Данные из ГИСА
    if row[0] is not None:  # Пропускаем пустые ячейки
        accounts_doc2.add(str(row[0]))


# Создаём новый лист для результатов
result_workbook = openpyxl.Workbook()
result_sheet = result_workbook.active
result_sheet.title = "Уникальные номера счетчиков"

# Копируем заголовок из первого документа
header = sheet1.cell(row=1, column=2).value
result_sheet.cell(row=1, column=1, value=header)

# Перебираем счетчики из БД
current_row = 2
for row in sheet1.iter_rows(min_row=2, min_col=2, max_col=2, values_only=True):
    account = row[0]
    if account is not None and str(account) not in accounts_doc2:
        # Если счёта нет во втором документе, добавляем его в результат
        result_sheet.cell(row=current_row, column=1, value=account)
        current_row += 1

# print(accounts_doc2)
# Сохраняем результат в новый файл
result_workbook.save('уникальные_счетчики.xlsx')

print("Обработка завершена! Результат сохранён в 'уникальные_счетчики.xlsx'")