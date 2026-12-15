import os
import pandas as pd
import numpy as np
pd.options.display.float_format = '{:,.2f}'.format
# Автоматически определяем папку, где лежит сам файл скрипта (Рабочий стол)
base_dir = os.path.dirname(os.path.abspath(__file__))
folder = os.path.join(base_dir, 'Real_Company_Data')

# ==============================================================================
# ЭТАП 1: ЧТЕНИЕ И ЖЕСТКАЯ ЗАЧИСТКА 50 000 СТРОК ИЗ 1С
# ==============================================================================
# skiprows=4 пропускает 4 верхние строки с названием фирмы и подписью главбуха
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4)

# 1. Удаляем 50 пустых строк, которые затесались в выгрузку
sales = sales.dropna(how='all').copy()

# 2. Лечим "кривые" артикулы: убираем пробелы по краям и переводим все буквы в ЗАГЛАВНЫЕ
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()

# 3. Лечим цены: меняем запятую на точку ("1250,50" -> "1250.50") и превращаем текст в число float
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

# ==============================================================================
# ЭТАП 2: ПОДТЯГИВАЕМ ЗАКУПОЧНЫЕ ЦЕНЫ И ИЩЕМ ОШИБКИ ОПЕРАТОРОВ 1С
# ==============================================================================
zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

# Объединяем продажи и справочник закупок (аналог ВПР)
df = pd.merge(sales, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')

# Выделяем товары, где оператор 1С забыл поставить закупочную цену (пусто или 0)
errors_1c = df[(df['Закупка_AMD'].isna()) | (df['Закупка_AMD'] <= 0)].copy()

# Для честного расчета прибыли оставляем только строки с нормальной закупочной ценой
clean_df = df[(df['Закупка_AMD'].notna()) & (df['Закупка_AMD'] > 0)].copy()

# ==============================================================================
# ЭТАП 3: ФИНАНСОВЫЙ АУДИТ И ПОИСК МЕНЕДЖЕРА-ВРЕДИТЕЛЯ
# ==============================================================================
clean_df['Выручка_AMD'] = clean_df['Кол_во'] * clean_df['Цена_прод']
clean_df['Себестоимость_AMD'] = clean_df['Кол_во'] * clean_df['Закупка_AMD']
clean_df['Прибыль_AMD'] = clean_df['Выручка_AMD'] - clean_df['Себестоимость_AMD']

# Ищем сделки, проданные В МИНУС (исключая возвраты товара, где Кол_во < 0)
loss_deals = clean_df[(clean_df['Кол_во'] > 0) & (clean_df['Прибыль_AMD'] < 0)].copy()

# Рейтинг менеджеров по убыточным сделкам (кто больше всех наторговал в минус)
bad_managers = loss_deals.groupby('Менеджер', as_index=False).agg(
    Убыточных_сделок=('Артикул', 'count'),
    Сумма_убытка_AMD=('Прибыль_AMD', 'sum')
).sort_values(by='Сумма_убытка_AMD', ascending=True) # Сортируем от самого большого минуса

# Общая прибыль по складам (филиалам)
filial_profit = clean_df.groupby('Склад', as_index=False).agg(
    Выручка_AMD=('Выручка_AMD', 'sum'),
    Чистая_прибыль_AMD=('Прибыль_AMD', 'sum')
).sort_values(by='Чистая_прибыль_AMD', ascending=False)
#Общая выручка по категориям товаров
category_profit = clean_df.groupby('Категория', as_index=False).agg(
    Выручка_AMD=('Выручка_AMD', 'sum'),
    Чистая_прибыль_AMD=('Прибыль_AMD', 'sum')
).sort_values(by='Чистая_прибыль_AMD', ascending=False)
#  Считаем товары, проданные со скидкой 35% (без цикла, одной фильтрацией!)
skidka_35 = clean_df[clean_df['Скидка_%'] == 35]
total_qty_35 = skidka_35['Кол_во'].sum()
# ==============================================================================
# ЭТАП 4: АУДИТ ИНВЕНТАРИЗАЦИИ СКЛАДА (НЕДОСТАЧИ И ПЕРЕСОРТ)
# ==============================================================================
inv = pd.read_excel(os.path.join(folder, 'Sklad_Ostatki_Fakt.xlsx'))
inv['Артикул'] = inv['Артикул'].astype(str).str.strip().str.upper()

inv = pd.merge(inv, zakupka[['Артикул', 'Закупка_AMD']], on='Артикул', how='left')
inv['Разница_шт'] = inv['Факт_ТСД_шт'] - inv['Учет_1С_шт']
inv['Сумма_расхождения_AMD'] = inv['Разница_шт'] * inv['Закупка_AMD'].fillna(0)

# Топ-5 самых крупных недостач в деньгах
top5_shortages = inv[inv['Разница_шт'] < 0].sort_values(by='Сумма_расхождения_AMD', ascending=True).head(5)

# Неопознанные товары на складе (которых нет в базе 1С)
unknown_items = inv[inv['Закупка_AMD'].isna()]

# ==============================================================================
# ЭТАП 5: СОХРАНЯЕМ ГОТОВЫЙ АУДИТ ДЛЯ ГЕНЕРАЛЬНОГО ДИРЕКТОРА
# ==============================================================================
from openpyxl.styles import Font, PatternFill, Alignment

output_path = os.path.join(base_dir, 'Director_Audit_50K.xlsx')

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    filial_profit.to_excel(writer, sheet_name='1_Прибыль_филиалов', index=False)
    bad_managers.to_excel(writer, sheet_name='2_Убытки_менеджеров', index=False)
    top5_shortages.to_excel(writer, sheet_name='3_Топ5_недостач_склада', index=False)
    unknown_items.to_excel(writer, sheet_name='4_Левый_товар_на_складе', index=False)
    errors_1c[['Артикул', 'Товар', 'Закупка_AMD']].drop_duplicates().to_excel(writer, sheet_name='5_Ошибки_базы_1С', index=False)
    category_profit.to_excel(writer, sheet_name='6_Прибыль_по_категориям', index=False)

    # === АВТОМАТИЧЕСКИЙ ДИЗАЙН ВСЕХ ЛИСТОВ ===
    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid') # Темно-синяя шапка
    header_font = Font(color='FFFFFF', bold=True, size=11)                               # Белый жирный шрифт
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')    # Светло-красный фон для минусов
    red_font = Font(color='9C0006', bold=True)                                             # Темно-красный текст

    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        
        # 1. Красим первую строку (шапку)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # 2. Проходим по всем ячейкам с данными: форматируем числа и подсвечиваем отрицательные значения
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0' # Красивые пробелы в больших числах
                    if cell.value < 0:
                        cell.fill = red_fill
                        cell.font = red_font

        # 3. Автоматически раздвигаем ширину каждого столбца под длину текста
        for col in ws.columns:
            max_length = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max_length + 5

print("Готово! Отчет оформлен в корпоративном стиле и сохранен в Director_Audit_50K.xlsx")
