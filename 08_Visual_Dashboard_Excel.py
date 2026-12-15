import os
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Real_Company_Data')

# 1. Загружаем и чистим базу 50 000 сделок и справочник закупок
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

df = pd.merge(sales, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')
df = df[(df['Закупка_AMD'].notna()) & (df['Закупка_AMD'] > 0)].copy()

df['Выручка_AMD'] = df['Кол_во'] * df['Цена_прод']
df['Прибыль_AMD'] = (df['Цена_прод'] - df['Закупка_AMD']) * df['Кол_во']

# 2. Вытаскиваем Месяц из даты (формат даты "15.10.2026" -> берем символы с 3 по 5 -> "10")
df['Номер_месяца'] = df['Дата'].astype(str).str[3:5]
month_names = {'10': 'Октябрь', '11': 'Ноябрь', '12': 'Декабрь'}
df['Месяц'] = df['Номер_месяца'].map(month_names)

# Таблица 1: Динамика выручки и прибыли по месяцам
monthly_trend = df.groupby(['Номер_месяца', 'Месяц'], as_index=False).agg(
    Выручка_AMD=('Выручка_AMD', 'sum'),
    Чистая_прибыль_AMD=('Прибыль_AMD', 'sum')
).sort_values(by='Номер_месяца').drop(columns=['Номер_месяца'])

# Таблица 2: Прибыль по складам
filial_chart_data = df.groupby('Склад', as_index=False)['Прибыль_AMD'].sum().sort_values(by='Прибыль_AMD', ascending=False)

# 3. Записываем данные в Excel и АВТОМАТИЧЕСКИ СТРОИМ ГРАФИКИ
output_path = os.path.join(desktop, 'Executive_Dashboard.xlsx')
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    monthly_trend.to_excel(writer, sheet_name='Дашборд_Директора', startrow=1, startcol=1, index=False)
    filial_chart_data.to_excel(writer, sheet_name='Дашборд_Директора', startrow=8, startcol=1, index=False)

    ws = writer.sheets['Дашборд_Директора']
    
    # Заголовок дашборда
    ws['B1'] = "УПРАВЛЕНЧЕСКИЙ ДАШБОРД: ДИНАМИКА И ФИЛИАЛЫ (4 КВАРТАЛ 2026)"
    ws['B1'].font = Font(size=14, bold=True, color='1F4E78')

    # Оформляем шапки обеих таблиц
    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True)
    for row_idx in [2, 9]:  # Шапки таблиц находятся в строках 2 и 9
        for col_idx in range(2, 5):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')

    # Форматируем числа и раздвигаем столбцы
    for row in ws.iter_rows(min_row=3, max_row=15, min_col=2, max_col=4):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 24

    # === ГРАФИК 1: СТОЛБЧАТАЯ ДИАГРАММА ПО МЕСЯЦАМ (Справа от первой таблицы в ячейке F2) ===
    chart1 = BarChart()
    chart1.title = "Динамика Выручки и Прибыли по месяцам (AMD)"
    chart1.style = 10
    chart1.y_axis.title = "Сумма (AMD)"
    data1 = Reference(ws, min_col=3, max_col=4, min_row=2, max_row=5)
    cats1 = Reference(ws, min_col=2, min_row=3, max_row=5)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.width = 16
    chart1.height = 8
    ws.add_chart(chart1, "F2")

    # === ГРАФИК 2: СРАВНЕНИЕ СКЛАДОВ ПО ПРИБЫЛИ (Справа от второй таблицы в ячейке F18) ===
    chart2 = BarChart()
    chart2.title = "Чистая прибыль по филиалам за квартал (AMD)"
    chart2.style = 11
    data2 = Reference(ws, min_col=3, min_row=9, max_row=13)
    cats2 = Reference(ws, min_col=2, min_row=10, max_row=13)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    chart2.legend = None
    chart2.width = 16
    chart2.height = 8
    ws.add_chart(chart2, "F18")

print("ГОТОВО! Открой файл Executive_Dashboard.xlsx на Рабочем столе — внутри уже построены два графика!")
