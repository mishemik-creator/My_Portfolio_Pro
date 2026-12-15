import os
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Real_Company_Data')

# 1. Загружаем продажи (50 000 строк) и считаем чистый спрос за 90 дней (без возвратов)
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()

# Берем только реальные отгрузки (Кол_во > 0)
real_sales = sales[sales['Кол_во'] > 0].groupby('Артикул', as_index=False).agg(
    Продано_за_90_дней=('Кол_во', 'sum')
)
# Считаем среднедневной расход (за квартал = 90 дней)
real_sales['Расход_в_день_шт'] = real_sales['Продано_за_90_дней'] / 90.0

# 2. Загружаем фактические остатки со склада (после инвентаризации ТСД)
inv = pd.read_excel(os.path.join(folder, 'Sklad_Ostatki_Fakt.xlsx'))
inv['Артикул'] = inv['Артикул'].astype(str).str.strip().str.upper()

# Отсекаем неопознанный товар UNKNOWN, оставляем только рабочие артикулы
inv = inv[~inv['Артикул'].str.startswith('UNKNOWN')].copy()

# 3. Загружаем закупочные цены (чтобы посчитать бюджет на закупку)
zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

# 4. Объединяем: Остатки + Скорость продаж + Закупочные цены
forecast = pd.merge(inv[['Артикул', 'Наименование', 'Факт_ТСД_шт']], real_sales, on='Артикул', how='left')
forecast = pd.merge(forecast, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')

forecast['Продано_за_90_дней'] = forecast['Продано_за_90_дней'].fillna(0)
forecast['Расход_в_день_шт'] = forecast['Расход_в_день_шт'].fillna(0.01) # защита от деления на ноль

# 5. Главная формула логиста: НА СКОЛЬКО ДНЕЙ ХВАТИТ ТЕКУЩЕГО ОСТАТКА
forecast['Хватит_на_дней'] = (forecast['Факт_ТСД_шт'] / forecast['Расход_в_день_шт']).round(1)

# 6. Расчет заказа на 14 дней вперед (Норма запаса = Расход в день * 14)
forecast['Норма_на_14_дней'] = np.ceil(forecast['Расход_в_день_шт'] * 14)
forecast['К_заказу_шт'] = np.maximum(0, forecast['Норма_на_14_дней'] - forecast['Факт_ТСД_шт'])
forecast['Бюджет_закупки_AMD'] = forecast['К_заказу_шт'] * forecast['Закупка_AMD'].fillna(0)

# Ставим светофор срочности
forecast['Статус'] = np.where(forecast['Хватит_на_дней'] <= 3, 'КРИТИЧЕСКИЙ ДЕФИЦИТ (<=3 дн.)',
                     np.where(forecast['Хватит_на_дней'] <= 7, 'СКОРО ЗАКОНЧИТСЯ (4-7 дн.)',
                     np.where(forecast['Хватит_на_дней'] > 45, 'ЗАТОВАРКА / НЕЛИКВИД (>45 дн.)', 'НОРМА')))

# Сортируем от самых срочных позиций к тем, которых хватит надолго
forecast = forecast.sort_values(by='Хватит_на_дней', ascending=True)

# 7. Сохраняем готовый файл для отдела закупок
output_path = os.path.join(desktop, 'Zakaz_Postavshiku_14d.xlsx')
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    # Лист 1: Только то, что нужно срочно заказать (Хватит <= 7 дней)
    urgent = forecast[forecast['Хватит_на_дней'] <= 7]
    urgent.to_excel(writer, sheet_name='1_СРОЧНЫЙ_ЗАКАЗ', index=False)
    
    # Лист 2: Вся база по 500 товарам
    forecast.to_excel(writer, sheet_name='2_Весь_склад_прогноз', index=False)

    # Дизайн Excel
    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True)
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    red_font = Font(color='9C0006', bold=True)

    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.0'
                if isinstance(cell.value, str) and 'КРИТИЧЕСКИЙ' in cell.value:
                    cell.fill = red_fill
                    cell.font = red_font
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

pd.options.display.float_format = '{:,.1f}'.format
print("=== ПРОГНОЗ ДЕФИЦИТА СКЛАДА ЗАВЕРШЕН ===")
print(f"Позиций в критическом дефиците (хватит <= 3 дней): {len(forecast[forecast['Хватит_на_дней'] <= 3])} шт.")
print(f"Общий бюджет на срочную закупку (горизонт 7 дней): {urgent['Бюджет_закупки_AMD'].sum():,.0f} AMD")
print("\n--- ТОП-10 ТОВАРОВ, КОТОРЫЕ ЗАКОНЧАТСЯ ПЕРВЫМИ ---")
print(urgent[['Артикул', 'Наименование', 'Факт_ТСД_шт', 'Расход_в_день_шт', 'Хватит_на_дней', 'К_заказу_шт']].head(10).to_string(index=False))
