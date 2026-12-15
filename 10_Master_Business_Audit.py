import os
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Real_Company_Data')

print("Запускаем полный аудит бизнеса...")

# ==============================================================================
# 1. ЗАГРУЗКА И АВТО-ЧИСТКА ВСЕХ ВХОДНЫХ ДАННЫХ
# ==============================================================================
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

inv = pd.read_excel(os.path.join(folder, 'Sklad_Ostatki_Fakt.xlsx'))
inv['Артикул'] = inv['Артикул'].astype(str).str.strip().str.upper()
inv = inv[~inv['Артикул'].str.startswith('UNKNOWN')].copy()

df = pd.merge(sales, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')
errors_1c = df[(df['Закупка_AMD'].isna()) | (df['Закупка_AMD'] <= 0)][['Артикул', 'Товар', 'Закупка_AMD']].drop_duplicates()

clean_df = df[(df['Закупка_AMD'].notna()) & (df['Закупка_AMD'] > 0)].copy()
clean_df['Выручка_AMD'] = clean_df['Кол_во'] * clean_df['Цена_прод']
clean_df['Прибыль_AMD'] = (clean_df['Цена_прод'] - clean_df['Закупка_AMD']) * clean_df['Кол_во']
clean_df['Месяц'] = clean_df['Дата'].astype(str).str[3:5].map({'10': '10_Октябрь', '11': '11_Ноябрь', '12': '12_Декабрь'})

# ==============================================================================
# 2. РАСЧЕТ ВСЕХ 6 УПРАВЛЕНЧЕСКИХ БЛОКОВ
# ==============================================================================
# Блок 1: Динамика и Филиалы
monthly_df = clean_df.groupby('Месяц', as_index=False)[['Выручка_AMD', 'Прибыль_AMD']].sum().sort_values('Месяц')
filial_df = clean_df.groupby('Склад', as_index=False)[['Выручка_AMD', 'Прибыль_AMD']].sum().sort_values('Прибыль_AMD', ascending=False)

# Блок 2: Матрица ABC-XYZ по чистой прибыли
piv_m = pd.pivot_table(clean_df, values='Прибыль_AMD', index=['Артикул', 'Товар', 'Категория'], columns='Месяц', aggfunc='sum', fill_value=0).reset_index()
piv_m['Итого_прибыль'] = piv_m['10_Октябрь'] + piv_m['11_Ноябрь'] + piv_m['12_Декабрь']
piv_m = piv_m.sort_values('Итого_прибыль', ascending=False).reset_index(drop=True)

piv_m['Доля_%'] = piv_m['Итого_прибыль'] / piv_m['Итого_прибыль'].sum()
piv_m['Накоп_доля'] = piv_m['Доля_%'].cumsum()
piv_m['ABC'] = np.where(piv_m['Накоп_доля'] <= 0.80, 'A', np.where(piv_m['Накоп_доля'] <= 0.95, 'B', 'C'))

m_cols = ['10_Октябрь', '11_Ноябрь', '12_Декабрь']
piv_m['CV'] = piv_m[m_cols].std(axis=1, ddof=0) / piv_m[m_cols].mean(axis=1).replace(0, np.nan)
piv_m['XYZ'] = np.where(piv_m['CV'] <= 0.10, 'X', np.where(piv_m['CV'] <= 0.25, 'Y', 'Z'))
piv_m['Группа'] = piv_m['ABC'] + piv_m['XYZ']

# Блок 3: Убыточные сделки из-за скидок
loss_deals = clean_df[(clean_df['Кол_во'] > 0) & (clean_df['Прибыль_AMD'] < 0)]
bad_mgr = loss_deals.groupby('Менеджер', as_index=False).agg(Убыточных_сделок=('Артикул', 'count'), Прямой_убыток_AMD=('Прибыль_AMD', 'sum')).sort_values('Прямой_убыток_AMD')

# Блок 4: KPI Менеджеров
ship = clean_df[clean_df['Кол_во'] > 0]
ret = clean_df[clean_df['Кол_во'] < 0]
kpi_mgr = ship.groupby('Менеджер', as_index=False).agg(Отгружено_шт=('Кол_во', 'sum'), Выручка_AMD=('Выручка_AMD', 'sum'), Прибыль_AMD=('Прибыль_AMD', 'sum'), Ср_скидка=('Скидка_%', 'mean'))
ret_mgr = ret.groupby('Менеджер', as_index=False).agg(Возврат_шт=('Кол_во', lambda x: abs(x.sum())))
kpi_mgr = pd.merge(kpi_mgr, ret_mgr, on='Менеджер', how='left').fillna(0)
kpi_mgr['Рентабельность_%'] = (kpi_mgr['Прибыль_AMD'] / kpi_mgr['Выручка_AMD']) * 100
kpi_mgr = kpi_mgr.sort_values('Прибыль_AMD', ascending=False)

# Блок 5: Прогноз дефицита (заказ на 14 дней)
speed = ship.groupby('Артикул', as_index=False)['Кол_во'].sum().rename(columns={'Кол_во': 'Продано_90д'})
speed['Расход_в_день'] = speed['Продано_90д'] / 90.0
forecast = pd.merge(inv[['Артикул', 'Наименование', 'Факт_ТСД_шт']], speed, on='Артикул', how='left').fillna(0)
forecast = pd.merge(forecast, zakupka[['Артикул', 'Закупка_AMD']], on='Артикул', how='left').fillna(0)
forecast['Хватит_на_дней'] = (forecast['Факт_ТСД_шт'] / forecast['Расход_в_день'].replace(0, 0.01)).round(1)
forecast['К_заказу_шт'] = np.maximum(0, np.ceil(forecast['Расход_в_день'] * 14) - forecast['Факт_ТСД_шт'])
forecast['Бюджет_AMD'] = forecast['К_заказу_шт'] * forecast['Закупка_AMD']
urgent_order = forecast[forecast['Хватит_на_дней'] <= 7].sort_values('Хватит_на_дней')

# ==============================================================================
# 3. СБОРКА И КОРПОРАТИВНЫЙ ДИЗАЙН ЕДИНОГО ОТЧЕТА EXCEL
# ==============================================================================
out_file = os.path.join(desktop, 'FULL_BUSINESS_REPORT.xlsx')
with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
    monthly_df.to_excel(writer, sheet_name='1_Дашборд', startrow=1, startcol=1, index=False)
    filial_df.to_excel(writer, sheet_name='1_Дашборд', startrow=8, startcol=1, index=False)
    piv_m.to_excel(writer, sheet_name='2_Матрица_ABC_XYZ', index=False)
    bad_mgr.to_excel(writer, sheet_name='3_Убытки_Скидки', index=False)
    kpi_mgr.to_excel(writer, sheet_name='4_KPI_Менеджеров', index=False)
    urgent_order.to_excel(writer, sheet_name='5_Срочный_Заказ', index=False)
    errors_1c.to_excel(writer, sheet_name='6_Ошибки_1С', index=False)

    # Стилизация
    h_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    h_font = Font(color='FFFFFF', bold=True)
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')

    for s_name in writer.sheets:
        ws = writer.sheets[s_name]
        if s_name != '1_Дашборд':
            for cell in ws[1]:
                cell.fill = h_fill
                cell.font = h_font
                cell.alignment = Alignment(horizontal='center')
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.0'
                    if cell.value < 0:
                        cell.fill = red_fill
                elif cell.value == 'AX':
                    cell.fill = green_fill
                elif cell.value == 'CZ':
                    cell.fill = red_fill
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max(max_len + 4, 14)

    # Графики на 1-й лист
    ws1 = writer.sheets['1_Дашборд']
    ws1['B1'] = "СВОДНЫЙ УПРАВЛЕНЧЕСКИЙ ОТЧЕТ (4 КВАРТАЛ 2026)"
    ws1['B1'].font = Font(size=14, bold=True, color='1F4E78')
    for r in [2, 8]:
        for c in range(2, 5):
            ws1.cell(r, c).fill = h_fill
            ws1.cell(r, c).font = h_font

    ch1 = BarChart()
    ch1.title = "Выручка и Прибыль по месяцам (AMD)"
    ch1.y_axis.scaling.min = 0           # Честная шкала от нуля
    ch1.x_axis.delete = False            # Показываем подписи месяцев снизу
    ch1.y_axis.delete = False            # Показываем шкалу цифр слева
    ch1.add_data(Reference(ws1, min_col=3, max_col=4, min_row=2, max_row=5), titles_from_data=True)
    ch1.set_categories(Reference(ws1, min_col=2, min_row=3, max_row=5))
    ws1.add_chart(ch1, "F2")

    ch2 = BarChart()
    ch2.title = "Прибыль по филиалам (AMD)"
    ch2.y_axis.scaling.min = 0           # Честная шкала от нуля
    ch2.x_axis.delete = False            # Показываем названия складов снизу
    ch2.y_axis.delete = False            # Показываем шкалу цифр слева
    ch2.add_data(Reference(ws1, min_col=4, min_row=9, max_row=13), titles_from_data=True)
    ch2.set_categories(Reference(ws1, min_col=2, min_row=10, max_row=13))
    ch2.legend = None
    ws1.add_chart(ch2, "F18")
print("ГОТОВО! Главный отчет FULL_BUSINESS_REPORT.xlsx (6 вкладок + 2 графика) сохранен на Рабочем столе!")
