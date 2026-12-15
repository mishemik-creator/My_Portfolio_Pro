import os
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

# Ищем папку Real_Company_Data на Рабочем столе
desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Real_Company_Data')

# 1. Загружаем и чистим 50 000 сделок и справочник закупок
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

df = pd.merge(sales, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')
df = df[(df['Закупка_AMD'].notna()) & (df['Закупка_AMD'] > 0)].copy()

df['Выручка_AMD'] = df['Кол_во'] * df['Цена_прод']
df['Прибыль_AMD'] = (df['Цена_прод'] - df['Закупка_AMD']) * df['Кол_во']

# ==============================================================================
# БЛОК 1: КАК СОКРАТИТЬ УБЫТКИ ПО КАЖДОМУ СКЛАДУ
# ==============================================================================
# Считаем потери от убыточных скидок (где продали в плюс по штукам, но в минус по деньгам)
losses = df[(df['Кол_во'] > 0) & (df['Прибыль_AMD'] < 0)].groupby('Склад', as_index=False).agg(
    Убыточных_сделок=('Артикул', 'count'),
    Прямой_убыток_скидок_AMD=('Прибыль_AMD', 'sum')
)

# Считаем потери от возвратов товара клиентами (где Кол_во < 0)
returns = df[df['Кол_во'] < 0].groupby('Склад', as_index=False).agg(
    Возвратов_шт=('Кол_во', lambda x: abs(x.sum())),
    Упущенная_выручка_возвратов_AMD=('Выручка_AMD', lambda x: abs(x.sum()))
)

# Считаем общую чистую прибыль по складу
total_sklad = df.groupby('Склад', as_index=False).agg(
    Текущая_прибыль_AMD=('Прибыль_AMD', 'sum')
)

# Объединяем всё в единую таблицу диагностики потерь по складам
loss_report = pd.merge(total_sklad, losses, on='Склад')
loss_report = pd.merge(loss_report, returns, on='Склад')
loss_report['Потенциал_роста_прибыли_%'] = (abs(loss_report['Прямой_убыток_скидок_AMD']) / loss_report['Текущая_прибыль_AMD']) * 100
loss_report['Рекомендация_по_убыткам'] = "Запретить скидки >15% без согласования директора"

# ==============================================================================
# БЛОК 2: КАК УВЕЛИЧИТЬ ПРИБЫЛЬ ПО КАЖДОМУ СКЛАДУ (ТОП-3 ТОВАРА-ЛОКОМОТИВА)
# ==============================================================================
sklad_prod = df.groupby(['Склад', 'Артикул', 'Товар', 'Категория'], as_index=False)['Прибыль_AMD'].sum()
sklad_prod = sklad_prod.sort_values(by=['Склад', 'Прибыль_AMD'], ascending=[True, False])

# Берем ТОП-3 самых прибыльных товара для каждого склада отдельно
top3_per_sklad = sklad_prod.groupby('Склад').head(3).reset_index(drop=True)
top3_per_sklad['Действие_для_роста'] = "Держать страховой запас +20%, мотивировать менеджеров на допродажу"

# Сохраняем готовый управленческий план в Excel
output_path = os.path.join(desktop, 'Upravlencheskiy_Plan_Sklady.xlsx')
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    loss_report.to_excel(writer, sheet_name='1_Сокращение_убытков', index=False)
    top3_per_sklad.to_excel(writer, sheet_name='2_Точки_роста_Топ3_товара', index=False)

    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True)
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
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

pd.options.display.float_format = '{:,.0f}'.format
print("=== ПЛАН ПО СОКРАЩЕНИЮ УБЫТКОВ В КАЖДОМ ФИЛИАЛЕ ===")
print(loss_report[['Склад', 'Текущая_прибыль_AMD', 'Прямой_убыток_скидок_AMD', 'Возвратов_шт']].to_string(index=False))
print("\n=== ТОП-3 ТОВАРА-ЛОКОМОТИВА ДЛЯ РОСТА ПРИБЫЛИ ПО КАЖДОМУ СКЛАДУ ===")
print(top3_per_sklad[['Склад', 'Артикул', 'Товар', 'Категория', 'Прибыль_AMD']].to_string(index=False))
