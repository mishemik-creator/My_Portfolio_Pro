import os
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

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

# ==============================================================================
# БЛОК 1: ПОЛНОЕ ДОСЬЕ НА КАЖДОГО МЕНЕДЖЕРА (KPI, МАРЖА, ВОЗВРАТЫ, СРЕДНИЙ ЧЕК)
# ==============================================================================
# Разделяем отгрузки и возвраты
shipments = df[df['Кол_во'] > 0]
returns = df[df['Кол_во'] < 0]

mgr_sales = shipments.groupby('Менеджер', as_index=False).agg(
    Всего_сделок=('Артикул', 'count'),
    Отгружено_шт=('Кол_во', 'sum'),
    Валовая_выручка_AMD=('Выручка_AMD', 'sum'),
    Чистая_прибыль_AMD=('Прибыль_AMD', 'sum'),
    Средняя_скидка_проц=('Скидка_%', 'mean')
)

mgr_returns = returns.groupby('Менеджер', as_index=False).agg(
    Кол_во_возвратов=('Артикул', 'count'),
    Возвращено_шт=('Кол_во', lambda x: abs(x.sum())),
    Сумма_возвратов_AMD=('Выручка_AMD', lambda x: abs(x.sum()))
)

# Собираем единую карточку эффективности менеджеров
kpi_managers = pd.merge(mgr_sales, mgr_returns, on='Менеджер', how='left').fillna(0)

# Считаем ключевые показатели качества работы:
kpi_managers['Рентабельность_%'] = (kpi_managers['Чистая_прибыль_AMD'] / kpi_managers['Валовая_выручка_AMD']) * 100
kpi_managers['Доля_возвратов_%'] = (kpi_managers['Возвращено_шт'] / kpi_managers['Отгружено_шт']) * 100
kpi_managers['Итого_прибыль_с_учетом_возвратов'] = df.groupby('Менеджер')['Прибыль_AMD'].sum().values

kpi_managers = kpi_managers.sort_values(by='Итого_прибыль_с_учетом_возвратов', ascending=False)

# ==============================================================================
# БЛОК 2: АНТИРЕЙТИНГ ТОВАРОВ ПО ВОЗВРАТАМ (ИЩЕМ БРАК И ПРОБЛЕМНЫЕ ПОЗИЦИИ)
# ==============================================================================
prod_ship = shipments.groupby(['Артикул', 'Товар', 'Категория'], as_index=False)['Кол_во'].sum().rename(columns={'Кол_во': 'Продано_шт'})
prod_ret = returns.groupby('Артикул', as_index=False)['Кол_во'].sum().rename(columns={'Кол_во': 'Возврат_шт'})
prod_ret['Возврат_шт'] = prod_ret['Возврат_шт'].abs()

bad_products = pd.merge(prod_ship, prod_ret, on='Артикул', how='inner')
bad_products['Процент_возврата_%'] = (bad_products['Возврат_шт'] / bad_products['Продано_шт']) * 100
# Берем товары, где продано хотя бы 100 штук, чтобы исключить случайные единичные возвраты
bad_products = bad_products[bad_products['Продано_шт'] >= 100].sort_values(by='Процент_возврата_%', ascending=False).head(15)

# Сохраняем в Excel
output_path = os.path.join(desktop, 'KPI_Managers_And_Returns.xlsx')
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    kpi_managers.to_excel(writer, sheet_name='1_Рейтинг_менеджеров', index=False)
    bad_products.to_excel(writer, sheet_name='2_Проблемные_товары_возвраты', index=False)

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
                    cell.number_format = '#,##0.00'
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

pd.options.display.float_format = '{:,.2f}'.format
print("=== ДОСЬЕ НА МЕНЕДЖЕРОВ (ЭФФЕКТИВНОСТЬ И ВОЗВРАТЫ) ===")
print(kpi_managers[['Менеджер', 'Чистая_прибыль_AMD', 'Рентабельность_%', 'Средняя_скидка_проц', 'Доля_возвратов_%']].to_string(index=False))
print("\n=== ТОП-5 ПРОБЛЕМНЫХ ТОВАРОВ С ВЫСОКИМ ПРОЦЕНТОМ ВОЗВРАТОВ ===")
print(bad_products[['Артикул', 'Товар', 'Продано_шт', 'Возврат_шт', 'Процент_возврата_%']].head(5).to_string(index=False))
