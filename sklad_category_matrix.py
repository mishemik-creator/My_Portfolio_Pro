import os
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

base_dir = os.path.dirname(os.path.abspath(__file__))
folder = os.path.join(base_dir, 'Real_Company_Data')

# 1. Загружаем и чистим продажи (50 000 строк) и справочник закупок
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

# 2. Объединяем таблицы и оставляем валидные позиции
df = pd.merge(sales, zakupka[['Артикул', 'Категория', 'Закупка_AMD']], on='Артикул', how='left')
df = df[(df['Закупка_AMD'].notna()) & (df['Закупка_AMD'] > 0)].copy()

df['Прибыль_AMD'] = (df['Цена_прод'] - df['Закупка_AMD']) * df['Кол_во']

# 3. Строим Сводную матрицу: Склады (строки) x Категории (столбцы) по ЧИСТОЙ ПРИБЫЛИ
matrix_profit = pd.pivot_table(
    df,
    values='Прибыль_AMD',
    index='Склад',
    columns='Категория',
    aggfunc='sum',
    fill_value=0
)

# Находим для каждого склада категорию-лидера и сумму её прибыли
matrix_profit['ЛИДЕР_ПО_ПРИБЫЛИ'] = matrix_profit.idxmax(axis=1)
matrix_profit['Прибыль_лидера_AMD'] = matrix_profit.drop(columns=['ЛИДЕР_ПО_ПРИБЫЛИ']).max(axis=1)
matrix_profit = matrix_profit.reset_index()

# 4. Строим вторую матрицу: Склады x Категории по КОЛИЧЕСТВУ ШТУК
matrix_qty = pd.pivot_table(
    df,
    values='Кол_во',
    index='Склад',
    columns='Категория',
    aggfunc='sum',
    fill_value=0
)
matrix_qty['ЛИДЕР_ПО_ШТУКАМ'] = matrix_qty.idxmax(axis=1)
matrix_qty = matrix_qty.reset_index()

# 5. Сохраняем в красиво оформленный Excel-файл
output_path = os.path.join(base_dir, 'Matrix_Sklad_Category.xlsx')
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    matrix_profit.to_excel(writer, sheet_name='Матрица_Прибыль_AMD', index=False)
    matrix_qty.to_excel(writer, sheet_name='Матрица_Штуки', index=False)

    # Корпоративное оформление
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
                    cell.number_format = '#,##0'
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

pd.options.display.float_format = '{:,.0f}'.format
print("=== МАТРИЦА ЧИСТОЙ ПРИБЫЛИ: СКЛАДЫ x КАТЕГОРИИ (AMD) ===")
print(matrix_profit.to_string(index=False))
