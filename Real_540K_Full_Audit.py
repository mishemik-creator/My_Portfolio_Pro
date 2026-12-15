import os
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
file_path = os.path.join(desktop, 'Input_Data', 'Real_Retail_540K.csv')

print("1. Загружаем 541 909 реальных сделок (43 МБ)...")
df = pd.read_csv(file_path, encoding='ISO-8859-1')
raw_count = len(df)

# ==============================================================================
# ЭТАП 1: ЖЕСТКАЯ ПРОМЫШЛЕННАЯ ЧИСТКА ДАННЫХ
# ==============================================================================
df['InvoiceNo'] = df['InvoiceNo'].astype(str).str.strip()
df['StockCode'] = df['StockCode'].astype(str).str.strip().str.upper()
df['Description'] = df['Description'].fillna('БЕЗ ОПИСАНИЯ').astype(str).str.strip()

# Отделяем возвраты/отмены (чеки, начинающиеся на 'C' или Quantity < 0)
returns_df = df[(df['InvoiceNo'].str.startswith('C')) | (df['Quantity'] < 0)].copy()
returns_df['Сумма_возврата'] = (returns_df['Quantity'] * returns_df['UnitPrice']).abs()

# Отсекаем служебные коды (почта, комиссии, ручные правки) — у реальных товаров код начинается с цифры
service_codes = ['POST', 'D', 'M', 'BANK CHARGES', 'PADS', 'DOT', 'CRUK', 'AMAZONFEE', 'S']
clean_sales = df[
    (~df['InvoiceNo'].str.startswith('C')) &
    (df['Quantity'] > 0) &
    (df['UnitPrice'] > 0) &
    (~df['StockCode'].isin(service_codes))
].copy()

# Считаем выручку по каждой строке и вытаскиваем Месяц из даты
clean_sales['Выручка'] = clean_sales['Quantity'] * clean_sales['UnitPrice']
clean_sales['Дата_чистая'] = pd.to_datetime(clean_sales['InvoiceDate'])
clean_sales['Год_Месяц'] = clean_sales['Дата_чистая'].dt.to_period('M').astype(str)

# ==============================================================================
# ЭТАП 2: РАСЧЕТ 5 УПРАВЛЕНЧЕСКИХ ОТЧЕТОВ
# ==============================================================================
# 1. Динамика по месяцам
monthly = clean_sales.groupby('Год_Месяц', as_index=False).agg(
    Чеков=('InvoiceNo', 'nunique'),
    Продано_шт=('Quantity', 'sum'),
    Выручка=('Выручка', 'sum')
).sort_values('Год_Месяц')
monthly['Средний_чек'] = (monthly['Выручка'] / monthly['Чеков']).round(2)

# 2. ABC-анализ всех товаров по выручке
abc_prod = clean_sales.groupby(['StockCode', 'Description'], as_index=False).agg(
    Продано_шт=('Quantity', 'sum'),
    Выручка=('Выручка', 'sum')
).sort_values('Выручка', ascending=False).reset_index(drop=True)

abc_prod['Доля_%'] = abc_prod['Выручка'] / abc_prod['Выручка'].sum()
abc_prod['Накоп_доля'] = abc_prod['Доля_%'].cumsum()
abc_prod['Группа_ABC'] = np.where(abc_prod['Накоп_доля'] <= 0.80, 'A',
                         np.where(abc_prod['Накоп_доля'] <= 0.95, 'B', 'C'))

# 3. Рейтинг стран (рынков сбыта)
countries = clean_sales.groupby('Country', as_index=False).agg(
    Заказов=('InvoiceNo', 'nunique'),
    Выручка=('Выручка', 'sum')
).sort_values('Выручка', ascending=False)
countries['Доля_рынка_%'] = ((countries['Выручка'] / countries['Выручка'].sum()) * 100).round(2)

# 4. Топ-50 VIP-клиентов (исключая анонимную розницу без CustomerID)
vip_clients = clean_sales[clean_sales['CustomerID'].notna()].copy()
vip_clients['CustomerID'] = vip_clients['CustomerID'].astype(int).astype(str)
top_vip = vip_clients.groupby(['CustomerID', 'Country'], as_index=False).agg(
    Заказов=('InvoiceNo', 'nunique'),
    Куплено_шт=('Quantity', 'sum'),
    Выручка=('Выручка', 'sum')
).sort_values('Выручка', ascending=False).head(50)

# 5. Антирейтинг товаров по отменам и возвратам
top_returns = returns_df[~returns_df['StockCode'].isin(service_codes)].groupby(['StockCode', 'Description'], as_index=False).agg(
    Случаев_возврата=('InvoiceNo', 'nunique'),
    Возвращено_шт=('Quantity', lambda x: abs(x.sum())),
    Убыток_от_возвратов=('Сумма_возврата', 'sum')
).sort_values('Убыток_от_возвратов', ascending=False).head(30)

# ==============================================================================
# ЭТАП 3: СОХРАНЕНИЕ В EXCEL С АВТО-ДИЗАЙНОМ И ГРАФИКОМ
# ==============================================================================
out_file = os.path.join(desktop, 'Real_540K_Director_Report.xlsx')
with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
    monthly.to_excel(writer, sheet_name='1_Динамика_и_График', index=False)
    abc_prod.to_excel(writer, sheet_name='2_ABC_Анализ_Товаров', index=False)
    countries.to_excel(writer, sheet_name='3_Рынки_Сбыта', index=False)
    top_vip.to_excel(writer, sheet_name='4_Топ50_VIP_Клиентов', index=False)
    top_returns.to_excel(writer, sheet_name='5_Антирейтинг_Возвратов', index=False)

    h_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    h_font = Font(color='FFFFFF', bold=True)
    green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

    for s_name in writer.sheets:
        ws = writer.sheets[s_name]
        for cell in ws[1]:
            cell.fill = h_fill
            cell.font = h_font
            cell.alignment = Alignment(horizontal='center')
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col[:50]) # проверяем первые 50 строк для скорости
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    # Строим график динамики выручки по месяцам на 1-м листе
    ws1 = writer.sheets['1_Динамика_и_График']
    chart = BarChart()
    chart.title = "Динамика чистой выручки по месяцам"
    chart.y_axis.scaling.min = 0
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.add_data(Reference(ws1, min_col=4, min_row=1, max_row=len(monthly)+1), titles_from_data=True)
    chart.set_categories(Reference(ws1, min_col=1, min_row=2, max_row=len(monthly)+1))
    chart.legend = None
    chart.width = 18
    chart.height = 9
    ws1.add_chart(chart, "G2")

print("==========================================================")
print(f"ОБРАБОТАНО {raw_count:,} РЕАЛЬНЫХ СТРОК ЗА СЧИТАННЫЕ СЕКУНДЫ!")
print(f"Отсеяно мусора, нулевых цен и списаний: {raw_count - len(clean_sales) - len(returns_df):,} строк")
print(f"Чистая выручка по валидным продажам: {clean_sales['Выручка'].sum():,.2f}")
print(f"Потери на отменах и возвратах ({len(returns_df):,} строк): {returns_df['Сумма_возврата'].sum():,.2f}")
print(f"Товаров категории 'A' (приносят 80% выручки): {len(abc_prod[abc_prod['Группа_ABC'] == 'A'])} из {len(abc_prod)}")
print("\n--- ТОП-3 СТРАНЫ ПО ВЫРУЧКЕ ---")
print(countries.head(3).to_string(index=False))
print("==========================================================")
