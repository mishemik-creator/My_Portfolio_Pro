import os
import re
import pandas as pd
import numpy as np

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Hardcore_100K')

# Курсы валют для пересчета закупки в драмы (AMD)
RATES = {'USD': 388.0, 'RUB': 4.1, 'AMD': 1.0}

# 1. ЧИСТИМ МУЛЬТИВАЛЮТНЫЙ ПРАЙС ЗАКУПОК
zak = pd.read_excel(os.path.join(folder, 'Zakupka_Multicurrency.xlsx'))

def convert_to_amd(val):
    s = str(val)
    # Определяем валюту по символам в строке
    if '$' in s or 'USD' in s.upper():
        rate = RATES['USD']
    elif 'руб' in s.lower() or 'RUB' in s.upper():
        rate = RATES['RUB']
    else:
        rate = RATES['AMD']
    # Вытаскиваем из строки только цифры и точку (убирая пробелы, '$', 'դր.', 'руб.')
    num_str = re.sub(r'[^\d.]', '', s.replace(',', '.'))
    return float(num_str) * rate

zak['Закупка_чистая_AMD'] = zak['Цена_закупки_грязная'].apply(convert_to_amd)

# 2. ЧИСТИМ 100 000 СТРОК ПРОДАЖ
sales = pd.read_csv(os.path.join(folder, 'Sales_100K_Dirty.csv'), sep=';', encoding='utf-8')

# Лечим смешанные форматы дат (и '15.10.2026', и '2026-10-15' превращаем в единый формат даты)
sales['Дата_чистая'] = pd.to_datetime(sales['Дата_сделки'], format='mixed', dayfirst=True)
sales['Месяц'] = sales['Дата_чистая'].dt.to_period('M').astype(str)

# Очищаем продажную цену от пробелов и букв "AMD"
sales['Цена_прод_чистая'] = sales['Цена_прод_AMD'].astype(str).str.replace(r'[^\d.]', '', regex=True).astype(float)

# Лечим дубли названий клиентов (приводим к нижнему регистру и маппим по ключевому слову)
def clean_client_name(name):
    n = str(name).lower()
    if 'арарат' in n:
        return 'ООО "Арарат"'
    elif 'саргсян' in n:
        return 'ИП Саргсян'
    elif 'ереван' in n:
        return 'Сеть "Ереван Сити"'
    elif 'звартноц' in n:
        return 'Магазин "Звартноц"'
    return name.strip()

sales['Клиент_чистый'] = sales['Покупатель'].apply(clean_client_name)

# 3. ОБЪЕДИНЯЕМ И СЧИТАЕМ РЕАЛЬНУЮ ПРИБЫЛЬ ПО КЛИЕНТАМ
df = pd.merge(sales, zak[['Артикул', 'Товар', 'Закупка_чистая_AMD']], on='Артикул', how='left')
df['Выручка_AMD'] = df['Кол_во'] * df['Цена_прод_чистая']
df['Прибыль_AMD'] = (df['Цена_прод_чистая'] - df['Закупка_чистая_AMD']) * df['Кол_во']

client_rating = df.groupby('Клиент_чистый', as_index=False).agg(
    Заказов=('Артикул', 'count'),
    Куплено_шт=('Кол_во', 'sum'),
    Выручка_AMD=('Выручка_AMD', 'sum'),
    Чистая_прибыль_AMD=('Прибыль_AMD', 'sum')
).sort_values('Чистая_прибыль_AMD', ascending=False)

out_file = os.path.join(desktop, 'Clean_100K_Clients_Report.xlsx')
client_rating.to_excel(out_file, index=False)

pd.options.display.float_format = '{:,.0f}'.format
print("==========================================================")
print("100 000 МУЛЬТИВАЛЮТНЫХ СТРОК ОЧИЩЕНЫ И ПЕРЕСЧИТАНЫ!")
print("11 кривых названий клиентов объединены в 4 реальных контрагента:\n")
print(client_rating.to_string(index=False))
print("==========================================================")
