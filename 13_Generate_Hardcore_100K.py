import os
import random
import pandas as pd
import numpy as np

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Hardcore_100K')
os.makedirs(folder, exist_ok=True)

np.random.seed(100)
random.seed(100)

print("Генерируем 100 000 строк мультивалютного хаоса (AMD / USD / RUB)...")

# 1. Справочник закупок (цены в РАЗНЫХ ВАЛЮТАХ: USD, RUB, AMD!)
zakupka_rows = []
currencies = ['USD', 'RUB', 'AMD']
for i in range(1, 301):
    sku = f"IMP-{2000 + i}"
    curr = random.choice(currencies)
    if curr == 'USD':
        price = round(random.uniform(2.5, 45.0), 2)
        price_str = f"$ {price}"
    elif curr == 'RUB':
        price = round(random.uniform(250, 4000), 0)
        price_str = f"{int(price)} руб."
    else:
        price = random.randint(1000, 18000)
        price_str = f"{price:,} դր.".replace(',', ' ')
    zakupka_rows.append([sku, f"Импорт_Товар_{i}", price_str])

pd.DataFrame(zakupka_rows, columns=['Артикул', 'Товар', 'Цена_закупки_грязная']).to_excel(
    os.path.join(folder, 'Zakupka_Multicurrency.xlsx'), index=False
)

# 2. Выгрузка 100 000 продаж с разными форматами дат и грязными названиями клиентов
clients_dirty = [
    'ООО "Арарат"', '  арарат ооо ', 'ООО АРАРАТ',
    'ИП Саргсян', 'Саргсян ИП', '  ип саргсян',
    'Сеть "Ереван Сити"', 'ЕРЕВАН СИТИ', 'ереван сити сеть',
    'Магазин "Звартноц"', 'звартноц магазин  '
]

sales_rows = []
for _ in range(100000):
    sku = f"IMP-{random.randint(2001, 2300)}"
    client = random.choice(clients_dirty)
    qty = random.randint(1, 50)
    # Продажная цена в драмах (иногда с текстом "AMD" и пробелами)
    sell_amd = random.randint(2000, 25000)
    sell_str = f"{sell_amd:,} AMD".replace(',', ' ') if random.random() < 0.3 else str(sell_amd)
    
    # Ловушка: два разных формата дат в одном столбце!
    d = random.randint(1, 28)
    m = random.choice([10, 11, 12])
    date_val = f"{d:02d}.{m:02d}.2026" if random.random() < 0.5 else f"2026-{m:02d}-{d:02d}"
    
    sales_rows.append([date_val, client, sku, qty, sell_str])

df_sales = pd.DataFrame(sales_rows, columns=['Дата_сделки', 'Покупатель', 'Артикул', 'Кол_во', 'Цена_прод_AMD'])
df_sales.to_csv(os.path.join(folder, 'Sales_100K_Dirty.csv'), sep=';', encoding='utf-8', index=False)

print("ГОТОВО! На Рабочем столе в папке 'Hardcore_100K' созданы 100 000 грязных строк.")
