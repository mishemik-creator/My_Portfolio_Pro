import os
import random
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
np.random.seed(42)
random.seed(42)

# ==============================================================================
# 1. ГЕНЕРИРУЕМ ТИПИЧНЫЙ ОТЧЕТ МАРКЕТПЛЕЙСА (WB / OZON) НА 5 000 ОПЕРАЦИЙ
# ==============================================================================
items = [
    ('WB-101', 'Худи оверсайз черный', 4500),
    ('WB-102', 'Кроссовки беговые', 8200),
    ('WB-103', 'Рюкзак городской', 3100),
    ('WB-104', 'Термос стальной 1л', 1900),
    ('WB-105', 'Набор носков (5 пар)', 950),
    ('WB-106', 'Кепка хлопковая', 1100)
]

rows = []
for _ in range(5000):
    sku, name, cost_price = random.choice(items)
    # Цена продажи с учетом акций площадки
    retail_price = round(cost_price * random.uniform(1.4, 2.3), 0)
    # 12% заказов — возвраты (клиент отказался в пункте выдачи)
    is_return = random.random() < 0.12
    op_type = 'Возврат' if is_return else 'Продажа'
    
    # Комиссия маркетплейса (15% - 25% от продажи, при возврате = 0)
    commission = 0 if is_return else round(retail_price * random.uniform(0.15, 0.25), 0)
    # Логистика (платится ВСЕГДА: и при доставке, и обратная логистика при возврате!)
    logistics = random.randint(450, 950)
    # Хранение и реклама на единицу товара
    ads_and_storage = random.randint(150, 600)
    
    rows.append([sku, name, op_type, retail_price if not is_return else 0, cost_price if not is_return else 0, commission, logistics, ads_and_storage])

df_mp = pd.DataFrame(rows, columns=['Артикул_МП', 'Товар', 'Тип_операции', 'Выручка_AMD', 'Себестоимость_AMD', 'Комиссия_МП', 'Логистика_AMD', 'Реклама_и_хранение'])

# ==============================================================================
# 2. СЧИТАЕМ РЕАЛЬНУЮ ЮНИТ-ЭКОНОМИКУ ПО КАЖДОМУ ТОВАРУ
# ==============================================================================
summary = df_mp.groupby(['Артикул_МП', 'Товар'], as_index=False).agg(
    Успешных_продаж=('Тип_операции', lambda x: (x == 'Продажа').sum()),
    Возвратов_шт=('Тип_операции', lambda x: (x == 'Возврат').sum()),
    Валовая_выручка=('Выручка_AMD', 'sum'),
    Себестоимость=('Себестоимость_AMD', 'sum'),
    Комиссия_площадки=('Комиссия_МП', 'sum'),
    Логистика_туда_обратно=('Логистика_AMD', 'sum'),
    Реклама_и_хранение=('Реклама_и_хранение', 'sum')
)

# Процент выкупа (главная метрика на WB/Ozon!)
summary['Процент_выкупа_%'] = (summary['Успешных_продаж'] / (summary['Успешных_продаж'] + summary['Возвратов_шт'])) * 100

# Налог с оборота в Армении (для ИП на налоге с оборота 5% от выручки)
summary['Налог_5%_AMD'] = summary['Валовая_выручка'] * 0.05

# РЕАЛЬНАЯ ЧИСТАЯ ПРИБЫЛЬ НА РУКИ
summary['Чистая_прибыль_AMD'] = (
    summary['Валовая_выручка']
    - summary['Себестоимость']
    - summary['Комиссия_площадки']
    - summary['Логистика_туда_обратно']
    - summary['Реклама_и_хранение']
    - summary['Налог_5%_AMD']
)

summary['Чистая_маржа_%'] = (summary['Чистая_прибыль_AMD'] / summary['Валовая_выручка']) * 100
summary = summary.sort_values('Чистая_прибыль_AMD', ascending=False)

out_mp = os.path.join(desktop, 'Marketplace_Unit_Economics.xlsx')
summary.to_excel(out_mp, index=False)

pd.options.display.float_format = '{:,.1f}'.format
print("=== АУДИТ ПРОДАЖ НА МАРКЕТПЛЕЙСЕ (WB / OZON) ===")
print(summary[['Артикул_МП', 'Товар', 'Процент_выкупа_%', 'Валовая_выручка', 'Чистая_прибыль_AMD', 'Чистая_маржа_%']].to_string(index=False))
