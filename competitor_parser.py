import os
import pandas as pd
import numpy as np
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Alignment

base_dir = os.path.dirname(os.path.abspath(__file__))

# ==============================================================================
# ШАГ 1: ИМИТАЦИЯ HTML-СТРАНИЦЫ САЙТА КОНКУРЕНТА (В реальности берется через requests.get(url))
# ==============================================================================
html_page = """
<html>
<body>
  <div class="catalog">
    <div class="product-card" data-sku="ART-1001">
      <h3 class="title">Товар_Напитки_1</h3>
      <span class="price">1 450 AMD</span>
      <span class="stock">В наличии</span>
    </div>
    <div class="product-card" data-sku="ART-1002">
      <h3 class="title">Товар_Снеки_2</h3>
      <span class="price">3 200 AMD</span>
      <span class="stock">В наличии</span>
    </div>
    <div class="product-card" data-sku="ART-1003">
      <h3 class="title">Товар_Бакалея_3</h3>
      <span class="price">890 AMD</span>
      <span class="stock">Нет в наличии</span>
    </div>
    <div class="product-card" data-sku="ART-1004">
      <h3 class="title">Товар_Кондитерка_4</h3>
      <span class="price">2 100 AMD</span>
      <span class="stock">В наличии</span>
    </div>
    <div class="product-card" data-sku="ART-1005">
      <h3 class="title">Товар_Хозтовары_5</h3>
      <span class="price">4 500 AMD</span>
      <span class="stock">В наличии</span>
    </div>
  </div>
</body>
</html>
"""

# ==============================================================================
# ШАГ 2: ПАРСИМ HTML (ВЫТАСКИВАЕМ АРТИКУЛ, ЦЕНУ И НАЛИЧИЕ У КОНКУРЕНТА)
# ==============================================================================
soup = BeautifulSoup(html_page, 'html.parser')
parsed_data = []

for card in soup.find_all('div', class_='product-card'):
    sku = card.get('data-sku').strip()
    name = card.find('h3', class_='title').text.strip()
    # Очищаем цену от пробелов и слова "AMD", превращаем в число
    raw_price = card.find('span', class_='price').text
    clean_price = float(raw_price.replace('AMD', '').replace(' ', '').strip())
    stock = card.find('span', class_='stock').text.strip()
    
    parsed_data.append([sku, name, clean_price, stock])

df_comp = pd.DataFrame(parsed_data, columns=['Артикул', 'Товар_конкурента', 'Цена_конкурента_AMD', 'Наличие_конкурента'])

# ==============================================================================
# ШАГ 3: СРАВНИВАЕМ С НАШЕЙ БАЗОЙ И ДАЕМ РЕКОМЕНДАЦИЮ ПО ЦЕНЕ
# ==============================================================================
# Берем наши товары из файла Real_Company_Data
our_db = pd.read_excel(os.path.join(base_dir, 'Real_Company_Data', 'Price_Zakupka_1C.xlsx')).head(5)
# Допустим, наша текущая розничная цена = Закупка * 1.45
our_db['Наша_цена_AMD'] = (our_db['Закупка_AMD'].fillna(1000) * 1.45).round(0)

report = pd.merge(our_db[['Артикул', 'Наименование', 'Закупка_AMD', 'Наша_цена_AMD']], df_comp, on='Артикул', how='inner')
report['Разница_AMD'] = report['Наша_цена_AMD'] - report['Цена_конкурента_AMD']

# Умный советник ценообразования
report['Рекомендация'] = np.where(
    report['Наличие_конкурента'] == 'Нет в наличии', 'ПОДНЯТЬ ЦЕНУ +10% (У конкурента пусто!)',
    np.where(report['Разница_AMD'] > 0, 'СНИЗИТЬ ЦЕНУ (Мы дороже конкурента)', 'ПОДНЯТЬ ЦЕНУ (Мы дешевле, есть запас маржи)')
)

output_path = os.path.join(base_dir, 'Price_Monitor_Report.xlsx')
report.to_excel(output_path, index=False)

print("=== МОНИТОРИНГ ЦЕН КОНКУРЕНТА ЗАВЕРШЕН ===")
print(report[['Артикул', 'Наша_цена_AMD', 'Цена_конкурента_AMD', 'Наличие_конкурента', 'Рекомендация']].to_string(index=False))
