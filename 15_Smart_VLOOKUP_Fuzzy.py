import os
import difflib
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')

# ==============================================================================
# 1. ИСХОДНЫЕ ДАННЫЕ: НАША БАЗА 1С И ПРАЙС ПОСТАВЩИКА (АРТИКУЛЫ НЕ СОВПАДАЮТ!)
# ==============================================================================
our_1c = pd.DataFrame([
    ['1С-001', 'Напиток газированный Кока-Кола 0.5л ПЭТ', 230],
    ['1С-002', 'Вода минеральная Джермук 1.0л стекло', 195],
    ['1С-003', 'Чипсы картофельные Лейс Сметана и Зелень 150г', 420],
    ['1С-004', 'Сок Добрый Апельсин 1 литр тетрапак', 490],
    ['1С-005', 'Кофе растворимый Нескафе Голд 95г пакет', 1450],
    ['1С-006', 'Масло подсолнечное Олейна рафинированное 1л', 680],
    ['1С-007', 'Уникальный товар которого нет у поставщика XYZ-99', 1000] # Ловушка: нет пары!
], columns=['Код_1С', 'Наименование_1С', 'Наша_текущая_закупка_AMD'])

supplier_price = pd.DataFrame([
    ['SUP-881', 'Вода мин. Джермук 1л ст/б', 180],                     # Дешевле на 15 драм!
    ['SUP-882', 'Кока-Кола 0.5л ПЭТ газ. напиток', 235],              # Дороже на 5 драм
    ['SUP-883', 'Чипсы Лейс 150г со вкусом сметаны и зелени', 390],   # Дешевле на 30 драм!
    ['SUP-884', 'Нескафе Голд кофе 95 г мягкая упаковка', 1450],      # Цена такая же
    ['SUP-885', 'Сок апельсиновый Добрый 1л', 465],                   # Дешевле на 25 драм!
    ['SUP-886', 'Масло Олейна подсолнечное 1 литр', 650],             # Дешевле на 30 драм!
    ['SUP-887', 'Чай черный Ахмад 100 пакетиков', 1100]
], columns=['Артикул_поставщика', 'Товар_поставщика', 'Новая_цена_поставщика_AMD'])

# ==============================================================================
# 2. ФУНКЦИЯ «УМНОГО ВПР» (НЕЧЕТКИЙ ПОИСК ПО СХОЖЕСТИ НАЗВАНИЙ)
# ==============================================================================
def normalize_text(text):
    # Приводим к нижнему регистру и разбиваем на отсортированные слова,
    # чтобы "Кола 0.5л" и "0.5л Кола" считались на 100% одинаковыми!
    words = str(text).lower().replace(',', '.').replace('-', ' ').split()
    return " ".join(sorted(words))

# Подготавливаем нормализованный список товаров поставщика
sup_choices = supplier_price['Товар_поставщика'].tolist()
sup_norm_map = {normalize_text(name): idx for idx, name in enumerate(sup_choices)}
sup_norm_list = list(sup_norm_map.keys())

matched_names = []
matched_skus = []
matched_prices = []
similarity_scores = []

for our_name in our_1c['Наименование_1С']:
    our_norm = normalize_text(our_name)
    # Ищем 1 самое близкое совпадение с порогом схожести от 0.35 (35%)
    matches = difflib.get_close_matches(our_norm, sup_norm_list, n=1, cutoff=0.35)
    
    if matches:
        best_norm = matches[0]
        idx = sup_norm_map[best_norm]
        # Считаем точный процент похожести строк
        score = round(difflib.SequenceMatcher(None, our_norm, best_norm).ratio() * 100, 1)
        
        matched_names.append(supplier_price.loc[idx, 'Товар_поставщика'])
        matched_skus.append(supplier_price.loc[idx, 'Артикул_поставщика'])
        matched_prices.append(supplier_price.loc[idx, 'Новая_цена_поставщика_AMD'])
        similarity_scores.append(score)
    else:
        matched_names.append('НЕ НАЙДЕНО В ПРАЙСЕ')
        matched_skus.append('-')
        matched_prices.append(np.nan)
        similarity_scores.append(0.0)

# Записываем найденные пары в нашу таблицу
result = our_1c.copy()
result['Совпадение_%'] = similarity_scores
result['Артикул_поставщика'] = matched_skus
result['Товар_поставщика'] = matched_names
result['Новая_цена_поставщика_AMD'] = matched_prices

# Считаем выгоду при переходе на нового поставщика
result['Выгода_на_шт_AMD'] = result['Наша_текущая_закупка_AMD'] - result['Новая_цена_поставщика_AMD']
result['Решение'] = np.where(
    result['Совпадение_%'] < 50, 'ПРОВЕРИТЬ ВРУЧНУЮ (Низкое совпадение)',
    np.where(result['Выгода_на_шт_AMD'] > 0, 'ПЕРЕКЛЮЧИТЬ ЗАКУПКУ (Выгодно!)',
    np.where(result['Выгода_на_шт_AMD'] < 0, 'ОСТАВИТЬ СТАРОГО ПОСТАВЩИКА', 'ЦЕНА ОДИНАКОВАЯ'))
)

# Сохраняем в Excel
out_path = os.path.join(desktop, 'Smart_VLOOKUP_Comparison.xlsx')
result.to_excel(out_path, index=False)

print("=== УМНЫЙ ВПР (СОПОСТАВЛЕНИЕ ПРАЙСОВ БЕЗ АРТИКУЛОВ) ЗАВЕРШЕН ===")
print(result[['Наименование_1С', 'Товар_поставщика', 'Совпадение_%', 'Выгода_на_шт_AMD', 'Решение']].to_string(index=False))
