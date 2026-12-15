import os
import re
import time
import urllib.request
import pandas as pd
from bs4 import BeautifulSoup

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')

# ==============================================================================
# СЮДА ВСТАВЛЯЕШЬ ССЫЛКИ НА КАРТОЧКИ КОМПАНИЙ СО SPYUR.AM (МОЖНО 10, 50 ИЛИ 100 ШТУК)
# ==============================================================================
urls = [
    "https://www.spyur.am/ru/companies/food-product/49425/", # Замени на реальные ссылки из браузера
    "https://www.spyur.am/ru/companies/fresh-frozen/34824/","https://www.spyur.am/ru/companies/megafood/5180/","https://www.spyur.am/ru/companies/aragats-poultry-farm/36579/","https://www.spyur.am/ru/companies/megatorg/40998/","https://www.spyur.am/ru/companies/voske-artsiv/42916/","https://www.spyur.am/ru/companies/fit-goods/45544/","https://www.spyur.am/ru/companies/gastronomia/49395/","https://www.spyur.am/ru/companies/alfa-ed/51546/","https://www.spyur.am/ru/companies/ararat-muradyan/60123/","https://www.spyur.am/ru/companies/pishka/60122/","https://www.spyur.am/ru/companies/lucy-t/60121/","https://www.spyur.am/ru/companies/tss-group/60124/","https://www.spyur.am/ru/companies/alpha-food-service/5239/","https://www.spyur.am/ru/companies/food-depot/53698/","https://www.spyur.am/ru/companies/sovrano/5266/","https://www.spyur.am/ru/companies/vas-group-food-import-company/25990/","https://www.spyur.am/ru/companies/sun-food/26673/"
]

results = []
headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}

print(f"Начинаем сбор контактов по {len(urls)} компаниям...")

for url in urls:
    if "..." in url:
        continue
    try:
        req = urllib.request.Request(url, headers=headers)
        html = urllib.request.urlopen(req, timeout=10).read().decode('utf-8', errors='ignore')
        soup = BeautifulSoup(html, 'html.parser')
        
        # 1. Название компании
        title_tag = soup.find('h1')
        company_name = title_tag.text.strip() if title_tag else "Не найдено"
        
        # 2. Ищем все Email на странице с помощью регулярного выражения
        emails = set(re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', html))
        # Убираем служебные почты самого справочника spyur.am
        clean_emails = [e for e in emails if 'spyur.am' not in e.lower()]
        email_str = ", ".join(clean_emails) if clean_emails else "Нет на странице"
        
        # 3. Ищем упоминание количества работников в тексте страницы
        text = soup.get_text(" ", strip=True)
        emp_match = re.search(r'(Количество работников|Աշխատակիցների քանակը|Number of employees)[:\s]+([\d\s\-–]+)', text, re.IGNORECASE)
        employees = emp_match.group(2).strip() if emp_match else "Не указано"
        
        results.append([company_name, email_str, employees, url])
        print(f"OK: {company_name} | {email_str} | Штат: {employees}")
        time.sleep(1.5) # Вежливая пауза, чтобы сайт не заблокировал за частые запросы
        
    except Exception as e:
        print(f"Ошибка на ссылке {url}: {e}")

if results:
    df_out = pd.DataFrame(results, columns=['Компания', 'Email', 'Сотрудников', 'Ссылка'])
    out_file = os.path.join(desktop, 'Baza_Kompaniy_Erevan.xlsx')
    df_out.to_excel(out_file, index=False)
    print(f"\nГОТОВО! Таблица сохранена на Рабочем столе: Baza_Kompaniy_Erevan.xlsx")
else:
    print("\nВставь реальные ссылки на компании в список urls внутри скрипта и запусти снова!")
