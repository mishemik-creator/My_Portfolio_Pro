import os
import sqlite3
import pandas as pd

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
folder = os.path.join(desktop, 'Real_Company_Data')

# 1. Загружаем и чистим исходные файлы (как обычно)
sales = pd.read_csv(os.path.join(folder, '1C_Sales_2026.csv'), sep=';', encoding='cp1251', skiprows=4).dropna(how='all')
sales['Артикул'] = sales['Артикул'].astype(str).str.strip().str.upper()
sales['Цена_прод'] = sales['Цена_прод'].astype(str).str.replace(',', '.').astype(float)

zakupka = pd.read_excel(os.path.join(folder, 'Price_Zakupka_1C.xlsx'))
zakupka['Артикул'] = zakupka['Артикул'].astype(str).str.strip().str.upper()

# 2. Создаем настоящую базу данных SQLite и загружаем туда две таблицы: sales и zakupka
db_path = os.path.join(desktop, 'company_database.db')
conn = sqlite3.connect(db_path)

sales.to_sql('sales', conn, if_exists='replace', index=False)
zakupka.to_sql('zakupka', conn, if_exists='replace', index=False)

pd.options.display.float_format = '{:,.0f}'.format

# ==============================================================================
# SQL-ЗАПРОС №1: ОБЪЕДИНЕНИЕ ТАБЛИЦ (JOIN) И ПРИБЫЛЬ ПО СКЛАДАМ
# ==============================================================================
query_1 = """
SELECT 
    s.Склад,
    COUNT(*) AS Всего_сделок,
    SUM(s.Кол_во * s.Цена_прод) AS Выручка_AMD,
    SUM(s.Кол_во * (s.Цена_прод - z.Закупка_AMD)) AS Чистая_прибыль_AMD
FROM sales s
INNER JOIN zakupka z ON s.Артикул = z.Артикул
WHERE z.Закупка_AMD > 0
GROUP BY s.Склад
ORDER BY Чистая_прибыль_AMD DESC;
"""
print("=== SQL ЗАПРОС 1: ПРИБЫЛЬ ПО СКЛАДАМ (JOIN + GROUP BY) ===")
print(pd.read_sql_query(query_1, conn).to_string(index=False))

# ==============================================================================
# SQL-ЗАПРОС №2: ФИЛЬТРАЦИЯ АГРЕГАТОВ (HAVING) — ТОВАРЫ С ЧАСТЫМИ ВОЗВРАТАМИ
# ==============================================================================
query_2 = """
SELECT 
    Артикул,
    Товар,
    COUNT(*) AS Кол_во_возвратов,
    ABS(SUM(Кол_во)) AS Возвращено_штук
FROM sales
WHERE Кол_во < 0
GROUP BY Артикул, Товар
HAVING Возвращено_штук >= 18
ORDER BY Возвращено_штук DESC;
"""
print("\n=== SQL ЗАПРОС 2: ТОВАРЫ С ВОЗВРАТАМИ >= 18 ШТ. (HAVING) ===")
print(pd.read_sql_query(query_2, conn).to_string(index=False))

# ==============================================================================
# SQL-ЗАПРОС №3: ОКОННАЯ ФУНКЦИЯ (RANK OVER) — ТОП-2 ТОВАРА В КАЖДОМ СКЛАДЕ
# ==============================================================================
query_3 = """
WITH Sklad_Ranking AS (
    SELECT 
        s.Склад,
        s.Артикул,
        s.Товар,
        SUM(s.Кол_во * (s.Цена_прод - z.Закупка_AMD)) AS Прибыль_AMD,
        RANK() OVER (
            PARTITION BY s.Склад 
            ORDER BY SUM(s.Кол_во * (s.Цена_прод - z.Закупка_AMD)) DESC
        ) AS Место_в_складе
    FROM sales s
    INNER JOIN zakupka z ON s.Артикул = z.Артикул
    WHERE z.Закупка_AMD > 0
    GROUP BY s.Склад, s.Артикул, s.Товар
)
SELECT Склад, Место_в_складе, Артикул, Товар, Прибыль_AMD
FROM Sklad_Ranking
WHERE Место_в_складе <= 2;
"""
print("\n=== SQL ЗАПРОС 3: ОКОННАЯ ФУНКЦИЯ (ТОП-2 ТОВАРА В КАЖДОМ СКЛАДЕ) ===")
print(pd.read_sql_query(query_3, conn).to_string(index=False))

conn.close()
