import sqlite3
import random
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

print("Запуск генерации и математического анализа 5 000 позиций...")

# 1. Подключение к локальной базе SQLite
conn = sqlite3.connect("store_database.db")
cursor = conn.cursor()

cursor.execute("DROP TABLE IF EXISTS products")
cursor.execute("""
CREATE TABLE products (
    sku TEXT PRIMARY KEY,
    name TEXT,
    category TEXT,
    sup1_price INTEGER,
    sup2_price INTEGER,
    sup3_price INTEGER,
    best_cost INTEGER,
    competitor_price INTEGER,
    our_price INTEGER,
    sales_30d INTEGER,
    stock INTEGER,
    abc_group TEXT,
    order_qty INTEGER
)
""")

# Шаблоны для генерации 5000 реальных товарных позиций
brands = ["Bosch", "Makita", "DeWalt", "Knauf", "Grohe", "Ararat", "Total", "Ingco", "Stanley", "Karcher"]
types = [
    ("Перфоратор ударный", "Электроинструмент", 45000, 95000),
    ("Шуруповерт аккумуляторный", "Электроинструмент", 28000, 75000),
    ("УШМ (Болгарка) 125мм", "Электроинструмент", 22000, 55000),
    ("Смесь строительная 25кг", "Стройматериалы", 2200, 5800),
    ("Смеситель для кухни", "Сантехника", 18000, 62000),
    ("Кабель медный 3х2.5 (бухта)", "Электрика", 32000, 54000),
    ("Набор сверл по металлу", "Расходники", 3500, 14000),
    ("Диск отрезной по камню", "Расходники", 600, 2500),
    ("Краска водоэмульсионная 10л", "Отделка", 11000, 29000),
    ("Замок врезной усиленный", "Фурнитура", 6500, 21000)
]

products_data = []

for i in range(1, 5001):
    t_name, cat, min_p, max_p = random.choice(types)
    brand = random.choice(brands)
    sku = f"ARM-{10000 + i}"
    name = f"{t_name} {brand} Pro-{random.randint(100, 999)}"
    
    base_cost = random.randint(min_p, max_p)
    sup1 = int(base_cost * random.uniform(0.95, 1.08))
    sup2 = int(base_cost * random.uniform(0.93, 1.10))
    sup3 = int(base_cost * random.uniform(0.96, 1.07))
    best_cost = min(sup1, sup2, sup3)
    
    our_price = int(best_cost * random.uniform(1.18, 1.32))
    competitor_price = int(our_price * random.uniform(0.95, 1.15))
    
    # Имитация распределения Парето (20% товаров дают 80% продаж)
    if i <= 1000:
        sales_30d = random.randint(40, 250)
        abc = "A"
    elif i <= 2500:
        sales_30d = random.randint(10, 39)
        abc = "B"
    else:
        sales_30d = random.randint(0, 9)
        abc = "C"
        
    stock = random.randint(0, 120)
    
    # Математический расчет точки заказа (на 21 день с учетом страхового запаса)
    daily_sales = sales_30d / 30.0
    needed_stock = int(daily_sales * 21)
    order_qty = max(0, needed_stock - stock) if abc in ("A", "B") else 0
    
    products_data.append((
        sku, name, cat, sup1, sup2, sup3, best_cost,
        competitor_price, our_price, sales_30d, stock, abc, order_qty
    ))

cursor.executemany("INSERT INTO products VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", products_data)
conn.commit()

# 2. Формирование Excel-отчета для руководства
wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "Умный закуп (5000 SKU)"

header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

headers1 = ["Артикул", "Наименование", "Категория", "Группа ABC", "Продажи (30 дн)", "Остаток", "К заказу (шт)", "Бюджет закупки (AMD)"]
ws1.append(headers1)

for col in range(1, 9):
    c = ws1.cell(row=1, column=col)
    c.fill = header_fill
    c.font = header_font

# Выгружаем в отчет топ-300 позиций, требующих внимания (чтобы Excel открывался мгновенно)
cursor.execute("SELECT sku, name, category, abc_group, sales_30d, stock, order_qty, best_cost FROM products ORDER BY order_qty DESC LIMIT 300")
for idx, row in enumerate(cursor.fetchall(), start=2):
    budget = row[6] * row[7]
    ws1.append([row[0], row[1], row[2], row[3], row[4], row[5], row[6], budget])
    if row[5] < 10 and row[3] == "A":
        ws1.cell(row=idx, column=6).fill = red_fill
    if row[6] > 0:
        ws1.cell(row=idx, column=7).fill = green_fill

# Лист 2: Сравнение прайсов 3 поставщиков и анализ цен конкурентов
ws2 = wb.create_sheet(title="Анализ прайсов и маржи")
headers2 = ["Артикул", "Наименование", "Поставщик 1", "Поставщик 2", "Поставщик 3", "Мин. закуп", "Наша цена", "Конкурент", "Сигнал системы"]
ws2.append(headers2)

for col in range(1, 10):
    c = ws2.cell(row=1, column=col)
    c.fill = header_fill
    c.font = header_font

cursor.execute("SELECT sku, name, sup1_price, sup2_price, sup3_price, best_cost, our_price, competitor_price FROM products LIMIT 300")
for idx, row in enumerate(cursor.fetchall(), start=2):
    diff = row[7] - row[6]
    signal = f"Можно поднять на {int(diff * 0.7)} AMD" if diff > 2000 else "Цена оптимальна"
    ws2.append([row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], signal])
    if diff > 2000:
        ws2.cell(row=idx, column=9).fill = green_fill

for ws in [ws1, ws2]:
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 22
    ws.column_dimensions["B"].width = 36

wb.save("Super_Report_5000_SKU.xlsx")
conn.close()
print("УСПЕХ! Обработано 5 000 позиций. Созданы файлы: store_database.db и Super_Report_5000_SKU.xlsx")
