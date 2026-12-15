import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, Reference

wb = openpyxl.Workbook()

# Стили оформления
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
green_font = Font(color="006100", bold=True)
yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
yellow_font = Font(color="9C6500", bold=True)
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
red_font = Font(color="9C0006", bold=True)
thin_border = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9')
)

# --- ЛИСТ 1: СВОДКА ПРАЙСОВ И КОНКУРЕНТЫ ---
ws1 = wb.active
ws1.title = "Сводка прайсов (Авто)"

headers1 = [
    "Артикул", "Наименование товара", "Поставщик 1 (AMD)",
    "Поставщик 2 (AMD)", "Мин. закуп (AMD)", "Цена конкурента",
    "Наша цена (AMD)", "Маржа %", "Рекомендация системы"
]
ws1.append(headers1)

items1 = [
    ["BOS-240", "Перфоратор Bosch GBH 2-26", 68500, 66000, 66000, 84000, 79000, "19.7%", "ПОДНЯТЬ ЦЕНУ (+3 500 AMD)"],
    ["MAK-125", "УШМ (Болгарка) Makita GA5030", 29000, 30500, 29000, 36500, 35900, "23.8%", "Цена в рынке"],
    ["CEM-500", "Цемент Арарат М500 (50 кг)", 3150, 3050, 3050, 3600, 3550, "16.4%", "Цена в рынке"],
    ["DEW-18V", "Шуруповерт DeWalt DCD771", 54000, 52500, 52500, 68000, 61000, "16.2%", "ПОДНЯТЬ ЦЕНУ (+5 000 AMD)"],
    ["KAB-325", "Кабель ВВГнг 3х2.5 (100м)", 41000, 42800, 41000, 49500, 48900, "19.3%", "Цена в рынке"],
    ["KNA-125", "Гипсокартон Knauf 12.5мм", 4200, 4050, 4050, 4900, 4800, "18.5%", "Цена в рынке"],
    ["GRO-320", "Смеситель для кухни Grohe", 46000, 44500, 44500, 58000, 52000, "16.9%", "ПОДНЯТЬ ЦЕНУ (+4 000 AMD)"],
    ["MET-100", "Профиль направляющий 100х40", 1850, 1920, 1850, 2300, 2250, "21.6%", "Цена в рынке"],
]

for row in items1:
    ws1.append(row)

for col in range(1, 10):
    cell = ws1.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

for r in range(2, len(items1) + 2):
    for c in range(1, 10):
        cell = ws1.cell(row=r, column=c)
        cell.border = thin_border
        if c in (3, 4, 5, 6, 7):
            cell.number_format = '#,##0'
            cell.alignment = Alignment(horizontal="right")
        elif c in (1, 8, 9):
            cell.alignment = Alignment(horizontal="center")

    # Подсветка лучшего поставщика
    p1 = ws1.cell(row=r, column=3)
    p2 = ws1.cell(row=r, column=4)
    if p1.value < p2.value:
        p1.fill = green_fill
        p1.font = green_font
    else:
        p2.fill = green_fill
        p2.font = green_font

    # Подсветка рекомендации
    rec = ws1.cell(row=r, column=9)
    if "ПОДНЯТЬ" in rec.value:
        rec.fill = yellow_fill
        rec.font = yellow_font
    else:
        rec.fill = green_fill
        rec.font = green_font

# --- ЛИСТ 2: УМНЫЙ ЗАКУП И ABC-АНАЛИЗ ---
ws2 = wb.create_sheet(title="Модель закупок и ABC")

headers2 = [
    "Товар", "Категория ABC", "Продаж за 30 дн.",
    "Остаток на складе", "Хватит на (дней)", "Статус", "Рекомендация к заказу"
]
ws2.append(headers2)

items2 = [
    ["Кофе зерновой Lavazza Oro 1кг", "A (Топ прибыль)", 140, 18, 4, "КРИТИЧЕСКИЙ ОСТАТОК", "Заказать 95 шт. сегодня"],
    ["Масло сливочное 82.5% (уп.)", "A (Топ прибыль)", 310, 42, 4, "КРИТИЧЕСКИЙ ОСТАТОК", "Заказать 210 шт. сегодня"],
    ["Чай черный листовой 250г", "A (Топ прибыль)", 180, 95, 16, "Норма", "Заказать 60 шт. в пятницу"],
    ["Оливковое масло Extra Virgin 1л", "B (Средний спрос)", 45, 38, 25, "Норма", "Заказ не требуется"],
    ["Шоколад подарочный Ассорти", "B (Средний спрос)", 60, 55, 28, "Норма", "Заказ не требуется"],
    ["Специи экзотические (набор)", "C (Неликвид)", 4, 86, 645, "ЗАМОРОЖЕНЫ ДЕНЬГИ", "Остановить закуп, сделать акцию"],
    ["Консервы овощные (премиум)", "C (Неликвид)", 6, 110, 550, "ЗАМОРОЖЕНЫ ДЕНЬГИ", "Остановить закуп, распродать"],
]

for row in items2:
    ws2.append(row)

for col in range(1, 8):
    cell = ws2.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center")

for r in range(2, len(items2) + 2):
    for c in range(1, 8):
        cell = ws2.cell(row=r, column=c)
        cell.border = thin_border
        if c in (3, 4, 5, 6):
            cell.alignment = Alignment(horizontal="center")

    status = ws2.cell(row=r, column=6)
    if "КРИТИЧЕСКИЙ" in status.value:
        status.fill = red_fill
        status.font = red_font
    elif "ЗАМОРОЖЕНЫ" in status.value:
        status.fill = yellow_fill
        status.font = yellow_font
    else:
        status.fill = green_fill
        status.font = green_font

# Мини-таблица для круговой диаграммы
ws2["A11"] = "Группа товаров"
ws2["B11"] = "Доля в выручке %"
ws2.append(["Группа A (20% товаров)", 78])
ws2.append(["Группа B (30% товаров)", 17])
ws2.append(["Группа C (50% неликвид)", 5])

chart = PieChart()
labels = Reference(ws2, min_col=1, min_row=12, max_row=14)
data = Reference(ws2, min_col=2, min_row=11, max_row=14)
chart.add_data(data, titles_from_data=True)
chart.set_categories(labels)
chart.title = "ABC-анализ: Структура выручки магазина"
chart.width = 14
chart.height = 8
ws2.add_chart(chart, "D11")

# Автоширина колонок
for ws in [ws1, ws2]:
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 4

wb.save("Demo_Optima_Retail.xlsx")
print("Готово! Файл Demo_Optima_Retail.xlsx успешно создан.")

