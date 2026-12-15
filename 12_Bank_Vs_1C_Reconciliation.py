import os
import random
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
np.random.seed(42)
random.seed(42)

print("Генерируем 10 000 операций кассы 1С и банковской выписки...")

# ==============================================================================
# 1. ГЕНЕРАЦИЯ РЕАЛЬНЫХ ДАННЫХ: ЗАКАЗЫ В 1С И ВЫПИСКА ИЗ БАНКА
# ==============================================================================
orders_1c = []
bank_rows = []

for i in range(1, 10001):
    order_id = f"INV-{100000 + i}"
    date_day = random.randint(1, 28)
    date_1c = f"{date_day:02d}.11.2026"
    amount = random.randint(5000, 250000)
    manager = random.choice(['Иванов М.', 'Петросян К.', 'Саргсян Д.', 'Арамян А.'])
    
    orders_1c.append([order_id, date_1c, manager, amount, 'Оплачен безнал'])
    
    # Имитируем реальные проблемы при прохождении денег через банк:
    r = random.random()
    if r < 0.002:
        # ЛОВУШКА 1 (~20 заказов): Товар отгружен в 1С как "Оплачен", но в банк деньги НЕ ПРИШЛИ!
        continue
    elif r < 0.005:
        # ЛОВУШКА 2 (~30 заказов): Клиент недоплатил или банк удержал завышенную комиссию (5% вместо 2%)
        bank_fee = round(amount * 0.05, 0)
        net_amount = amount - bank_fee
    else:
        # Нормальная операция: стандартная комиссия эквайринга 2%
        bank_fee = round(amount * 0.02, 0)
        net_amount = amount - bank_fee
        
    # В банке деньги часто приходят на 1 день позже, чем пробит чек в 1С
    bank_day = min(30, date_day + random.choice([0, 1]))
    date_bank = f"{bank_day:02d}.11.2026"
    
    # В назначении платежа банк пишет длинную строку с номером заказа внутри
    purpose = f"Оплата по терминалу/счету {order_id} от {date_1c}, без НДС"
    bank_rows.append([date_bank, purpose, amount, bank_fee, net_amount])

# ЛОВУШКА 3: 5 левых переводов пришли в банк, но в 1С вообще не проведены
for j in range(1, 6):
    bank_rows.append([f"{10+j}.11.2026", f"Перевод от клиента по счету INV-99999{j}", 85000, 0, 85000])

df_1c = pd.DataFrame(orders_1c, columns=['Номер_заказа', 'Дата_1С', 'Менеджер', 'Сумма_1С_AMD', 'Статус_1С'])
df_bank = pd.DataFrame(bank_rows, columns=['Дата_банка', 'Назначение_платежа', 'Сумма_платежа_AMD', 'Комиссия_банка_AMD', 'Зачислено_на_счет_AMD'])

# ==============================================================================
# 2. БОЕВАЯ СВЕРКА 1С И БАНКА (ПОИСК НЕДОСТАЧ И ОШИБОК)
# ==============================================================================
# Вытаскиваем номер заказа вида INV-XXXXXX из длинного текста назначения платежа в банке (регулярное выражение)
df_bank['Номер_заказа'] = df_bank['Назначение_платежа'].str.extract(r'(INV-\d+)')

# Объединяем все заказы 1С и все банковские проводки (outer join — чтобы увидеть пропажи с обеих сторон!)
reconcil = pd.merge(df_1c, df_bank, on='Номер_заказа', how='outer')

# Считаем реальный процент комиссии банка там, где деньги пришли
reconcil['Факт_комиссия_%'] = ((reconcil['Комиссия_банка_AMD'] / reconcil['Сумма_платежа_AMD']) * 100).round(2)

# Ставим точный финансовый диагноз каждой операции
reconcil['Статус_сверки'] = np.where(
    reconcil['Сумма_платежа_AMD'].isna(), 'КРИТИЧНО: Отгружено в 1С, но ДЕНЕГ В БАНКЕ НЕТ!',
    np.where(reconcil['Сумма_1С_AMD'].isna(), 'ВНИМАНИЕ: Деньги пришли в банк, но НЕТ ЗАКАЗА В 1С',
    np.where(reconcil['Факт_комиссия_%'] > 2.1, 'ПЕРЕПЛАТА БАНКУ: Комиссия > 2%!', 'ОК (Сошлось)'))
)

# Выделяем только проблемные операции
problems = reconcil[reconcil['Статус_сверки'] != 'ОК (Сошлось)'].copy()

# Сводка по потерям
missing_money = problems[problems['Статус_сверки'].str.startswith('КРИТИЧНО')]
overpaid_fee = problems[problems['Статус_сверки'].str.startswith('ПЕРЕПЛАТА')]

# Сохраняем красивый отчет ревизора
out_path = os.path.join(desktop, 'Bank_Vs_1C_Audit.xlsx')
with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
    problems.to_excel(writer, sheet_name='1_ВСЕ_РАСХОЖДЕНИЯ', index=False)
    missing_money.to_excel(writer, sheet_name='2_ПРОПАВШИЕ_ОПЛАТЫ', index=False)
    overpaid_fee.to_excel(writer, sheet_name='3_ЛИШНЯЯ_КОМИССИЯ_БАНКА', index=False)

    h_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    h_font = Font(color='FFFFFF', bold=True)
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

    for s_name in writer.sheets:
        ws = writer.sheets[s_name]
        for cell in ws[1]:
            cell.fill = h_fill
            cell.font = h_font
            cell.alignment = Alignment(horizontal='center')
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.00'
                if isinstance(cell.value, str) and 'КРИТИЧНО' in cell.value:
                    cell.fill = red_fill
        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

print("==========================================================")
print("СВЕРКА 10 000 ОПЕРАЦИЙ 1С И БАНКА ЗАВЕРШЕНА!")
print(f"Найдено отгруженных заказов БЕЗ ОПЛАТЫ в банке: {len(missing_money)} шт. на сумму {missing_money['Сумма_1С_AMD'].sum():,.0f} AMD")
print(f"Найдено сделок с завышенной комиссией банка: {len(overpaid_fee)} шт.")
print(f"Найдено неучтенных поступлений в банк (нет в 1С): {len(problems[problems['Статус_сверки'].str.startswith('ВНИМАНИЕ')])} шт.")
print("\n--- ПРИМЕРЫ ЗАКАЗОВ, ГДЕ ДЕНЬГИ НЕ ДОШЛИ ДО БАНКА ---")
print(missing_money[['Номер_заказа', 'Дата_1С', 'Менеджер', 'Сумма_1С_AMD']].head(5).to_string(index=False))
print("==========================================================")
