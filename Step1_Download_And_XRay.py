import os
import urllib.request
import pandas as pd

desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
input_folder = os.path.join(desktop, 'Input_Data')
os.makedirs(input_folder, exist_ok=True)

url = "https://githubusercontent.com"
file_path = os.path.join(input_folder, "Real_Retail_540K.csv")

if not os.path.exists(file_path):
    print("Скачиваем реальную базу на 541 909 строк (45 МБ)...")
    urllib.request.urlretrieve(url, file_path)
    print("Файл успешно скачан в папку Input_Data!\n")

# ЗАПУСКАЕМ ТВОЙ ИНСТРУМЕНТ "РЕНТГЕН" (X-RAY)
print("=== РЕНТГЕН РЕАЛЬНОГО ДОКУМЕНТА ЗАКАЗЧИКА ===")
file_size_mb = os.path.getsize(file_path) / (1024 * 1024)
print(f"Имя файла: Real_Retail_540K.csv | Размер: {file_size_mb:.1f} МБ")

# Читаем первые 10 строк для разведки структуры
df_preview = pd.read_csv(file_path, nrows=10)
print(f"Точные названия столбцов: {list(df_preview.columns)}")
print("\nПервые 5 строк (пример данных):")
print(df_preview.head(5).to_string(index=False))
