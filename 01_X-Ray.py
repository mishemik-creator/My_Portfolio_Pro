import os
import pandas as pd

base_dir = os.path.dirname(os.path.abspath(__file__))
input_folder = os.path.join(base_dir, 'Input_Data')
os.makedirs(input_folder, exist_ok=True)

print("=== РЕНТГЕН ВХОДНЫХ ДАННЫХ ЗАКАЗЧИКА ===\n")

files = [f for f in os.listdir(input_folder) if f.endswith(('.xlsx', '.xls', '.csv'))]

if not files:
    print("Папка 'Input_Data' пуста! Положи туда файлы заказчика и запусти снова.")
else:
    for file in files:
        path = os.path.join(input_folder, file)
        print(f"ФАЙЛ: {file}")
        try:
            if file.endswith('.csv'):
                # Пробуем прочитать CSV (подбирая разделитель и кодировку)
                for enc in ['utf-8', 'cp1251']:
                    try:
                        df = pd.read_csv(path, sep=None, engine='python', encoding=enc, nrows=10)
                        print(f"  [Кодировка: {enc}]")
                        break
                    except Exception:
                        continue
            else:
                # Читаем Excel (показываем названия всех листов)
                xl = pd.ExcelFile(path)
                print(f"  [Листы в файле: {xl.sheet_names}]")
                df = pd.read_excel(path, sheet_name=0, nrows=10)

            print(f"  Столбцы: {list(df.columns)}")
            print("  Первые 5 строк (пример данных):")
            print(df.head(5).to_string(index=False))
            print("-" * 60)
        except Exception as e:
            print(f"  Ошибка чтения файла: {e}\n" + "-" * 60)
