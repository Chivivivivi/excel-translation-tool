import openpyxl
import os

def refine_files():
    # 1. ГЛОССАРИЙ: Исправляем "глупый" перевод на инженерный
    GLOSSARY = {
        "Unit change": "UoM",
        "tires 3L": "Busbars 3L",
        "but input": "Incoming",
        "x-ka C": "Curve C",
        "x-ka S": "Curve C",
        "Hydraulic contactor": "Compact contactor",
        "pH 6 kgf": "Pset 6 kgf",
        "external thread": "male thread",
        "external": "male",
        "Transition K": "Concentric reducer",
        "Light output board": "Illuminated EXIT sign",
        "Light and sound detector": "Sounder/Beacon",
        "HEAT UNIT": "IHS (Individual Heat Station)",
        "Cleaning (plug)": "Cleanout plug",
        "Seamless welded": "Seamless",
        "pc.": "pcs.",
        "pcs": "pcs.",
        "st.": "pcs."
    }

    # 2. ПОИСК ФАЙЛОВ
    # Ищем все .xlsx файлы, кроме уже исправленных (Refined_) и временных (~$)
    target_files = [f for f in os.listdir('.') if f.lower().endswith('.xlsx') 
                    and not f.startswith(('Refined_', '~$'))]

    if not target_files:
        print("В папке не найдено файлов для исправления (нужны .xlsx файлы).")
        return

    print(f"Найдено файлов для обработки: {len(target_files)}")

    for input_file in target_files:
        output_file = f"Refined_{input_file}"
        print(f"\n>>> Исправляю термины в файле: {input_file}")
        
        try:
            # data_only=False КРИТИЧНО для сохранения формул в целости
            wb = openpyxl.load_workbook(input_file, data_only=False)
            replacements_count = 0

            for sheet in wb.worksheets:
                # Названия листов (sheet.title) НЕ МЕНЯЕМ, чтобы ссылки не сломались
                for row in sheet.iter_rows():
                    for cell in row:
                        if cell.value and isinstance(cell.value, str):
                            val = cell.value.strip()

                            # 3. ЗАЩИТА ФОРМУЛ И ССЫЛОК
                            # Если ячейка начинается с "=" — это формула, её не трогаем
                            if val.startswith('='):
                                continue
                            
                            new_val = val
                            # Проверяем наличие ошибок из глоссария в тексте ячейки
                            for bad, good in GLOSSARY.items():
                                if bad in new_val:
                                    new_val = new_val.replace(bad, good)
                            
                            if new_val != val:
                                cell.value = new_val
                                replacements_count += 1

            wb.save(output_file)
            print(f"Успешно! Исправлено технических терминов: {replacements_count}")
            print(f"Результат сохранен в файл: {output_file}")

        except Exception as e:
            print(f"Ошибка при обработке файла {input_file}: {e}")

if __name__ == "__main__":
    print("Запуск процесса инженерной коррекции...")
    refine_files()
    print("\n" + "="*40)
    input("Все файлы обработаны. Нажмите ENTER для выхода...")