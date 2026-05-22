import openpyxl
from deep_translator import GoogleTranslator
import os

def translate_excel(input_file, output_file):
    if not os.path.exists(input_file):
        print(f"Файл {input_file} не найден!")
        return

    try:
        print(f"Загрузка: {input_file}...")
        # data_only=False важно, чтобы сохранить сами формулы, а не их значения
        wb = openpyxl.load_workbook(input_file)
        translator = GoogleTranslator(source='ru', target='en')

        # Проходим по каждому листу
        for sheet in wb.worksheets:
            print(f"Перевод текста в листе: {sheet.title} (название листа не меняем)")
            
            for row in sheet.iter_rows():
                for cell in row:
                    # Проверяем, что в ячейке текст, а не число или дата
                    if cell.value and isinstance(cell.value, str):
                        val = cell.value.strip()
                        
                        # ПРОПУСКАЕМ формулы (все, что начинается на =)
                        if val.startswith('='):
                            continue
                        
                        # Переводим только если есть русские буквы (кириллица)
                        if any('\u0400' <= char <= '\u04FF' for char in val):
                            try:
                                # Переводим текст
                                translated = translator.translate(val)
                                cell.value = translated
                            except Exception as e:
                                # Если одна ячейка не перевелась, идем дальше
                                continue

        print(f"Сохранение в: {output_file}...")
        wb.save(output_file)
        print("\n--- ГОТОВО! Текст переведен, формулы и названия вкладок сохранены. ---")

    except Exception as e:
        print(f"Произошла критическая ошибка: {e}")

if __name__ == "__main__":
    # Находим первый попавшийся Excel файл в папке
    files = [f for f in os.listdir('.') if f.endswith('.xlsx') and not f.startswith('Final_')]
    if files:
        input_excel = files[0]
        output_excel = f"Final_Translated_{input_excel}"
        translate_excel(input_excel, output_excel)
    else:
        print("Excel файл (.xlsx) не найден в папке!")
    
    print("\n" + "="*30)
    input("Нажмите ENTER, чтобы закрыть это окно...")