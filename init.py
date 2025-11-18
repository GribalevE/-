# Импорт необходимых модулей
import tkinter as tk  # Основной модуль для создания графического интерфейса
from tkinter import filedialog  # Модуль для диалоговых окон выбора файлов
import shutil  # Модуль для высокоуровневых файловых операций (копирование, перемещение)
from pathlib import Path  # Современный объектно-ориентированный подход к работе с путями файловой системы

def quick_upload(target_directory, file_types=None):
    """
    Быстрая загрузка файлов в указанную директорию
    
    Args:
        target_directory (str): Целевая директория для загрузки файлов
        file_types (list): Список типов файлов для фильтрации в диалоговом окне
    
    Returns:
        list: Список путей к успешно загруженным файлам
    """
    # Если file_types не указан, используем фильтр "Все файлы"
    if file_types is None:
        file_types = [("Все файлы", "*.*")]
    
    # Создаем целевую директорию если она не существует:
    # - Path(target_directory) создает объект Path из строки
    # - .mkdir(parents=True, exist_ok=True) создает директорию:
    #   * parents=True - создает все родительские директории по пути если их нет
    #   * exist_ok=True - не вызывает ошибку если директория уже существует
    Path(target_directory).mkdir(parents=True, exist_ok=True)
    
    # === ВЫБОР ФАЙЛОВ ЧЕРЕЗ ДИАЛОГОВОЕ ОКНО ===
    # Создаем скрытое главное окно tkinter (необходимо для работы filedialog)
    root = tk.Tk()
    root.withdraw()  # Скрываем главное окно, чтобы показывался только диалог выбора файлов
    
    # Открываем диалоговое окно выбора файлов:
    # - askopenfilenames() позволяет выбрать несколько файлов
    # - title - заголовок диалогового окна
    # - filetypes - фильтры типов файлов, которые будут показаны в диалоге
    files = filedialog.askopenfilenames(
        title="Выберите файлы для загрузки",
        filetypes=file_types
    )
    # Закрываем и уничтожаем окно tkinter после выбора файлов
    root.destroy()
    
    # Проверяем, были ли выбраны файлы
    # Если files пустой (пользователь нажал "Отмена"), выводим сообщение и возвращаем пустой список
    if not files:
        print("Файлы не выбраны")
        return []  # Возвращаем пустой список
    
    # === ПРОЦЕСС ЗАГРУЗКИ ФАЙЛОВ ===
    uploaded_files = []  # Список для хранения путей успешно загруженных файлов
    
    # Проходим по всем выбранным файлам
    for file_path in files:
        try:
            # Создаем объект Path для исходного файла
            source = Path(file_path)
            # Создаем путь для целевого файла (в целевой директории с тем же именем)
            target = Path(target_directory) / source.name
            
            # === ОБРАБОТКА ДУБЛИКАТОВ ===
            # Если файл с таким именем уже существует в целевой директории,
            # добавляем числовой суффикс к имени файла
            counter = 1  # Счетчик для суффикса
            # Цикл выполняется пока файл с таким именем существует
            while target.exists():
                # Создаем новое имя файла:
                # - source.stem - имя файла без расширения (например, "document" из "document.pdf")
                # - counter - текущий номер суффикса
                # - source.suffix - расширение файла (например, ".pdf")
                new_name = f"{source.stem}_{counter}{source.suffix}"
                # Обновляем целевой путь с новым именем
                target = Path(target_directory) / new_name
                # Увеличиваем счетчик для следующей возможной итерации
                counter += 1
            
            # === КОПИРОВАНИЕ ФАЙЛА ===
            # shutil.copy2() копирует файл и сохраняет метаданные:
            # - время создания, время изменения, права доступа и т.д.
            shutil.copy2(source, target)
            # Добавляем путь к успешно загруженному файлу в список
            uploaded_files.append(str(target))
            # Выводим сообщение об успешной загрузке
            print(f"✅ Успешно: {source.name} -> {target.name}")
            
        except Exception as e:
            # Обработка ошибок при копировании файла
            # Выводим сообщение об ошибке с именем файла и описанием ошибки
            print(f"❌ Ошибка: {file_path} - {e}")
    
    # === ВЫВОД ИТОГОВОЙ ИНФОРМАЦИИ ===
    # Выводим общее количество загруженных файлов
    print(f"\nЗагружено файлов: {len(uploaded_files)}")
    # Возвращаем список загруженных файлов
    return uploaded_files

# === ПРИМЕРЫ ИСПОЛЬЗОВАНИЯ ФУНКЦИИ ===
if __name__ == "__main__":
    # Пример 1: Загрузка любых файлов в папку "my_uploads"
    # "./my_uploads" - относительный путь (папка создается в текущей директории)
    uploaded = quick_upload("./Zagruzka")
    
   
   
import os
import openpyxl 


WO = openpyxl.load_workbook('./Itog.xlsx')


count = 0
for files in os.walk('./Zagruzka'):
    
    print(f"Файлы: {files}")
   
    while files != 0:
        WR = openpyxl.load_workbook({files[1]})
        Reg = WR.worksheets[0]
        d = list(range(11,90))
        for i in d:
            if Reg['N{i}'] == 1 or Reg['N{i}'] == 2 or Reg['N{i}'] == 3 or Reg['N{i}'] == 4:
                row_data = []
                for col in range(1, Reg.max_column + 1):
                    cell_value = Reg.cell(row=i, column=col).value
                    row_data.append(str(cell_value) if cell_value is not None else "")
                WO = openpyxl.load_workbook('./Itog.xlsx')
                SO = WO.active
                con = count+2
                SO['A{con}'] = row_data
                row_data.clear
                count = count + 1
        WR.save
        WR.close
        delete_excel_file(files[1])  # Закрывает и удаляет файл
        
        

                
                
                
            
            


