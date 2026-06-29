import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox
import importlib.util

# Эти импорты нужны, чтобы PyInstaller "увидел" зависимости, 
# которые используются в динамически загружаемых обработчиках.
import docx
import openpyxl

def resource_path(relative_path):
    """Получает абсолютный путь к ресурсам для обычного запуска и PyInstaller."""
    if getattr(sys, 'frozen', False):
        base_path = sys._MEIPASS if hasattr(sys, '_MEIPASS') else os.path.dirname(sys.executable)
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))

    candidate = os.path.join(base_path, relative_path)
    if os.path.exists(candidate):
        return candidate

    # Дополнительный запасной вариант: рядом с исполняемым файлом
    fallback = os.path.join(os.path.dirname(sys.executable), relative_path)
    if os.path.exists(fallback):
        return fallback

    return candidate

def get_template_files(directory="templates"):
    """Получает список всех файлов .docx в папке шаблонов."""
    if not os.path.exists(directory):
        os.makedirs(directory)
        print(f"Папка '{directory}' не найдена. Создана пустая папка. Поместите туда файлы шаблонов.")
        return []
    
    allowed_templates = ["202538_ダニイル_NAME_報告書.docx", "202538_ダニイル_name_申請書.docx"]
    files = [f for f in os.listdir(directory) if f in allowed_templates]
    return files

def main():
    def select_and_run(selected_file):
        # Папка, где лежат скрипты-обработчики
        handlers_folder = resource_path("handlers")
        if not os.path.exists(handlers_folder):
            os.makedirs(handlers_folder)

        # Имя обработчика совпадает с именем шаблона (без .docx)
        handler_name = os.path.splitext(selected_file)[0]
        handler_path = os.path.join(handlers_folder, f"{handler_name}.py")

        if not os.path.exists(handler_path):
            messagebox.showerror("Ошибка", f"Файл-обработчик не найден:\n{handler_path}")
            return

        try:
            # Скрываем окно выбора вместо удаления
            root.withdraw()
            
            # Динамически загружаем файл как модуль Python
            spec = importlib.util.spec_from_file_location(handler_name, handler_path)
            handler_module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(handler_module)
            
            # Вызываем функцию run() в загруженном модуле
            if hasattr(handler_module, 'run'):
                handler_module.run(selected_file)
            
            # После закрытия окна обработчика возвращаем окно выбора
            root.deiconify()
        except Exception as e:
            root.deiconify()
            messagebox.showerror("Ошибка", f"Ошибка при запуске обработчика: {e}")

    def open_folder(path):
        """Открывает указанную папку в проводнике."""
        abs_path = os.path.abspath(path)
        if not os.path.exists(abs_path):
            os.makedirs(abs_path)
        os.startfile(abs_path)

    templates_folder = resource_path("templates")
    files = get_template_files(templates_folder)

    # Настройка главного окна
    root = tk.Tk()
    root.title("Выберите шаблон")
    root.geometry("450x400") 
    root.configure(padx=20, pady=20)

    # Установка иконки окна
    try:
        root.iconbitmap(resource_path("app_icon.ico"))
    except Exception:
        pass # Если иконки нет, программа просто запустится со стандартной

    # Описание программы
    ttk.Label(root, text="Генератор документов JobReporter", font=('Segoe UI', 12, 'bold')).pack(pady=(0, 5))
    ttk.Label(root, text="Выберите шаблон для создания создания документа.", wraplength=400, justify='center').pack(pady=(0, 15))

    # Элементы интерфейса
    ttk.Label(root, text="Нажмите на нужный файл:", font=('Segoe UI', 10, 'bold')).pack(pady=(0, 10))

    # Специальная кнопка для еженедельного отчета Excel (прижата к нижнему краю)
    excel_report_name = "202538_ダニイル_週報.xlsx"
    excel_frame = ttk.Frame(root)
    excel_frame.pack(side='bottom', fill='x', pady=(20, 0))
    
    excel_btn = ttk.Button(excel_frame, text=f"📊 {excel_report_name}", command=lambda f=excel_report_name: select_and_run(f))
    excel_btn.pack(side='left', fill='x', expand=True, ipady=15)
    
    excel_f_btn = ttk.Button(excel_frame, text="📂", width=5, command=lambda: open_folder("reports"))
    excel_f_btn.pack(side='right', padx=(5, 0), ipady=15)

    if not files:
        ttk.Label(root, text="Файлы не найдены в папке templates").pack()
    else:
        # Создаем кнопку для каждого файла
        for filename in files:
            row_frame = ttk.Frame(root)
            row_frame.pack(fill='x', pady=2)
            
            btn = ttk.Button(row_frame, text=filename, command=lambda f=filename: select_and_run(f))
            btn.pack(side='left', fill='x', expand=True)
            
            target_folder = "shinseisho" if "申請書" in filename else "reports"
            folder_btn = ttk.Button(row_frame, text="📂", width=5, command=lambda p=target_folder: open_folder(p))
            folder_btn.pack(side='right', padx=(5, 0))

    # Центрирование окна на экране
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - (root.winfo_width() // 2)
    y = (root.winfo_screenheight() // 2) - (root.winfo_height() // 2)
    root.geometry(f"+{x}+{y}")
    
    root.mainloop()

if __name__ == "__main__":
    main()