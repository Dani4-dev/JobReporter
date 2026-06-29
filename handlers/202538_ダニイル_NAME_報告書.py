import os
import tkinter as tk
from tkinter import ttk, messagebox
from docx import Document

def get_existing_reports(directory="reports"):
    """Получает список всех отчетов в папке reports."""
    if not os.path.exists(directory):
        return []
    return [f for f in os.listdir(directory) if f.endswith('.docx')]

def replace_text(doc, replacements):
    """Поиск и замена текста во всех элементах документа."""
    sorted_keys = sorted(replacements.keys(), key=len, reverse=True)

    if hasattr(doc, 'paragraphs'):
        for p in doc.paragraphs:
            for key in sorted_keys:
                if key and key in p.text:
                    p.text = p.text.replace(key, str(replacements[key]))
    
    if hasattr(doc, 'tables'):
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    replace_text(cell, replacements)

    if hasattr(doc, 'sections'):
        for section in doc.sections:
            replace_text(section.header, replacements)
            replace_text(section.footer, replacements)

def open_editor(file_path):
    # Определение вариантов для кнопок-переключателей
    exam_options = ["受験する", "受験しない", "検討中"]
    contact_options = ["Ｗｅｂ", "E-MAIL", "電話", "書類郵送", "説明会参加"]
    doc_options = ["履歴書", "エントリーシート", "卒業見込証明書", "成績証明書", "健康診断書"]

    # Инициализация переменных: для статуса экзамена используем одну общую StringVar
    exam_var = tk.StringVar(value="") 
    # Для остальных групп (мультивыбор) оставляем словари BooleanVar
    contact_vars = {opt: tk.BooleanVar(value=(opt == "Ｗｅｂ")) for opt in contact_options}
    doc_vars = {opt: tk.BooleanVar(value=(opt == "エントリーシート")) for opt in doc_options}

    def on_save():
        # Собираем данные из полей ввода
        data = {
            "Информация_компании": entry_info_comp.get("1.0", "end-1c"),
            "Информация_найма": entry_info_hire.get("1.0", "end-1c"),
            "Впечатления": entry_impressions.get("1.0", "end-1c"),
            "Месяц_экз": entry_month.get(),
            "День_экз": entry_day.get(),
            "День_недели_экз": combo_weekday.get(),
            "Время_экз": entry_time.get()
        }

        # Логика замены чекбоксов для всех трех групп (☑ если выбрано, ☐ если нет)
        CHECKED, UNCHECKED = "☑", "☐"
        
        # 1. Обработка статуса экзамена (Radiobutton)
        selected_exam = exam_var.get()
        for opt in exam_options:
            new_state = CHECKED if selected_exam == opt else UNCHECKED
            data[f"{UNCHECKED}{opt}"] = f"{new_state}{opt}"
            data[f"{CHECKED}{opt}"] = f"{new_state}{opt}"

        # 2. Обработка способа связи и документов (Checkbutton)
        for group_options, group_vars in [(contact_options, contact_vars), (doc_options, doc_vars)]:
            for opt in group_options:
                new_state = CHECKED if group_vars[opt].get() else UNCHECKED
                # Программа найдет в документе либо ☐Название, либо ☑Название и заменит на правильный значок
                data[f"{UNCHECKED}{opt}"] = f"{new_state}{opt}"
                data[f"{CHECKED}{opt}"] = f"{new_state}{opt}"

        # Валидация: хотя бы одно поле должно быть заполнено
        if not any(data.values()):
            messagebox.showwarning("Внимание", "Заполните хотя бы одно поле для замены")
            return

        try:
            doc = Document(file_path)
            replace_text(doc, data)
            doc.save(file_path)
            
            messagebox.showinfo("Успех", f"Документ успешно обновлен:\n{os.path.basename(file_path)}")
            editor_window.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить изменения: {e}")

    # Окно формы редактирования
    editor_window = tk.Toplevel()
    editor_window.title(f"Редактирование отчета: {os.path.basename(file_path)}")
    editor_window.geometry("850x900")
    editor_window.configure(padx=20, pady=20)

    # Центрирование
    editor_window.update_idletasks()
    x = (editor_window.winfo_screenwidth() // 2) - (editor_window.winfo_width() // 2)
    y = (editor_window.winfo_screenheight() // 2) - (editor_window.winfo_height() // 2)
    editor_window.geometry(f"+{x}+{y}")

    # Подсказка
    help_text = "Редактор отчета: Внесите изменения в соответствующие разделы. Поля даты и времени экзамена станут активными только при выборе статуса '受験する'."
    ttk.Label(editor_window, text=help_text, foreground="darkgreen", wraplength=750, justify='left').grid(row=0, column=0, columnspan=2, pady=(0, 15))

    # Разметка полей (Grid)
    labels = [
        "Информация компании:", 
        "Информация найма:", 
        "Впечатления:", 
        "Статус экзамена:",
        "Способ связи:",
        "Документы:"
    ]

    for i, label_text in enumerate(labels):
        # Пропускаем строку 5 для специального блока дедлайна
        target_row = i + 1 if i < 4 else i + 2
        ttk.Label(editor_window, text=label_text).grid(row=target_row, column=0, sticky='w', pady=8)

    # Виджеты
    # Используем tk.Text для многострочного ввода (3 строки) и делаем поля шире
    entry_info_comp = tk.Text(editor_window, width=65, height=3, font=('Segoe UI', 9), wrap='word')
    entry_info_comp.grid(row=1, column=1, pady=5, padx=10)

    entry_info_hire = tk.Text(editor_window, width=65, height=3, font=('Segoe UI', 9), wrap='word')
    entry_info_hire.grid(row=2, column=1, pady=5, padx=10)

    entry_impressions = tk.Text(editor_window, width=65, height=3, font=('Segoe UI', 9), wrap='word')
    entry_impressions.grid(row=3, column=1, pady=5, padx=10)

    def on_time_key(event):
        """Автоматически вставляет двоеточие после ввода двух цифр часа."""
        if event.keysym == "BackSpace": return
        content = event.widget.get()
        if len(content) == 2 and ":" not in content:
            event.widget.insert(tk.END, ":")
        if len(content) > 5:
            event.widget.delete(5, tk.END)

    # Отрисовка групп кнопок (чекбоксов)
    # Группа 1: Статус экзамена (перенесена выше)
    exam_frame = ttk.Frame(editor_window)
    exam_frame.grid(row=4, column=1, sticky='w', pady=5, padx=10)
    for opt in exam_options:
        tk.Radiobutton(exam_frame, text=opt, variable=exam_var, value=opt, indicatoron=False, 
                       relief="raised", padx=10, pady=2, selectcolor="#e1e1e1").pack(side='left', padx=2)

    # --- СПЕЦИАЛЬНЫЙ БЛОК: ДЕДЛАЙН ЭКЗАМЕНА ---
    ttk.Label(editor_window, text="ДЕДЛАЙН\nЭКЗАМЕНА", font=('Segoe UI', 11, 'bold'), 
              foreground="darkred", justify="center").grid(row=5, column=0, sticky='e', padx=(0, 10))

    deadline_frame = ttk.Frame(editor_window)
    deadline_frame.grid(row=5, column=1, sticky='w', pady=10)

    # Месяц и День
    ttk.Label(deadline_frame, text="Месяц:").grid(row=0, column=0, sticky='w')
    entry_month = ttk.Entry(deadline_frame, width=12)
    entry_month.grid(row=0, column=1, sticky='w', padx=5)

    ttk.Label(deadline_frame, text="День:").grid(row=0, column=2, sticky='w', padx=(15, 5))
    entry_day = ttk.Entry(deadline_frame, width=12)
    entry_day.grid(row=0, column=3, sticky='w')

    # День недели и Время
    ttk.Label(deadline_frame, text="День недели:").grid(row=1, column=0, sticky='w', pady=(10, 0))
    combo_weekday = ttk.Combobox(deadline_frame, width=10, values=["月", "火", "水", "木", "金", "土", "日"], state="readonly")
    combo_weekday.grid(row=1, column=1, sticky='w', padx=5, pady=(10, 0))
    combo_weekday.current(0)

    ttk.Label(deadline_frame, text="Время:").grid(row=1, column=2, sticky='w', padx=(15, 5), pady=(10, 0))
    entry_time = ttk.Entry(deadline_frame, width=12)
    entry_time.bind("<KeyRelease>", on_time_key)
    entry_time.grid(row=1, column=3, sticky='w', pady=(10, 0))
    # ------------------------------------------

    # Группа 2: Способ связи
    contact_frame = ttk.Frame(editor_window)
    contact_row = len(labels) if len(labels) > 4 else 9 # Динамический расчет строки
    contact_frame.grid(row=6, column=1, sticky='w', pady=5, padx=10)
    for opt in contact_options:
        tk.Checkbutton(contact_frame, text=opt, variable=contact_vars[opt], indicatoron=False, 
                       relief="raised", padx=5, pady=2, selectcolor="#e1e1e1").pack(side='left', padx=2)

    # Группа 3: Документы
    doc_frame = ttk.Frame(editor_window)
    doc_frame.grid(row=7, column=1, sticky='w', pady=5, padx=10)
    for opt in doc_options:
        tk.Checkbutton(doc_frame, text=opt, variable=doc_vars[opt], indicatoron=False, 
                       relief="raised", padx=5, pady=2, selectcolor="#e1e1e1").pack(side='left', padx=2)

    def toggle_exam_fields(*args):
        """Включает или выключает поля даты/времени в зависимости от статуса экзамена."""
        state = "normal" if exam_var.get() == "受験する" else "disabled"
        entry_month.config(state=state)
        entry_day.config(state=state)
        # Для Combobox нужно менять и состояние, чтобы запретить выбор
        combo_weekday.config(state=("readonly" if state == "normal" else "disabled"))
        entry_time.config(state=state)

    # Привязываем функцию к переменной выбора статуса
    exam_var.trace_add("write", toggle_exam_fields)
    # Вызываем один раз при запуске, чтобы установить начальное состояние
    toggle_exam_fields()

    # Кнопки управления
    btn_frame = ttk.Frame(editor_window)
    btn_frame.grid(row=8, column=0, columnspan=2, pady=25)

    ttk.Button(btn_frame, text="Сохранить", command=on_save).pack(side='left', padx=10)
    ttk.Button(btn_frame, text="Отмена", command=editor_window.destroy).pack(side='left', padx=10)

    editor_window.transient()
    editor_window.grab_set()
    editor_window.wait_window()

def run(template_filename):
    # 1. Получаем список существующих отчетов
    reports = get_existing_reports()
    
    if not reports:
        messagebox.showwarning("Внимание", "В папке 'reports' не найдено ни одного файла для редактирования.")
        return

    # 2. Создаем окно выбора файла
    # Проверяем наличие основного окна, чтобы избежать появления пустого "tk"
    if tk._default_root is None:
        selector_window = tk.Tk()
    else:
        selector_window = tk.Toplevel()

    selector_window.title("Выбор отчета для редактирования")
    selector_window.geometry("550x450")
    selector_window.configure(padx=20, pady=20)

    # Центрируем окно
    selector_window.update_idletasks()
    x = (selector_window.winfo_screenwidth() // 2) - (selector_window.winfo_width() // 2)
    y = (selector_window.winfo_screenheight() // 2) - (selector_window.winfo_height() // 2)
    selector_window.geometry(f"+{x}+{y}")

    ttk.Label(selector_window, text="Выберите отчет из папки reports:", font=('Segoe UI', 10, 'bold')).pack(pady=(0, 10))
    ttk.Label(selector_window, text="В списке отображаются все сохраненные файлы .docx. Выберите нужный и нажмите 'Редактировать'.", wraplength=450).pack(pady=(0, 10))

    # Контейнер для списка и прокрутки
    list_frame = ttk.Frame(selector_window)
    list_frame.pack(fill='both', expand=True, pady=5)

    scrollbar = ttk.Scrollbar(list_frame)
    scrollbar.pack(side='right', fill='y')

    # Поле со списком (Listbox)
    file_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, font=('Segoe UI', 9), selectmode='single')
    file_listbox.pack(side='left', fill='both', expand=True)
    scrollbar.config(command=file_listbox.yview)

    # Заполняем список файлами
    for report in reports:
        file_listbox.insert(tk.END, report)
    
    if reports:
        file_listbox.selection_set(0) # Выбираем первый файл по умолчанию

    def on_select():
        selection = file_listbox.curselection()
        if not selection:
            messagebox.showwarning("Ошибка", "Файл не выбран")
            return
        selected_file = file_listbox.get(selection[0])
        full_path = os.path.join("reports", selected_file)
        selector_window.destroy()
        open_editor(full_path)

    btn_frame = ttk.Frame(selector_window)
    btn_frame.pack(pady=20)

    ttk.Button(btn_frame, text="Редактировать", command=on_select).pack(side='left', padx=5)
    ttk.Button(btn_frame, text="Отмена", command=selector_window.destroy).pack(side='left', padx=5)

    selector_window.transient()
    selector_window.grab_set()
    selector_window.wait_window()

if __name__ == "__main__":
    # Тестовый запуск
    run("202538_ダニイル_NAME_報告書.docx")