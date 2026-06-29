import os
import tkinter as tk
from tkinter import ttk, messagebox
from docx import Document

def replace_text(doc, replacements):
    """Поиск и замена текста во всех элементах документа."""
    # Сортируем ключи по длине (от самых длинных к коротким).
    # Это предотвращает ситуацию, когда короткое слово (например, "День")
    # заменяется внутри более длинного слова (например, "День_недели").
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

def run(template_filename):
    def on_submit():
        def clear_fields():
            """Очищает все поля ввода для новой записи."""
            # Очистка статических текстовых полей
            entry_company.delete(0, tk.END)
            entry_zip.delete(0, tk.END)
            entry_address.delete(0, tk.END)
            entry_phone.delete(0, tk.END)
            entry_manager.delete(0, tk.END)
            
            # Сброс чекбоксов (エントリーシート по умолчанию True)
            for opt, var in doc_vars.items():
                var.set(opt == "エントリーシート")
            
            # Сброс выпадающего списка ивентов и динамических полей
            entry_event.current(0)
            update_dynamic_fields()

        # --- КОНФИГУРАЦИЯ ТЕГОВ (СЛОВА ДЛЯ ЗАМЕНЫ В WORD) ---
        # Эти ключи должны в точности совпадать с текстом в вашем шаблоне .docx
        TAGS = {
            "event":    "Ивент",
            "company":  "Название_компании",
            "zip":      "Индекс",
            "address":  "Адрес",
            "phone":    "Телефон",
            "manager":  "Имя_ответственного",
            # Для 説明会
            "dt_full":  "2026年　Месяц月　День日（День_недели）Время_начала ～ Время_конца",
            # Для 面接
            "month":    "Месяц",
            "day":      "День",
            "wday":     "День_недели",
            "start":    "Время_начала",
            "end":      "Время_конца"
        }

        # Словарь, который пойдет в функцию замены
        data = {}

        # Заполняем значения из статических полей ввода
        data[TAGS["event"]] = entry_event.get()
        data[TAGS["company"]] = entry_company.get()
        data[TAGS["zip"]] = entry_zip.get()
        data[TAGS["address"]] = entry_address.get()
        data[TAGS["phone"]] = entry_phone.get()
        data[TAGS["manager"]] = entry_manager.get()
        
        # --- БЛОК 1: ДОКУМЕНТЫ (Автоматический поиск чекбоксов) ---
        CHECKED, UNCHECKED = "☑", "☐"
        for doc_name in doc_options:
            new_state = CHECKED if doc_vars[doc_name].get() else UNCHECKED
            # Программа найдет в документе либо ☐Название, либо ☑Название 
            # и заменит на правильный значок + название.
            # Это позволяет менять галочки в обе стороны.
            data[f"{UNCHECKED}{doc_name}"] = f"{new_state}{doc_name}"
            data[f"{CHECKED}{doc_name}"] = f"{new_state}{doc_name}"

        # --- БЛОК 2: ДАТА И ВРЕМЯ ---
        # Эта часть работает только со строкой даты, не затрагивая кнопки документов
        selected_event = entry_event.get()
        if selected_event == "説明会":
            data[TAGS["dt_full"]] = dynamic_entries["datetime"].get()
        else:  # 面接
            data[TAGS["month"]] = dynamic_entries["month"].get()
            data[TAGS["day"]] = dynamic_entries["day"].get()
            data[TAGS["wday"]] = dynamic_entries["weekday"].get()
            data[TAGS["start"]] = dynamic_entries["start_time"].get()
            data[TAGS["end"]] = dynamic_entries["end_time"].get()

        # Простая валидация (проверка на пустоту)
        if not any(data.values()):
            messagebox.showwarning("Внимание", "Заполните хотя бы одно поле")
            return

        try:
            company_name = entry_company.get()

            # Список шаблонов для параллельной обработки: (имя_шаблона, маркер_в_имени, целевая_папка)
            templates_to_process = [
                (template_filename, "name", "shinseisho"),
                ("202538_ダニイル_NAME_報告書.docx", "NAME", "reports")
            ]
            
            created_paths = []
            for t_name, marker, folder in templates_to_process:
                t_path = os.path.join("templates", t_name)
                
                if not os.path.exists(t_path):
                    if t_name == template_filename:
                        messagebox.showerror("Ошибка", f"Основной шаблон {t_name} не найден")
                        return
                    continue # Пропускаем отчет, если файла шаблона нет в папке
                
                # Создаем целевую папку, если она отсутствует
                if not os.path.exists(folder):
                    os.makedirs(folder)
                
                doc = Document(t_path)
                replace_text(doc, data)
                
                # Формируем имя выходного файла, заменяя name/NAME на название компании
                out_filename = t_name.replace(marker, company_name)
                out_path = os.path.join(folder, out_filename)
                doc.save(out_path)
                created_paths.append(out_path)
            
            messagebox.showinfo("Успех", "Документы успешно созданы:\n" + "\n".join(created_paths))
            clear_fields()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать документы: {e}")

    def update_dynamic_fields(event=None):
        # Очищаем фрейм динамических полей
        for widget in dynamic_frame.winfo_children():
            widget.destroy()
        dynamic_entries.clear()

        def on_time_key(event):
            """Автоматически вставляет двоеточие после ввода двух цифр часа."""
            if event.keysym == "BackSpace": return
            content = event.widget.get()
            if len(content) == 2 and ":" not in content:
                event.widget.insert(tk.END, ":")
            if len(content) > 5:
                event.widget.delete(5, tk.END)

        selected_event = entry_event.get()
        
        if selected_event == "説明会":
            fields_to_add = [("Дата и время:", "datetime")]
        else:  # 面接
            fields_to_add = [
                ("Месяц:", "month"),
                ("День:", "day"),
                ("День недели:", "weekday"),
                ("Время начала:", "start_time"),
                ("Время конца:", "end_time"),
            ]

        for i, (label_text, var_name) in enumerate(fields_to_add):
            ttk.Label(dynamic_frame, text=label_text).grid(row=i, column=0, sticky='w', pady=2)
            if var_name == "weekday":
                # Создаем выпадающий список для дней недели
                entry = ttk.Combobox(dynamic_frame, width=38, values=["月", "火", "水", "木", "金", "土", "日"], state="readonly")
                entry.current(0)  # По умолчанию выбран понедельник (月)
            else:
                entry = ttk.Entry(dynamic_frame, width=40)
                # Привязываем форматирование к полям времени (начало и конец)
                if var_name in ["start_time", "end_time"]:
                    entry.bind("<KeyRelease>", on_time_key)
                
            entry.grid(row=i, column=1, pady=2, padx=(10, 0))
            dynamic_entries[var_name] = entry

    # Создаем окно ввода данных
    # Используем существующее корневое окно или создаем новое (для тестов)
    if tk._default_root is None:
        window = tk.Tk()
    else:
        window = tk.Toplevel()

    window.title("Ввод данных для заявки")
    window.geometry("700x650")
    window.configure(padx=20, pady=20)

    # Центрируем окно
    window.update_idletasks()
    x = (window.winfo_screenwidth() // 2) - (window.winfo_width() // 2)
    y = (window.winfo_screenheight() // 2) - (window.winfo_height() // 2)
    window.geometry(f"+{x}+{y}")

    # Информационный блок
    info_text = "Инструкция: Заполните данные ниже. Программа создаст заявку в папке 'shinseisho' и черновик отчета в папке 'reports'. Кнопки документов изменят состояние чекбоксов ☑/☐ в Word."
    ttk.Label(window, text=info_text, foreground="blue", wraplength=600, justify='left').grid(row=0, column=0, columnspan=2, pady=(0, 15))

    # 1. Поле Ивент (влияет на остальные поля)
    ttk.Label(window, text="Ивент:").grid(row=1, column=0, sticky='w', pady=5)
    entry_event = ttk.Combobox(window, width=38, values=["説明会", "面接"], state="readonly")
    entry_event.grid(row=1, column=1, pady=5, padx=(10, 0))
    entry_event.current(0)
    entry_event.bind("<<ComboboxSelected>>", update_dynamic_fields)

    # 2. Статические поля
    static_fields = [
        ("Название компании:", "entry_company"),
        ("Индекс:", "entry_zip"),
        ("Адрес:", "entry_address"),
        ("Телефон:", "entry_phone"),
        ("Имя ответственного:", "entry_manager"),
    ]
    entries = {}
    for i, (label_text, var_name) in enumerate(static_fields, start=2):
        ttk.Label(window, text=label_text).grid(row=i, column=0, sticky='w', pady=5)
        entry = ttk.Entry(window, width=40)
        entry.grid(row=i, column=1, pady=5, padx=(10, 0))
        entries[var_name] = entry

    entry_company = entries["entry_company"]
    entry_zip = entries["entry_zip"]
    entry_address = entries["entry_address"]
    entry_phone = entries["entry_phone"]
    entry_manager = entries["entry_manager"]

    # 3. Выбор документов (кнопки-переключатели)
    ttk.Label(window, text="Документы:").grid(row=len(static_fields) + 2, column=0, sticky='w', pady=5)
    docs_frame = ttk.Frame(window)
    docs_frame.grid(row=len(static_fields) + 2, column=1, sticky='w', pady=5)
    
    doc_options = ["履歴書", "エントリーシート", "卒業見込証明書", "成績証明書", "健康診断書"]
    # По умолчанию エントリーシート уже отмечено в шаблоне, 
    # поэтому устанавливаем значение True для этого пункта.
    doc_vars = {opt: tk.BooleanVar(value=(opt == "エントリーシート")) for opt in doc_options}
    
    for opt in doc_options:
        # Используем стандартный tk.Checkbutton с indicatoron=False, чтобы он выглядел как кнопка
        btn = tk.Checkbutton(docs_frame, text=opt, variable=doc_vars[opt], 
                             indicatoron=False, relief="raised", padx=5, pady=2,
                             selectcolor="#e1e1e1")
        btn.pack(side='left', padx=2)

    # 4. Динамический фрейм для даты и времени
    dynamic_frame = ttk.Frame(window)
    dynamic_frame.grid(row=len(static_fields) + 3, column=0, columnspan=2, pady=10, sticky='ew')
    dynamic_entries = {}
    update_dynamic_fields() # Первичная инициализация

    btn_frame = ttk.Frame(window)
    btn_frame.grid(row=len(static_fields) + 4, column=0, columnspan=2, pady=20)

    ttk.Button(btn_frame, text="Создать документ", command=on_submit).pack(side='left', padx=5)
    ttk.Button(btn_frame, text="Отмена", command=window.destroy).pack(side='left', padx=5)

    # Делаем окно модальным (блокируем основное окно)
    window.transient()
    window.grab_set()
    window.wait_window()

if __name__ == "__main__":
    # Для тестирования отдельно от основного скрипта
    run("202538_ダニイル_name_申請書.docx")