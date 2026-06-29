import os
import tkinter as tk
from tkinter import ttk, messagebox
import openpyxl


def extract_company_name(filename):
    """Извлекает название компании из имени файла."""
    base_name = os.path.splitext(filename)[0]
    parts = base_name.split('_')

    if len(parts) >= 3 and parts[2].upper() not in ["NAME", "TEMPLATE"]:
        return parts[2]

    return "Неизвестно"


def get_work_data(source_dir="shinseisho"):
    """Извлекает имена компаний из имен файлов и сортирует их по дате создания файлов."""
    entries = []

    if source_dir not in {"shinseisho", "reports"}:
        source_dir = "shinseisho"

    if os.path.exists(source_dir):
        for filename in os.listdir(source_dir):
            filepath = os.path.join(source_dir, filename)
            if not os.path.isfile(filepath):
                continue
            if not filename.endswith(".docx") or filename.startswith("~$"):
                continue

            comp_name = extract_company_name(filename)
            if comp_name != "Неизвестно":
                entries.append((os.path.getctime(filepath), comp_name))

    entries.sort()
    return [e[1] for e in entries]

def run(template_filename):
    template_path = os.path.join("templates", template_filename)
    if not os.path.exists(template_path):
        messagebox.showerror("Ошибка", f"Шаблон Excel '{template_filename}' не найден.")
        return

    # --- ПОДГОТОВКА ДАННЫХ ---
    work_items = get_work_data()
    if not work_items:
        work_items = ["--- Данные не найдены ---"]
    
    # Генерируем список ячеек для обработки (C4 - C33)
    rows = [f"C{i}" for i in range(4, 34)]
    
    # Соответствие дней недели и уроков ячейкам
    days = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日"]
    lessons = ["1限", "2限", "3限", "4限", "5限", "6限"]
    cell_info = [f"{day}、{lesson}" for day in days for lesson in lessons]

    results = {row: "" for row in rows}  # Словарь для хранения введенных данных
    current_idx = 0

    def update_ui():
        """Обновляет заголовок для новой ячейки, сохраняя текущий выбор."""
        cell = rows[current_idx]
        info = cell_info[current_idx]
        lbl_step.config(text=f"Настройка ячейки {cell}: {info}\n({current_idx + 1} из {len(rows)})")
        on_type_change()

    def on_type_change():
        """Блокирует или разблокирует поля в зависимости от выбора типа активности."""
        is_work = (main_var.get() == "work")
        state = "readonly" if is_work else "disabled"
        comp_combo.config(state=state)
        rb_event1.config(state=("normal" if is_work else "disabled"))
        rb_event2.config(state=("normal" if is_work else "disabled"))

    def go_next():
        """Сохраняет текущий выбор и переходит к следующей ячейке."""
        nonlocal current_idx
        
        # Собираем строку для записи
        choice = main_var.get()
        if choice == "work":
            val = f"{comp_combo.get()} ({event_var.get()})"
        elif choice == "study":
            val = "授業"
        elif choice == "udemy":
            val = "Udemy (オンデマンド)"
        elif choice == "online":
            val = "授業 (オンライン)"
        else:
            val = "学校休み"

        results[rows[current_idx]] = val

        if current_idx < len(rows) - 1:
            current_idx += 1
            update_ui()
        else:
            finish_and_save()

    def finish_and_save():
        """Записывает все собранные данные в Excel-файл."""
        try:
            wb = openpyxl.load_workbook(template_path)
            sheet = wb.active
            
            for cell, text in results.items():
                if text: # Записываем только если ячейка была заполнена
                    sheet[cell] = text

            output_dir = "reports"
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
            
            output_file = os.path.join(output_dir, "202538_ダニイル_週報.xlsx")
            wb.save(output_file)
            
            messagebox.showinfo("Успех", f"Недельный отчет успешно создан:\n{output_file}")
            window.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить Excel: {e}")

    # --- ИНТЕРФЕЙС ---
    # Автоматически определяем тип окна, чтобы не открывалось пустое поле tk
    if tk._default_root is None:
        window = tk.Tk()
    else:
        window = tk.Toplevel()

    window.title("Мастер заполнения еженедельного отчета")
    window.geometry("600x500")
    window.configure(padx=25, pady=25)

    lbl_step = ttk.Label(window, text="", font=("Segoe UI", 12, "bold"))
    lbl_step.pack(pady=(0, 20))

    # Основной контейнер
    main_var = tk.StringVar(value="work")
    container = ttk.LabelFrame(window, text="Выберите активность для этой ячейки", padding=15)
    container.pack(fill="x", pady=10)

    # Вариант 1: Работа (Компания + Ивент)
    rb_work = ttk.Radiobutton(container, text="Поиск работы / Интервью", variable=main_var, value="work", command=on_type_change)
    rb_work.pack(anchor="w", pady=5)
    
    work_frame = ttk.Frame(container, padding=(25, 0, 0, 10))
    work_frame.pack(fill="x", anchor="w") # anchor="w" для выравнивания по левому краю
    
    source_var = tk.StringVar(value="shinseisho")

    def refresh_company_list(*args):
        """Обновляет список компаний в зависимости от выбранного источника."""
        current_value = comp_combo.get()
        items = get_work_data(source_var.get())
        if not items:
            items = ["--- Данные не найдены ---"]

        comp_combo.config(values=items)
        if current_value in items:
            comp_combo.set(current_value)
        elif items and items[0] != "--- Данные не найдены ---":
            comp_combo.set(items[0])
        else:
            comp_combo.set("")

    # Используем grid для размещения элементов внутри work_frame
    ttk.Label(work_frame, text="Источник:").grid(row=0, column=0, sticky='w', pady=2)
    source_combo = ttk.Combobox(work_frame, values=["shinseisho", "reports"], width=20, state="readonly", textvariable=source_var)
    source_combo.grid(row=0, column=1, padx=10, sticky='w', pady=2)

    ttk.Label(work_frame, text="Компания:").grid(row=1, column=0, sticky='w', pady=2)
    comp_combo = ttk.Combobox(work_frame, values=work_items, width=45)
    comp_combo.grid(row=1, column=1, padx=10, sticky='w', pady=2)
    if work_items:
        if work_items[0] != "--- Данные не найдены ---":
            comp_combo.current(0)
        else:
            comp_combo.set("")

    source_var.trace_add("write", refresh_company_list)
    refresh_company_list()
    
    event_var = tk.StringVar(value="説明会")

    # Создаем отдельный фрейм для кнопок 説明会 и 面接, чтобы они были под списком
    event_buttons_frame = ttk.Frame(work_frame)
    event_buttons_frame.grid(row=2, column=1, columnspan=2, sticky='w', pady=(5,0))
    
    rb_event1 = ttk.Radiobutton(event_buttons_frame, text="説明会", variable=event_var, value="説明会")
    rb_event1.pack(side="left", padx=5) # Размещаем внутри event_buttons_frame
    rb_event2 = ttk.Radiobutton(event_buttons_frame, text="面接", variable=event_var, value="面接")
    rb_event2.pack(side="left", padx=5) # Размещаем внутри event_buttons_frame


    # Вариант 2: 授業
    rb_study = ttk.Radiobutton(container, text="授業 (Занятия)", variable=main_var, value="study", command=on_type_change)
    rb_study.pack(anchor="w", pady=5)

    # Вариант 2.1: Udemy
    rb_udemy = ttk.Radiobutton(container, text="Udemy (オンデマンド)", variable=main_var, value="udemy", command=on_type_change)
    rb_udemy.pack(anchor="w", pady=5)

    # Вариант 2.2: Онлайн-урок
    rb_online = ttk.Radiobutton(container, text="授業 (オンライン)", variable=main_var, value="online", command=on_type_change)
    rb_online.pack(anchor="w", pady=5)

    # Вариант 3: 学校休み
    rb_holiday = ttk.Radiobutton(container, text="学校休み (Выходной)", variable=main_var, value="holiday", command=on_type_change)
    rb_holiday.pack(anchor="w", pady=5)

    # Кнопки навигации
    nav_frame = ttk.Frame(window)
    nav_frame.pack(side="bottom", fill="x", pady=10)

    ttk.Button(nav_frame, text="Завершить досрочно", command=finish_and_save).pack(side="left")
    ttk.Button(nav_frame, text="Далее", command=go_next).pack(side="right")

    # Инициализация первого шага
    update_ui()
    
    window.transient()
    window.grab_set()
    window.wait_window()

if __name__ == "__main__":
    # Запуск для теста
    run("202538_ダニイル_週報.xlsx")