import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
from typing import List, Sequence, Tuple
import pandas as pd
from openpyxl import load_workbook
from tkcalendar import Calendar
import openpyxl

# --- Constants ---
PRICE_TYPES: Tuple[str, ...] = (
    'MAGNIT_ONLINE', 'MAGNIT_PICKUP', 'SBER_ONLINE', 'YANDEX_ONLINE', 'T_BANK', 'OZON_FOOD_TECH'
)
SEGMENTS: Tuple[str, ...] = (
    'КОСМЕТИКА', 'МД', 'ΓΜ', 'ДС', 'ds_mk', 'gs', 'gs_spb', 'gs_msk'
)
SHEET_MAIN = 'main'
SHEET_RESULTS_PROMO = 'promo results'
SHEET_RESULTS_FIX = 'fix results'
REQUIRED_COLUMNS_FIX: Tuple[str, ...] = ('goodID', 'basePrice', 'actionPrice', 'startDate', 'endDate')
REQUIRED_COLUMNS_PROMO: Tuple[str, ...] = ('goodID', 'value', 'startDate', 'endDate')


def _to_list(variable: tk.Variable) -> List[str]:
    """Safely extract a list of strings from a tk.Variable that stores list-like data."""
    try:
        value = variable.get()
        if isinstance(value, (list, tuple)):
            return list(value)
        if isinstance(value, str):
            return []
        return list(value)  # fallback for other iterable types
    except Exception:
        return []


def _format_date(value) -> str:
    """Normalize date to YYYY-MM-DD. Accepts datetime or string in dd.mm.yyyy or yyyy-mm-dd."""
    if isinstance(value, str):
        for fmt in ('%Y-%m-%d', '%Y-%m-%d %H:%M:%S', '%d.%m.%Y', '%d.%m.%Y %H:%M:%S'):
            try:
                return datetime.strptime(value, fmt).strftime('%Y-%m-%d')
            except ValueError:
                continue
        return value  # leave as is if unknown format
    if hasattr(value, 'strftime'):
        return value.strftime('%Y-%m-%d')
    return str(value)


class ExcelPromoProcessor:
    """Encapsulates reading, validation, transform and writing promo results into Excel."""

    def validate_main_sheet(self, xls: pd.ExcelFile) -> None:
        if SHEET_MAIN not in xls.sheet_names:
            raise ValueError("Лист 'main' не найден в файле")

    def read_main(self, xls: pd.ExcelFile, is_promo_tab: bool = False) -> pd.DataFrame:
        df = pd.read_excel(xls, sheet_name=SHEET_MAIN, dtype=str)
        df = df.fillna('')
        required = REQUIRED_COLUMNS_PROMO if is_promo_tab else REQUIRED_COLUMNS_FIX
        missing = [c for c in required if c not in df.columns]
        if missing:
            raise ValueError(
                "Отсутствуют столбцы на листе 'main': " + ', '.join(missing)
            )
        return df

    def build_results(self, df_main: pd.DataFrame, price_types: Sequence[str], segments: Sequence[str], is_promo_tab: bool = False) -> pd.DataFrame:
        rows: List[List[object]] = []
        for _, row in df_main.iterrows():
            std = _format_date(row['startDate'])
            ed = _format_date(row['endDate'])
            for pt in price_types:
                for seg in segments:
                    if is_promo_tab:
                        rows.append([
                            str(pt),
                            str(seg),
                            str(row['goodID']),
                            str(row['value']),
                            str(std),
                            str(0),
                            str(0),
                            str(0),
                            str(ed),
                            str(0),
                            str(0),
                            str(0),
                        ])
                    else:
                        rows.append([
                            str(pt),
                            str(seg),
                            str(row['goodID']),
                            str(row['basePrice']),
                            str(row['actionPrice']),
                            str(std),
                            str(ed),
                        ])
        if is_promo_tab:
            columns = ['priceType', 'segment', 'goodID', 'value', 'startDate', 'startHour', 'startMinute', 'startSecond', 'endDate', 'endHour',	'endMinute', 'endSecond']
        else:
            columns = ['priceType', 'segment', 'goodID', 'basePrice', 'actionPrice', 'startDate', 'endDate']
        return pd.DataFrame(rows, columns=columns)

    def write_results(self, file_path: str, df_results: pd.DataFrame, is_promo_tab: bool = False) -> None:
        sheet_name = SHEET_RESULTS_PROMO if is_promo_tab else SHEET_RESULTS_FIX

        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            # Записываем данные
            df_results.to_excel(writer, sheet_name=sheet_name, index=False)

            workbook = writer.book
            worksheet = workbook[sheet_name]

            for row in worksheet.iter_rows():
                for cell in row:
                    cell.number_format = '@'

class MultiSelectComboBox(ttk.Frame):
    _style_inited = False

    def __init__(self, master, values: Sequence[str], variable: tk.Variable, label_text: str = None, **kwargs):
        super().__init__(master, **kwargs)
        self.values = list(values)
        self.variable = variable
        self.selected = set(_to_list(variable))
        self.label_text = label_text

        self.entry_var = tk.StringVar()
        self.entry = ttk.Entry(self, textvariable=self.entry_var, state='readonly')
        self.entry.grid(row=0, column=0, sticky='ew')

        if not MultiSelectComboBox._style_inited:
            style = ttk.Style()
            style.configure("ComboBtn.TButton", padding=(2, 0), font=("Arial", 8), width=1)
            MultiSelectComboBox._style_inited = True

        self.btn = ttk.Button(self, text='▼', width=2, command=self.show_menu, style="ComboBtn.TButton")
        self.btn.grid(row=0, column=1, padx=(2, 0), pady=0, ipadx=0, ipady=0, sticky='ns')

        self.columnconfigure(0, weight=1)
        self.update_entry()
        self.menu = None

    def show_menu(self):
        if self.menu and self.menu.winfo_exists():
            self.menu.destroy()
        self.menu = tk.Toplevel(self)
        self.menu.wm_overrideredirect(True)
        x = self.entry.winfo_rootx()
        y = self.entry.winfo_rooty() + self.entry.winfo_height()
        self.menu.geometry(f'+{x}+{y}')
        self.vars = []
        for val in self.values:
            var = tk.BooleanVar(value=val in self.selected)
            cb = ttk.Checkbutton(self.menu, text=val, variable=var, command=self.on_check)
            cb.pack(anchor='w', padx=5, pady=2)
            self.vars.append((val, var))
        ok_btn = ttk.Button(self.menu, text='OK', command=self.menu.destroy)
        ok_btn.pack(fill='x', padx=5, pady=(5, 5))
        self.menu.focus_set()

    def on_check(self):
        self.selected = {val for val, var in self.vars if var.get()}
        self.variable.set(list(self.selected))
        self.update_entry()

    def update_entry(self):
        self.entry_var.set(', '.join(sorted(self.selected)))


class PromoUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Шаблон")
        # self.root.geometry("600x700")  # Убираем фиксированный размер
        # self.root.configure(bg='#f0f0f0')  # Убираем фон для всего окна
        
        # Переменные для хранения значений
        # По вкладке свои переменные выбора
        self.tab_price_type_vars = {}
        self.tab_segment_vars = {}
        self.tab_file_path_vars = {}
        
        self.create_widgets()
        # Запрещаем растягивание окна
        self.root.resizable(False, False)
        
    def create_widgets(self):
        # --- Добавлен Notebook с двумя вкладками ---
        self.notebook = ttk.Notebook(self.root)
        self.notebook.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Вкладка 1 — Фикс-лист
        frame_fix = ttk.Frame(self.notebook, padding="20")
        self._create_tab_content(frame_fix, "Фикс-лист")
        self.notebook.add(frame_fix, text='Фикс-лист')

        # Вкладка 2 — Промо-лист
        frame_promo = ttk.Frame(self.notebook, padding="20")
        self._create_tab_content(frame_promo, "Промо-лист")
        self.notebook.add(frame_promo, text='Промо-лист')

        # хранить выбранный таб
        self.selected_tab_type = 'Фикс-лист'
        self.notebook.bind('<<NotebookTabChanged>>', self._on_tab_changed)

    def _on_tab_changed(self, event):
        current_tab = event.widget.tab(event.widget.index('current'), 'text')
        self.selected_tab_type = current_tab

    def _create_tab_content(self, main_frame, title_text):
        # Заголовок
        title_label = ttk.Label(main_frame, text=title_text,
                                font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))

        # Тип цены (мультивыбор через выпадающий список с чекбоксами)
        ttk.Label(main_frame, text="priceType:", font=('Arial', 10, 'bold')).grid(
            row=1, column=0, sticky=tk.W, pady=5)

        price_type_var = tk.Variable(value=[])
        segment_var = tk.Variable(value=[])
        self.tab_price_type_vars[title_text] = price_type_var
        self.tab_segment_vars[title_text] = segment_var

        # Создаём комбобоксы
        price_combo = MultiSelectComboBox(main_frame, PRICE_TYPES, price_type_var)
        price_combo.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=5, padx=(10, 0))

        # Сегмент
        ttk.Label(main_frame, text="segment:", font=('Arial', 10, 'bold')).grid(
            row=2, column=0, sticky=tk.W, pady=5)
        segment_combo = MultiSelectComboBox(main_frame, SEGMENTS, segment_var)
        segment_combo.grid(row=2, column=1, sticky=(tk.W, tk.E), pady=5, padx=(10, 0))

        # Сохраняем ссылки на комбобоксы по вкладке
        if not hasattr(self, 'tab_combos'):
            self.tab_combos = {}
        self.tab_combos[title_text] = {
            'price': price_combo,
            'segment': segment_combo,
        }

        # Прикрепление файла
        ttk.Label(main_frame, text="Файл:", font=('Arial', 10, 'bold')).grid(
            row=6, column=0, sticky=tk.W, pady=5)

        file_frame = ttk.Frame(main_frame)
        file_frame.grid(row=6, column=1, sticky=(tk.W, tk.E), pady=5, padx=(10, 0))

        file_path_var = tk.StringVar()
        self.tab_file_path_vars[title_text] = file_path_var
        file_entry = ttk.Entry(file_frame, textvariable=file_path_var, width=25)
        file_entry.grid(row=0, column=0, sticky=(tk.W, tk.E))

        browse_button = ttk.Button(file_frame, text="Обзор", command=lambda: self.browse_file(title_text))
        browse_button.grid(row=0, column=1, padx=(5, 0))

        # Кнопки действий
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=7, column=0, columnspan=2, pady=30)

        save_button = ttk.Button(button_frame, text="Сохранить",
                                 command=self.save_data, style='Accent.TButton')
        save_button.grid(row=0, column=0, padx=5)

        clear_button = ttk.Button(button_frame, text="Очистить",
                                  command=self.clear_fields)
        clear_button.grid(row=0, column=1, padx=5)

        # Область для отображения данных
        ttk.Label(main_frame, text="log:",
                  font=('Arial', 10, 'bold')).grid(row=8, column=0, columnspan=2,
                                                   sticky=tk.W, pady=(20, 5))

        log_text = tk.Text(main_frame, height=10, width=60,
                           font=('Consolas', 9))
        log_text.grid(row=9, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)

        # Скроллбар для текстовой области
        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL,
                                  command=log_text.yview)
        scrollbar.grid(row=9, column=2, sticky=(tk.N, tk.S))
        log_text.configure(yscrollcommand=scrollbar.set)

        # Настройка весов для адаптивности
        main_frame.columnconfigure(1, weight=1)
        file_frame.columnconfigure(0, weight=1)

        # Привязываем логи к вкладкам
        if not hasattr(self, 'tab_logs'):
            self.tab_logs = {}
        self.tab_logs[title_text] = log_text

    def browse_file(self, tab_type=None):
        """Открыть диалог выбора файла для указанной вкладки"""
        file_path = filedialog.askopenfilename(
            title="Выберите файл",
            filetypes=[
                ("Excel файлы", "*.xlsx *.xls"),
                ("Все файлы", "*.*")
            ]
        )
        key = tab_type or getattr(self, 'selected_tab_type', 'Фикс-лист')
        file_var = self.tab_file_path_vars.get(key)
        if file_path and file_var is not None:
            file_var.set(file_path)
            self.update_preview()

    def save_data(self):
        try:
            if not self.validate_fields():
                return

            tab = getattr(self, 'selected_tab_type', 'Фикс-лист')
            file_var = self.tab_file_path_vars.get(tab)
            file_path = file_var.get() if file_var else ''
            if not file_path or not file_path.lower().endswith('.xlsx'):
                self.log_message("Ошибка: выберите xlsx файл для обработки!")
                return

            is_promo_tab = tab == 'Промо-лист'

            processor = ExcelPromoProcessor()

            with pd.ExcelFile(file_path, engine='openpyxl') as xls:
                processor.validate_main_sheet(xls)
                df_main = processor.read_main(xls, is_promo_tab=is_promo_tab)
                # xls автоматически закроется при выходе из 'with'

            # Теперь файл свободен — можно писать
            price_var = self.tab_price_type_vars.get(tab)
            segment_var = self.tab_segment_vars.get(tab)
            df_results = processor.build_results(
                df_main,
                _to_list(price_var) if price_var else [],
                _to_list(segment_var) if segment_var else [],
                is_promo_tab=is_promo_tab
            )
            processor.write_results(file_path, df_results, is_promo_tab=is_promo_tab)
            sheet_log = SHEET_RESULTS_PROMO if is_promo_tab else SHEET_RESULTS_FIX
            self.log_message(f"Готово, лист '{sheet_log}' успешно создан/обновлён.")

        except Exception as e:
            self.log_message(f"Ошибка: {str(e)}")

    def clear_fields(self):
        tab = self.selected_tab_type
        # Очистка данных в переменных
        self.tab_price_type_vars[tab].set([])
        self.tab_segment_vars[tab].set([])
        self.tab_file_path_vars[tab].set("")

        # Обновляем UI комбобоксов
        combo = self.tab_combos.get(tab, {})
        price_combo = combo.get('price')
        segment_combo = combo.get('segment')
        if price_combo:
            price_combo.selected = set()  # синхронизируем внутреннее состояние
            price_combo.update_entry()
        if segment_combo:
            segment_combo.selected = set()
            segment_combo.update_entry()

        self.log_message("")
    
    def validate_fields(self):
        """Проверка заполнения обязательных полей"""
        # Для мультивыбора проверяем поля только текущей вкладки
        tab = getattr(self, 'selected_tab_type', 'Фикс-лист')
        price_var = self.tab_price_type_vars.get(tab)
        segment_var = self.tab_segment_vars.get(tab)
        required_fields = [
            ("Тип цены", _to_list(price_var) if price_var else []),
            ("Сегмент", _to_list(segment_var) if segment_var else [])
        ]
        for field_name, value in required_fields:
            if not value:
                messagebox.showerror("Ошибка", f"Поле '{field_name}' обязательно для заполнения!")
                return False

        return True

    def update_preview(self):
        """Обновить предварительный просмотр"""
        # Отключаем вывод данных формы в лог
        pass

    def open_calendar(self, target_var):
        """Открыть календарь для выбора даты рядом с полем ввода"""
        # Получаем фокусный виджет (Entry), чтобы позиционировать календарь
        entry_widget = self.root.focus_get()
        top = tk.Toplevel(self.root)
        top.title("Выберите дату")
        cal = Calendar(top, selectmode='day', date_pattern='yyyy-mm-dd')
        cal.pack(padx=10, pady=10)
        def set_date():
            date_str = cal.get_date()
            try:
                dt = datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                dt = datetime.strptime(date_str, "%d.%m.%Y")
            target_var.set(dt.strftime("%Y-%m-%d"))
            top.destroy()
            self.update_preview()
        ok_btn = ttk.Button(top, text="Выбрать", command=set_date)
        ok_btn.pack(pady=(0,10))
        # --- Позиционирование окна календаря рядом с Entry ---
        try:
            if entry_widget and isinstance(entry_widget, tk.Entry):
                # Получаем координаты Entry относительно экрана
                x = entry_widget.winfo_rootx()
                y = entry_widget.winfo_rooty() + entry_widget.winfo_height()
                top.geometry(f"+{x}+{y}")
            else:
                # Центрируем, если не удалось определить Entry
                self.center_window(top)
        except Exception:
            self.center_window(top)

    def center_window(self, win):
        win.update_idletasks()
        width = win.winfo_width()
        height = win.winfo_height()
        x = (win.winfo_screenwidth() // 2) - (width // 2)
        y = (win.winfo_screenheight() // 2) - (height // 2)
        win.geometry(f'{width}x{height}+{x}+{y}')

    def log_message(self, msg):
        # Писать лог только в поле выбранной вкладки
        tab = getattr(self, 'selected_tab_type', None)
        log_widget = self.tab_logs.get(tab or 'Фикс-лист')
        if log_widget:
            log_widget.delete(1.0, tk.END)
            log_widget.insert(1.0, msg)

def main():
    root = tk.Tk()
    
    # Настройка стилей
    style = ttk.Style()
    style.theme_use('clam')
    
    # Создание и запуск приложения
    app = PromoUI(root)
    
    # Центрирование окна по содержимому
    root.update_idletasks()
    width = root.winfo_width()
    height = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (width // 2)
    y = (root.winfo_screenheight() // 2) - (height // 2)
    root.geometry(f'{width}x{height}+{x}+{y}')
    
    root.mainloop()

if __name__ == "__main__":
    main() 