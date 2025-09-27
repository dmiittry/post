import customtkinter as ctk # type: ignore
from tkinter import messagebox
import threading
import openpyxl # type: ignore
from openpyxl.utils import get_column_letter # type: ignore
from datetime import datetime, timedelta
import os
import subprocess
import sys

DRIVERS_FILE = 'drivers.xlsx'
REGISTRY_FILE = 'registry.xlsx'
REGISTRY_HEADERS = [
    '№', 'ФИО первого водителя', 'ФИО второго водителя', 'Подрядчик', 'Марка/модель ТС', 'Госномер ТС', 'Маршрут',
    'Номер ПЛ', 'Дата выдачи путевой', 'Время выдачи ПЛ', 'Время сдачи ПЛ', 'Дата сдачи путевой', 'Время Рейса',
    '№ ТТД', 'Дата погрузки', 'Дата выгрузки', 'Перевезено ТОНН'
]

DEFAULT_ORG_DATA = {
    'organization': ('Организация:', 'ООО "А-Групп", ОГРН 1111435010598, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 309, тел.: +7 (914) 8222100'),
    'customer': ('Заказчик:', 'АО "ЮГВК"'),
    'loading_place': ('Пункт погрузки:', 'ГОК "Нежданинское"'),
    'unloading_place': ('Пункт разгрузки:', 'с. Чурапча'),
    'cargo': ('Наименование груза:', 'Флотконцентрат'),
    'distance': ('Расстояние, км:', '500'),
    'dispatcher': ('Диспетчер:', 'Эльберяков Д.Э.')
}

def load_drivers_data(filename=DRIVERS_FILE):
    """Загружает данные о водителях из Excel в память."""
    if not os.path.exists(filename):
        messagebox.showerror("Ошибка", f"Файл с водителями '{filename}' не найден!")
        return []
    try:
        # Используем read_only mode для ускорения
        wb = openpyxl.load_workbook(filename, data_only=True, read_only=True)
        ws = wb.active
        
        # Читаем только первую строку для заголовков
        headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        
        # Проверка на наличие ключевых заголовков
        required_headers = ['ФИО', 'Номер ТС']
        if not all(h in headers for h in required_headers):
            messagebox.showerror("Ошибка формата", f"В файле '{filename}' отсутствуют обязательные колонки: {required_headers}")
            wb.close()
            return []
            
        # Читаем данные построчно
        drivers = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(cell is not None for cell in row):  # Проверяем, что строка не пустая
                drivers.append(dict(zip(headers, row)))
        
        wb.close()
        return drivers
    except Exception as e:
        messagebox.showerror("Ошибка чтения файла", f"Не удалось прочитать '{filename}': {e}")
        return []

def initialize_registry():
    """Создает файл реестра с новыми заголовками, если он не существует."""
    if not os.path.exists(REGISTRY_FILE):
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Registry'
            ws.append(REGISTRY_HEADERS)
            wb.save(REGISTRY_FILE)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать файл реестра: {e}")

def get_next_pl_number():
    """Получает следующий порядковый номер из реестра."""
    if not os.path.exists(REGISTRY_FILE):
        return 1
    try:
        wb = openpyxl.load_workbook(REGISTRY_FILE)
        ws = wb.active
        # Последняя строка - это ws.max_row. Значение в первой колонке ('№')
        last_num = ws.cell(row=ws.max_row, column=1).value
        if isinstance(last_num, int):
            return last_num + 1
        return ws.max_row # Если последняя запись не число, возвращаем номер строки
    except Exception:
        return 1

def open_file_externally(filepath):
    """Открывает файл с помощью системного приложения по умолчанию."""
    try:
        if sys.platform == "win32":
            os.startfile(os.path.abspath(filepath))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", os.path.abspath(filepath)])
        else:
            subprocess.Popen(["xdg-open", os.path.abspath(filepath)])
    except Exception as e:
        messagebox.showwarning("Внимание", f"Не удалось автоматически открыть файл.\nОшибка: {e}\nФайл сохранен здесь: {os.path.abspath(filepath)}")

def add_to_registry(data):
    """Добавляет новую запись в реестр в новом формате."""
    try:
        wb = openpyxl.load_workbook(REGISTRY_FILE)
        ws = wb.active
        next_row_num = ws.max_row + 1

        route = f"{data.get('loading_place', '')} - {data.get('unloading_place', '')}"

        # Собираем данные в строгом порядке новых заголовков
        row_values = [
            next_row_num - 1,  # № п/п
            data.get('driver_name', ''),
            data.get('second_driver_name', ''),
            data.get('contractor', ''),
            data.get('brand', ''),
            data.get('number_car', ''),
            route,
            data.get('number_pl', ''),
            data.get('date_from', ''), # Дата выдачи путевой
            datetime.now().strftime("%H:%M"),  # Время выдачи ПЛ (пусто)
            '',  # Время сдачи ПЛ (пусто)
            '', # Дата сдачи путевой (из интерфейса)
            '',  # Время Рейса (пусто)
            '',  # № ТТД (пусто)
            '',  # Дата погрузки (пусто)
            '',  # Дата выгрузки (пусто)
            ''   # Перевезено ТОНН (пусто)
        ]
        ws.append(row_values)
        wb.save(REGISTRY_FILE)
    except Exception as e:
        messagebox.showerror("Ошибка", f"Не удалось сохранить данные в реестр: {e}")

def read_registry():
    """Читает все записи из файла реестра."""
    if not os.path.exists(REGISTRY_FILE): return []
    try:
        wb = openpyxl.load_workbook(REGISTRY_FILE)
        ws = wb.active
        headers = [cell.value for cell in ws[1]] # Читаем актуальные заголовки
        records = [dict(zip(headers, row)) for row in ws.iter_rows(min_row=2, values_only=True) if any(row)]
        return records
    except Exception as e:
        messagebox.showerror("Ошибка", f"Не удалось прочитать реестр: {e}")
        return []

def get_default_dates():
    """Возвращает сегодняшнюю дату и дату через 10 дней в формате ДД.ММ.ГГГГ."""
    today = datetime.now()
    date_from = today.strftime('%d.%m.%Y')
    date_to = (today + timedelta(days=10)).strftime('%d.%m.%Y')
    return date_from, date_to

def fill_travel_sheet(data, template_path='shablon.xlsx', output_path='filled_travel_sheet.xlsx'):
    try:
        wb = openpyxl.load_workbook(template_path)
        sheet_first = wb['first_page']
        sheet_second = wb['second_page']

        sheet_first[f'{get_column_letter(31)}3'] = data.get('number_pl', '')
        sheet_first[f'{get_column_letter(9)}12'] = data.get('brand', '') #Марка
        sheet_first[f'{get_column_letter(12)}13'] = data.get('number_car', '') #Номер ТС
        sheet_first[f'{get_column_letter(5)}14'] = data.get('driver_name', '') #ФИО водителя
        sheet_first[f'{get_column_letter(5)}17'] = data.get('driver_license', '') #Удостоверение
        sheet_first[f'{get_column_letter(18)}17'] = data.get('snils', '') #СНИЛС
        
        sheet_first[f'{get_column_letter(5)}19'] = data.get('second_driver_name', '') #ФИО водителя
        sheet_first[f'{get_column_letter(5)}21'] = data.get('second_driver_license', '') #Удостоверение
        sheet_first[f'{get_column_letter(18)}21'] = data.get('second_snils', '') #СНИЛС

        sheet_first[f'{get_column_letter(31)}4'] = data.get('date_from', '')  #Срок действия от 10.02.2024
        sheet_first[f'{get_column_letter(35)}4'] = data.get('date_to', '') #Срок действия до 11.02.2024
        sheet_first[f'{get_column_letter(2)}40'] = data.get('customer', '') #Заказчик
        sheet_first[f'{get_column_letter(8)}6'] = data.get('organization', '') #Заказчик ООО
        sheet_first[f'{get_column_letter(18)}40'] = data.get('loading_place', '') #Погрузка
        sheet_first[f'{get_column_letter(28)}40'] = data.get('unloading_place', '') #Разгрузка
        sheet_first[f'{get_column_letter(38)}40'] = data.get('cargo', '') #Наименование груза
        sheet_first[f'{get_column_letter(49)}40'] = data.get('distance', '') #Расстояние км
        sheet_first[f'{get_column_letter(12)}46'] = data.get('dispatcher', '') #ФИО Диспетчера

        sheet_second[f'{get_column_letter(1)}8'] = data.get('loading_place', '')  #Погрузка
        sheet_second[f'{get_column_letter(1)}9'] = data.get('unloading_place', '')  #Разгрузка
        sheet_second[f'{get_column_letter(36)}35'] = data.get('distance', '') #Расстояние км
        
        wb.save(output_path)
        print(f"Файл успешно создан: {output_path}")
        return output_path
    
    except FileNotFoundError:
        messagebox.showerror("Ошибка", f"Файл шаблона 'shablon.xlsx' не найден. Убедитесь, что он находится в той же папке, что и программа.")
        return None
    except KeyError as e:
        messagebox.showerror("Ошибка", f"В шаблоне отсутствует лист: {e}. Проверьте имена листов ('first_page', 'second_page').")
        return None
    except Exception as e:
        messagebox.showerror("Критическая ошибка", f"Произошла непредвиденная ошибка при работе с Excel: {e}")
        return None
    
class TravelSheetApp(ctk.CTk):
    def __init__(self, drivers_data):
        super().__init__()
        self.title("Генератор путевых листов (v3.0)")
        screen_width = self.winfo_screenwidth()-10 
        screen_height = self.winfo_screenheight()
        self.geometry(f"{screen_width-10}x{screen_height-120}+5+25")

        self.drivers_data = drivers_data
        if not self.drivers_data:
            self.destroy() # Закрыть приложение, если база водителей не загрузилась
            return
        
        self.grid_columnconfigure((0, 1, 2), weight=1, uniform="group1")
        self.grid_rowconfigure(0, weight=1)

        self.entries = {}
        self._create_widgets() # Создаем все виджеты
        self.reset_fields_for_new_entry() # Устанавливаем начальные значения
        self.load_registry_data()

    def _create_widgets(self):
        # --- Левая колонка: Организация и маршрут ---
        org_frame = ctk.CTkScrollableFrame(self, label_text="1. Данные о рейсе")
        org_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

        for i, (key, (label, default)) in enumerate(DEFAULT_ORG_DATA.items()):
            ctk.CTkLabel(org_frame, text=label).grid(row=i, column=0, padx=10, pady=5, sticky="w")
            # Делаем поле организации шире
            width = 250 if key == 'organization' else 200
            entry = ctk.CTkEntry(org_frame, width=width)
            entry.grid(row=i, column=1, padx=10, pady=5, sticky="ew")
            entry.insert(0, default)
            self.entries[key] = entry

        # --- Центральная колонка: Путевой лист и водитель ---
        driver_frame = ctk.CTkScrollableFrame(self, label_text="2. Поиск и данные водителя")
        driver_frame.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")

        date_from, date_to = self._get_default_dates()
        driver_fields = {
            'number_pl': ('Номер ПЛ:', ''),

            'driver_name': ('ФИО водителя:', ''), 
            'driver_license': ('В/У водителя:', ''), 
            'snils': ('СНИЛС водителя:', ''),

            'brand': ('Марка/модель ТС:', ''), 
            'number_car': ('Гос. номер ТС:', ''),

            'second_driver_name': ('ФИО второго водителя:', ''), 
            'second_driver_license': ('В/У второго водителя:', ''),
            'second_snils': ('СНИЛС 2 водителя:', ''),
            
            'contractor': ('Подрядчик:', ''),
            'date_from': ('Дата выдачи ПЛ:', date_from), 
            'date_to': ('Срок действия до:', date_to)
        }
        for i, (key, (label, default)) in enumerate(driver_fields.items()):
            ctk.CTkLabel(driver_frame, text=label).grid(row=i, column=0, padx=10, pady=5, sticky="w")
            entry = ctk.CTkEntry(driver_frame, width=280)
            entry.grid(row=i, column=1, padx=10, pady=5, sticky="ew")
            entry.insert(0, default)
            self.entries[key] = entry

            # Привязка событий поиска по Enter
            if key == 'driver_name':
                entry.bind("<Return>", lambda event, k='ФИО': self.search_first_driver(event, search_key=k))
            if key == 'number_car':
                entry.bind("<Return>", lambda event, k='Номер ТС': self.search_first_driver(event, search_key=k))
            if key == 'second_driver_name':
                entry.bind("<Return>", self.search_second_driver)

        # --- Правая колонка: Реестр ---
        registry_frame = ctk.CTkFrame(self)
        registry_frame.grid(row=0, column=2, padx=10, pady=10, sticky="nsew")
        registry_frame.grid_rowconfigure(1, weight=1)
        registry_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(registry_frame, text="3. Реестр выданных листов", font=ctk.CTkFont(size=16, weight="bold")).grid(row=0, column=0, pady=10)
        self.registry_textbox = ctk.CTkTextbox(registry_frame, state="disabled", wrap="none")
        self.registry_textbox.grid(row=1, column=0, sticky="nsew", padx=10)
        
        self.refresh_button = ctk.CTkButton(registry_frame, text="Обновить реестр", command=self.load_registry_data)
        self.refresh_button.grid(row=2, column=0, pady=10, padx=10, sticky="ew")

        # --- Кнопка создания ---
        self.create_button = ctk.CTkButton(self, text="Создать, сохранить и открыть", command=self.start_creation_thread)
        self.create_button.grid(row=1, column=0, columnspan=3, pady=10, padx=10, sticky="ew")

        self.load_registry_data()

    def search_first_driver(self, event, search_key):
        """Ищет первого водителя по ФИО или номеру ТС и заполняет поля."""
        query = event.widget.get()
        if not query: return

        driver_found = None
        for driver in self.drivers_data:
            value = driver.get(search_key)
            if value and query.lower() in str(value).lower():
                driver_found = driver
                break
        
        if driver_found:
            # Обновляем все поля, включая то, по которому искали
            self._fill_entry(self.entries['driver_name'], driver_found.get('ФИО'))
            self._fill_entry(self.entries['number_car'], driver_found.get('Номер ТС'))
            self._fill_entry(self.entries['contractor'], driver_found.get('Подрядчик'))
            self._fill_entry(self.entries['brand'], driver_found.get('Марка ТС'))
            self._fill_entry(self.entries['driver_license'], driver_found.get('Удост №'))
            self._fill_entry(self.entries['snils'], driver_found.get('СНИЛС'))
        else:
            messagebox.showinfo("Не найдено", f"Водитель с данными '{query}' не найден в базе.")

    def search_second_driver(self, event):
        """Ищет второго водителя по ФИО и заполняет его В/У и СНИЛС."""
        query = self.entries['second_driver_name'].get()
        if not query: return
        
        driver_found = None
        for driver in self.drivers_data:
            value = driver.get('ФИО')
            if value and query.lower() in str(value).lower():
                driver_found = driver
                break
        
        if driver_found:
            # Обновляем поле ФИО до полного и заполняем остальные
            self._fill_entry(self.entries['second_driver_name'], driver_found.get('ФИО'))
            self._fill_entry(self.entries['second_driver_license'], driver_found.get('Удост №'))
            self._fill_entry(self.entries['second_snils'], driver_found.get('СНИЛС'))
        else:
            messagebox.showinfo("Не найдено", f"Водитель с ФИО '{query}' не найден в базе.")
    
    def _fill_entry(self, entry, value):
        """Вспомогательная функция для очистки и заполнения поля ввода."""
        entry.delete(0, 'end')
        if value is not None:
            entry.insert(0, str(value))

    def _get_default_dates(self):
        today = datetime.now()
        return today.strftime('%d.%m.%Y'), (today + timedelta(days=10)).strftime('%d.%m.%Y')

    def load_registry_data(self):
        """Загружает данные из реестра и отображает их в обратном порядке."""
        self.refresh_button.configure(state="disabled", text="Обновление...")
        records = read_registry()
        self.registry_textbox.configure(state="normal")
        self.registry_textbox.delete("1.0", "end")
        if not records:
            self.registry_textbox.insert("1.0", "Реестр пока пуст.")
        else:
            # Новые записи вверху
            for record in reversed(records):
                display_line = f"№{record.get('№')} от {record.get('Дата выдачи путевой', 'N/A')}\n" \
                               f"Водитель: {record.get('ФИО первого водителя', 'N/A')}\n" \
                               f"Маршрут: {record.get('Маршрут', 'N/A')}\n" \
                               f"------------------------------------\n"
                self.registry_textbox.insert("end", display_line)
        self.registry_textbox.configure(state="disabled")
        self.refresh_button.configure(state="normal", text="Обновить реестр")

    def start_creation_thread(self):
        self.create_button.configure(state="disabled", text="Создание...")
        threading.Thread(target=self.create_sheet_logic, daemon=True).start()

    def reset_fields_for_new_entry(self):
        """Очищает только изменяемые поля и устанавливает новые значения по умолчанию."""
        # Поля, которые нужно очистить
        fields_to_clear = [
            'number_pl', 'contractor', 'brand', 'number_car',
            'driver_name', 'driver_license', 'snils',
            'second_driver_name', 'second_driver_license', 'second_snils'
        ]
        for key in fields_to_clear:
            if key in self.entries:
                self.entries[key].delete(0, 'end')

        # Устанавливаем новые динамические значения (даты и номер ПЛ)
        date_from, date_to = self._get_default_dates()
        self.entries['date_from'].delete(0, 'end')
        self.entries['date_from'].insert(0, date_from)
        self.entries['date_to'].delete(0, 'end')
        self.entries['date_to'].insert(0, date_to)
        
        # Получаем и вставляем следующий номер ПЛ
        self.entries['number_pl'].insert(0, str(get_next_pl_number()))

    def create_sheet_logic(self):
        """Основная логика создания файла."""
        data = {key: entry.get() for key, entry in self.entries.items()}
        
        if not all([data['number_pl'], data['driver_name']]):
            messagebox.showwarning("Внимание", "Пожалуйста, заполните 'Номер ПЛ' и 'ФИО водителя'.")
        else:
            output_filename = f"Путевой_лист_№{data['number_pl']}_от_{data['date_from']}.xlsx"
            if fill_travel_sheet(data, output_path=output_filename):
                add_to_registry(data)
                self.after(0, self.load_registry_data)
                self.after(0, lambda: open_file_externally(output_filename))
                self.after(0, self.reset_fields_for_new_entry) # Очищаем поля для новой записи
                self.after(0, lambda: messagebox.showinfo("Успех!", "Файл создан, добавлен в реестр и открыт.\nМожно создавать следующий."))
        
        self.after(0, lambda: self.create_button.configure(state="normal", text="Создать, сохранить и открыть"))
    

# --- Точка входа в программу ---
if __name__ == "__main__":
    initialize_registry()
    drivers = load_drivers_data()
    if drivers:
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")
        app = TravelSheetApp(drivers)
        app.mainloop()