from openpyxl import load_workbook # type: ignore
from openpyxl.utils import get_column_letter # type: ignore
from collections import defaultdict
from datetime import datetime, timedelta

excel = "ngok"
name = ''
url_reestr = ''

ngok = f"C:/Users/pc1sc/Downloads/Реестр ТТН Тополиное-ЮВГК (94).xlsm"
prognos = f"C:/Users/pc1sc/Downloads/Реестр ТТН ПС-Тополиное-ЮВГК_03.04.2025.xlsm"

otchet = False

if excel == "ngok":
    name = ngok
    url_reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР ТОП-НГОК 3 сезон 2024г.xlsx'

elif excel == "prognos":
    name = prognos
    url_reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР ПРОГНОЗ-ТОПОЛИНОЕ 3 сезон 2024г.xlsx'

date = (datetime.now()-timedelta(1)).strftime("%d.%m.%Y")
col_pogruski = 0
col_tonn = 0
col_tonn_ktk = 0
col_tonn_xab = 0
col_tonn_scam = 0
col_vygruski_ktk = 0
col_vygruski_xab = 0
col_vygruski_scam = 0
col_vygruski = 0
col_ktk = 0
col_xab = 0
col_scam = 0
marsh = ""
def read_excel_columns(file_path):
    global marsh
    global col_pogruski
    global col_tonn
    global col_vygruski
    global col_ktk
    global col_xab
    global col_scam
    global col_tonn_ktk
    global col_tonn_xab
    global col_tonn_scam
    global col_vygruski_ktk
    global col_vygruski_xab
    global col_vygruski_scam
    
    col_pogruski = 0
    col_tonn = 0
    col_tonn_ktk = 0
    col_tonn_xab = 0
    col_tonn_scam = 0
    col_vygruski_ktk = 0
    col_vygruski_xab = 0
    col_vygruski_scam = 0
    col_vygruski = 0
    col_ktk = 0
    col_xab = 0
    col_scam = 0
    # Загружаем рабочую книгу
    wb = load_workbook(file_path, data_only=True)
    # Выбираем активный лист
    ws = wb.active
    # Список для хранения данных
    data = []
    # Перебираем строки в листе
    for row in ws.iter_rows(min_row=2):  # Начинаем с 2-й строки, если первая строка - заголовок
        # Извлекаем данные из указанных столбцов (индексы начинаются с 0)
        if "Т" in f"{row[3].value}":
            marsh = "НГОК"
        else:
            marsh = "ПРОГНОЗ"
        if type(row[10].value) == datetime and row[10].value.strftime("%d.%m.%Y") == date and row[4].value != None: #pogruska
            if "КТК" in row[4].value:
                col_ktk += 1
                col_pogruski += 1
            elif "Хабилис-Логистик" in row[4].value:
                col_xab += 1
                col_pogruski += 1
            else:
                col_scam += 1
                col_pogruski += 1
        if type(row[16].value) == datetime and row[16].value.strftime("%d.%m.%Y") == date and row[4].value != None:
            if "КТК" in row[4].value:
                col_vygruski_ktk += 1
                col_vygruski += 1
                col_tonn_ktk += row[18].value
                col_tonn += row[18].value
            elif "Хабилис-Логистик" in row[4].value:
                col_vygruski_xab += 1
                col_vygruski += 1
                col_tonn_xab += row[18].value
                col_tonn += row[18].value
            else:
                col_vygruski_scam += 1
                col_vygruski += 1
                col_tonn_scam += row[18].value
                col_tonn += row[18].value
        
        row_data = [
            row[3].value,  # Столбец 0 (D) ['01/25_2606', 
            row[4].value,  # Столбец 1 (E) 'Хабилис-Логистик'
            row[5].value,  # Столбец 2 (F)  'FAW',
            row[6].value,  # Столбец 3 (G)'Н 691 НЕ 14'
            row[7].value,  # Столбец 4 (H) 'Тадевосян Паруйр Ванушович'
            row[10].value, # Столбец 5 (K)  datetime.datetime(2025, 1, 21, 0, 0)
            row[14].value, # Столбец 6 (O)'12:41',
            row[16].value, # Столбец 7 (Q)  datetime.datetime(2025, 1, 21, 0, 0),
            row[18].value  # Столбец 8 (S)  40]
        ]
        data.append(row_data)
    print(f"""
{marsh} на {date}
Скам-групп:
погрузились: {col_scam}
выгрузились: {col_vygruski_scam}
кол-во тонн: {col_tonn_scam:,.2f}

Хабилис-логистик:
погрузились: {col_xab}
выгрузились: {col_vygruski_xab}
кол-во тонн: {col_tonn_xab:,.2f}

КТК:
погрузились: {col_ktk}
выгрузились: {col_vygruski_ktk}
кол-во тонн: {col_tonn_ktk:,.2f}

Всего:
погрузились: {col_pogruski}
выгрузились: {col_vygruski}
кол-во тонн: {col_tonn:,.2f}

""")
    return data
# Укажите путь к вашему Excel файлу
# Выводим извлеченные данные

def generate_report(data):
    report = defaultdict(lambda: {'trips': 0, 'total_tons': 0, 'unique_cars': set()})
    for row in data:
        company_name = row[1]  # Столбец 5 (название компании)
        car_number = row[3]     # Столбец 7 (номер машины)
        tons = row[8]      # Столбец 19 (количество тонн)
        # Проверяем и преобразуем значение тонн
        if tons is None:
            tons = 0.0  # Если значение None, устанавливаем 0.0
        else:
            try:
                tons = float(tons)  # Пробуем преобразовать в float
            except ValueError:
                tons = 0.
        report[company_name]['trips'] += 1  # Увеличиваем количество рейсов
        report[company_name]['total_tons'] += tons if tons is not None else 0  # Суммируем тонны
        report[company_name]['unique_cars'].add(car_number)  # Добавляем номер машины в множество уникальных машин
    # Форматируем отчет для вывода
    formatted_report = []
    for company, stats in report.items():
        formatted_report.append({
            'Company': company,
            'Trips': stats['trips'],
            'Total Tons': stats['total_tons'],
            'Unique Cars': len(stats['unique_cars'])
        })
    return formatted_report

# Читаем данные из таблицы
# Генерируем отчет
if otchet == False:
    data = read_excel_columns(name)
    report = generate_report(data)
    # Выводим отчет
    tonn = 0
    for entry in report:
        tonn += entry['Total Tons']
        print(f"{entry['Company']}: Рейс: {entry['Trips']}, Тонн: {entry['Total Tons']:,.2f}, ТС: {entry['Unique Cars']}")
    print(f"Всего тонн: {tonn:,.2f}")
else:
    reportN = generate_report(read_excel_columns(ngok))
    # Выводим отчет
    tonn = 0
    for entry in reportN[3:]:
        tonn += entry['Total Tons']
        print(f"{entry['Company']}: Рейс: {entry['Trips']}, Тонн: {entry['Total Tons']:,.2f}, ТС: {entry['Unique Cars']}")
    print(f"Всего тонн: {tonn:,.2f}")

    reportP = generate_report(read_excel_columns(prognos))
    # Выводим отчет
    tonn = 0
    for entry in reportP[3:]:
        tonn += entry['Total Tons']
        print(f"{entry['Company']}: Рейс: {entry['Trips']}, Тонн: {entry['Total Tons']:,.2f}, ТС: {entry['Unique Cars']}")
    print(f"Всего тонн: {tonn:,.2f}")

def parsing_reestr(file):
    wb = load_workbook(file)
    nameSheet = wb.sheetnames[0]
    ws = wb[nameSheet] 
    row = 1
    col = 0
    col1 = 0
    ttn_list = []
    while type(ws[f"b{row}"].value) == str:
        ttn_list.append(ws[f"n{row}"].value)
        if ws[f"k{row}"].value is None and ws[f"n{row}"].value is None:
            for item in reversed(data):
                carnumb = ws[f"e{row}"].value
                if carnumb is None:
                    carnumb = "carnumb"  # Если значение None, устанавливаем 0.0
                else:
                    try:
                        carnumb = carnumb.replace(' ', '')  # Пробуем преобразовать в float
                    except ValueError:
                        carnumb = "carnumb"
                dataVYD = ws[f"h{row}"].value
                try:
                    dataVYD = datetime.strptime(dataVYD , "%d.%m.%Y")
                except:
                    dataVYD = datetime.strptime("01.01.2030", "%d.%m.%Y")
                nomer = item[3]
                if nomer is None:
                    nomer = "none"  # Если значение None, устанавливаем 0.0
                else:
                    try:
                        nomer = nomer.replace(' ', '')  # Пробуем преобразовать в float
                    except ValueError:
                        nomer = "none"
                if carnumb in nomer and dataVYD <= item[5] and item[0] not in ttn_list:
                    ws[f"n{row}"].value = f"{item[0]}"
                    ws[f"o{row}"].value = item[5]
                    ws[f"p{row}"].value = item[7]
                    ws[f"q{row}"].value = item[8]
                    col += 1
                    print(f"{col} {item[4]} {item[5]} {item[7]} {item[8]}")
    
        for t in data:
            if ws[f"n{row}"].value == f"{t[0]}" and ws[f"q{row}"].value != t[8]:
                if t[5] != None:
                    ws[f"o{row}"].value = t[5]
                if t[7] != None:
                    ws[f"p{row}"].value = t[7]
                if t[8] != None:
                    ws[f"q{row}"].value = t[8]
                col1 += 1
                print(f"{col1} поправил - {t[4]} {t[5]} {t[7]} {t[8]}")
        row += 1
    wb.save(file)
    wb.close()
    return list

if otchet == False:
    base_data = parsing_reestr(url_reestr)