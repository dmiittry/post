import customtkinter # type: ignore
from CTkTable import * # type: ignore
from datetime import datetime, timedelta, time
import os
from openpyxl import load_workbook # type: ignore
from openpyxl.utils import get_column_letter # type: ignore
from openpyxl.styles import PatternFill # type: ignore

# dispetcher = 'Григорьев В.И.'
dispetcher = 'Софронов В.Д.'
date_now = str(datetime.now().strftime("%d.%m.%Y")) #"08.02.2025"
# date_now = "16.02.2025"
time1 = datetime.strptime("08:00", "%H:%M")
time2 = datetime.strptime("20:00", "%H:%M")
temp = "-15" 
smena = 1


url_spisok = 'C:/Users/pc1sc/Downloads/Список ТС Прогноз зима 2025 от 07.03.2025.xlsx'

app = customtkinter.CTk()
app.title("СКАМ-ГРУПП")
screen_width = app.winfo_screenwidth()-10 
screen_height = app.winfo_screenheight()
app.geometry(f"{screen_width-600}x{screen_height-200}+500+25")
uwidhtBoldFont = customtkinter.CTkFont(family="Consolas", weight="bold")
labelFont = customtkinter.CTkFont(family="Arial", weight="bold")
# ------------------- Название и Настройка ТАБОВ

tabName3 = "ПУТЕВОЙ ЛИСТ"
tabName5 = "ОТЧЁТ"

tabview = customtkinter.CTkTabview(master=app,width=screen_width-30, height=screen_height-100)
tabview.pack(padx=10, pady=10, side="top")
tabview.add(tabName3)
tabview.add(tabName5)
tabview.set(tabName3)

total_reestr = []
total_drivers = []

maxTop = ''
def get_maxtop():
    global maxTop
    maxTop = total_reestr[-1]["id"]
    if maxTop == "№":
        maxTop = 0
    print(maxTop)

zakazchik = 'ООО "Прогноз-серебро"'
zakazchik_ooo = 'ООО "Прогноз-серебро"'
grusName = 'Руда (навал)'
url_reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР ПРОГНОЗ-ТОПОЛИНОЕ 3 сезон 2024г.xlsx'
url_rev_reestr = ''
pogruska = ""
rasgruska = ""
rastoyanie = ""
marsh = "Прогноз-ТОП"
pristavka = ''
pristavka_ttn = ''
btn_name = "Прогноз-Серебро"

url_reestr1 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР ПРОГНОЗ-ТОПОЛИНОЕ 3 сезон 2024г.xlsx'
url_rev_reestr1 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/reestr1.xlsx'
pogruska1 = "Прогноз-серебро"
rasgruska1 = 'уч. Тополиное'
rastoyanie1 = '316'
marsh1 = "Прогноз-ТОП" 
pristavka1 = ''
pristavka_ttn1 = ''
btn_name1 = "Прогноз-Серебро"
zakazchik1 = 'ООО "Прогноз-серебро"'
zakazchik_ooo1 = 'ООО "Скам-Групп", ОГРН 1111435010598, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 504, тел.: +7 (914) 8222100 '
grusName1 = 'Руда (навал)'

url_reestr2 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР ТОП-НГОК 3 сезон 2024г.xlsx'
url_rev_reestr2 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/reestr2.xlsx'
pogruska2 = "уч. Тополиное"
rasgruska2 = 'ГОК "Нежданинский"'
rastoyanie2 = '353'
marsh2 = "ТОП-НГОК "#"ТОП-НГОК Нежданка" 
pristavka2 = 'НГОК-'
pristavka_ttn2 = 'Т_'
btn_name2 = "НГОК-Нежданка"
zakazchik2 = 'ООО "Прогноз-серебро"'
zakazchik_ooo2 = 'ООО "Скам-Групп", ОГРН 1111435010598, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 504, тел.: +7 (914) 8222100 '
grusName2 = 'Руда (навал)'

# Нижний бестях
url_reestr3 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР НГОК НБ ХАНДЫГА.xlsx'
url_rev_reestr3 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/reestr3.xlsx'

pogruska3 = 'ГОК "Нежданинский"'
rasgruska3 = 'г. Якутск'
rastoyanie3 = ''
marsh3 = "НГОК-НБ "#"ТОП-НГОК Нежданка" 
pristavka3 = 'НБ-'
btn_name3 = "Якутск"
zakazchik3 = 'ООО "Скам-Групп"'
zakazchik_ooo3 = 'ООО "Скам-Групп", ОГРН 1111435010598, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 504, тел.: +7 (914) 8222100 '
grusName3 = ''

# НГОК-НБ
# pogruska3 = 'ГОК "Нежданинский"'
# rasgruska3 = 'п. Нижний-Бестях'
# rastoyanie3 = '660'
# marsh3 = "НГОК-НБ "#"ТОП-НГОК Нежданка" 
# pristavka3 = 'НБ-'
# btn_name3 = "Нижний-Бестях"
# zakazchik3 = 'АО "ЮВГК"'
# zakazchik_ooo3 = 'ООО "Скам-Групп", ОГРН 1111435010598, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 504, тел.: +7 (914) 8222100 '
# grusName3 = 'флотконцентрат'

# Джебарики
# url_reestr3 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР НГОК НБ ХАНДЫГА.xlsx'
# url_rev_reestr3 = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/reestr3.xlsx'
# pogruska3 = 'угольный разрез «Джебарики-Хая» '
# rasgruska3 = 'п. Батагай'
# rastoyanie3 = '914'
# marsh3 = "Джебарики-Батагай "#"ТОП-НГОК Нежданка" 
# pristavka3 = 'УТД-'
# btn_name3 = "Джебарики-Батагай"
# zakazchik3 = 'ИП Акимов Николай Иннокентьевич'
# zakazchik_ooo3 = 'ИП Акимов Николай Иннокентьевич, ОГРН 315144700018330, 677000, Саха /Якутия/ Респ, г Якутск, ул Орджоникидзе, д. 36/1, кв. 504, тел.: +7 (964) 076-95-90'
# grusName3 = 'Уголь'

def toggle_button():
    global url_reestr
    global url_rev_reestr
    global pogruska
    global rasgruska
    global rastoyanie
    global marsh
    global total_reestr
    global pristavka
    global pristavka_ttn
    global btn_name
    global zakazchik
    global zakazchik_ooo
    global grusName
    # Получаем текущее состояние кнопки
    current_text = btn1.cget("text")
    
    # Переключаем состояние кнопки
    if btn_name == btn_name1:
        zakazchik = zakazchik1
        zakazchik_ooo = zakazchik_ooo1
        grusName = grusName1
        url_reestr = url_reestr1
        url_rev_reestr = url_rev_reestr1
        pogruska = pogruska1
        rasgruska = rasgruska1
        rastoyanie = rastoyanie1
        marsh = marsh1
        pristavka = pristavka1
        pristavka_ttn = pristavka_ttn1
        btn1.configure(text=btn_name1, fg_color="blue")
        btn_name = btn_name2
    elif btn_name == btn_name2:
        zakazchik = zakazchik2
        zakazchik_ooo = zakazchik_ooo2
        grusName = grusName2
        url_reestr = url_reestr2
        url_rev_reestr = url_rev_reestr2
        pogruska = pogruska2
        rasgruska = rasgruska2
        rastoyanie = rastoyanie2
        marsh = marsh2
        pristavka = pristavka2
        pristavka_ttn = pristavka_ttn2
        btn1.configure(text=btn_name2, fg_color="green")
        btn_name = btn_name3
    elif btn_name == btn_name3:
        zakazchik = zakazchik3
        zakazchik_ooo = zakazchik_ooo3
        grusName = grusName3
        url_reestr = url_reestr3
        url_rev_reestr = url_rev_reestr3
        pogruska = pogruska3
        rasgruska = rasgruska3
        rastoyanie = rastoyanie3
        marsh = marsh3
        pristavka = pristavka3
        btn1.configure(text=btn_name3, fg_color="red")
        btn_name = btn_name1
    total_reestr = []
    updateButton()
# Создаем кнопку

def parsing_reestr():
    global total_reestr
    total_reestr = []
    url = url_reestr
    wb = load_workbook(url, data_only=True)
    nameSheet = wb.sheetnames[0]
    print(nameSheet)
    ws = wb[nameSheet]
    row = 1
    while type(ws[f"b{row}"].value) == str:
        row += 1
    for i in range(row-1): #max minus 6
        n = 1 + i
        id =ws[f"a{n}"].value
        name =ws[f"b{n}"].value.lower() 
        podryadchik =ws[f"c{n}"].value
        carMarka =ws[f"d{n}"].value
        carNumb =ws[f"e{n}"].value
        marshrut =ws[f"f{n}"].value
        numbPT =ws[f"g{n}"].value
        datePT =ws[f"h{n}"].value
        timeVY =ws[f"i{n}"].value
        timePR =ws[f"j{n}"].value
        datePR =ws[f"k{n}"].value
        numbTTN =ws[f"n{n}"].value
        datePO =ws[f"o{n}"].value
        dateVY =ws[f"p{n}"].value
        tonn =ws[f"q{n}"].value
        gsm =ws[f"p{n}"].value
        comment =ws[f"v{n}"].value
        # print(type(timeVY), timeVY)
        # if timeVY != "Время выдачи ПЛ" and type(timeVY) == datetime:
        #     timeVY = timeVY.strftime("%H:%M")
        # elif timeVY != "Время выдачи ПЛ" and type(timeVY) == str:
        #     timeVY = datetime.strptime(timeVY, "%H:%M")
        # if timeVY != "Время выдачи ПЛ" and timeVY > time1:
        #     print("bolshe")
        # else:
        #     print("menshe")
        if type(datePT) == datetime:
            datePT = datePT.strftime("%d.%m.%Y")
        if type(datePR) == datetime:
            datePR = datePR.strftime("%d.%m.%Y")
        if type(datePO) == datetime:
            datePO = datePO.strftime("%d.%m.%Y")
        if type(dateVY) == datetime:
            dateVY = dateVY.strftime("%d.%m.%Y")
        # "id","name","podryadchik","numbPT","datePT","timeVY","timePR","datePR", "carMarka","carNumb","marshrut","numbTTN","datePO", "dateVY", "tonn","gsm", "comment", 
        data ={
            "id": id,
            "name": name,
            "podryadchik": podryadchik,
            "numbPT": numbPT,
            "datePT": datePT,
            "timeVY": timeVY,
            "timePR": timePR,
            "datePR": datePR,
            "carMarka": carMarka,
            "carNumb": carNumb,
            "marshrut": marshrut,
            "numbTTN": numbTTN,
            "datePO": datePO,
            "dateVY": dateVY,
            "tonn": tonn,
            "gsm": gsm,
            "comment": comment
            }
        total_reestr.append(data)
    get_maxtop()
    wb.close()

parsing_reestr()

def parsing_drivers():
    url = 'C:/Users/pc1sc/OneDrive/Рабочий стол/ВОДИТЕЛИ.xlsx'
    wb = load_workbook(url)
    nameSheet = wb.sheetnames[0]
    print(nameSheet)
    ws = wb[nameSheet]
    row = 1
    while type(ws[f"b{row}"].value) == str:
        row += 1
    for i in range(row-1): #max minus 6
        n = 1 + i
        id =ws[f"a{n}"].value
        name =ws[f"b{n}"].value.lower() 
        podryadchik =ws[f"c{n}"].value
        carMarka =ws[f"d{n}"].value
        carNumb =ws[f"e{n}"].value
        udost =ws[f"f{n}"].value
        snils =ws[f"g{n}"].value
        # status =ws[f"h{n}"].value
        data ={
            "id": id,
            "name": name,
            "podryadchik": podryadchik,
            "carMarka": carMarka,
            "carNumb": carNumb,
            "udost": udost,
            "snils": snils,
            # "status": status,
            }
        if id != "№":
            total_drivers.append(data)
    wb.close()

parsing_drivers()

is_second_driver = False

item = {
    "id": '',
    "name": '',
    "podryadchik": '',
    "numbPT": '',
    "datePT": '',
    "datePT1": '',
    "timeVY": '',
    "timePR": '',
    "datePR": '',
    "carMarka": '',
    "carNumb": '',
    "marshrut": '',
    "numbTTN": '',
    "datePO": '',
    "dateVY": '',
    "tonn": '',
    "gsm": '',
    "comment": '',
    'snils' : '',
    'udost' : ''
}

item2 = {
    "id": '',
    "name": '',
    "podryadchik": '',
    "numbPT": '',
    "datePT": '',
    "datePT1": '',
    "timeVY": '',
    "timePR": '',
    "datePR": '',
    "carMarka": '',
    "carNumb": '',
    "marshrut": '',
    "numbTTN": '',
    "datePO": '',
    "dateVY": '',
    "tonn": '',
    "gsm": '',
    "comment": '',
    'snils' : '',
    'udost' : ''
}

isCreateTopList : bool = False

def update_widget():
    global item
    global item2
    if item2 == True:
        nameTab3.configure(text=f"ФИО Водителя: {item2["name"]}")
        # maxLabel.configure(text=f"{int(maxTop)+1}/{maxTop}")
        topLabel3.configure(text=f"ТОП/{int(maxTop)+1}")
        udostTab3.configure(text=f"Удовстоверение: {item2["udost"]}")
        snilsTab3.configure(text=f"СНИЛС: {item2["snils"]}")
        markaTab3.configure(text=f"Марка: {item2["carMarka"]}")
        numberTab3.configure(text=f"Номер: {item2["carNumb"]}")
        marshrutTab3.configure(text=f"Подрядчик: {item2["podryadchik"]}")
    else:
        nameTab3.configure(text=f"ФИО Водителя: {item["name"]}")
        # maxLabel.configure(text=f"{int(maxTop)+1}/{maxTop}")
        topLabel3.configure(text=f"ТОП/{int(maxTop)+1}")
        udostTab3.configure(text=f"Удовстоверение: {item["udost"]}")
        snilsTab3.configure(text=f"СНИЛС: {item["snils"]}")
        markaTab3.configure(text=f"Марка: {item["carMarka"]}")
        numberTab3.configure(text=f"Номер: {item["carNumb"]}")
        marshrutTab3.configure(text=f"Подрядчик: {item["podryadchik"]}")

def defouldWidget():
    global item
    global item2
    item = {
    "id": '',
    "name": '',
    "podryadchik": '',
    "numbPT": '',
    "datePT": '',
    "datePT1": '',
    "timeVY": '',
    "timePR": '',
    "datePR": '',
    "carMarka": '',
    "carNumb": '',
    "marshrut": '',
    "numbTTN": '',
    "datePO": '',
    "dateVY": '',
    "tonn": '',
    "gsm": '',
    "comment": '',
    'snils' : '',
    'udost' : ''
    }
    item2 = {
    "id": '',
    "name": '',
    "podryadchik": '',
    "numbPT": '',
    "datePT": '',
    "datePT1": '',
    "timeVY": '',
    "timePR": '',
    "datePR": '',
    "carMarka": '',
    "carNumb": '',
    "marshrut": '',
    "numbTTN": '',
    "datePO": '',
    "dateVY": '',
    "tonn": '',
    "gsm": '',
    "comment": '',
    'snils' : '',
    'udost' : ''
    }

def searchNameEntry(event):
    marshEntry.delete(0, "end")
    print("поиск первого водителя")
    defouldWidget()
    global isCreateTopList
    s = searchNameTab3.get().lower()
    marshEntry.insert(1, marsh)
    for value in reversed(total_drivers):
        if s in value['name'].lower()  or s in value['carNumb'].lower():
            global item
            for dri in total_drivers:
                if dri['name'].lower() == value['name'].lower():
                    item['snils'] = dri['snils']
                    item['udost'] = dri['udost']
                    break
            statusTab3.configure(text=f"Совпадение: {value["name"]}")
            item['name'] = value['name'].title().strip()
            item['podryadchik'] = value['podryadchik']
            item['carMarka'] = value['carMarka']
            item['carNumb'] = value['carNumb']
            item['snils'] = dri['snils']
            item['udost'] = dri['udost']
            isCreateTopList = True
            print(f"Первый водитель: {value['name']}")
            break
        else:
            statusTab3.configure(text=f"Нет совпадений")
            isCreateTopList = False
    update_widget()
    reestrBoxUpdate()

def searchNameEntry2(event):
    print("...")
    print("поиск второго водителя...")
    print("...")
    # defouldWidget()
    global is_second_driver
    global isCreateTopList
    s = searchNameTab23.get().lower()
    for value in reversed(total_drivers):
        if s in value['name'].lower()  or s in value['carNumb'].lower():
            global item2
            global item
            for dri in total_drivers:
                if dri['name'].lower() == value['name'].lower():
                    item2['snils'] = dri['snils']
                    item2['udost'] = dri['udost']
                    break
            statusTab3.configure(text=f"Второй водитель: {value["name"]}")
            item2['name'] = value['name'].title()
            item2['podryadchik'] = value['podryadchik']
            item2['carMarka'] = value['carMarka']
            item2['carNumb'] = value['carNumb']
            item2['snils'] = dri['snils']
            item2['udost'] = dri['udost']
            isCreateTopList = True
            is_second_driver = True
            print(f"Первый водитель: {item['name']}")
            print(f"Второй водитель: {value['name']}")
            break
        else:
            statusTab3.configure(text=f"Нет совпадений")
            isCreateTopList = False
            is_second_driver = False
    update_widget()
    reestrBoxUpdate()

def createTopList():
    global item
    global item2
    global isCreateTopList
    statusTab3.configure(text='ЗАГРУЗКА!!!')
    
    ma = marshEntry.get()
    if isCreateTopList == True and is_second_driver == False:
        print("...")        
        print(f"Создан путевой лист на одного")
        print(f"{item['name']}")
        url = 'C:/Users/pc1sc/SkamApp/шаблон1.xlsx'
        wb = load_workbook(url)
        # Выбор нужного листа
        sheetname = wb.sheetnames[0]
        sheetname1 = wb.sheetnames[1]
        ws = wb[sheetname]
        ws1 = wb[sheetname1]
        # Изменение значения ячейки
        ws[f'{get_column_letter(31)}3'] = f"{pristavka}{int(maxTop)+1}" #ТОП/0000
        ws[f'{get_column_letter(9)}12'] = item['carMarka'] #Марка
        ws[f'{get_column_letter(12)}13'] = item['carNumb'] #Номер ТС
        ws[f'{get_column_letter(5)}14'] = item['name'] #ФИО водителя
        ws[f'{get_column_letter(5)}17'] = item['udost'] #Удостоверение
        ws[f'{get_column_letter(18)}17'] = item['snils'] #СНИЛС
        ws[f'{get_column_letter(31)}4'] = datetime.now().strftime('%d.%m.%Y')  #Срок действия от 10.02.2024
        ws[f'{get_column_letter(35)}4'] = (datetime.now()+timedelta(10)).strftime('%d.%m.%Y') #Срок действия до 11.02.2024
        ws[f'{get_column_letter(2)}40'] = zakazchik #Заказчик
        ws[f'{get_column_letter(8)}6'] = zakazchik_ooo #Заказчик ООО
        ws[f'{get_column_letter(18)}40'] = pogruska #Погрузка
        ws[f'{get_column_letter(28)}40'] = rasgruska #Разгрузка
        ws[f'{get_column_letter(38)}40'] = grusName #Наименование груза
        ws[f'{get_column_letter(49)}40'] = rastoyanie #Расстояние км
        ws[f'{get_column_letter(12)}46'] = dispetcher #ФИО Диспетчера        
        ws1[f'{get_column_letter(1)}8'] = pogruska #Погрузка
        ws1[f'{get_column_letter(1)}9'] = rasgruska #Разгрузка
        ws1[f'{get_column_letter(36)}35'] = rastoyanie #Расстояние км

        # Сохранение изменений
        new_file = f"C:/Users/pc1sc/OneDrive/Рабочий стол/Путевые Листы/{pristavka}{int(maxTop)+1}.xlsx"
        wb.save(new_file)
        wb.close()
        statusTab3.configure(text='Завершена')

        new_reestr = url_reestr
        rev_reestr = url_rev_reestr
        workbook = load_workbook(new_reestr)
        nameSheet1 = workbook.sheetnames[0]
        workSheet = workbook[nameSheet1]
        row = 1
        while type(workSheet[f"b{row}"].value) == str:
            row += 1
        workSheet[f"b{row}"].value = item['name']
        workSheet[f"c{row}"].value = item['podryadchik']
        workSheet[f"d{row}"].value = item['carMarka']
        workSheet[f"e{row}"].value = item['carNumb']
        workSheet[f"f{row}"].value = ma
        workSheet[f"g{row}"].value = int(maxTop)+1
        workSheet[f"h{row}"].value = date_now
        workSheet[f"i{row}"].value = datetime.now().strftime("%H:%M")
        workbook.save(new_reestr)
        
        workbook.save(rev_reestr)
        workbook.close()
        updateButton()
        os.startfile(new_file)
    elif isCreateTopList == True and is_second_driver == True:
        print("...")
        print("Создан путевой лист на двоих")
        print(f"{item['name']}")
        print(f"{item2['name']}")
        url = 'C:/Users/pc1sc/SkamApp/шаблон2.xlsx'
        wb = load_workbook(url)
        # Выбор нужного листа
        sheetname = wb.sheetnames[0]
        sheetname1 = wb.sheetnames[1]
        ws = wb[sheetname]
        ws1 = wb[sheetname1]
        # Изменение значения ячейки
        ws[f'{get_column_letter(31)}3'] = f"{pristavka}{int(maxTop)+1}" #ТОП/0000
        ws[f'{get_column_letter(9)}12'] = item['carMarka'] #Марка
        ws[f'{get_column_letter(12)}13'] = item['carNumb'] #Номер ТС
        ws[f'{get_column_letter(5)}14'] = item['name'] #ФИО водителя
        ws[f'{get_column_letter(5)}17'] = item['udost'] #Удостоверение
        ws[f'{get_column_letter(18)}17'] = item['snils'] #СНИЛС

        ws[f'{get_column_letter(5)}19'] = item2['name'] #ФИО водителя
        ws[f'{get_column_letter(5)}21'] = item2['udost'] #Удостоверение
        ws[f'{get_column_letter(18)}21'] = item2['snils'] #СНИЛС

        ws[f'{get_column_letter(31)}4'] = datetime.now().strftime('%d.%m.%Y')  #Срок действия от 10.02.2024
        ws[f'{get_column_letter(35)}4'] = (datetime.now()+timedelta(10)).strftime('%d.%m.%Y') #Срок действия до 11.02.2024
        ws[f'{get_column_letter(2)}40'] = zakazchik#Заказчик
        ws[f'{get_column_letter(18)}40'] = pogruska #Погрузка
        ws[f'{get_column_letter(28)}40'] = rasgruska #Разгрузка
        ws[f'{get_column_letter(38)}40'] = grusName #Наименование груза
        ws[f'{get_column_letter(49)}40'] = rastoyanie #Расстояние км
        ws[f'{get_column_letter(12)}46'] = dispetcher #ФИО Диспетчера

        ws1[f'{get_column_letter(1)}8'] = pogruska #Погрузка
        ws1[f'{get_column_letter(1)}9'] = rasgruska #Разгрузка
        ws1[f'{get_column_letter(36)}35'] = rastoyanie #Расстояние км

        # Сохранение изменений
        new_file = f"C:/Users/pc1sc/OneDrive/Рабочий стол/Путевые Листы/{pristavka}{int(maxTop)+1}.xlsx"
        wb.save(new_file)
        wb.close()
        statusTab3.configure(text='Завершена')

        new_reestr = url_reestr
        rev_reestr = url_rev_reestr
        workbook = load_workbook(new_reestr)
        nameSheet1 = workbook.sheetnames[0]
        workSheet = workbook[nameSheet1]
        row = 1
        while type(workSheet[f"b{row}"].value) == str:
            row += 1
        workSheet[f"b{row}"].value = str(f"{item['name']} / {item2['name']}")
        workSheet[f"c{row}"].value = item['podryadchik']
        workSheet[f"d{row}"].value = item['carMarka']
        workSheet[f"e{row}"].value = item['carNumb']
        workSheet[f"f{row}"].value = ma
        workSheet[f"g{row}"].value = int(maxTop)+1
        workSheet[f"h{row}"].value = date_now
        workSheet[f"i{row}"].value = datetime.now().strftime("%H:%M")
        workbook.save(new_reestr)
        workbook.save(rev_reestr)
        workbook.close()
        os.startfile(new_file)
        searchNameTab23.delete(0, "end")
    else:
        statusTab3.configure(text='Ошибка. Возможно нету водителя')
        print("НЕТ ПОДХОДЯЩИХ ВАРИАНТОВ")
        isCreateTopList = False
    
    print("SAAAAAAAAAAAAAAAAVVVEEEEEEEEEEEEEEEEED")
    updateButton()
    searchNameTab3.delete(0, "end")
    marshEntry.delete(0, "end")

def doverka_create():
    global isCreateTopList
    if marsh == "Джебарики-Батагай " and isCreateTopList == True:
        workbook1 = load_workbook('C:/Users/pc1sc/OneDrive/Рабочий стол/Довереннности/doverka.xlsx')
        sheet1 = workbook1.sheetnames[0]  # Предполагаем, что данные на первом листе
        ws_ud = workbook1[sheet1]
        # Загрузка второй таблицы (таблица 2)
        workbook2 = load_workbook(url_spisok)
        sheet2 = workbook2.active  # Предполагаем, что данные на первом листе

        # Чтение данных из таблицы 2 и заполнение словаря
        for row in sheet2.iter_rows(min_row=7, values_only=True):  # Пропускаем заголовок
            fio = row[0]  # ФИО находится во втором столбце
            data_roj = row[1]  # Паспорт находится в третьем столбце
            if type(data_roj) == datetime:
                data_roj = data_roj.strftime('%d.%m.%Y')
            seria = row[2]
            nomer = row[3]
            kem = row[4]
            data_vy = row[5]
            if type(data_vy) == datetime:
                data_vy = data_vy.strftime('%d.%m.%Y')
            try:
                if item['name'].lower() == fio.lower().rstrip():
                    ws_ud[f"j{12}"].value = int(maxTop)+1
                    ws_ud[f"b{22}"].value = f"{item['name']} (далее - Поверенный), паспорт гражданина Российской Федерации серия {seria} №{nomer}, выдан {kem} от {data_vy}"
                    ws_ud[f"b{36}"].value = f"Настоящая доверенность выдана {date_now} года и действует по «31» мая 2025 года. Настоящая доверенность выдана без права передоверия полномочий третьим лицам."
                    ws_ud[f"b{43}"].value = f"Образец подписи {item['name']} ___________ удостоверяю."
                    
                    new_doverka = f'C:/Users/pc1sc/OneDrive/Рабочий стол/Довереннности/{int(maxTop)+1} {item['name']}.xlsx'
                    workbook1.save(new_doverka)
                    workbook1.close()
                    os.startfile(new_doverka)
            except:
                print('саахтааа билэээт, инник киhини булбатым')
    else:
        print("SAXTA")

def updateButton():
    global is_second_driver
    is_second_driver = False
    reestrBox3.delete("1.0", customtkinter.END)
    searchNameTab3.delete(0, 'end')
    reestrBoxUpdate()
    parsing_reestr()
    parsing_drivers()
    defouldWidget()
    update_widget()
    reestrBoxUpdate()
    print("...")
    print("ГОТОВ Создать путевой лист для одного!")

tab3_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName3), height=screen_height-200)
button31 = customtkinter.CTkButton(master=tab3_frame, text="Обновить реестр", command=updateButton)
button31.grid(row=0, column=0, padx=5, pady=5, sticky="w")
button3 = customtkinter.CTkButton(master=tab3_frame, text="Создать Путевой лист", command=createTopList)
button3.grid(row=0, column=1, padx=5, pady=5, sticky="w")

statusTab3 = customtkinter.CTkLabel(master=tab3_frame, text='*')
statusTab3.grid(row=0, column=2, columnspan=2, sticky="w")
searchNameTab3 = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="ФИО или Номер машины" , width=400)
searchNameTab3.bind("<Return>", command=searchNameEntry)
searchNameTab3.grid(row=1, column=0, padx=5, sticky="w", columnspan=2)
app.after(1000, searchNameTab3.focus)
searchNameTab23 = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Второй водитель" , width=400)
searchNameTab23.bind("<Return>", command=searchNameEntry2)
searchNameTab23.grid(row=2, column=0, padx=5, sticky="w", columnspan=3)

marshEntry = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Маршрут")
marshEntry.grid(row=3, column=1, padx=5, sticky="w")

topLabel3 = customtkinter.CTkLabel(master=tab3_frame, text=f"ТОП/", width= 60, anchor='w',font=uwidhtBoldFont)
topLabel3.grid(row=3, column=0, padx=5, sticky="w")
nameTab3 = customtkinter.CTkLabel(master=tab3_frame, text="ФИО Водителя: ", anchor='w', width= 5)
nameTab3.grid(row=4, column=0, padx=5, sticky="w", columnspan=3)
udostTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Удостоверение: ", anchor='w', width= 5)
udostTab3.grid(row=5, column=0, padx=5, sticky="w", columnspan=3)
snilsTab3 = customtkinter.CTkLabel(master=tab3_frame, text="СНИЛС: ", anchor='w', width= 5)
snilsTab3.grid(row=6, column=0, padx=5, sticky="w", columnspan=3)
markaTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Марка: ", anchor='w', width= 5)
markaTab3.grid(row=7, column=0, padx=5, sticky="w", columnspan=3)
numberTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Номер: ", anchor='w', width= 5)
numberTab3.grid(row=8, column=0, padx=5, sticky="w", columnspan=3)
marshrutTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Подрядчик:", anchor='w', width= 5)
marshrutTab3.grid(row=9, column=0, padx=5, sticky="w", columnspan=3)

reestrBox3 = customtkinter.CTkTextbox(master=tab3_frame, width=1000, height=350, font=uwidhtBoldFont)

def reestrBoxUpdate():
    global item
    reestrBox3.delete("1.0", customtkinter.END)
    st_row = 0
    for rees3 in reversed(total_reestr):
        if item['name'] == "":
            dap = rees3['datePR']
            if dap == None:
                dap = "НЕ СДАЛ ПУТЕВКУ!"
            st_row += 1
            if st_row <= 20:
                id = str(rees3['id']) + "|"
                marshrut = str(rees3['marshrut']) + "|"
                name = str(rees3['name'].title()) + "|"
                numbPT = str(rees3['numbPT']) + "|"
                datePT = str(rees3['datePT']) + "|"
                podryadchik = str(rees3['podryadchik']) + "|"
                carMarka = str(rees3['carMarka']) + "|"
                carNumb = str(rees3['carNumb']) + "|"
                dataPR = str(dap)
                reestrBox3.insert("0.0", f"{id+name+podryadchik+numbPT+datePT+carMarka+carNumb+marshrut+dataPR}\n")
        elif item['carNumb'] == rees3['carNumb']:
            dap = rees3['datePR']
            if dap == None:
                dap = "НЕ СДАЛ ПУТЕВКУ!"
            st_row += 1
            # if st_row <= 20:
            # print(st_row, rees3['numbPT'],rees3['carNumb'],rees3['name'])
            id = str(rees3['id']) + "|"
            marshrut = str(rees3['marshrut']) + "|"
            name = str(rees3['name'].title()) + "|"
            numbPT = str(rees3['numbPT']) + "|"
            datePT = str(rees3['datePT']) + "|"
            podryadchik = str(rees3['podryadchik']) + "|"
            carMarka = str(rees3['carMarka']) + "|"
            carNumb = str(rees3['carNumb']) + "|"
            dataPR = str(dap)
            reestrBox3.insert("0.0", f"{st_row}-{id+name+podryadchik+numbPT+datePT+carMarka+carNumb+marshrut+dataPR}\n")
    reestrBox3.configure(state="normal")
    reestrBox3.grid(row=1, column=3, padx=5, pady=5, sticky="e", rowspan=9, columnspan=3)
    tab3_frame.pack(fill="x")
reestrBoxUpdate()

def compare_time(time_str, hour):
    if "." in time_str:
        time_str = time_str.split(".")[0]
    try:
        # Попытка преобразовать строку в datetime, если есть дата
        dt_obj = datetime.strptime(time_str, '%Y-%m-%d %H:%M:%S.%f')
        time_obj = dt_obj.time()  # Извлечение времени из datetime
    except ValueError:
        try:
        # Попытка преобразовать строку в datetime, если есть дата и мили секунда
            dt_obj = datetime.strptime(time_str, '%Y-%m-%d %H:%M:%S.%f')
            time_obj = dt_obj.time()  # Извлечение времени из datetime
        except:
            try:
                # Если даты нет, пробуем преобразовать только время
                dt_obj = datetime.strptime(time_str, '%H:%M:%S')
                time_obj = dt_obj.time()
            except ValueError:
                try:
                    # Если секунд нет, пробуем HH:MM
                    dt_obj = datetime.strptime(time_str, '%H:%M')
                    time_obj = dt_obj.time()
                except ValueError:
                    # Если ни один формат не подошел, возвращаем None
                    return False 
    if time_obj >= time(hour, 0, 0):
        return True
    else:
        return False

def otchet_parsing(url1, ma):
    total_reestr = []
    wb = load_workbook(url1, data_only=True)
    nameSheet = wb.sheetnames[0]
    print(nameSheet)
    ws = wb[nameSheet]
    row = 1
    while type(ws[f"b{row}"].value) == str:
        row += 1
    for i in range(row-1): #max minus 6
        n = 1 + i
        id =ws[f"a{n}"].value
        name =ws[f"b{n}"].value.lower() 
        podryadchik =ws[f"c{n}"].value
        carMarka =ws[f"d{n}"].value
        carNumb =ws[f"e{n}"].value
        marshrut =ws[f"f{n}"].value
        numbPT =ws[f"g{n}"].value
        datePT =ws[f"h{n}"].value
        timeVY =ws[f"i{n}"].value
        timePR =ws[f"j{n}"].value
        datePR =ws[f"k{n}"].value
        numbTTN =ws[f"n{n}"].value
        datePO =ws[f"o{n}"].value
        dateVY =ws[f"p{n}"].value
        tonn =ws[f"q{n}"].value
        gsm =ws[f"p{n}"].value
        comment =ws[f"v{n}"].value
        if type(datePT) == datetime:
            datePT = datePT.strftime("%d.%m.%Y")
        if type(datePR) == datetime:
            datePR = datePR.strftime("%d.%m.%Y")
        if type(datePO) == datetime:
            datePO = datePO.strftime("%d.%m.%Y")
        if type(dateVY) == datetime:
            dateVY = dateVY.strftime("%d.%m.%Y")
        # "id","name","podryadchik","numbPT","datePT","timeVY","timePR","datePR", "carMarka","carNumb","marshrut","numbTTN","datePO", "dateVY", "tonn","gsm", "comment", 
        data ={
            "id": id,
            "name": name,
            "podryadchik": podryadchik,
            "numbPT": numbPT,
            "datePT": datePT,
            "timeVY": timeVY,
            "timePR": timePR,
            "datePR": datePR,
            "carMarka": carMarka,
            "carNumb": carNumb,
            "marshrut": marshrut,
            "numbTTN": numbTTN,
            "datePO": datePO,
            "dateVY": dateVY,
            "tonn": tonn,
            "gsm": gsm,
            "comment": comment
            }
        total_reestr.append(data)
    wb.close()

    reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/Отчёт.xlsx'
    workbook = load_workbook(reestr)
    workSheet1 = workbook[workbook.sheetnames[0]]
    workSheet2 = workbook[workbook.sheetnames[1]]
    row = 1
    unique_list = []
    to_day = datetime.now().strftime('%d.%m.%Y')
    date1 = datetime.strptime(to_day, '%d.%m.%Y')
    col_puti = 0
    col_puti_r = 0
    col_puti_u = 0
    col_remont = 0
    col_domoi = 0
    col_prostoi = 0
    col_putevok = 0
    col_priexal = 0
    col_rudy_segodnya = 0
    col_rudy_za_mesyas = 0
    col_rudy_vsego = 0
    col_ts = 0
    col_error = 0
    for item in total_reestr:
        if item['datePR'] != 'Дата сдачи путевой' :
            if item['carNumb'] not in unique_list and item['carNumb'] != 'Госномер ТС':
                unique_list.append(item['carNumb'])
            if smena == 1:
                try:
                    if item['datePR'] == date_now and item['tonn'] != None and compare_time(str(item['timePR']), 8) == True and compare_time(str(item['timePR']), 20) == False:
                        col_rudy_segodnya += float(item['tonn'])
                        col_priexal += 1
                    if item['datePT'] == date_now and compare_time(str(item['timeVY']), 8) == True and compare_time(str(item['timeVY']), 20) == False:
                        col_putevok += 1
                except:
                    col_error += 1
            elif smena == 2:
                try:
                    if item['timePR'] != None and item['datePR'] == (datetime.now()-timedelta(1)).strftime("%d.%m.%Y") and item['tonn'] != None and compare_time(str(item['timePR']), 20) == True:
                        col_rudy_segodnya += float(item['tonn'])
                        col_priexal += 1
                    if item['timePR'] != None and item['datePR'] == date_now and item['tonn'] != None and compare_time(str(item['timePR']), 8) == False:
                        col_rudy_segodnya += float(item['tonn'])
                        col_priexal += 1
                    if item['datePT'] == (datetime.now()-timedelta(1)).strftime("%d.%m.%Y") and datetime.strptime(item['timeVY'], '%H:%M') > datetime.strptime(str("20:00"), '%H:%M'):
                        col_putevok += 1
                    if item['datePT'] == date_now and datetime.strptime(item['timeVY'], '%H:%M') < datetime.strptime(str("08:00"), '%H:%M'):
                        col_putevok += 1
                except:
                    col_error += 1
            if item['datePR'] != None and datetime.strptime(item['datePR'], '%d.%m.%Y') > datetime.strptime("31.01.2025", '%d.%m.%Y') and item['tonn'] != None :
                col_rudy_za_mesyas += float(item['tonn'])
            if item['tonn'] != None:
                col_rudy_vsego += float(item['tonn'])
    print(f"Кол-во временных ошибок {ma} = {col_error}")
    col_ts = len(unique_list)
    for value in total_reestr:
        if value["datePR"] == None:
            row += 1
            col_puti +=1
            if value['marshrut'].rstrip() == marsh2.rstrip() or value['marshrut'].rstrip() == marsh1.rstrip():
                col_puti_r += 1
            else:
                col_puti_u += 1
            if value['carNumb'] in unique_list:
                unique_list.remove(value['carNumb'])
            workSheet1[f"a{row}"].value = row-1
            workSheet1[f"b{row}"].value = value['name'].title()
            workSheet1[f"c{row}"].value = value['podryadchik']
            workSheet1[f"d{row}"].value = value['carMarka']
            workSheet1[f"e{row}"].value = value['carNumb']
            workSheet1[f"f{row}"].value = value['marshrut']  
            workSheet1[f"g{row}"].value = value['datePT']
            workSheet1[f"h{row}"].value = value['timeVY']
            workSheet1[f"i{row}"].value = "в пути"
    row = 1
    for value in reversed(total_reestr):
        if value["carNumb"] in unique_list:
            row += 1
            if value['carNumb'] in unique_list:
                workSheet2[f"a{row}"].value = row-1
                workSheet2[f"b{row}"].value = value['name'].title()
                workSheet2[f"c{row}"].value = value['podryadchik']
                workSheet2[f"d{row}"].value = value['carMarka']
                workSheet2[f"e{row}"].value = value['carNumb']
                workSheet2[f"f{row}"].value = value['datePR']
                date2 = datetime.strptime(value['datePR'], '%d.%m.%Y')
                delta = date1 - date2
                days_passed = delta.days
                if days_passed > 1 and days_passed < 11:
                    workSheet2[f"g{row}"].value = "ремонт"
                    col_remont +=1
                elif days_passed > 10:
                    workSheet2[f"g{row}"].value = "домой"
                    col_domoi +=1
                else:
                    workSheet2[f"g{row}"].value = "простой"
                    col_prostoi +=1
                unique_list.remove(value["carNumb"])
            
    new_otchet = f'C:/Users/pc1sc/OneDrive/Рабочий стол/ОТЧЁТ ПРОГНОЗ-СЕРЕБРО/Список водителей {ma} {(datetime.now()).strftime('%d.%m.%Y')}.xlsx'
    workbook.save(new_otchet)
    workbook.close()
    data = {
        "col_puti" : col_puti,
        "col_puti_r" : col_puti_r,
        "col_puti_u" : col_puti_u,
        "col_remont" : col_remont,
        "col_domoi" : col_domoi,
        "col_prostoi" : col_prostoi,
        "col_putevok" : col_putevok,
        "col_priexal" : col_priexal,
        "col_rudy_segodnya" : col_rudy_segodnya,
        "col_rudy_za_mesyas" : col_rudy_za_mesyas,
        "col_rudy_vsego" : col_rudy_vsego,
        "col_ts" : col_ts
    }
    return data

def createOtchet():
    prognos = otchet_parsing(url_reestr1, marsh1)
    nejdanka = otchet_parsing(url_reestr2, marsh2)
    print("отчёт создан")
    print(f"""
    
{date_now}
отчёт за {smena} смену
{marsh1}
Выдано путёвок: {prognos['col_putevok']} шт
Приехали с Прогноза: {prognos["col_priexal"]} тс
Руда за смену: *{prognos['col_rudy_segodnya']:,.2f}* тонн
Руда за месяц: *{prognos['col_rudy_za_mesyas']:,.2f}* тонн
Вся руда: *{prognos['col_rudy_vsego']:,.2f}* тонн
Прогноз-ТОП на линии: *{prognos['col_puti_r']}*
БАТ-Прогноз-ТОП на линии: *{prognos['col_puti_u']}*
Всего на линии: *{prognos['col_puti']}*

{marsh2}	
Выдано путёвок: {nejdanka['col_putevok']} шт
Приехали с Нежданки: {nejdanka["col_priexal"]} тс
Руда за смену: *{nejdanka['col_rudy_segodnya']:,.2f}* тонн
Руда за месяц: *{nejdanka['col_rudy_za_mesyas']:,.2f}* тонн
Вся руда: *{nejdanka['col_rudy_vsego']:,.2f}* тонн
ТОП-НГОК на линии: *{nejdanka['col_puti_r']}*
ТОП-НГОК-ДЖ на линии: *{nejdanka['col_puti_u']}*
ВСЕГО на линии: *{nejdanka['col_puti']}*

Всего ТС на линии: *{nejdanka['col_puti']+prognos['col_puti']}*
            
Температура сегодня: {temp}С
        """)
    
createOtchet()

tab5_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName5))
button5 = customtkinter.CTkButton(master=tab5_frame, text="Создать отчёт", command=createOtchet)
button5.grid(row=0, column=0,padx=5, pady=5)
tab5_frame.pack(fill="x")

def ochistka_widget(event):
    if event == 0:
        nomer_putevki.delete(0, "end")
        nomer_ttn.delete(0, "end")
        comment.delete(0, "end")
        data_pogruski.delete(0, "end")
        # data_priesda.delete(0, "end")
        data_vygruski.delete(0, "end")
        col_tonn.delete(0, "end")
        col_gsm.delete(0, "end")
        col_gsm_vyesd.delete(0, "end")
        col_gsm_return.delete(0, "end")
        searchNameTab3.delete(0, 'end')
        searchNameTab23.delete(0, 'end')
    else:
        nomer_ttn.delete(0, "end")
        comment.delete(0, "end")
        data_pogruski.delete(0, "end")
        # data_priesda.delete(0, "end")
        data_vygruski.delete(0, "end")
        col_tonn.delete(0, "end")
        col_gsm.delete(0, "end")
        col_gsm_vyesd.delete(0, "end")
        col_gsm_return.delete(0, "end")
        searchNameTab3.delete(0, 'end')
        searchNameTab23.delete(0, 'end')
    nomer_putevki.focus()

def get_nomer_putevki(event):
    new_reestr = url_reestr
    workbook = load_workbook(new_reestr)
    nameSheet1 = workbook.sheetnames[0]
    workSheet = workbook[nameSheet1]
    row = 1
    npl = int(nomer_putevki.get())  # Убедитесь, что это число
    found = False  # Флаг для отслеживания найденных значений
    # Цикл для проверки значений в столбце "G"
    while True:
        cell_value = workSheet[f"G{row}"].value  # Получаем значение ячейки
        if cell_value is None:  # Проверяем на пустую ячейку
            break
        if cell_value == npl:  # Сравниваем с npl
            print(f"Значение найдено. {npl} {workSheet[f"b{row}"].value}")
            ochistka_widget(1)
            searchNameTab3.insert(1, workSheet[f"e{row}"].value)
            searchNameEntry(event)
            try:
                comment.insert(1, workSheet[f"v{row}"].value)
            except:
                print('none')
            # try:
            #     data_priesda.insert(1,  workSheet[f"k{row}"].value.strftime("%d.%m.%Y"))
            # except:
            #     print('none')
            try:
                nomer_ttn.insert(1, workSheet[f"n{row}"].value)
            except:
                print('none')
            try:
                data_pogruski.insert(1, workSheet[f"o{row}"].value.strftime("%d.%m.%Y"))
            except:
                print('none')
            try:
                data_vygruski.insert(1, workSheet[f"p{row}"].value.strftime("%d.%m.%Y"))
            except:
                print('none')
            try:
                col_tonn.insert(1, workSheet[f"q{row}"].value)
            except:
                print('none')
            try:
                col_gsm.insert(1, workSheet[f"r{row}"].value)
            except:
                print('none')
            try:
                col_gsm_vyesd.insert(1, workSheet[f"s{row}"].value)
            except:
                print('none')
            try:
                col_gsm_return.insert(1, workSheet[f"t{row}"].value)
            except:
                print('none')
            found = True  # Устанавливаем флаг, если значение найдено
        row += 1
    if not found:
        print("Значение не найдено.")
    col_gsm.focus()

def get_commet(event):
    save_data()
    nomer_putevki.focus()
# def get_vremya_priesda(event):
#     col_gsm.focus()
def get_col_gsm(event):
    gsm = col_gsm.get()
    def sum_values(input_string):
    # Разделяем строку по знаку "+" и удаляем пробелы
        numbers = input_string.split('+')
        # Преобразуем каждую подстроку в целое число и суммируем
        total = sum(int(num.strip()) for num in numbers)
        return total
    col_gsm.delete(0, 'end')
    col_gsm.insert(1, sum_values(gsm))
    col_gsm_vyesd.focus()

def get_col_gsm_vyesd(event):
    col_gsm_return.focus()
def get_col_gsm_return(event):
    nomer_ttn.focus()
def get_nomer_ttn(event):
    data_pogruski.focus()
def get_data_pogruski(event):
    data_vygruski.focus()
def get_data_vygruski(event):
    col_tonn.focus()
def get_col_tonn(event):
    comment.focus()

def save_data():
    # print(data_pogruski.get(), data_priesda.get())
    new_reestr = url_reestr
    workbook = load_workbook(new_reestr)
    nameSheet1 = workbook.sheetnames[0]
    workSheet = workbook[nameSheet1]
    row = 1
    npl = int(nomer_putevki.get())  # Убедитесь, что это число
    found = False  # Флаг для отслеживания найденных значений
    # Цикл для проверки значений в столбце "G"
    while True:
        cell_value = workSheet[f"G{row}"].value  # Получаем значение ячейки
        if cell_value is None:  # Проверяем на пустую ячейку
            break
        if cell_value == npl:  # Сравниваем с npl
            red_fill = PatternFill(fill_type='solid', fgColor='00FF00')
            tonn = col_tonn.get()
            dp = data_pogruski.get()
            ttn = nomer_ttn.get()
            dv = data_vygruski.get()
            mesyas = date_now.split('.')[1]
            t = datetime.now().time()
            com = comment.get()
            if com == None:
                com = ""
            dataPR = date_now
            if "," in tonn:
                tonn = tonn.replace(',', '.')
                print("tonn", tonn)
            if len(dp) == 2 or len(dp) == 1:
                dp = datetime.strptime(f"{dp}.{mesyas}.2025", '%d.%m.%Y')
            else:
                dp = datetime.strptime(dp, '%d.%m.%Y')
            if "/" in ttn:
                ttn = ttn
            else:
                ttn = f"{pristavka_ttn}{str(dp).split('-')[1]}/25_{ttn}"
                print(ttn)
            if len(dv) == 2:
                dv = datetime.strptime(f"{dv}.{mesyas}.2025", '%d.%m.%Y')
            else:
                dv = datetime.strptime(dv, '%d.%m.%Y')
            workSheet[f"b{row}"].fill = red_fill
            workSheet[f"j{row}"].value = t
            workSheet[f"k{row}"].value = dataPR
            workSheet[f"n{row}"].value = ttn
            workSheet[f"o{row}"].value = dp
            workSheet[f"p{row}"].value = dv
            workSheet[f"q{row}"].value = float(tonn)
            workSheet[f"r{row}"].value = int(col_gsm.get())
            workSheet[f"s{row}"].value = int(col_gsm_vyesd.get())
            workSheet[f"t{row}"].value = int(col_gsm_return.get())
            workSheet[f"v{row}"].value = com
            found = True  # Устанавливаем флаг, если значение найдено
            print(f"Сохранил: {npl} {workSheet[f"b{row}"].value}")
        row += 1
    if not found:
        print("Значение не найдено.")
    workbook.save(new_reestr)
    workbook.close()
    ochistka_widget(0) # очистка виджетов
    print("SAAAAAAAAAAAAAAAAVVVEEEEEEEEEEEEEEEEED")

btn1 = customtkinter.CTkButton(master=tab3_frame, text=btn_name1, command=toggle_button)
btn1.grid(row=0, column=4, padx=5, pady=5, sticky="w")

btn_doverka = customtkinter.CTkButton(master=tab3_frame, text='Создать доверку', command=doverka_create)
btn_doverka.grid(row=0, column=5, padx=5, pady=5, sticky="w")

nomer_putevki = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Номер путевки" , width=150)
nomer_putevki.bind("<Return>", command=get_nomer_putevki)
nomer_putevki.grid(row=10, column=1, padx=5, pady=5, sticky="w", columnspan=2)
nomer_putevki_text = customtkinter.CTkLabel(master=tab3_frame, text="Номер путевки", anchor='w')
nomer_putevki_text.grid(row=10, column=0, padx=5,sticky="W")

change_reestr_btn = customtkinter.CTkButton(master=tab3_frame, text="Сохранить", command=save_data)
change_reestr_btn.grid(row=10, column=2, padx=5, pady=5, sticky="w", columnspan=2)
chistka_wig = customtkinter.CTkButton(master=tab3_frame, text="Очистить", command=lambda:ochistka_widget(0))
chistka_wig.grid(row=11, column=2, padx=5, pady=5, sticky="W", columnspan=2)

col_gsm = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Выдано ГСМ" , width=150)
col_gsm.bind("<Return>", command=get_col_gsm)
col_gsm.grid(row=11, column=1, padx=5, pady=5, sticky="w", columnspan=2)
col_gsm_text = customtkinter.CTkLabel(master=tab3_frame, text="Выдано ГСМ", anchor='w')
col_gsm_text.grid(row=11, column=0, padx=5, sticky="W")

col_gsm_vyesd = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="ГСМ при Выезде" , width=150)
col_gsm_vyesd.bind("<Return>", command=get_col_gsm_vyesd)
col_gsm_vyesd.grid(row=12, column=1, padx=5, pady=5, sticky="w", columnspan=2)
col_gsm_vyesd_text = customtkinter.CTkLabel(master=tab3_frame, text="ГСМ при Выезде", anchor='w')
col_gsm_vyesd_text.grid(row=12, column=0, padx=5, sticky="W")

col_gsm_return = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="ГСМ при возвращение" , width=150)
col_gsm_return.bind("<Return>", command=get_col_gsm_return)
col_gsm_return.grid(row=13, column=1, padx=5, pady=5, sticky="w", columnspan=2)
col_gsm_return_text = customtkinter.CTkLabel(master=tab3_frame, text="ГСМ при возвращение", anchor='w')
col_gsm_return_text.grid(row=13, column=0, padx=5, sticky="w")

nomer_ttn = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Номер ТН" , width=150)
nomer_ttn.bind("<Return>", command=get_nomer_ttn)
nomer_ttn.grid(row=14, column=1, padx=5, pady=5, sticky="w", columnspan=2)
nomer_ttn_text = customtkinter.CTkLabel(master=tab3_frame, text="Номер ТН", anchor='w')
nomer_ttn_text.grid(row=14, column=0, padx=5,sticky="W")

data_pogruski = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="День погрузки" , width=150)
data_pogruski.bind("<Return>", command=get_data_pogruski)
data_pogruski.grid(row=15, column=1, padx=5, pady=5, sticky="w", columnspan=2)
data_pogruski_text = customtkinter.CTkLabel(master=tab3_frame, text="День погрузки", anchor='w')
data_pogruski_text.grid(row=15, column=0, padx=5, sticky="W")

data_vygruski = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="День выгрузки" , width=150)
data_vygruski.bind("<Return>", command=get_data_vygruski)
data_vygruski.grid(row=16, column=1, padx=5, pady=5, sticky="w", columnspan=2)
data_vygruski_text = customtkinter.CTkLabel(master=tab3_frame, text="День выгрузки", anchor='w')
data_vygruski_text.grid(row=16, column=0, padx=5, sticky="W")

col_tonn = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Кол-во тонн" , width=150)
col_tonn.bind("<Return>", command=get_col_tonn)
col_tonn.grid(row=17, column=1, padx=5, pady=5, sticky="w", columnspan=2)
col_tonn_text = customtkinter.CTkLabel(master=tab3_frame, text="Кол-во тонн", anchor='w')
col_tonn_text.grid(row=17, column=0, padx=5, sticky="W")
 
comment = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Коммент" , width=400)
comment.bind("<Return>", command=get_commet)
comment.grid(row=18, column=1, padx=5, pady=5, sticky="w", columnspan=3)
comment_text = customtkinter.CTkLabel(master=tab3_frame, text="Примечание:", anchor='w')
comment_text.grid(row=18, column=0, padx=5,sticky="W")

# vremya_priesda = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="время приезда 2030" , width=150)
# vremya_priesda.bind("<Return>", command=get_vremya_priesda)
# vremya_priesda.grid(row=12, column=1, padx=5, pady=5, sticky="w", columnspan=2)
# vremya_priesda_text = customtkinter.CTkLabel(master=tab3_frame, text="время приезда 2030", anchor='w')
# vremya_priesda_text.grid(row=12, column=0, padx=5,sticky="W")


toggle_button()
def create_user_table(tab, users):
    # Заголовки таблицы
    headers = ["№","ФИО", "Марка машины", "Номер машины", "Кол-во рейсов", "Кол-во тонн", "Средний тоннаж"]
    for col, header in enumerate(headers):
        label = customtkinter.CTkLabel(master=tab, text=header, font=("Arial", 12, "bold"))
        label.grid(row=1, column=col, padx=5, pady=5)

    # Добавляем строки пользователей
    for row, user in enumerate(users, start=2):
        customtkinter.CTkLabel(master=tab, text=row-1).grid(row=row, column=0, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["ФИО"]).grid(row=row, column=1, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["Марка машины"]).grid(row=row, column=2, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["Номер машины"]).grid(row=row, column=3, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["Кол-во рейсов"]).grid(row=row, column=4, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["Кол-во тонн"]).grid(row=row, column=5, padx=5, pady=5)
        customtkinter.CTkLabel(master=tab, text=user["Средний тоннаж"]).grid(row=row, column=6, padx=5, pady=5)

users = [
        {"ФИО": "Иванов Иван", "Марка машины": "Toyota", "Номер машины": "A123BC", "Кол-во рейсов": 10,
         "Кол-во тонн": 50.0, "Средний тоннаж": 5.0},
        {"ФИО": "Петров Петр", "Марка машины": "Ford", "Номер машины": "B456CD", "Кол-во рейсов": 8,
         "Кол-во тонн": 40.0, "Средний тоннаж": 5.0},
        {"ФИО": "Сидоров Алексей", "Марка машины": "BMW", "Номер машины": "C789DE", "Кол-во рейсов": 12,
         "Кол-во тонн": 60.0, "Средний тоннаж": 5.0}
    ]
create_user_table(tab5_frame, users)
if __name__ in '__main__':
    app.mainloop()