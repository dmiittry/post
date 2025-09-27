import customtkinter
from CTkTable import *
from datetime import datetime, timedelta
import os
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

app = customtkinter.CTk()
app.title("67Y9IKOLP")
screen_width = app.winfo_screenwidth()-10
screen_height = app.winfo_screenheight()
app.geometry(f"{screen_width-600}x{screen_height-200}+300+25")
uwidhtBoldFont = customtkinter.CTkFont(family="Consolas", weight="bold")
labelFont = customtkinter.CTkFont(family="Arial", weight="bold")
# ------------------- Название и Настройка ТАБОВ
tabName = "Реестр"
tabName1 = "Статистика"
tabName2 = "Поиск"
tabName3 = "Создать ТОП"
tabName4 = "Водители"
tabName5 = "Отчеты"
tabName6 = "В пути"
tabName7 = "История"
tabName8 = "Настройки"

tabview = customtkinter.CTkTabview(master=app,width=screen_width-30, height=screen_height-100)
tabview.pack(padx=10, pady=10, side="top")
# tabview.add(tabName)
# tabview.add(tabName1)
# tabview.add(tabName2)
tabview.add(tabName3)
# tabview.add(tabName4)
tabview.add(tabName5)
# tabview.add(tabName6)
# tabview.add(tabName7)
# tabview.add(tabName8)
tabview.set(tabName3)

total_reestr = []
total_drivers = []

maxTop = ''
def get_maxtop():
    global maxTop
    maxTop = total_reestr[-1]["id"]
    if maxTop == "№":
        maxTop = 0
    print(f"maxTop = {maxTop}")

def parsing_reestr():
    url = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР НБ 2024г.xlsx'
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
        marshrut =ws[f"f{n}"].value
        numbPT =ws[f"g{n}"].value
        numbTA =ws[f"h{n}"].value
        datePT =ws[f"i{n}"].value
        timeVY =ws[f"j{n}"].value
        timePR =ws[f"k{n}"].value
        datePR =ws[f"l{n}"].value
        numbTTN =ws[f"m{n}"].value
        datePO =ws[f"n{n}"].value
        dateVY =ws[f"o{n}"].value
        tonn =ws[f"p{n}"].value
        gsm =ws[f"q{n}"].value
        comment =ws[f"q{n}"].value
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
            "numbTA": numbTA,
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
    url = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР НБ 2024г.xlsx'
    wb = load_workbook(url)
    nameSheet = wb.sheetnames[1]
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
        status =ws[f"h{n}"].value
        data ={
            "id": id,
            "name": name,
            "podryadchik": podryadchik,
            "carMarka": carMarka,
            "carNumb": carNumb,
            "udost": udost,
            "snils": snils,
            "status": status,
            }
        if id != "№":
            total_drivers.append(data)
    wb.close()
parsing_drivers()

item = {
    "id": '',
    "name": '',
    "podryadchik": '',
    "numbPT": '',
    "numbTA": '',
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
# -------------------------------------------------------------------------
# ------------------- Настройка 1 ТАБА
# tab1_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName1))
# labelNaLinii = customtkinter.CTkLabel(master=tab1_frame, text="НА БАЗЕ: 240", font=labelFont)
# labelNaLinii.grid(row=0, column=0, padx=(20, 0), pady=(20, 20), sticky="w")
# labelNaRemonte = customtkinter.CTkLabel(master=tab1_frame, text="НА РЕМОНТЕ: 20", font=labelFont)
# labelNaRemonte.grid(row=0, column=1, padx=(20, 0), pady=(20, 20), sticky="w")
# labelVputi = customtkinter.CTkLabel(master=tab1_frame, text="В ПУТИ: 15", font=labelFont)
# labelVputi.grid(row=0, column=2, padx=(20, 0), pady=(20, 20), sticky="w")
# labelVputiPrognos = customtkinter.CTkLabel(master=tab1_frame, text="ПРОГНОЗ: 5", font=labelFont)
# labelVputiPrognos.grid(row=0, column=3, padx=(20, 0), pady=(20, 20), sticky="w")
# labelVputiNejdanka = customtkinter.CTkLabel(master=tab1_frame, text="НЕЖДАНКА: 5", font=labelFont)
# labelVputiNejdanka.grid(row=0, column=4, padx=(20, 0), pady=(20, 20), sticky="w")
# tab1_frame.pack(fill="x")
# -------------------------------------------------------------------------
# ------------------- Настройка 2 ТАБА

# tab2_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName2))
# search1 = customtkinter.CTkEntry(master=tab2_frame, placeholder_text="Поиск водителя").pack()
# search2 = customtkinter.CTkEntry(master=tab2_frame, placeholder_text="Поиск водителя").pack()
# # tab2_frame.pack(fill="x")

# -------------------------------------------------------------------------
# ------------------- Настройка 3 ТАБА

isCreateTopList : bool = False

def update_widget():
    global item
    nameTab3.configure(text=f"ФИО Водителя: {item["name"]}")
    maxLabel.configure(text=f"{int(maxTop)+1}/{maxTop}")
    topLabel3.configure(text=f"ТОП/{int(maxTop)+1}")
    udostTab3.configure(text=f"Удовстоверение: {item["udost"]}")
    snilsTab3.configure(text=f"СНИЛС: {item["snils"]}")
    markaTab3.configure(text=f"Марка: {item["carMarka"]}")
    numberTab3.configure(text=f"Номер: {item["carNumb"]}")

def defouldWidget():
    global item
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
    'udost' : '',
    }
colMKRvalue = 25

def colMKREntry(event):
    global colMKRvalue
    col = colMKR.get().lower()
    colMKRvalue = col
    print(f"Количество МКР = {colMKRvalue}")
def searchNameEntry(event):
    defouldWidget()
    global isCreateTopList
    s = searchNameTab3.get().lower()
    for value in reversed(total_drivers):
        if s in value['name'].lower()  or s in value['carNumb'].lower():
            global item
            for dri in total_drivers:
                
                # print(dri['name'], ' = ', value['name'])
                if dri['name'].lower() == value['name'].lower():
                    # print(dri)
                    item['snils'] = dri['snils']
                    item['udost'] = dri['udost']
                    break 
                
            statusTab3.configure(text=f"Совпадение: {value["name"]}")
            item['name'] = value['name'].title()
            item['podryadchik'] = value['podryadchik']
            item['carMarka'] = value['carMarka']
            item['carNumb'] = value['carNumb']
            item['snils'] = dri['snils']
            item['udost'] = dri['udost']
            isCreateTopList = True
            break
        else:
            statusTab3.configure(text=f"Нет совпадений")
            isCreateTopList = False
    update_widget()
    reestrBoxUpdate()


def createTopList():
    global item
    statusTab3.configure(text='ЗАГРУЗКА!!!')
    if isCreateTopList == True:
        url = 'C:/Users/pc1sc/OneDrive/Рабочий стол/прочее/шаблон - НБ.xlsx'
        wb = load_workbook(url)
        # Выбор нужного листа
        sheetname = wb.sheetnames[0]
        ws = wb[sheetname]
        # Изменение значения ячейки
        ws[f'{get_column_letter(31)}3'] = f"{int(maxTop)+1}" #ТОП/0000
        ws[f'{get_column_letter(9)}12'] = item['carMarka'] #Марка
        ws[f'{get_column_letter(12)}13'] = item['carNumb'] #Номер ТС
        ws[f'{get_column_letter(5)}14'] = item['name'] #ФИО водителя
        ws[f'{get_column_letter(5)}17'] = item['udost'] #Удостоверение
        ws[f'{get_column_letter(18)}17'] = item['snils'] #СНИЛС
        ws[f'{get_column_letter(31)}4'] = datetime.now().strftime('%d.%m.%Y')  #Срок действия от 10.02.2024
        ws[f'{get_column_letter(35)}4'] = (datetime.now()+timedelta(5)).strftime('%d.%m.%Y') #Срок действия до 11.02.2024
        ws[f'{get_column_letter(2)}40'] = 'ООО "Скам-Групп"' #'ООО "Прогноз-серебро"' #Заказчик
        ws[f'{get_column_letter(18)}40'] = 'уч Мегино-Алдан' #Погрузка
        ws[f'{get_column_letter(28)}40'] = 'уч. Нижний-Бестях' #Разгрузка
        ws[f'{get_column_letter(38)}40'] = 'Флотконцентрат' #Наименование груза
        ws[f'{get_column_letter(49)}40'] = '330' #Расстояние км
        ws[f'{get_column_letter(12)}46'] = 'Эльберяков Д.Э.' #ФИО Диспетчера
        # ws[f'{get_column_letter(12)}46'] = 'Дьоллооноп А.Б.' #ФИО Диспетчера

        # Сохранение изменений
        new_file = f"C:/Users/pc1sc/OneDrive/Рабочий стол/Путевые Листы НБ/{int(maxTop)+1}.xlsx"
        wb.save(new_file)
        wb.close()
        statusTab3.configure(text='Завершена')

        new_reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/РЕЕСТР НБ 2024г.xlsx'
        workbook = load_workbook(new_reestr)
        # workbook.save("C:/Users/pc1sc/OneDrive/Рабочий стол/old_reestr.xlsx")
        nameSheet1 = workbook.sheetnames[0]
        workSheet = workbook[nameSheet1]
        row = 1
        while type(workSheet[f"b{row}"].value) == str:
            row += 1
        workSheet[f"b{row}"].value = item['name']
        workSheet[f"c{row}"].value = item['podryadchik']
        workSheet[f"d{row}"].value = item['carMarka']
        workSheet[f"e{row}"].value = item['carNumb']
        workSheet[f"f{row}"].value = "МА-НБ"
        workSheet[f"g{row}"].value = f"НБ-{int(maxTop)+1}"  
        workSheet[f"h{row}"].value = '0'#f"МА-{int(maxTop)+1}-(1-2)"  
        workSheet[f"i{row}"].value = datetime.now().strftime('%d.%m.%Y')
        workSheet[f"j{row}"].value = datetime.now().strftime("%H:%M")


        # ta_nameSheet1 = workbook.sheetnames[1]
        # ta_workSheet = workbook[ta_nameSheet1]
        # ta_row = 1
        # while type(ta_workSheet[f"b{ta_row}"].value) == str:
        #     ta_row += 1
        # ta_workSheet[f"b{ta_row}"].value = item['name']
        # ta_workSheet[f"c{ta_row}"].value = item['podryadchik']
        # ta_workSheet[f"d{ta_row}"].value = item['carMarka']
        # ta_workSheet[f"e{ta_row}"].value = item['carNumb']
        # ta_workSheet[f"f{ta_row}"].value = "НГОК-МА"
        # ta_workSheet[f"a{ta_row}"].value = f"МА-{int(maxTop)+1}-1"

        # ta_workSheet[f"b{ta_row+1}"].value = item['name']
        # ta_workSheet[f"c{ta_row+1}"].value = item['podryadchik']
        # ta_workSheet[f"d{ta_row+1}"].value = item['carMarka']
        # ta_workSheet[f"e{ta_row+1}"].value = item['carNumb']
        # ta_workSheet[f"f{ta_row+1}"].value = "НГОК-МА"
        # ta_workSheet[f"a{ta_row+1}"].value = f"МА-{int(maxTop)+1}-2"


        workbook.save(new_reestr)
        workbook.close()
        
        ta_url = 'C:/Users/pc1sc/OneDrive/Рабочий стол/ТН КНР ПС-1/ТН — шаблон.xlsx'
        ta_wb = load_workbook(ta_url)

        ta_sheetname = ta_wb.sheetnames[0]
        ta_ws =ta_wb[ta_sheetname]
        ta_ws[f"AC{3}"].value = f"{int(maxTop)-222}"
        ta_ws[f"BE{19}"].value = colMKRvalue
        ta_ws[f"BF{38}"].value = f"{item['name'].split(' ')[0]} {item['name'].split(' ')[1][0]}.{item['name'].split(' ')[2][0]}."
        ta_ws[f"BF{41}"].value = item['carNumb']
        ta_ws[f"B{41}"].value = item['carMarka']
        # ta_ws[f'{get_column_letter('AC')}3'] = f"{int(maxTop)+99}" #номер ТН 1
        # ta_ws[f'{get_column_letter(2)}9'] = f"{item['carMarka']} {item['carNumb']}" #Марка
        # ta_ws[f'{get_column_letter(2)}8'] = item['name'] #ФИО водителя
        # ta_ws[f'{get_column_letter(3)}34'] = datetime.now().strftime('%d.%m.%Y')  #Date
        #C:\Users\pc1sc\OneDrive\Рабочий стол\ТН КНР ПС-2
        ta_new_file = f"C:/Users/pc1sc/OneDrive/Рабочий стол/ТН КНР ПС-2/ТН{int(maxTop)-222}.xlsx"
        ta_wb.save(ta_new_file)
        ta_wb.close()
        print("SAAAAAAAAAAAAAAAAVVVEEEEEEEEEEEEEEEEED")
        updateButton()
        os.startfile(new_file)
        os.startfile(ta_new_file)
    else:
        statusTab3.configure(text='Ошибка. Возможно нету водителя')

tab3_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName3), height=screen_height-200)
def updateButton():
    parsing_reestr()
    defouldWidget()
    update_widget()
    reestrBoxUpdate()
button31 = customtkinter.CTkButton(master=tab3_frame, text="Обновить реестр", command=updateButton)
button31.grid(row=0, column=0, padx=5, sticky="w")
button3 = customtkinter.CTkButton(master=tab3_frame, text="Создать Путевой лист", command=createTopList)
button3.grid(row=0, column=1, padx=5, sticky="w")

statusTab3 = customtkinter.CTkLabel(master=tab3_frame, text='*')
statusTab3.grid(row=0, column=2)
# searchPL = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Номер путевого листа", width=150)
# searchPL.bind("<Return>", command=searchPLEntry)
# searchPL.grid(row=2, column=0, padx=5, pady=5, sticky="w")


searchNameTab3 = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="ФИО или Номер машины" , width=400)
searchNameTab3.bind("<Return>", command=searchNameEntry)
searchNameTab3.grid(row=1, column=0, padx=5, sticky="w", columnspan=3)
colMKR = customtkinter.CTkEntry(master=tab3_frame, placeholder_text="Кол-во МКР" , width=400)
colMKR.bind("<Return>", command=colMKREntry)
colMKR.grid(row=2, column=1, padx=5, sticky="w", columnspan=3)
maxLabel = customtkinter.CTkLabel(master=tab3_frame, text=f"{maxTop}/{maxTop}", width= 60, anchor='w',font=uwidhtBoldFont)
maxLabel.grid(row=2, column=0, padx=5, sticky="w")
topLabel3 = customtkinter.CTkLabel(master=tab3_frame, text=f"ТОП/", width= 60, anchor='w',font=uwidhtBoldFont)
topLabel3.grid(row=3, column=0, padx=5, sticky="w")
nameTab3 = customtkinter.CTkLabel(master=tab3_frame, text="ФИО Водителя: ", anchor='w', width= 500)
nameTab3.grid(row=4, column=0, padx=5, sticky="w", columnspan=3)
udostTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Удостоверение: ", anchor='w', width= 500)
udostTab3.grid(row=5, column=0, padx=5, sticky="w", columnspan=3)
snilsTab3 = customtkinter.CTkLabel(master=tab3_frame, text="СНИЛС: ", anchor='w', width= 500)
snilsTab3.grid(row=6, column=0, padx=5, sticky="w", columnspan=3)
markaTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Марка: ", anchor='w', width= 500)
markaTab3.grid(row=7, column=0, padx=5, sticky="w", columnspan=3)
numberTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Номер: ", anchor='w', width= 500)
numberTab3.grid(row=8, column=0, padx=5, sticky="w", columnspan=3)
marshrutTab3 = customtkinter.CTkLabel(master=tab3_frame, text="Маршрут: Нежданка-НГОК", anchor='w', width= 500)
marshrutTab3.grid(row=9, column=0, padx=5, sticky="w", columnspan=3)

reestrBox3 = customtkinter.CTkTextbox(master=tab3_frame, width=1000, height=screen_height-300, font=uwidhtBoldFont)
def reestrBoxUpdate():
    global item
    reestrBox3.delete("1.0", "end")
    st_row = 0
    for rees3 in reversed(total_reestr):
        if item['name'] == "":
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
                reestrBox3.insert("0.0", f"{id+name+podryadchik+numbPT+datePT+carMarka+carNumb+marshrut}\n")
        elif item['name'].lower() == rees3['name']:
            # st_row += 1
            # if st_row <= 20:
                id = str(rees3['id']) + "|"
                marshrut = str(rees3['marshrut']) + "|"
                name = str(rees3['name'].title()) + "|"
                numbPT = str(rees3['numbPT']) + "|"
                datePT = str(rees3['datePT']) + "|"
                podryadchik = str(rees3['podryadchik']) + "|"
                carMarka = str(rees3['carMarka']) + "|"
                carNumb = str(rees3['carNumb']) + "|"
                reestrBox3.insert("0.0", f"{id+name+podryadchik+numbPT+datePT+carMarka+carNumb+marshrut}\n")
    reestrBox3.configure(state="normal")
    reestrBox3.grid(row=0, column=4, padx=5, pady=5, sticky="e", rowspan=10)
    tab3_frame.pack(fill="x")
reestrBoxUpdate()
# -------------------------------------------------------------------------
# ------------------- Настройка 4 ТАБА
# tab4_frame = customtkinter.CTkFrame(master=tabview.tab(tabName4))
# button4 = customtkinter.CTkButton(master=tab4_frame, text="Создать документ")
# button4.pack(padx=5, pady=5)
# tab4_frame.pack(fill="y")
# -------------------------------------------------------------------------
# ------------------- Настройка 5 ТАБА

def createOtchet():
    reestr = 'C:/Users/pc1sc/OneDrive/Рабочий стол/Отчёт.xlsx'
    workbook = load_workbook(reestr)
    workSheet1 = workbook[workbook.sheetnames[0]]
    row = 0
    r = 0
    for value in total_reestr:
        row += 1
        workSheet1[f"a{row}"].value = value['id']
        workSheet1[f"b{row}"].value = value['name'].title()
        workSheet1[f"c{row}"].value = value['carMarka']
        workSheet1[f"d{row}"].value = value['carNumb']
        workSheet1[f"e{row}"].value = value['marshrut']
        workSheet1[f"f{row}"].value = value['numbPT']
        workSheet1[f"g{row}"].value = value['datePT']        
        workSheet1[f"h{row}"].value = value['timeVY']      
        workSheet1[f"i{row}"].value = value['timePR'] 
        workSheet1[f"j{row}"].value = value['datePR']
        workSheet1[f"k{row}"].value = value['numbTTN']
        workSheet1[f"l{row}"].value = value['datePO']
        workSheet1[f"m{row}"].value = value['dateVY']
        workSheet1[f"n{row}"].value = value['tonn']
    workSheet2 = workbook[workbook.sheetnames[1]]
    for driver in total_drivers:
        r += 1
        if r == 1:
            workSheet2[f"a{r}"].value = "№"
            workSheet2[f"b{r}"].value = "ФИО"
            workSheet2[f"c{r}"].value = "Марка ТС"
            workSheet2[f"d{r}"].value = "Номер ТС"
            workSheet2[f"e{r}"].value = "Статус"
            r += 1
        workSheet2[f"a{r}"].value = driver['id']
        workSheet2[f"b{r}"].value = driver['name'].title()
        workSheet2[f"c{r}"].value = driver['carMarka']
        workSheet2[f"d{r}"].value = driver['carNumb']
        workSheet2[f"e{r}"].value = driver['status']
    new_reestr = f'C:/Users/pc1sc/OneDrive/Рабочий стол/Отчёт ТОП-НГОК {(datetime.now()-timedelta(1)).strftime('%d.%m.%Y')}.xlsx'
    workbook.save(new_reestr)
    workbook.close()
    
    #Список водителей которые на линии и на ремонте

    
    spisok = 'C:/Users/pc1sc/OneDrive/Рабочий стол/Список.xlsx'
    spisokbook = load_workbook(spisok)
    spisokSheet1 = spisokbook[spisokbook.sheetnames[0]]
    spisokSheet2 = spisokbook[spisokbook.sheetnames[1]]
    r1 = 1
    r2 = 1
    for driv in total_drivers:
        if r1 == 1:
            spisokSheet1[f"a{r1}"].value = "№"
            spisokSheet1[f"b{r1}"].value = "ФИО"
            spisokSheet1[f"c{r1}"].value = "Марка ТС"
            spisokSheet1[f"d{r1}"].value = "Номер ТС"
            spisokSheet1[f"e{r1}"].value = "Подрядчик"
            spisokSheet2[f"a{r2}"].value = "№"
            spisokSheet2[f"b{r2}"].value = "ФИО"
            spisokSheet2[f"c{r2}"].value = "Марка ТС"
            spisokSheet2[f"d{r2}"].value = "Номер ТС"
            spisokSheet2[f"e{r2}"].value = "Подрядчик"
            r1 += 1
            r2 += 1
        for item in total_reestr:
            if item["name"] == driv['name']:
                if item["datePR"] == None:
                    driv['status'] = "ТОП-НГОК"
                    spisokSheet1[f"a{r1}"].value = r1-1
                    spisokSheet1[f"b{r1}"].value = driv['name'].title()
                    spisokSheet1[f"c{r1}"].value = driv['carMarka']
                    spisokSheet1[f"d{r1}"].value = driv['carNumb']
                    # spisokSheet1[f"e{r1}"].value = driv['podryadchik']
                    r1 += 1
                    break
                else:
                    if driv['status'] != 'Break':
                        driv['status'] = "Ремонт/Домой"
                        continue
    for drr in total_drivers:
        if drr['status'] == "ТОП-НГОК":
            print(drr['name'])
        else:
            if drr['status'] != 'Break':
                print(drr['status'])
                spisokSheet2[f"a{r2}"].value = r2-1
                spisokSheet2[f"b{r2}"].value = drr['name'].title()
                spisokSheet2[f"c{r2}"].value = drr['carMarka']
                spisokSheet2[f"d{r2}"].value = drr['carNumb']
                # spisokSheet2[f"e{r2}"].value = drr['podryadchik']
                r2 += 1

    new_spisok = f'C:/Users/pc1sc/OneDrive/Рабочий стол/Список Водителей ТОП-НГОК {datetime.now().strftime('%d.%m.%Y')}.xlsx'
    spisokbook.save(new_spisok)
    spisokbook.close()

    print("отчёт создан")

tab5_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName5))
button5 = customtkinter.CTkButton(master=tab5_frame, text="Создать отчёт", command=createOtchet)
button5.pack(padx=5, pady=5)
tab5_frame.pack(fill="x")
# -------------------------------------------------------------------------
# ------------------- Настройка 6 ТАБА
# tab6_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName6))
# button6 = customtkinter.CTkButton(master=tab6_frame, text="Создать документ")
# button6.pack(padx=20, pady=20)
# tab6_frame.pack(fill="x")
# -------------------------------------------------------------------------
# ------------------- Настройка 7 ТАБА
# tab7_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName7))
# tab7_frame.pack(fill="x")
# -------------------------------------------------------------------------
# ------------------- Настройка 8 ТАБА
# tab8_frame = customtkinter.CTkScrollableFrame(master=tabview.tab(tabName8))
# tab8_frame.pack(fill="x")
# -------------------------------------------------------------------------


if __name__ in '__main__':
    app.mainloop()