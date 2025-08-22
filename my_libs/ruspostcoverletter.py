import os
from pathlib import Path

from openpyxl.workbook.workbook import Workbook

from . import makepdf


SIMPLE_LETTER = 0
DIFF_LETTER = 1
BEGIN_POS = 0

def MakeHeader(ws):
    ws.cell(row=1, column=1, value="FILE_NAME")
    ws.cell(row=1, column=2, value="ADDRESSLINE_TO")
    ws.cell(row=1, column=3, value="RECIPIENT_TYPE")
    ws.cell(row=1, column=4, value="RECIPIENT")
    ws.cell(row=1, column=5, value="SNILS")
    ws.cell(row=1, column=6, value="INN")
    ws.cell(row=1, column=7, value="KPP")
    ws.cell(row=1, column=8, value="LETTER_REG_NUMBER")
    ws.cell(row=1, column=9, value="LETTER_TITLE")
    ws.cell(row=1, column=10, value="MAILCATEGORY")
    ws.cell(row=1, column=11, value="ADDRESSLINE_RETURN")
    ws.cell(row=1, column=12, value="WOMAILRANK ")
    ws.cell(row=1, column=13, value="ADDITIONAL_INFO")
    ws.cell(row=1, column=14, value="LETTER_COMMENT")
    ws.cell(row=1, column=15, value="NOTIFICATIONTYPE ")
    ws.cell(row=1, column=16, value="NO_RETURN")
    ws.cell(row=1, column=17, value="M4D_REFERENCE")
    ws.cell(row=1, column=18, value="M4D_INFO")

def CollectData(file_name, account, position, m4d):
    #print(account[position])
    if position > 0:
        letter_reg_number = file_name[0:27] + "-" + str(position)
        letter_title = file_name[0:27] + "-" + str(position)
        file_name = file_name[0:27] + "-" + str(position) + ".pdf"
    else:
        letter_reg_number = file_name[0:27]
        letter_title = file_name[0:27]
    
    letter_comment = "Копия заявления о вынесении судебного приказа: " + letter_title

    single_defendants = (
        file_name,
        account[position][4],
        0,
        "Собственнику жилого помещения" if position == -1 else account[position][1],
        None,
        None,
        None,
        letter_reg_number,
        letter_title,
        1,
        "108814, г Москва, п Сосенское, п Газопровод, д. 101, корп 10",
        1,
        None,
        letter_comment,
        None,
        1,
        m4d,
        None,
        position)
        
    return single_defendants

def MakeExcelBody(ws, common_list):
    # Start point for complete cover letter
    row_number = 2
    for x in range(0, len(common_list)):
        for y in range(0, 18):
            ws.cell(row=row_number, column= y + 1, value=common_list[x][y])
        row_number += 1

def MakePdf(dir_name, files, common_list):
    common_dict = {}
    for counter in range(0, len(common_list)):
        try:
            common_dict[common_list[counter][0][0:10]].append(common_list[counter])
        except KeyError:
            common_dict[common_list[counter][0][0:10]] = []
            common_dict[common_list[counter][0][0:10]].append(common_list[counter])
    

    makepdf.AppendAddr(dir_name, files, common_dict)
    

### Check no data template
def CheckNoData(defendants: list) -> bool:
    for x in defendants:
        if x[5] == "Нет данных" or x[5] == "нет данных":
            return False
    return True


def MakeSimpleLetter(dir_name, files, defendants, ready_file_name, m4d):
    wb = Workbook()
    ws = wb.worksheets[0]
    MakeHeader(ws)

    common_list = []
    for x in files:
        try:
            if not CheckNoData(defendants[x[0:10]]):
                common_list.append(CollectData(x, defendants[x[0:10]], -1, m4d))
            else:
                common_list.append(CollectData(x, defendants[x[0:10]], BEGIN_POS, m4d))
        except KeyError:
            if not os.path.isdir("Неопознанные"):
                os.mkdir("Неопознанные")
            os.replace(dir_name +"/"+ x, "./" + "Неопознанные/" + x)
            print(f"Нет никаких сведений про лицевой счёт {x[0:10]}. \
Файл перемещён в отдельную папку")

    MakeExcelBody(ws, common_list)
    wb.save(ready_file_name)

    MakePdf(dir_name, os.listdir(dir_name), common_list)

            
# Make short list with acount_num, qty of reps and "no data templ"
# [(ACCOUNT, QTY, FALSE/TRUE), (...)] where FALSE means "no data template"
def SortAccList(acc_list):
    temp_list = []
    for x in acc_list:
        temp_list.append([x, len(acc_list[x]), CheckNoData(acc_list[x])])

    temp_list = sorted(temp_list, key=lambda qty: qty[1], reverse=True)    
    
    return temp_list

# Check maximum qty of defendance in sorted_short_list
def CheckMax(collection):
    max_value = 0
    max_value_index = 0
    for x in collection:
        if x[1] > max_value:
            max_value = x[1]
            max_value_index = collection.index(x)
    return (max_value, max_value_index)

# Count cases in single account and return tuple
# like (CASE_QTY, [(position_start, position_end), (...)])
def CaseCount(account: list):
    count = 0
    last_case = ""
    position_change = []
    for x in range(0, len(account)):
        if account[x][2] != last_case:
            count += 1
            position_change.append(x)
            last_case = account[x][2]
    
    position_new = []
    
    for x in range(0, count):
        try:
            position_new.append((position_change[x], position_change[x + 1]))
        except IndexError:
            position_new.append((position_change[x], len(account)))

    return (count, position_new)
    
    
def New_CollectData(file_name: str, account: list, position: int , m4d: str):
    if position > 0:
        letter_reg_number = file_name[0:27] + "-" + str(position)
        letter_title = file_name[0:27] + "-" + str(position)
        file_name = file_name[0:27] + "-" + str(position) + ".pdf"
    else:
        letter_reg_number = file_name[0:27]
        letter_title = file_name[0:27]
    
    letter_comment = "Копия заявления о вынесении судебного приказа: " + letter_title

    single_defendants = (
        file_name,
        account[4],
        0,
        "Собственнику жилого помещения" if position == -1 else account[1],
        #account[position][1],
        None,
        None,
        None,
        letter_reg_number,
        letter_title,
        1,
        "108814, г Москва, п Сосенское, п Газопровод, д. 101, корп 10",
        1,
        None,
        letter_comment,
        None,
        1,
        m4d,
        None,
        position)
        
    return single_defendants

def MakeShortList(defendants: list, case_number: str):
    #for x in defendants:
    #    print(x)
    new_list = []
    for x in defendants:
        if x[2] == case_number:
            new_list.append(x)
    return new_list

def New_MakePdf(dir_name, files, common_list):
    common_dict = {}
    for counter in range(0, len(common_list)):
        try:
            common_dict[common_list[counter][0][0:10]].append(common_list[counter])
        except KeyError:
            common_dict[common_list[counter][0][0:10]] = []
            common_dict[common_list[counter][0][0:10]].append(common_list[counter])
    
    makepdf.AppendAddr(dir_name, files, common_dict)

# Main func for make letters
def MakeLetter(dir_name: str,
               files: list,
               defendants: dict,
               ready_file_name: str,
               send_type: int,
               max_qty: int,
               m4d: str):
    
    common_list = []
    
    for file_name in files:
        acc_number = file_name[0:10]
        case_number = file_name[11:20]
        short_list = MakeShortList(defendants[acc_number], case_number)
        if not CheckNoData(defendants[acc_number]):
            common_list.append(New_CollectData(file_name, short_list[0], -1, m4d))
        else:
            for i in range(0, len(short_list)):
                common_list.append(New_CollectData(file_name, short_list[i], i, m4d))

    wb = Workbook()
    ws = wb.worksheets[0]
    MakeHeader(ws)

    MakeExcelBody(ws, common_list)
    wb.save(dir_name + "/../" + ready_file_name)

    makepdf.AppendAddr(dir_name, files, common_list)
