from openpyxl.reader.excel import load_workbook
from openpyxl.utils.cell import get_column_letter

# Count of columns 
def CountColQty(case_ws):
    qty = [case_ws[get_column_letter(column) + str(1)].value
        for column in range(1, case_ws.max_column + 1)
        if (case_ws[get_column_letter(column) + str(1)].value) != None]
    
    return len(qty)


# Count of total case qty
def CountListQty(case_ws):
    qty = [case_ws['A' + str(row)].value for row in range(1, case_ws.max_row+1)
        if (case_ws['A'+str(row)].value) != None]
    return len(qty)

# Detect column letter
def DetectColumnLetter(case_ws, string: str):
    col_qty = CountColQty(case_ws)
    for x in range(1, col_qty + 1):
        ## Add InStr method for compare strings
        if (case_ws[get_column_letter(x) + str(1)].value == string):
            col_letter = get_column_letter(x)
            break
        else:
            col_letter = None

    return col_letter


# Collect info about acc
def CollectAcc(case_ws):
    acc_col = DetectColumnLetter(case_ws, "Лицевой счет")
    name_col = DetectColumnLetter(case_ws, "Ответчик")
    case_num_col = DetectColumnLetter(case_ws, "Номер")
    case_date_col = DetectColumnLetter(case_ws, "Дата")
    address_col = DetectColumnLetter(case_ws, "Адрес")   
    template_type = DetectColumnLetter(case_ws, "Шаблон")

    common_list = {}
    account_list = []

    for counter in range(2, CountListQty(case_ws) + 1):
        account_list = []
        single_human = (case_ws[acc_col + str(counter)].value, \
                        case_ws[name_col + str(counter)].value, \
                        case_ws[case_num_col + str(counter)].value, \
                        case_ws[case_date_col + str(counter)].value, \
                        case_ws[address_col + str(counter)].value, \
                        case_ws[template_type + str(counter)].value)
        try:
            common_list[single_human[0]].append(single_human)
        except KeyError:
            common_list[single_human[0]] = account_list
            common_list[single_human[0]].append(single_human)
        
    return common_list

def CollectDefendants(path_to_file):
    defendants_wb = load_workbook(path_to_file)
    defendants_ws = defendants_wb.worksheets[0]
    acc_list = CollectAcc(defendants_ws)

    return acc_list


# Sort dictionary by template type in each account
def SortToWarning(acc_list: dict):
    new_dict = {}
    new_list = []
    for x in acc_list:
        new_dict[x] = sorted(acc_list[x], key=lambda x: x[5], reverse=True)
    
    return new_dict   
