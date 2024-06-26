
from openpyxl import Workbook, load_workbook
file_name = "nok_warning.xlsx"
len_column_interested = 17
dict_database = {}
keys = []


if __name__ == "__main__":
    # Start Program main
    wb = load_workbook("nok_warning.xlsx")
    ws = wb["query"]
    colums=ws.iter_cols(min_col = 1 , max_col = len_column_interested ) 
    index = 0
    for colum in (colums) :
        key_flag = 0
        for values in colum :
            if(key_flag == 0) :
                key = values.value
                keys.append (key)
            else :
                try :
                    dict_database[key].append(values.value)
                except :
                    dict_database[key] = [values.value]
            key_flag = 1
        index = index + 1
    print("chiave colonna")
    print(keys[2])
    print("valori chiave")
    print(dict_database[keys[2]])
    print("lunghezza")
    print(len(dict_database[keys[2]]))

