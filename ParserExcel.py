
import pandas as pd
from openpyxl import Workbook, load_workbook

file_name = "nok_warning.xlsx"
len_column_interested = 17 # select only relevant columns
key_code = "Codice"
key_cnc  = "Macchina"
key_part = "N° Pz Lavor"

dict_database = {}
keys  = []
codes = []
dict_database_code = {}
cncs  = []
dict_database_cnc = {}


if __name__ == "__main__":
    # Start Program main
    wb = load_workbook("nok_warning.xlsx")
    ws = wb["query"]
    colums=ws.iter_cols(min_col = 1 , max_col = len_column_interested ) 
    index = 0
    # From excell to dictionary 
    for colum in (colums) :
        key_flag = 0
        for values in colum :
            if(key_flag == 0) :
                key = values.value # column filters
                keys.append (key)
                dict_database[key] = [values.value]
            else :
                dict_database[key].append(values.value)
            key_flag = 1
        index = index + 1
    # From dict to new excell 
    # Chart Code : Code as principal column , nok , warning
    index = 0
    for values in dict_database[key_code]:
        if(values not in codes ) :
            codes.append(values)
            dict_database_code[values] = [dict_database[key_part][index]]
        else :
            dict_database_code[values].append(dict_database[key_part][index])
        index = index + 1
    
    print(dict_database_code["2006-836"])