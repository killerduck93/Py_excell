
import pandas as pd
from openpyxl import Workbook, load_workbook
import csv

file_name = "nok_warning.xlsx"
len_column_interested = 17 # select only relevant columns
key_code        = "Codice"
key_cnc         = "Macchina"
key_part        = "N° Pz Lavor"
key_approval    = "Benestare"
key_nok         = "NOK : Non può lavorare"
key_warning     = "MIGLIORABILE : può lavorare ma intervenire"
dict_database   = {}
keys            = []
codes           = []
dict_database_code = {}
dict_database_code_sum = {}
cncs            = []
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
            dict_database_code[values].append(dict_database[key_approval][index])
        else :
            dict_database_code[values].append(dict_database[key_part][index])
            dict_database_code[values].append(dict_database[key_approval][index])
        index = index + 1
    
    
    for values_key in dict_database_code:
        somma_nok = 0 ; somma_warning = 0 ; values_old = 0
        for values in dict_database_code[values_key]:
            if ( values == key_nok):
                somma_nok= somma_nok + int(values_old)
            elif (values == key_warning) :
                somma_warning = somma_warning + int(values_old)
            values_old = values
        dict_database_code_sum[values_key] = [somma_nok,somma_warning]
        #print("  error:  " + str(somma_nok) + "  warning:  " + str(somma_warning))

    with open('output_code.csv', 'w+') as output:
        writer = csv.writer(output)
        for key, value in dict_database_code_sum.items():
         if (key == key_code ) :
            writer.writerow([key, "NOK" , "WARNING"])
         else:
            writer.writerow([key, value[0] , value[1]])
    # delete empty rows
    df = pd.read_csv('output_code.csv')
    df.to_csv('output_code.csv', index=False)