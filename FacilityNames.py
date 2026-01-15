import pandas as pd
import pyodbc
import shutil
import openpyxl
import os
from tkinter import messagebox as mb
#for SQL Pandas
import warnings



excel_df = pd.read_excel("C:\\THPS\\Analyzer\\Facility Code.xlsx", "Sheet1")
#global filelist
global list_fac
list_fac = []

def fNames(filelist):
    for names in os.listdir():
        #file = os.listdir(os.getcwd())
        print(names)
        name, ext = os.path.splitext(names)
        #tuple_to_str = "".join(copyto)
        #toNormalPath = tuple_to_str.replace("/", "\\")
        #print(toNormalPath)
        #try:
        if ext == ".mdb":
            destinationpath = f"{filelist}{'\\'}{name}{ext}"
            conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                         f"DBQ={destinationpath}")

            conn = pyodbc.connect(conn_str1)
            # sql = pd.read_sql_query(
            #    "SELECT * FROM tblConfig",
            #    conn)
            # df = pd.DataFrame(sql)
            #excel_df.set_index('HFR Code')
            # hfrCode = df['HFRHealthCentreCode'] + excel_df['HFR Code']
            # print(hfrCode)

            cur = conn.cursor()
            cur.execute("SELECT * FROM tblConfig")
            global countRow
            countRow = 0
            excel_df['id'] = excel_df['HFR Code']
            excel_df.index = excel_df['id']
            for row in cur.fetchall():
                # ----------------------------------------------------------------------------------------PWANI----------------------------------------------------------------------------------------

                data = excel_df.loc[row[7],'Facility Name']
                list_fac.append(data)
                #print(data)
                return list(list_fac)





    #print(list_fac)

                #print(list_fac)
'''
        except Exception as e:
            res = mb.askquestion('Exit Application', e)
            if res == 'yes':
                window2.destroy()
            else:
                mb.showinfo('return', 'EXIT!')
'''

    #return list_fac





