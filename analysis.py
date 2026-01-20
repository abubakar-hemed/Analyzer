import tkinter
from tkinter import *
from tkinter import messagebox as mb
import pandas
import pyodbc
import warnings
import os
from tkinter import ttk
import  matplotlib.pyplot as plt
from tkinter import filedialog
import numpy as np
import seaborn as sns
#import plotly.plotly as py
import chart_studio.plotly
#from plotly.offline import download_plotlyjs,init_notebook_mode,plot,iplot
#init_notebook_mode(connected=True)
import plotly.graph_objs as go
import pandas as pd
import openpyxl
import shutil
import datetime
import babel.numbers
from tkcalendar import Calendar
from PyQt6.QtWidgets import QApplication, QWidget
import time
import TX_CURR_VRL
import TX_PVLS
import xlsxwriter
import pyperclip as pc
import csv
import io
import jinja2
import matplotlib.backends.backend_tkagg
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from PIL import Image, ImageTk
import matplotlib as mpl
import numpy as np
from matplotlib.animation import FuncAnimation
from hvl_cascade import hvl_cascade



x = np.linspace(0, 5 , 11)
y = x ** 2
def analysis(path, pathListView_1):
    global pathListView
    global to_normal_path
    to_normal_path = ''

    try:
        global num_of_files
        num_of_files = os.listdir(path)
        num_of_files_1 = len(num_of_files)
        window2 = Tk()
        # getting screen's height in pixels
        height = str(window2.winfo_screenheight())
        # getting screen's width in pixels
        width = str(window2.winfo_screenwidth())
        #area = widthxheight
        window2.title('More Analysis')
        window2.geometry(width+"x"+height)
        #window2.attributes('-fullscreen', True)
        window2.resizable(False, False)
        #window2.iconbitmap('Analysis.ico')
        note_book_frame = ttk.Notebook(window2)
        tab1 = ttk.Frame(note_book_frame)
        tab2 = ttk.Frame(note_book_frame)
        tab3 = ttk.Frame(note_book_frame)
        note_book_frame.add(tab1, text="Reports")
        note_book_frame.add(tab2, text="All Checks")
        note_book_frame.add(tab3, text="Run Query")
        note_book_frame.pack(expand=True, fill="both")
        #window2.resizable(400, 400)
        # img = PhotoImage(file='edit.ico')
        #window.iconbitmap('tableIcon.ico')

        panel_all_checks_1 = PanedWindow(tab2, orient=VERTICAL)
        panel_all_checks_1.pack(anchor=NW)
        panel_all_checks = PanedWindow(tab2, orient=HORIZONTAL)
        panel_all_checks.pack(anchor=NW, fill="both")


        panel_all_checks_1.grid_rowconfigure(0, weight=1)
        panel_all_checks_1.grid_rowconfigure(1, weight=1)
        panel_all_checks_1.grid_rowconfigure(2, weight=1)
        panel_all_checks_1.grid_columnconfigure(0, weight=1)
        panel_all_checks_1.grid_columnconfigure(1, weight=1)
        panel_all_checks_1.grid_columnconfigure(2, weight=1)
        fname1 = Label(panel_all_checks_1, text="Facility")
        fname1.grid(column=0, row=1, ipadx=2, ipady=2)
        fname2 = Label(panel_all_checks_1, text="Updated_Pharmacy")
        fname2.grid(column=1, row=1, ipadx=2, ipady=2)
        fname3 = Label(panel_all_checks_1, text="Not_Updated_Pharmacy")
        fname3.grid(column=2, row=1, ipadx=2, ipady=2)
        fname4 = Label(panel_all_checks_1, text="% Updated")
        fname4.grid(column=3, row=1, ipadx=2, ipady=2)
        fname4 = Label(panel_all_checks_1, text=" ")
        fname4.grid(column=4, row=1, ipadx=2, ipady=2)
        #TRUVADA
        fname1 = Label(panel_all_checks_1, text="TAS No. Clients")
        fname1.grid(column=5, row=1, ipadx=2, ipady=2)
        fname2 = Label(panel_all_checks_1, text="TAS Quantity Dispensed")
        fname2.grid(column=6, row=1, ipadx=2, ipady=2)
        fname3 = Label(panel_all_checks_1, text="PMD No. Clients")
        fname3.grid(column=7, row=1, ipadx=2, ipady=2)
        fname4 = Label(panel_all_checks_1, text="PMD Quantity Dispensed")
        fname4.grid(column=8, row=1, ipadx=2, ipady=2)
        fname3 = Label(panel_all_checks_1, text="% PMD No. Clients")
        fname3.grid(column=9, row=1, ipadx=2, ipady=2)
        fname4 = Label(panel_all_checks_1, text="% PMD Quantity Dispensed")
        fname4.grid(column=10, row=1, ipadx=2, ipady=2)
        #----------------PrEP report from TAS---------------------------------------#
        global truvada_checks_label
        def prep_report_TAS():
            global filenames_3
            filenames_3 = filedialog.askopenfilename()
            truvada_checks_label.config(text=filenames_3)
        def run_checks():
            # ---------------ALL CHECKS ------------------------------#
            global access_file_count_1
            access_file_count_1 = 0
            for file in os.listdir():
                name, ext = os.path.splitext(file)
                splitted = name.split(" ")
                if ext == ".mdb":
                    try:
                        # run strip to remove spaces
                        splitted = [s.strip() for s in splitted]
                        from_tuple = "".join(path)
                        to_normal_path_1 = from_tuple.replace("/", "\\")
                        new_name = f"{to_normal_path_1}{'\\'}{name}{ext}"
                        ren = os.renames(file, new_name)

                        conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                                     f"DBQ={new_name}")
                        if new_name:
                            # print(new_name)
                            csv_file_count = +1
                            conn = pyodbc.connect(conn_str1)
                            sql_1 = pd.read_sql_query(
                                "SELECT LastVisitARV.PatientID, LastVisitARV.LastVisitDate, LastVisitARV.ARVCode AS VisitARVCode, LastDispenseARV.LastDispenseDate, LastDispenseARV.ARVCode AS DispenseARVcode, LastVisitARV.VisitType, IIf([LastDispenseDate] Is Not Null And [LastDispenseDate]>=[LastVisitDate],'Yes','No') AS Updated_Pharmacy, IIf([LastDispenseDate]=[LastVisitDate],'Yes','No') AS SameVisitdate, LastStatusDate.StatusDate, LastStatusDate.Status FROM ((SELECT Visits.PatientID, Visits.LastVisitDate, tblVisits.ARVCode, tblVisits.VisitTypeCode AS VisitType FROM (SELECT tblVisits.PatientID, Max(tblVisits.VisitDate) AS LastVisitDate FROM tblVisits GROUP BY tblVisits.PatientID) as Visits INNER JOIN tblVisits ON (Visits.LastVisitDate = tblVisits.VisitDate) AND (Visits.PatientID = tblVisits.PatientID))  AS LastVisitARV LEFT JOIN (SELECT Pharmacy.PatientID, Pharmacy.LastDispenseDate, tblDispenseRecords.ARVCode FROM (SELECT tblDispenseRecords.PatientID, Max(tblDispenseRecords.DispenseDate) AS LastDispenseDate FROM tblDispenseRecords GROUP BY tblDispenseRecords.PatientID) as Pharmacy INNER JOIN tblDispenseRecords ON (Pharmacy.LastDispenseDate = tblDispenseRecords.DispenseDate) AND (Pharmacy.PatientID = tblDispenseRecords.PatientID))  AS LastDispenseARV ON LastVisitARV.PatientID = LastDispenseARV.PatientID) LEFT JOIN (SELECT tblStatus.PatientID, tblStatus.StatusDate, tblStatus.Status FROM (SELECT tblStatus.PatientID, Max(tblStatus.StatusDate) AS MaxOfStatusDate FROM tblStatus GROUP BY tblStatus.PatientID) as LastStatus INNER JOIN tblStatus ON (LastStatus.MaxOfStatusDate = tblStatus.StatusDate) AND (LastStatus.PatientID = tblStatus.PatientID)) as LastStatusDate ON LastVisitARV.PatientID = LastStatusDate.PatientID WHERE (((LastVisitARV.LastVisitDate)>=#01/Jul/2024#))",
                                conn)
                            sql_2_1 = pd.read_sql_query("SELECT * FROM tblConfig", conn)

                            facility_detalis = pd.read_excel("C:\\THPS\\Analyzer\\Facility Code.xlsx")
                            #-----TRUVADA EXPORTS-----------
                            sql_2_2 = pd.read_sql_query("SELECT tblDispenseRecords.PatientID, tblDispenseRecords.ProphylaxisCode, tblDispenseRecords.DispenseDate, tblDispense.Quantity FROM tblDispenseRecords INNER JOIN tblDispense ON tblDispenseRecords.DispenseRecordId = tblDispense.DispenseRecordId WHERE ((tblDispenseRecords.ProphylaxisCode) = 'PrEP') AND (tblDispenseRecords.DispenseDate BETWEEN #9/1/2025# AND #9/23/2025#)", conn)
                            prep_report = pd.read_csv(filenames_3)
                            prep_report = prep_report.rename(columns={'UIC':'PatientID', 'Tarehe ya hudhurio':'DispenseDate'})
                            global concut_new_truvada_exports
                            concut_new_truvada_exports = pd.merge(prep_report, sql_2_2, how='inner', on=['PatientID'])
                            #prep_report['TAS_export_date'] = pd.to_datetime(prep_report['DispenseDate'])
                            #sql_2_2['PMD_Date']
                            print(type(sql_2_2.iloc[1,2]))
                            print(type(prep_report.iloc[1,16]))
                            concut_new_truvada_exports['Difference'] = concut_new_truvada_exports['Idadi ya vidonge vya PrEP alivyopewa'] - concut_new_truvada_exports['Quantity']
                            concut_new_truvada_exports.to_clipboard(index=False)
                            #new_truvada_exports = prep_report[prep_report['UIC']==sql_2_2[sql_2_2['PatientID']]]
                            #print("truvada exports")
                            #print(concut_new_truvada_exports)
                            #-----TRUVADA EXPORTS-----------
                            global new_pandas
                            new_pandas = pd.DataFrame(
                                facility_detalis[facility_detalis['HFR Code'] == sql_2_1.iloc[0, 7]].values)

                            count_num = 0
                            for le_of_data in range(len(sql_1)):
                                last_new = facility_detalis[facility_detalis['HFR Code'] == sql_2_1.iloc[0, 7]].values
                                for new_try in last_new:
                                    new_pandas.loc[count_num] = new_try
                                count_num += 1
                            new_pandas = new_pandas.rename(
                                columns={0: 'Region', 1: 'Districts', 2: 'Facility', 3: 'FacilityID', 4: 'orgUnit'})

                            new_def_1 = pd.concat(
                                [new_pandas[['FacilityID', 'Region', 'Districts', 'Facility', 'orgUnit']], sql_1],
                                axis=1)

                            #----TRUVADA
                            '''global pre_new_pandas
                            pre_new_pandas = pd.DataFrame(
                                prep_report[prep_report['HFR Code'] == sql_2_1.iloc[0, 7]].values)
                            prep_count_num = 0
                            for le_of_data in range(len(sql_1)):
                                last_new = prep_report[prep_report['HFR Code'] == sql_2_1.iloc[0, 7]].values
                                for new_try in last_new:
                                    pre_new_pandas.loc[prep_count_num] = new_try
                                prep_count_num += 1
                            pre_new_pandas = pre_new_pandas.rename(
                                columns={1: 'Region', 2: 'Districts', 3: 'Facility', 4: 'FacilityID', 12: 'UIC',15:'Date', 34:'Quantity'})

                            prep_new_def_1 = pd.concat(
                                [pre_new_pandas[['FacilityID', 'Region', 'Districts', 'Facility', 'UIC', 'Date', 'Quantity']], sql_1],
                                axis=1)'''
                            #----TRUVADA

                            yes_value = new_def_1[new_def_1['Updated_Pharmacy']=='Yes'].groupby('Districts').count().iloc[0, 1]
                            no_value = new_def_1[new_def_1['Updated_Pharmacy']=='No'].groupby('Districts').count().iloc[0, 1]
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=new_def_1.iloc[0, 3])
                            fname3_access_file_count_1.grid(column=0, row=access_file_count_1 + 2, ipadx=2, ipady=2,
                                                            sticky=W)
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=yes_value)
                            fname3_access_file_count_1.grid(column=1, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=no_value)
                            fname3_access_file_count_1.grid(column=2, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            updated_in_percent = (int(yes_value) / int(yes_value + no_value))
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text="{:.1f}".format(updated_in_percent * 100)+"%")
                            fname3_access_file_count_1.grid(column=3, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            tas_no_clients = prep_report[prep_report['HFR Code'] == sql_2_1.iloc[0, 7]].groupby('Jina la Kituo cha Afya').count().iloc[0, 12]
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=tas_no_clients)
                            fname3_access_file_count_1.grid(column=5, row=access_file_count_1 + 2, ipadx=2, ipady=2,
                                                            sticky=W)
                            tas_quanity_dispensed = prep_report[prep_report['HFR Code'] == sql_2_1.iloc[0, 7]].groupby('Jina la Kituo cha Afya').sum().iloc[0, 33]
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=tas_quanity_dispensed)
                            fname3_access_file_count_1.grid(column=6, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            PMD_NO_clients = concut_new_truvada_exports[concut_new_truvada_exports['Difference'] == 0].groupby('Jina la Kituo cha Afya').count().iloc[0, 12]
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=PMD_NO_clients)
                            fname3_access_file_count_1.grid(column=7, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            new_concut_new_truvada_exports = concut_new_truvada_exports[['Jina la Kituo cha Afya', 'Quantity', 'Difference']]
                            PMD_quantity_dispensed = new_concut_new_truvada_exports[new_concut_new_truvada_exports['Difference'] == 0].groupby('Jina la Kituo cha Afya').sum().iloc[0, 0]
                            percent_PMD_quantity_dispensed = (int(PMD_quantity_dispensed) / int(tas_quanity_dispensed))
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text=PMD_quantity_dispensed)
                            fname3_access_file_count_1.grid(column=8, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text="{:.1f}".format(percent_PMD_quantity_dispensed * 100)+"%")
                            fname3_access_file_count_1.grid(column=9, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            percent_PMD_NO_clients = (int(PMD_NO_clients) / int(tas_no_clients))
                            fname3_access_file_count_1 = Label(panel_all_checks_1, text="{:.1f}".format(percent_PMD_NO_clients * 100)+"%")
                            fname3_access_file_count_1.grid(column=10, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                            access_file_count_1 += 1
                            window2.update_idletasks()
                    except Exception as e:
                        res = mb.askquestion('Exit Application', e)
                        if res == 'yes':
                            window2.destroy()
                        else:
                            mb.showinfo('return', 'EXIT!')
        run_checks_butoon = Button(panel_all_checks, text="Run Checks", command=run_checks)
        panel_all_checks.add(run_checks_butoon)
        #hvl_cascade

        truvada_checks_butoon = Button(panel_all_checks, text="Export", command=hvl_cascade)
        panel_all_checks.add(truvada_checks_butoon)
        truvada_checks_upload = Button(panel_all_checks, text="Upload TAS PrEP Report", command=prep_report_TAS)
        panel_all_checks.add(truvada_checks_upload)
        truvada_checks_label = Label(panel_all_checks, fg="blue")
        panel_all_checks.add(truvada_checks_label)
        #---------------ALL CHECKS ------------------------------#
        #----TEXT EDIT WIDGET--------------------------#
        panel_text_edit = PanedWindow(tab3, orient=VERTICAL)
        panel_text_edit.pack()
        text_edit_box = tkinter.Text(panel_text_edit, height=8)
        text_edit_box.pack(padx=10, pady=10, expand=True, fill=tkinter.BOTH)
        panel_text_edit.add(text_edit_box)
        #----TEXT EDIT WIDGET--------------------------#


        #-------TEXT EDIT FUNCTION TO RESULT TABLE-----------------------------#
        global df_from_query
        text_edit_result_table = ttk.Treeview(panel_text_edit)

        global vsb_text_edit
        vsb_text_edit = ttk.Scrollbar(text_edit_result_table, orient="vertical", command=text_edit_result_table.yview)
        vsb_text_edit.pack(side='right', fill='y')
        global hsb_text_edit
        hsb_text_edit = ttk.Scrollbar(text_edit_result_table, orient="horizontal", command=text_edit_result_table.xview)
        hsb_text_edit.pack(side='bottom', fill='x')

        global list_store
        list_store = []




        def text_edit_fun():
            for get_table_rows in text_edit_result_table.get_children():
                text_edit_result_table.delete(get_table_rows)
            # Create vertical scrollbar
            text_edit_result_table.configure(yscrollcommand=vsb_text_edit.set)
            # Create horizontal scrollbar
            text_edit_result_table.configure(xscrollcommand=hsb_text_edit.set)

            global access_file_count
            access_file_count = 0

            for file in os.listdir():
                name, ext = os.path.splitext(file)
                splitted = name.split(" ")
                if ext == ".mdb":
                    try:
                        # run strip to remove spaces
                        splitted = [s.strip() for s in splitted]
                        from_tuple = "".join(path)
                        to_normal_path_1 = from_tuple.replace("/", "\\")
                        new_name = f"{to_normal_path_1}{'\\'}{name}{ext}"
                        ren = os.renames(file, new_name)

                        conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                                     f"DBQ={new_name}")

                        if new_name:
                            # print(new_name)
                            csv_file_count = +1
                            conn = pyodbc.connect(conn_str1)
                            sql = pd.read_sql_query(
                                text_edit_box.get('1.0', tkinter.END),
                                conn)
                            sql_2 = pd.read_sql_query("SELECT * FROM tblConfig",
                                conn)
                            facility_detalis = pd.read_excel("C:\\THPS\\Analyzer\\Facility Code.xlsx")
                            global new_pandas
                            new_pandas = pd.DataFrame(facility_detalis[facility_detalis['HFR Code'] == sql_2.iloc[0, 7]].values)

                            count_num = 0
                            for le_of_data in range(len(sql)):
                                last_new = facility_detalis[facility_detalis['HFR Code'] == sql_2.iloc[0, 7]].values

                                for new_try in last_new:
                                    new_pandas.loc[count_num] = new_try
                                count_num += 1
                            new_pandas = new_pandas.rename(columns={0:'Region',1:'Districts',2:'Facility',3:'FacilityID',4:'orgUnit'})

                            new_def = pd.concat([new_pandas[['FacilityID','Region','Districts','Facility', 'orgUnit']], sql], axis=1)

                            df_from_query = pd.DataFrame(sql)
                            if access_file_count == 0:
                                text_edit_result_table['columns'] = tuple(list(new_def.columns))
                                text_edit_result_table.column("#0", width=0, stretch=NO)
                                text_edit_result_table.heading("#0", text="", anchor=W)

                            for new_data in new_def.fillna(value='').values:
                                text_edit_result_table.insert('', 'end', iid=access_file_count, values=(list(new_data)))
                                access_file_count += 1
                    except Exception as e:
                        res = mb.askquestion('Exit Application', e)
                        if res == 'yes':
                            window2.destroy()
                        else:
                            mb.showinfo('return', 'EXIT!')

            #print(list(df_from_query.columns))
        #-------TEXT EDIT FUNCTION TO RESULT TABLE-----------------------------#
        #-----TEXT EDIT RESULT TABLE------------------#
            #print(type(df_from_query.values))
            global table_Dict
            table_Dict = ''
            global table_headers
            table_headers = []
            global table_row_counter
            table_row_counter = 0
            for headers in list(new_def.columns):
                text_edit_result_table.heading(headers, text=headers)
                text_edit_result_table.column(headers, width="200", anchor="center")
                table_headers.append(headers)
                table_row_counter += 0
                window2.update()
                #text_edit_result_table

        run_butoon = Button(panel_text_edit, text="Run Query", command=text_edit_fun)
        run_butoon.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
        panel_text_edit.add(run_butoon)
        text_edit_result_table.pack()


        def copy_text():
            # get_those_data = pd.DataFrame(text_edit_result_table.get_children())
            # print(get_those_data)
            for new_data in text_edit_result_table.get_children():
                # print(text_edit_result_table.item(new_data)['values'])
                list_store.append(text_edit_result_table.item(new_data)['values'])
                # print(text_edit_result_table)
                # access_file_count += 1
            # pc.copy(list(list_store))
            copy_to_excel = pd.DataFrame(list_store)
            copy_to_excel.columns = table_headers
            copy_to_excel.to_clipboard(index=False)

        copy_button = Button(panel_text_edit, text="Copy", command=copy_text)
        panel_text_edit.add(text_edit_result_table)
        panel_text_edit.add(copy_button)
        #-----TEXT EDIT RESULT TABLE------------------#

        frame_body = Frame(tab1)
        frame_body.pack(fill=BOTH, expand=1)
        p = PanedWindow(frame_body)
        p.pack(padx=5, pady=5, fill=BOTH, expand=1)
        p_bottom = PanedWindow(p)
        p_top_heading = PanedWindow(p)
        p1 = PanedWindow(p, orient=VERTICAL, bg='white')
        #p1.pack(fill=BOTH)
        p2 = PanedWindow(p, orient=VERTICAL, bg='white')
        p3 = PanedWindow(p2, orient=VERTICAL, bg='white')
        #p2.pack(fill=BOTH)
        p.add(p1)
        p.add(p2)
        list_box_main = Listbox(p1, width=50)
        '''
         #sb = Scrollbar(p1, orient=VERTICAL)
        sb.pack(fill=Y)
        sb.config(command=list_box_main.yview)
        list_box_main.configure(yscrollcommand=sb.set)
        #list_box_main.pack()
        '''
        #to be seen later
        #list_box_main.insert(0, 'TX_PVLS')
        #list_box_main.insert(1, 'TX_NEW')
        #list_box_main.insert(2, 'DQA')
        # to be seen later
        #list_box_main.insert(1, 'HTN_Cascade')
        #list_box_main.insert(3, 'TX_CURR')
        #list_box_main.insert(3, 'T_RTT')
        #list_box_main.insert(4, 'TX_ML')
        #list_box_main.insert(5, 'Retention')
        #list_box_main.insert(6, 'CRAG')
        #list_box_main.insert(7, 'Visit')
        #list_box_main.insert(8, 'HTS')
        #list_box_main.insert(9, 'Adherence')
        #list_box_main.insert(10, 'HTS_SELF')
        #list_box_main.insert(11, 'EID')
        #list_box_main.insert(12, 'MMS-TPT')
        #list_box_main.insert(13, 'TPT')
        #list_box_main.insert(14, 'Pharmacy_Update')
        #list_box_main.insert(15, 'TB Cascade')
        #list_box_main.insert(16, 'EAC')
        #list_box_main.insert(17, 'TX_TB')
        #list_box_main.insert(18, 'TB')
        #list_box_main.insert(19, 'WHO Staging')
        #list_box_main.insert(20, 'Appointment')
        #list_box_main.insert(21, 'Biometric')
        # to be seen later
        #list_box_main.insert(2, 'DQA')
        #list_box_main.insert(23, 'CD4_Testing')
        list_box_main.insert(3, 'Supply Chain')
        list_box_main.insert(4, 'Lab_Test_Results')
        list_box_specific = Listbox(p1, width=50, height=500)
        global DispensedDate
        DispensedDate = Calendar(p1, slectmode = 'day', year = int(datetime.datetime.now().strftime("%Y")), month = int(datetime.datetime.now().strftime("%m")), day = int(datetime.datetime.now().strftime("%d")))
        p1.add(DispensedDate)
        def get_date():
            lastDate = DispensedDate.get_date().split('/')
            day = int(lastDate[1])
            month = int(lastDate[0])
            year = 2000+int(lastDate[2])
            date = datetime.datetime(year, month, day,)
            global monthPeriod
            monthPeriod = date.strftime("%d-%b-%Y")
            global myDate
            myDate = date.strftime("%m/%d/%Y")
            #print(myDate)
        def get_date_to():
            lastDate = DispensedDate.get_date().split('/')
            day = int(lastDate[1])
            month = int(lastDate[0])
            year = 2000+int(lastDate[2])
            date = datetime.datetime(year, month, day,)
            global myDate_to
            myDate_to = date.strftime("%m/%d/%Y")
            #print(myDate_to)

        global filPath
        def prevousReport():
            #filenames = filedialog.askdirectory()
            global filenames_2
            filenames_2 = filedialog.askopenfilename()
            filPath.config(text=filenames_2)
            warnings.filterwarnings("ignore", category=UserWarning)
            shutil.copy(filenames_2, 'C:\\THPS\\Analyzer')

        #from_image = PhotoImage(file=r"C:\THPS\Analyzer\Icons8-Ios7-Time-And-Date-Date-From.512.png")
        fromButton = Button(p1, text='from this date', command=get_date)
        p1.add(fromButton)
        #to_image = PhotoImage(file=r"C:\THPS\Analyzer\Icons8-Ios7-Time-And-Date-Date-to.512.png")
        toButton = Button(p1, text='to this date', command=get_date_to)
        p1.add(toButton)
        #p_report = PhotoImage(file=r"C:\THPS\Analyzer\Erix-Subyarko-Medical-Document-Analytics-List-Report-Health.512.png")
        prevReport = Button(p1, text='Upload previous round report', command=prevousReport)
        p1.add(prevReport)
        filPath = Label(p1, fg='blue')
        p1.add(filPath)
        #list_box_specific.pack(pady=10)
        #show_progress = Label(p2, highlightcolor='blue')
        show = Label(p2, fg='green')
        #show.pack()
        #p2.add(show_progress)
        p2.add(show)
        txt = list_box_main.get(ANCHOR)
        if txt == 'TX_PVLS':
            list_box_specific.insert(0, 'TX_PVLS')
            list_box_specific.insert(1, 'TX_NEW')
            list_box_specific.insert(2, 'TX_CURR')
            list_box_specific.insert(3, 'T_RTT')

        note_book_tab_plot = ttk.Notebook(p3)
        table_data_tab = ttk.Frame(note_book_tab_plot)
        plot_data_tab = ttk.Frame(note_book_tab_plot)
        #icon_table = Image.open("C:\\THPS\\Analyzer\\tableIcon.ico").resize((16, 16))
        #icon_table_tk = ImageTk.PhotoImage(icon_table)
        note_book_tab_plot.add(table_data_tab, text="Tabular Data", compound="left")
        note_book_tab_plot.add(plot_data_tab, text="Graph Data")
        note_book_tab_plot.pack(expand=True, fill="both")
        #tempbut = Button(table_data_tab, text='text button')
        #tempbut.pack()
        global grap_window
        grap_window = PanedWindow(plot_data_tab)
        grap_window.pack()

        global  progress_bar
        progress_bar = ttk.Progressbar(p2, mode='determinate', orient=HORIZONTAL, length=200)
        p2.add(progress_bar)
        pathListView = ttk.Treeview(table_data_tab)
        pathListView.pack(padx=5, pady=5, fill=BOTH, expand=1)
        global vsb
        vsb = ttk.Scrollbar(pathListView, orient="vertical", command=pathListView.yview)
        vsb.pack(side='right', fill='y')
        global hsb
        hsb = ttk.Scrollbar(pathListView, orient="horizontal", command=pathListView.xview)
        hsb.pack(side='bottom', fill='x')

        def g_value():
            workbook_upload = xlsxwriter.Workbook('PMD_data.xlsx')
            worksheet_upload = workbook_upload.add_worksheet()
            cell_format = workbook_upload.add_format()
            cell_format.set_text_wrap()
            bgColor = cell_format.set_bg_color('gray')
            cell_format.bold
            cell_format.set_align('center')
            cell_format.set_align('vcenter')
            cell_format.set_border(1)
            cell_format.set_font_size(8)
            lb_bg_color = workbook_upload.add_format()
            lb_bg_color.set_bg_color('#add8e6')
            lb_bg_color.bold
            lb_bg_color.set_text_wrap()
            lb_bg_color.set_align('center')
            lb_bg_color.set_align('vcenter')
            lb_bg_color.set_border(1)
            lb_bg_color.set_font_size(8)
            heading = ('SNU', 'PSNU', 'Facility', 'HFR Code', 'Month', 'Reporting Period', 'TLD  Tabs P/90_Beginning balance ','TLD  Tabs P/90_Dispensed','TLD  Tabs P/90_Expired/Damaged','TLD  Tabs P/90_Issued ','TLD  Tabs P/90_Received','TLD  Tabs P/90_Stock on hand', 'TLD  Tabs P/90_Stock_expiring_in_3months', 'ABC/3TC (600/300)mg Tabs  P/30_Beginning balance ','ABC/3TC (600/300)mg Tabs  P/30_Dispensed','ABC/3TC (600/300)mg Tabs  P/30_Expired/Damaged','ABC/3TC (600/300)mg Tabs  P/30__Issued ','ABC/3TC (600/300)mg Tabs  P/30_Received','ABC/3TC (600/300)mg Tabs  P/30_Stock on hand', 'ABC/3TC (600/300)mg Tabs  P/30_Stock_expiring_in_3months', 'Dolutegravir 50mg Tabs DTG, P/30_Beginning balance ','Dolutegravir 50mg Tabs DTG, P/30_Dispensed','Dolutegravir 50mg Tabs DTG, P/30_Expired/Damaged','Dolutegravir 50mg Tabs DTG, P/30_Issued ','Dolutegravir 50mg Tabs DTG, P/30_Received','Dolutegravir 50mg Tabs DTG, P/30_Stock on hand', 'Dolutegravir 50mg Tabs DTG, P/30_Stock_expiring_in_3months', 'Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Beginning balance ','Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Dispensed','Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Expired/Damaged','Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Issued ','Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Received','Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Stock on hand', 'Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Stock_expiring_in_3months', 'TRUVADA  PrEP TABS P/30_Beginning balance ','TRUVADA  PrEP TABS P/30_Dispensed','TRUVADA  PrEP TABS P/30_Expired/Damaged','TRUVADA  PrEP TABS P/30_Issued ','TRUVADA  PrEP TABS P/30_Received','TRUVADA  PrEP TABS P/30_Stock on hand', 'TRUVADA  PrEP TABS P/30_Stock_expiring_in_3months', 'Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Beginning balance ','Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Dispensed','Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Expired/Damaged','Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Issued ','Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Received','Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Stock on hand', 'Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Stock_expiring_in_3months', 'Isoaniazid 300 mg tbs_Beginning balance ','Isoaniazid 300 mg tbs_Dispensed','TLD  Tabs P/90_Expired/Damaged','Isoaniazid 300 mg tbs_Issued ','Isoaniazid 300 mg tbs_Received','Isoaniazid 300 mg tbs_Stock on hand', 'Isoaniazid 300 mg tbs_Stock_expiring_in_3months', 'Isoniazid 100 mg tbs_Beginning balance ','Isoniazid 100 mg tbs_Dispensed','Isoniazid 100 mg tbs_Expired/Damaged','Isoniazid 100 mg tbs_Issued ','Isoniazid 100 mg tbs_Received','Isoniazid 100 mg tbs_Stock on hand', 'Isoniazid 100 mg tbs_Stock_expiring_in_3months')
            col_count = 0
            #worksheet_upload.write(0, 0, 'muzo')
            for head in heading:
                if col_count <= 5:
                    worksheet_upload.write(0,col_count, head, cell_format)
                elif col_count > 5 and col_count <=12:
                    worksheet_upload.write(0, col_count, head, lb_bg_color)
                elif col_count > 12 and col_count <=19:
                    worksheet_upload.write(0, col_count, head, cell_format)
                elif col_count > 19 and col_count <=26:
                    worksheet_upload.write(0, col_count, head, lb_bg_color)
                elif col_count > 26 and col_count <=33:
                    worksheet_upload.write(0, col_count, head, cell_format)
                elif col_count > 33 and col_count <=40:
                    worksheet_upload.write(0, col_count, head, lb_bg_color)
                elif col_count > 40 and col_count <=47:
                    worksheet_upload.write(0, col_count, head, cell_format)
                elif col_count > 47 and col_count <=54:
                    worksheet_upload.write(0, col_count, head, lb_bg_color)
                elif col_count > 54 and col_count <=61:
                    worksheet_upload.write(0, col_count, head, cell_format)
                col_count +=1

            progress_bar['value'] = 0
            for rowData in pathListView.get_children():
                pathListView.delete(rowData)


            # Create vertical scrollbar
            pathListView.configure(yscrollcommand=vsb.set)
            # Create horizontal scrollbar
            pathListView.configure(xscrollcommand=hsb.set)

            txt = list_box_main.get(ANCHOR)
            if txt == 'TX_PVLS':
                list_box_specific.insert(0, 'TX_PVLS')
                list_box_specific.insert(1, 'TX_NEW')
                list_box_specific.insert(2, 'TX_CURR')
                list_box_specific.insert(3, 'T_RTT')
##-------------------------------------------FETCH AN EXPORT FILE FROM A FOLDER-------------------------------------###

            #wb_excel = openpyxl.load_workbook(
             #   'Data\\THPS_Template_20240422.xlsx')
            #ws = wb_excel['THPS Template']

            global csv_file_count
            csv_file_count = 0
            if txt == 'DQA':
                for file in os.listdir():
                    name, ext = os.path.splitext(file)
                    splitted = name.split(" ")
                    if ext == ".mdb":

                        try:
                            # run strip to remove spaces
                            splitted = [s.strip() for s in splitted]
                            from_tuple = "".join(path)
                            to_normal_path_2 = from_tuple.replace("/", "\\")
                            new_name = f"{to_normal_path_2}{'\\'}{name}{ext}"
                            #print(to_normal_path_2)
                            ren = os.renames(file, new_name)

                            conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                                             f"DBQ={new_name}")

                            if new_name:
                                # print(new_name)
                                csv_file_count =+1
                                conn = pyodbc.connect(conn_str1)
                                sql = pd.read_sql_query(
                                        "SELECT tblDispenseRecords.PatientID, Round(([tblDispenseRecords].[DispenseDate]-[tblDispenseRecords].[DateOfBirth])/365,0) AS Age, tblDispenseRecords.Weight, tblDispenseRecords.DispenseDate, tblDispenseRecords.PharmacyVisitType, tblSetupStockLocations.LocationName AS DispensingArea_Name, tblSetupSupplies.SupplyDescription AS ARVCode_Combination, tblSetupSupplies.TheForm, tblDispense.Quantity, tblDispenseRecords.IsTransit, tblDispenseRecords.IsHepatitis, tblDispenseRecords.ProphylaxisCode, tblDispenseRecords.BiometricsEnrollmentDate, tblDispense.MSDCode FROM ((tblDispenseRecords INNER JOIN (tblDispense INNER JOIN tblSetupSupplies ON tblDispense.MSDCode = tblSetupSupplies.MSDcode) ON tblDispenseRecords.DispenseRecordId = tblDispense.DispenseRecordId) INNER JOIN tblSetupStockLocations ON tblDispenseRecords.DispensingAreaID = tblSetupStockLocations.LocationID) INNER JOIN tblSetupARVFixedDoseCombinations ON tblDispenseRecords.ARVCode = tblSetupARVFixedDoseCombinations.ARVcode WHERE (((tblDispenseRecords.DispenseDate)>=#1/1/2024# And (tblDispenseRecords.DispenseDate)<=#03/31/2024#)) ORDER BY tblDispenseRecords.DispenseDate DESC",
                                        conn)

                                df = pd.DataFrame(sql)
                                print(df['ARVCode_Combination'])
                                df['ARVCode_Combination'].hist()
                                plt.plot()
                                plt.show()
                        except Exception as e:
                            res = mb.askquestion('Exit Application', e)
                            if res == 'yes':
                                window2.destroy()
                            else:
                                    mb.showinfo('return', 'EXIT!')

###--------------------------------------FETCH EXPORT FILE FROM A FOLDER----------------------------------------------#######



##-------------------------------------------FETCH AN EXPORT FILE FROM A FOLDER - SUPPLY CHAIN-------------------------------------###

            #shutil.copy('CC:\\Users\\AMOHAMED1\\Desktop\\THPS\\THPS_Template_20240422.xlsx', 'Data')
            wb_excel = openpyxl.load_workbook(
                'C:\\THPS\\Analyzer\\Upload_PMD_template.xlsx')
            ws = wb_excel['PMD Template']

            #LAB TEST RESULTS
            if txt == 'Lab_Test_Results':
                TX_PVLS.PVLS_Fun(pathListView,TX_CURR_VRL.query, show, list_box_main,path, window2, DispensedDate, filenames_2, progress_bar)
            if txt == 'Supply Chain':

                ###################
                # TABLEVIEW ----SUPPLY CHAIN-----
                pathListView['columns'] = (
                    'Region', 'Council', 'Facility', 'HFR Code', 'Month', 'Reporting period', 'Beginning balance',
                    'Dispensed', 'Damaged',
                    'Issued', 'Received', 'Stock on hand')
                pathListView.column("#0", width=0, stretch=NO)
                pathListView.column("Region", anchor=N, width=80)
                pathListView.column("Council", anchor=N, width=80)
                pathListView.column("HFR Code", anchor=N, width=80)
                pathListView.column("Facility", anchor=N, width=80)
                pathListView.column("Month", anchor=N, width=80)
                pathListView.column("Reporting period", anchor=N, width=80)
                pathListView.column("Beginning balance", anchor=N, width=80)
                pathListView.column("Dispensed", anchor=N, width=80)
                pathListView.column("Damaged", anchor=N, width=80)
                pathListView.column("Issued", anchor=N, width=80)
                pathListView.column("Received", anchor=N, width=80)
                pathListView.column("Stock on hand", anchor=N, width=80)
                pathListView.heading("#0", text="", anchor=W)
                pathListView.heading("Region", text="Region", anchor=W)
                pathListView.heading("Council", text="Council", anchor=W)
                pathListView.heading("HFR Code", text="HFR Code", anchor=W)
                pathListView.heading("Facility", text="Facility", anchor=W)
                pathListView.heading("Month", text="Month", anchor=W)
                pathListView.heading("Reporting period", text="Reporting period", anchor=W)
                pathListView.heading("Beginning balance", text="Beginning balance", anchor=W)
                pathListView.heading("Dispensed", text="Dispensed", anchor=W)
                pathListView.heading("Damaged", text="Damaged", anchor=W)
                pathListView.heading("Issued", text="Issued", anchor=W)
                pathListView.heading("Received", text="Received", anchor=W)
                pathListView.heading("Stock on hand", text="Stock on hand", anchor=W)

                show.config(text=list_box_main.get(ANCHOR))

                #####---Dispenced------###############
                global tld_90
                tld_90 = 0
                global tld_30
                tld_30 = 0
                global Dolutegravir_1_tbs
                Dolutegravir_1_tbs = 0
                global Dolutegravir_2_tabs
                Dolutegravir_2_tabs = 0
                global filr_export_counts
                filr_export_counts = 0
                global truvada
                truvada = 0
                global abc_3tc_1
                abc_3tc_1 = 0
                global abc_3tc_2
                abc_3tc_2 = 0
                global isonized_300
                isonized_300 = 0
                global isonized_100
                isonized_100 = 0
                #####---Dispenced------###############
                #####---Ledger------###############
                global tld_90_0
                tld_90_0 = 0
                global tld_30_0
                tld_30_0 = 0
                global Dolutegravir_1_tbs_0
                Dolutegravir_1_tbs_0 = 0
                global Dolutegravir_2_tabs_0
                Dolutegravir_2_tabs_0 = 0
                global filr_export_counts_0
                filr_export_counts_0 = 0
                global truvada_0
                truvada_0 = 0
                global abc_3tc_1_0
                abc_3tc_1_0 = 0
                global abc_3tc_2_0
                abc_3tc_2_0 = 0
                global isonized_300_0
                isonized_300_0 = 0
                global isonized_100_0
                isonized_100_0 = 0
                #####---Ledger------###############
                #####---Inventory------###############
                global tld_90_2
                tld_90_2 = 0
                global tld_30_2
                tld_30_2 = 0
                global Dolutegravir_1_tbs_2
                Dolutegravir_1_tbs_2 = 0
                global Dolutegravir__tabs_2
                Dolutegravir_2_tabs_2 = 0
                global filr_export_counts_2
                filr_export_counts_2 = 0
                global truvada_2
                truvada_2 = 0
                global abc_3tc_1_2
                abc_3tc_1_2 = 0
                global abc_3tc_2_2
                abc_3tc_2_2 = 0
                global isonized_300_2
                isonized_300_2 = 0
                global isonized_100_2
                isonized_100_2 = 0
                #####---Inventory------###############
                #####---STOCK------###############
                global tld_90_2_stk
                tld_90_2_stk = 0
                global tld_30_2_stk
                tld_30_2_stk = 0
                global Dolutegravir_1_tbs_2_stk
                Dolutegravir_1_tbs_2_stk = 0
                global Dolutegravir__tabs_2_stk
                Dolutegravir__tabs_2_stk = 0
                global filr_export_counts_2_stk
                filr_export_counts_2_stk = 0
                global truvada_2_stk
                truvada_2_stk = 0
                global abc_3tc_1_2_stk
                abc_3tc_1_2_stk = 0
                global abc_3tc_2_2_stk
                abc_3tc_2_2_stk = 0
                global isonized_300_2_stk
                isonized_300_2_stk = 0
                global isonized_100_2_stk
                isonized_100_2_stk = 0
                #####---STCK------###############
                #####---STOCK EXPIRED------###############
                global tld_90_2_stk_exp
                tld_90_2_stk_exp = 0
                global tld_30_2_stk_exp
                tld_30_2_stk_exp = 0
                global Dolutegravir_1_tbs_2_stk_exp
                Dolutegravir_1_tbs_2_stk_exp = 0
                global Dolutegravir__tabs_2_stk_exp
                Dolutegravir__tabs_2_stk_exp = 0
                global filr_export_counts_2_stk_exp_exp
                filr_export_counts_2_stk_exp = 0
                global truvada_2_stk_exp
                truvada_2_stk_exp = 0
                global abc_3tc_1_2_stk_exp
                abc_3tc_1_2_stk_exp = 0
                global abc_3tc_2_2_stk_exp
                abc_3tc_2_2_stk_exp = 0
                global isonized_300_2_stk_exp
                isonized_300_2_stk_exp = 0
                global isonized_100_2_stk_exp
                isonized_100_2_stk_exp = 0
                #####---STCK EXPIRED------###############
                global region
                region = ' '
                global council
                council = ' '
                global facility
                facility = ' '
                global Damaged
                Damaged = 0
                global issued
                issued = 0
                global received
                received = 0

                global  Damaged_2
                Damaged_2 = 0
                global issused_2
                issued_2 = 0
                global reversed_2
                received_2 = 0
                global Damaged_3
                Damaged_3 = 0
                global issued_3
                issued_3 = 0
                global received_3
                received_3 = 0
                global Damaged_4
                Damaged_4 = 0
                global issued_4
                issued_4 = 0
                global received_4
                received_4 = 0
                global Damaged_5
                Damaged_5 = 0
                global issued_5
                issued_5 = 0
                global received_5
                received_5 = 0
                global Damaged_6
                Damaged_6 = 0
                global issued_6
                issued_6 = 0
                global received_6
                received_6 = 0
                global Damaged_7
                Damaged_7 = 0
                global issued_7
                issued_7 = 0
                global received_7
                received_7 = 0
                global Damaged_8
                Damaged_8 = 0
                global issued_8
                issued_8 = 0
                global received_8
                received_8 = 0
                global Damaged_9
                Damaged_9 = 0
                global issued_9
                issued_9 = 0
                global received_9
                received_9 = 0
                global disp
                disp = 0
                global HFRCode
                HFRCode = 0
                ###################
                for file in os.listdir():
                    name, ext = os.path.splitext(file)
                    splitted = name.split(" ")
                    filr_export_counts += 1
                    if ext == ".mdb":

                        try:
                            # run strip to remove spaces
                            splitted = [s.strip() for s in splitted]
                            from_tuple = "".join(path)
                            to_normal_path = from_tuple.replace("/", "\\")
                            new_name = f"{to_normal_path}{'\\'}{name}{ext}"
                            #print(to_normal_path)
                            ren = os.renames(file, new_name)

                            conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                                             f"DBQ={new_name}")

                            if new_name:
                                ###################
                                tld_90 = 0
                                tld_30 = 0
                                Dolutegravir_1_tbs = 0
                                Dolutegravir_2_tabs = 0
                                filr_export_counts = 0
                                truvada = 0
                                abc_3tc_1 = 0
                                abc_3tc_2 = 0
                                isonized_300 = 0
                                isonized_100 = 0
                                ##############-----------
                                tld_90_2 = 0
                                tld_30_2 = 0
                                Dolutegravir_1_tbs_2 = 0
                                Dolutegravir_2_tabs_2 = 0
                                filr_export_counts_2 = 0
                                truvada_2 = 0
                                abc_3tc_1_2 = 0
                                abc_3tc_2_2 = 0
                                isonized_300_2 = 0
                                isonized_100_2 = 0
                                ##############-----------
                                tld_90_0 = 0
                                tld_30_0 = 0
                                Dolutegravir_1_tbs_0 = 0
                                Dolutegravir_2_tabs_0 = 0
                                filr_export_counts_0 = 0
                                truvada_0 = 0
                                abc_3tc_1_0 = 0
                                abc_3tc_2_0 = 0
                                isonized_300_0 = 0
                                isonized_100_0 = 0
                                Damaged = 0
                                issued = 0
                                received = 0
                                Damaged_2 = 0
                                issued_2 = 0
                                received_2 = 0
                                Damaged_3 = 0
                                issued_3 = 0
                                received_3 = 0
                                Damaged_4 = 0
                                issued_4 = 0
                                received_4 = 0
                                Damaged_5 = 0
                                issued_5 = 0
                                received_5 = 0
                                Damaged_6 = 0
                                issued_6 = 0
                                received_6 = 0
                                Damaged_7 = 0
                                issued_7 = 0
                                received_7 = 0
                                Damaged_8 = 0
                                issued_8 = 0
                                received_8 = 0
                                Damaged_9 = 0
                                issued_9 = 0
                                received_9 = 0
                                HFRCode = 0
                                #STOCK
                                tld_90_2_stk = 0
                                tld_30_2_stk = 0
                                Dolutegravir_1_tbs_2_stk = 0
                                Dolutegravir__tabs_2_stk = 0
                                filr_export_counts_2_stk = 0
                                truvada_2_stk = 0
                                abc_3tc_1_2_stk = 0
                                abc_3tc_2_2_stk = 0
                                isonized_300_2_stk = 0
                                isonized_100_2_stk = 0
                                #STOCK EXPIRED
                                tld_90_2_stk_exp = 0
                                tld_30_2_stk_exp = 0
                                Dolutegravir_1_tbs_2_stk_exp = 0
                                Dolutegravir__tabs_2_stk_exp = 0
                                filr_export_counts_2_stk_exp = 0
                                truvada_2_stk_exp = 0
                                abc_3tc_1_2_stk_exp = 0
                                abc_3tc_2_2_stk_exp = 0
                                isonized_300_2_stk_exp = 0
                                isonized_100_2_stk_exp = 0
                                # print(new_name)
                                csv_file_count +=1
                                conn = pyodbc.connect(conn_str1)
                                #print(myDate)

                                cur_1 = conn.cursor()
                                cur_1.execute("SELECT * FROM tblConfig")
                                df = pd.read_excel(filenames_2, "THPS")

                                print(df['HFR Code'][0])

                                for row in cur_1.fetchall():
                                    disp = 0
                                    Beginning_balance_1 = f"{'TLD  Tabs P/90_Stock on hand'}"
                                    Beginning_balance_2 = f"{'ABC/3TC (600/300)mg Tabs  P/30_Stock on hand '}"
                                    Beginning_balance_3 = f"{'Dolutegravir 50mg Tabs DTG, P/30_Stock on hand '}"
                                    Beginning_balance_4 = f"{'Dolutegravir 10mg Dispersible Tablets (90TB) DTG10_Stock on hand'}"

                                    Beginning_balance_5 = f"{'TRUVADA  PrEP TABS P/30_Stock on hand'}"
                                    Beginning_balance_6 = f"{'Abacavir/Lamivudine (ABC/3TC) 120/60 mg  P/60_Stock on hand '}"

                                    # ----------------------------------------------------------------------------------------PWANI----------------------------------------------------------------------------------------
                                    if row[4] == "TZ.ET.PW":
                                        if row[5] == "TZ.ET.PW.KH":
                                            if row[7] == "108444-1":
                                                #disp += 1
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Kongowe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104713-3":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Medewell Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108453-2":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Misugusugu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104993-1":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Miswe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105080-6":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Mkoani Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106001-1":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Mwendapole Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107942-5":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Tumbi Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108459-9":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Vikawe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108270-0":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Visiga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108271-8":
                                                region = 'Pwani'
                                                council = 'Kibaha TC'
                                                facility = 'Visiga Seminary  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.ET.PW.KH":
                                            if row[7] == "100391-2":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Boko mnemela  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100983-6":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Disunyara  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101044-6":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Dutumi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101267-3":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Gumba  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "113938-5":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Kibaha DC DH'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102790-3":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Kikongo  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108445-8":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Kwala  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103967-6":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Mkagindu  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108260-1":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Vikuge  Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105189-5":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Mlandizi Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107186-9":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Ruvu Station Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107530-8":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'Soga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107591-0":
                                                region = 'Pwani'
                                                council = 'Kibaha DC'
                                                facility = 'St. Getrude Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.ET.PW.KS":
                                            if row[7] == "100873-9":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Chole Dispensary (Kisarawe DC)'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101385-3":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Homboza Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103079-0":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Kisarawe District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104237-3":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Maneromango Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104371-0":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Masaki Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104380-1":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Masanganya Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105431-1":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Msanga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106047-4":
                                                region = 'Pwani'
                                                council = 'Kisarawe DC'
                                                facility = 'Mzenga Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.ET.PW.RF":
                                            if row[7] == "101136-0":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Faraja Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101700-3":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Ikwiriri Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101701-1":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Ikwiriri Mission Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105266-1":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Mohoro Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106731-3":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Nyaminywili Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106752-9":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Nyamwage Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108211-4":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Utete Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100571-9":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Bungu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102076-7":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Jaribu Mpakani Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102607-9":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Kibiti Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102769-7":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Kikale Dispesary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "113869-2":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Kinyanya Dispesary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104323-1":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Mariam Consolatha Dispesary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104685-3":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Mbwera Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104697-8":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Mchukwi Mission Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106734-7":
                                                region = 'Pwani'
                                                council = 'Kibiti DC'
                                                facility = 'Nyamisati Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TTZ.ET.PW.RF":
                                            if row[7] == "102839-8":
                                                region = 'Pwani'
                                                council = 'Rufiji DC'
                                                facility = 'Kilimani Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.ET.PW.BA":
                                            if row[7] == "100221-1":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Bagamoyo Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101157-6":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Fukayosi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102545-1":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Kerege Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103041-0":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Kiromo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104146-6":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Makurunge Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104301-7":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Mapinga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108388-0":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Yombo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108417-7":
                                                region = 'Pwani'
                                                council = 'Bagamoyo DC'
                                                facility = 'Zinga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100706-1":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Chalinze Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102601-2":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Kibindu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103224-2":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Kiwangwa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103389-3":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Kwaruhombo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103643-3":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Lugoba Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104471-8":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Matipwili Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104486-6":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Matuli Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104686-1":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Mbwewe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108452-4":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Milo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104955-0":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Miono Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105443-6":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Msata Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105483-2":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Msoga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107720-5":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Talawanda Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108502-6":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Ubena Zomozi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108252-8":
                                                region = 'Pwani'
                                                council = 'Chalinze DC'
                                                facility = 'Vigwaza Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.ET.PW.MU":
                                            if row[7] == "105898-1":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Mwanambaya Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106492-2":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Njia Nne Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100171-8":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Arafa-Kiparang\'anda Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101852-2":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Irene Kilimahewa Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111079-0":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Kisemvule Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103107-9":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Kisiju Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103912-2":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Magawa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111493-3":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Mfurumwambao Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105047-5":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Mkamba Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105143-2":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Mkuranga District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103109-5":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Nyota ya Bahari Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107586-0":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'St. Francis Xavier Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107642-1":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'St. Vicent Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108239-5":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Uzima Mission Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108258-5":
                                                region = 'Pwani'
                                                council = 'Mkuranga DC'
                                                facility = 'Vikindu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.ET.PW.MF":
                                            if row[7] == "100290-6":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Baleni Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100769-9":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Chemchem Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100889-5":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Chunguruma Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103045-1":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Kirongwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103875-1":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Mafia District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108204-9":
                                                region = 'Pwani'
                                                council = 'Mafia DC'
                                                facility = 'Utende Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]

                                # ------------------------------------------------------------------------------------------------END PWANI----------------------------------------------------------------------------------------------------------#
                                    if row[4] == "TZ.WT.KM":
                                        if row[5] == "TZ.WT.KM.BW":
                                            if row[7] == "101356-4":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Heri Mission Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102074-2":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Janda Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105237-2":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Mnanila Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110232-6":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Mugera Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105677-9":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Mulera Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108759-2":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Munzeze Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105742-1":
                                                region = 'Kigoma'
                                                council = 'Buhigwe DC'
                                                facility = 'Muyama Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.WT.KM.KK":
                                            if row[7] == "101281-4":
                                                region = 'Kigoma'
                                                council = 'Kakonko DC'
                                                facility = 'Gwanumpu Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102140-1":
                                                region = 'Kigoma'
                                                council = 'Kakonko DC'
                                                facility = 'Kabingo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102211-0":
                                                region = 'Kigoma'
                                                council = 'Kakonko DC'
                                                facility = 'Kakonko Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102396-9":
                                                region = 'Kigoma'
                                                council = 'Kakonko DC'
                                                facility = 'Kasanda Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106797-4":
                                                region = 'Kigoma'
                                                council = 'Kakonko DC'
                                                facility = 'Nyanzige Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.WT.KM.KS":
                                            if row[7] == "100195-7":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Asante Nyerere Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100434-0":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Bugaga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102163-3":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Kagera Nkanda Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102689-7":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Kigadye Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108754-3":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Kimwanya Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104100-3":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Makerere Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108748-5":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Mvugwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106680-2":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Nyakitonto Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106809-7":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Nyarugusu Refugee Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106841-0":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Nyenge Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107164-6":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Rungwe Mpya Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107170-3":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Rusesa Healtth Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107447-5":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Shunga Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107837-7":
                                                region = 'Kigoma'
                                                council = 'Kasulu DC'
                                                facility = 'Tiytye Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101358-0":
                                                region = 'Kigoma'
                                                council = 'Kasulu TC'
                                                facility = 'Heru Juu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102132-8":
                                                region = 'Kigoma'
                                                council = 'Kasulu TC'
                                                facility = 'Kabanga Mission Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102453-8":
                                                region = 'Kigoma'
                                                council = 'Kasulu TC'
                                                facility = 'Kasulu Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102694-7":
                                                region = 'Kigoma'
                                                council = 'Kasulu TC'
                                                facility = 'Kiganamo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105708-2":
                                                region = 'Kigoma'
                                                council = 'Kasulu TC'
                                                facility = 'Murufiti Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.WT.KM.KD":
                                            if row[7] == "100616-2":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Busunzu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102167-4":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Kagezi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102618-6":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Kibondo Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102687-1":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Kifura Health center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103145-9":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Kitahana Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103335-6":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Kumuhasha Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103815-7":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Mabamba Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111785-2":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Nduta Refugee Camp'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103041-0":
                                                region = 'Kigoma'
                                                council = 'Kibondo DC'
                                                facility = 'Mabamba Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.WT.KM.KG":
                                            if row[7] == "100377-1":
                                                region = 'Kigoma'
                                                council = 'Kigoma DC'
                                                facility = 'Bitale Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104492-4":
                                                region = 'Kigoma'
                                                council = 'Kigoma DC'
                                                facility = 'Mtyazo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105882-5":
                                                region = 'Kigoma'
                                                council = 'Kigoma DC'
                                                facility = 'Mwamgongo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105910-4":
                                                region = 'Kigoma'
                                                council = 'Kigoma DC'
                                                facility = 'Mwandiga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107476-4":
                                                region = 'Kigoma'
                                                council = 'Kigoma DC'
                                                facility = 'Simbo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100310-2":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Bangwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100318-5":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                                facility = 'Baptist DDH'
                                            elif row[7] == "100469-6":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Buhanda Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101270-7":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Gungu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110120-3":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Kigoma Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108713-9":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Kigoma Reginal Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105503-7":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Msufini Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107173-7":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Rusimbi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108046-4":
                                                region = 'Kigoma'
                                                council = 'Kigoma Ujiji MC'
                                                facility = 'Ujiji Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.WT.KM.UV":
                                            if row[7] == "100332-6":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Basanza Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100479-5":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Buhingu Mgambo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100695-6":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Chagu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101703-7":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Ilagara Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102241-7":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Kalenge Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102267-2":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Kalya Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102523-8":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Kazuramimba Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104158-1":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Malagarasi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105543-3":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Mtego wa noti Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105834-6":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Mwakizega Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106449-2":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Nguruka  Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107461-6":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Sigunga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107679-3":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Sunuka Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108224-7":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Uvinza Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "120363-7":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Uvinza District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108225-4":
                                                region = 'Kigoma'
                                                council = 'Uvinza'
                                                facility = 'Uvinza Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                # ----------------------------------------------------------------------------------------SHINYANGA----------------------------------------------------------------------------------------
                                    if row[4] == "TZ.WT.SY":
                                        if row[5] == "TZ.WT.SY.KA":
                                            if row[7] == "101866-2":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Isagehe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102041-1":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Iyenze Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102172-4":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Kagongwa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102181-5":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Kahama Ditrict Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102807-5":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Kilago Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102922-2":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Kinaga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111361-2":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Mwendakulima Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106022-7":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Mwime Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110123-7":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Ngogwa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106713-1":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Nyambula Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107342-8":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Seeke Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108427-6":
                                                region = 'Shinyanga'
                                                council = 'Kahama TC'
                                                facility = 'Zongomela Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100446-4":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Bugarama Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100536-2":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Bulige Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100587-5":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Busangi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100762-4":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Chela Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101869-6":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Isaka Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102073-4":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Jana Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107887-2":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Kakola Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102434-8":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Kashishi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103722-5":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Lunguya Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110028-8":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Mwalugulu Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "112136-7":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Mwanase Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106364-3":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Ngaya Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106607-5":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Ntobo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106619-0":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Nundu Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107349-3":
                                                region = 'Shinyanga'
                                                council = 'Msalala DC'
                                                facility = 'Segese Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100512-3":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Bukomela Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100548-7":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Bulungwa Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100594-1":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Busenda Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100718-6":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Chambo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101469-5":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Idahima Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101599-9":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Igwamanoni Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102924-8":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Kinamapula Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103136-8":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Kisuke Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104293-6":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Mapamba Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105395-8":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Mpunze Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110031-2":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Mwabomba Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106590-3":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Nsunga Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106685-1":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Nyalwelwe Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "110026-2":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Nyankende Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111083-2":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Sabasabini Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107987-0":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Ubagwe Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108063-9":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Ukune Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108080-3":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Ulowa Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108173-6":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Ushetu Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108231-2":
                                                region = 'Shinyanga'
                                                council = 'Ushetu DC'
                                                facility = 'Uyogo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.WT.SY.KU":
                                            if row[7] == "109245-1":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Badi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100424-1":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Bubiki Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100441-5":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Buganika Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100532-1":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Bulekela Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "100561-0":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Bunambiyu Heath Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "111779-5":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Dr. Jakaya Kikwete Ditrict Hospital'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101488-5":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Idukilo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "101983-5":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Itilima Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "102861-2":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Kiloleli Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103099-8":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Kishapu Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103444-6":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Lagana Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "103906-4":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Maganzo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "104956-8":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Mipa Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105805-6":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Mwadui Williamson Hospital'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "105868-4":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Mwamashele Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106303-1":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Negezi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106303-1":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Negezi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106467-4":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Nhobola Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "106818-8":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Nyasamba Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107352-7":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Sekebugoro Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107525-8":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Somagedi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "107547-2":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'SSongwa Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            elif row[7] == "108003-5":
                                                region = 'Shinyanga'
                                                council = 'Kishapu DC'
                                                facility = 'Uchunga Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        elif row[5] == "TZ.WT.SY.SH":
                                            if row[7] == "100455-5":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Bugisi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101623-7":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Ihugi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103790-2":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Lyabukande Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105833-8":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Mwakitolyo Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105843-7":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Mwalukwa Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105864-3":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Mwamanyunda Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106479-9":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Nindo Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107250-3":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Salawe Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107270-1":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Samuye Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107416-0":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Shilabela Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107523-3":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Solwa Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107827-8":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'STinde Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "108164-5":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Usanda Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100711-1":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Chamaguha Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100774-9":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Chibe Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101430-7":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Ibadakuli Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102281-3":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Kambarage Health Center'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103256-4":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Kizumbi Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103280-4":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Kolandoto DDH'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105980-7":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Mwawaza Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106395-7":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Ngokolo RC Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106896-4":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Shinyanga Dispensary'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107423-6":
                                                region = 'Shinyanga'
                                                council = 'Shinyanga DC'
                                                facility = 'Shinyanga Regional Ref Hospital'
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                    # ----------------------------------------------------------------------------------------END SHINYANGA----------------------------------------------------------------------------------------
                                    # ----------------------------------------------------------------------------------------TANGA----------------------------------------------------------------------------------------
                                    if row[4] == "TZ.NT.TN":
                                        if row[5] == "TZ.NT.TN.LS":
                                            if row[7] == "100556-0":
                                                region = 'Tanga'
                                                council = 'Bumbuli DC'
                                                facility = 'Bumbuli Mission Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104796-8":
                                                region = 'Tanga'
                                                council = 'Bumbuli DC'
                                                facility = 'Mgwashi Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105390-9":
                                                region = 'Tanga'
                                                council = 'Bumbuli DC'
                                                facility = 'Mponde Mvuga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107550-6":
                                                region = 'Tanga'
                                                council = 'Bumbuli DC'
                                                facility = 'Soni Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107731-2":
                                                region = 'Tanga'
                                                council = 'Bumbuli DC'
                                                facility = 'Tamota Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102319-1":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Kangagai Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103358-8":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Kwai Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103756-3":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Lushoto Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104178-9":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Malindi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104272-0":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Manolo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105183-8":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Mlalo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105211-7":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Mlola Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105240-6":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Mnazi Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105247-1":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Mng\'aro Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107668-6":
                                                region = 'Tanga'
                                                council = 'Lushoto DC'
                                                facility = 'Sunga Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.HD":
                                            if row[7] == "102144-3":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Kabuku Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102321-7":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Kang\'ata Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105060-8":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Mkata Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107346-9":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Segera Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103374-5":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'St. Francis Kwamkono Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "113572-2":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Chanika Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101313-5":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Handenni District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102656-6":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Kideleko Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104978-2":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Misima Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105414-7":
                                                region = 'Tanga'
                                                council = 'Handeni DC'
                                                facility = 'Msaje Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.KI":
                                            if row[7] == "100287-2":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Balang\'a Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100723-6":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Chamtui Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102605-3":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kibirashi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102797-8":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kikunde Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102852-1":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kilindi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102853-9":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kilindi Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103396-8":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kwediboma Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103403-2":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kwekivu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103417-2":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Kwinji Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105449-3":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Msente Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105509-4":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Mswaki Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106302-3":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Negero Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106950-9":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Pagwi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107542-3":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Songwe Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107952-4":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Tunguli Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "108290-8":
                                                region = 'Tanga'
                                                council = 'Kilindi DC'
                                                facility = 'Vyadigwa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.KO":
                                            if row[7] == "100572-7":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Bungu Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101300-2":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Hale Sisi Kwa Sisi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103975-9":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Magoma Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104529-3":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Mazinde Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105280-2":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Mombo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "109264-2":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Korogwe District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104048-4":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Majengo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104784-4":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'Mgombezi Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107603-3":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'St. Joseph Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107625-6":
                                                region = 'Tanga'
                                                council = 'Korogwe DC'
                                                facility = 'St. Raphael Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.MK":
                                            if row[7] == "100946-3":
                                                region = 'Tanga'
                                                council = 'Mkinga DC'
                                                facility = 'Daluni Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104309-0":
                                                region = 'Tanga'
                                                council = 'Mkinga DC'
                                                facility = 'Maramba Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105024-4":
                                                region = 'Tanga'
                                                council = 'Mkinga DC'
                                                facility = 'Mjesani Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105074-9":
                                                region = 'Tanga'
                                                council = 'Mkinga DC'
                                                facility = 'Mkinaga Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.MH":
                                            if row[7] == "100107-2":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Amani Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100549-5":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Bulwa Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102660-8":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Kididima Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102719-2":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Kigombe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103354-7":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Kwafungo Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103966-8":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Magila Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104983-2":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Misozwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105056-6":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Mkanyageni Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105158-0":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Mkuzi Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105568-0":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Mtindiro Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105648-0":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Muheza Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106545-7":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Nkumba Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107028-3":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Potwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107531-6":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Songa Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107865-8":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Tongwe Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107999-5":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Ibwari Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "108419-3":
                                                region = 'Tanga'
                                                council = 'Muheza DC'
                                                facility = 'Zirai Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.PA":
                                            if row[7] == "100601-4":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Bushiri Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102730-9":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Kiguru Simba Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102896-8":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Kimang\'a Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103017-0":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Kipumbwi Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105040-0":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Mkalamo Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106008-6":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Mwera Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106967-3":
                                                region = 'Tanga'
                                                council = 'Pangani DC'
                                                facility = 'Pangani District Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                        if row[5] == "TZ.NT.TN.TN":
                                            if row[7] == "100966-1":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Depot Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "101032-1":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Duga Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102322-5":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Kange Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "102568-3":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Kibafuta Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103031-1":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Kirare Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103135-0":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Kisosora Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103825-6":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Mabokweni Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "103884-3":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Mafuriko Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104130-0":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Makorora Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104365-2":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Marungu Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104415-5":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Masiwani Shamba Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "104897-4":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Mikanjuni Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "105829-6":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Mwakidila Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106339-5":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Ngamiani Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106450-0":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Nguvumali Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "106961-6":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Pande Dispensary'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107025-9":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Pongwe Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107225-5":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Safi Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107744-5":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Tanga Central Other Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "100405-0":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Tanga Regional Referral Hospital'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                            if row[7] == "107912-8":
                                                region = 'Tanga'
                                                council = 'Tanga CC'
                                                facility = 'Tumaini Health Center'
                                                HFRCode = row[7]
                                                for w in df['HFR Code']:
                                                    disp += 1
                                                    if row[7] == w:
                                                        tld_90_2 = df[Beginning_balance_1][disp-1]
                                                        Dolutegravir_1_tbs_2 = df[Beginning_balance_3][disp-1]
                                                        Dolutegravir_2_tabs_2 = df[Beginning_balance_4][disp-1]
                                                        truvada_2 = df[Beginning_balance_5][disp-1]
                                                        abc_3tc_1_2 = df[Beginning_balance_2][disp-1]
                                                        abc_3tc_2_2 = df[Beginning_balance_6][disp-1]
                                # ----------------------------------------------------------------------------------------END TANGA----------------------------------------------------------------------------------------

                                cur_0 = conn.cursor()
                                global dateRange
                                dateRange = ' '
                                d = '#11/1/2023#'
                                if myDate[3:5] == '01':
                                    dateRange = myDate[3:5] + 'st'
                                elif myDate[3:5] == '02':
                                    dateRange = myDate[3:5] + 'nd'
                                elif myDate[3:5] == '31':
                                    dateRange = myDate[3:5] + 'st'
                                else:
                                    dateRange = myDate[3:5] + 'th'
                                global dateRange_2
                                dateRange_2 = ' '
                                d = '#11/1/2023#'
                                if myDate_to[3:5] == '01':
                                    dateRange_2 = myDate_to[3:5] + 'st'
                                elif myDate[3:5] == '02':
                                    dateRange_2 = myDate_to[3:5] + 'nd'
                                elif myDate[3:5] == '31':
                                    dateRange_2 = myDate_to[3:5] + 'st'
                                else:
                                    dateRange_2 = myDate_to[3:5] + 'th'

                                ld = '#'+myDate+'#'
                                ld_to = '#'+myDate_to+'#'
                                cur_0.execute("SELECT tblLedger.LedgerDate, tblLedger.LedgerEntryTypeCode AS EntryCode, switch(EntryCode = 'DAM', 'Damaged', EntryCode = 'GOF', 'Transferred to other (unrelated) facility', EntryCode = 'ISR', 'Received from other store/disp area in this facility', EntryCode = 'IST', 'Issued to other store/disp. area in this facility', EntryCode = 'LOS', 'Lost', EntryCode = 'MSD', 'Received from MSD', EntryCode = 'PHO', 'Phased Out', EntryCode = 'RFE', 'Received from other (unrelated) facility', EntryCode = 'ROS', 'Procured from other supplier', EntryCode = 'RRN', 'Received from non-ordering satellite facility', EntryCode = 'RTRN', 'Transferred to non-ordering satellite facility') AS EntryCodeDisc, tblLedger.Quantity, tblSetupSupplies.SupplyDescription, tblSetupSupplies.TheForm FROM tblLedger INNER JOIN tblSetupSupplies ON tblLedger.MSDCode = tblSetupSupplies.MSDcode WHERE tblLedger.LedgerDate BETWEEN "+ld+" AND "+ld_to)
                                for row_0 in cur_0.fetchall():
                                    TLD_Tabs_p_90_D = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T90'}"
                                    TLD_Tabs_p_30_D = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T30'}"
                                    Dolutegravir_1_D = f"{'Dolutegravir'}"
                                    Dolutegravir_2_D = f"{'Dispersible'}{' '}{'Tablet'}{'10'}{' '}{'Mg'}"
                                    #Truvada_3_D = f"{'300'}{'/'}{'300mg'}{' '}{'Tablets'}"
                                    #Truvada_4_D = f"{'75'}{'/'}{'150mg'}{' '}{'Tablets'}"
                                    Truvada_D = f"{'TDF'}{'/'}{'FTC'}{' '}{'PrEP'}"
                                    Truvada_2_D = f"{'TDF'}{'/'}{'FTC'}"
                                    ABC_3TC_1_D = f"{'FDC'}{' '}{'Tablet'}{' '}{'600mg'}{'/'}{'300mg'}"
                                    ABC_3TC_2_D = f"{'FDC'}{' '}{'Tablet'}{' '}{'120mg'}{'/'}{'60mg'}"
                                    ISONIZED_300_D = f"{'Tablet'}{' '}{'300mg'}"
                                    ISONIZED_100_D = f"{'Tablet'}{' '}{'100mg'}"
                                    DAM = 'Damaged'
                                    GOF = 'Transferred to other (unrelated) facility'
                                    ISR = 'Received from other store/disp area in this facility'
                                    IST = 'Issued to other store/disp. area in this facility'
                                    LOST = 'Lost'
                                    MSD = 'Received from MSD'
                                    PHO = 'Phased Out'
                                    RFE = 'Received from other (unrelated) facility'
                                    ROS = 'Procured from other supplier'
                                    RRN = 'Received from non-ordering satellite facility'
                                    TRN = 'Transferred to non-ordering satellite facility'

                                    if row_0[4] == TLD_Tabs_p_90_D:
                                        #tld_90_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued += row_0[3]
                                        if row_0[1] == "ISR":
                                            received += row_0[3]
                                        if row_0[1] == "IST":
                                            issued += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged += row_0[3]
                                        if row_0[1] == "MSD":
                                            received += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged += row_0[3]
                                        if row_0[1] == "RFE":
                                            received += row_0[3]
                                        if row_0[1] == "ROS":
                                            received += row_0[3]
                                        if row_0[1] == "RRN":
                                            received += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued += row_0[3]
                                    elif row_0[4] == TLD_Tabs_p_30_D:
                                        #tld_30_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued += row_0[3]
                                        if row_0[1] == "ISR":
                                            received += row_0[3]
                                        if row_0[1] == "IST":
                                            issued += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged += row_0[3]
                                        if row_0[1] == "MSD":
                                            received += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged += row_0[3]
                                        if row_0[1] == "RFE":
                                            received += row_0[3]
                                        if row_0[1] == "ROS":
                                            received += row_0[3]
                                        if row_0[1] == "RRN":
                                            received += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued += row_0[3]
                                    elif row_0[4] == Dolutegravir_1_D:
                                        #Dolutegravir_1_tbs_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_3 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_3 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_3 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_3 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_3 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_3 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_3 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_3 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_3 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_3 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_3 += row_0[3]
                                    elif row_0[5] == Dolutegravir_2_D:
                                        #Dolutegravir_2_tabs_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_4 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_4 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_4 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_4 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_4 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_4 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_4 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_4 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_4 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_4 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_4 += row_0[3]
                                    elif row_0[4] == Truvada_D:
                                        if row_0[1] == "DAM":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_5 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_5 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_5 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_5 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_5 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_5 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_5 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_5 += row_0[3]
                                    elif row_0[4] == Truvada_2_D:
                                        #truvada_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_5 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_5 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_5 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_5 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_5 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_5 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_5 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_5 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_5 += row_0[3]
                                    elif row_0[5] == ABC_3TC_1_D:
                                        #abc_3tc_1_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_7 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_7 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_7 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_7 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_7 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_7 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_7 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_7 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_7 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_7 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_7 += row_0[3]
                                    elif row_0[5] == ABC_3TC_2_D:
                                        #abc_3tc_2_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_6 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_6 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_6 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_6 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_6 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_6 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_6 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_6 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_6 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_6 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_6 += row_0[3]
                                    elif row_0[5] == ISONIZED_300_D:
                                        #isonized_300_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_8 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_8 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_8 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_8 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_8 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_8 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_8 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_8 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_8 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_8 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_8 += row_0[3]
                                    elif row_0[5] == ISONIZED_100_D:
                                        #isonized_100_0 += row_0[3]
                                        if row_0[1] == "DAM":
                                            Damaged_9 += row_0[3]
                                        if row_0[1] == "GOF":
                                            issued_9 += row_0[3]
                                        if row_0[1] == "ISR":
                                            received_9 += row_0[3]
                                        if row_0[1] == "IST":
                                            issued_9 += row_0[3]
                                        if row_0[1] == "LOST":
                                            Damaged_9 += row_0[3]
                                        if row_0[1] == "MSD":
                                            received_9 += row_0[3]
                                        if row_0[1] == "PHO":
                                            Damaged_9 += row_0[3]
                                        if row_0[1] == "RFE":
                                            received_9 += row_0[3]
                                        if row_0[1] == "ROS":
                                            received_9 += row_0[3]
                                        if row_0[1] == "RRN":
                                            received_9 += row_0[3]
                                        if row_0[1] == "TRN":
                                            issued_9 += row_0[3]

                                #STOCK FROOM CTC2 DB


                                cur_1 = conn.cursor()
                                global date_month
                                date_month = str(int(myDate[0:2]))
                                global date_month_1
                                date_month_1 = str(int(myDate[0:2])+1)
                                global date_year
                                date_year = str(int(myDate[6:10]))
                                print(myDate[3:5])
                                if int(myDate[3:5]) > 15:
                                    #cur_1.execute("SELECT tblInventory.MSDCode, tblInventory.InventoryDate, tblSetupStockLocations.LocationName, tblSetupSupplies.SupplyDescription, tblSetupSupplies.TheForm, tblInventory.Quantity, tblInventory.BatchNumber, tblInventory.PackQuantity, tblInventory.EntryTimeStamp FROM (tblInventory INNER JOIN tblSetupStockLocations ON tblInventory.LocationID = tblSetupStockLocations.LocationID) INNER JOIN tblSetupSupplies ON tblInventory.MSDCode = tblSetupSupplies.MSDcode WHERE (((tblInventory.InventoryDate) BETWEEN #"+date_month+"/22/"+date_year+"# AND #"+date_month_1+"/5/"+date_year+"#) AND ((tblInventory.Quantity) Is Not Null))")
                                    cur_1.execute("SELECT tblInventory.MSDCode as MSDCode, tblInventory.InventoryDate as InventoryDate, tblSetupStockLocations.LocationName as LocationName, tblSetupSupplies.SupplyDescription as SupplyDescription, tblSetupSupplies.TheForm as TheForm, tblInventory.Quantity as Quantity, tblInventory.BatchNumber as BatchNumber, tblInventory.PackQuantity as PackQuantity, qAll.ReceivedDate as ReceivedDate, qAll.ExpiryDate as ExpiryDate, DateDiff('m', InventoryDate,ExpiryDate) as NumMonths, iif([NumMonths]<=3,1,0) as ExpireWithin3Months, tblInventory.EntryTimeStamp as EntryTimeStamp FROM ((tblInventory INNER JOIN tblSetupStockLocations ON tblInventory.LocationID = tblSetupStockLocations.LocationID) INNER JOIN tblSetupSupplies ON tblInventory.MSDCode = tblSetupSupplies.MSDcode) INNER JOIN (SELECT tblBatches.BatchNumber as BatchNumber, Max(tblBatches.DateReceived) as ReceivedDate, Max(tblBatches.ExpiryDate) as ExpiryDate FROM tblBatches GROUP BY BatchNumber) as qAll ON tblInventory.BatchNumber = qAll.BatchNumber WHERE (((tblInventory.InventoryDate) BETWEEN #"+date_month+"/22/"+date_year+"# AND #"+date_month_1+"/5/"+date_year+"#) AND ((tblInventory.Quantity) Is Not Null))")

                                    for row in cur_1.fetchall():
                                        TLD_Tabs_p_90_stk = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T90'}"
                                        TLD_Tabs_p_30_stk = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T30'}"
                                        Dolutegravir_1_stk = 'Tablet 50 Mg'
                                        Dolutegravir_2_stk = 'Dispersible Tablet 10 Mg'
                                        #Three_hp_stk = f"{'300'}{'/'}{'300mg'}{' '}{'Tablets'}"
                                        #Three_hr_stk = f"{'75'}{'/'}{'150mg'}{' '}{'Tablets'}"
                                        Truvada_stk = f"{'TDF'}{'/'}{'FTC'}{' '}{'PrEP'}"
                                        Truvada_str_stk = f"{'TDF'}{'/'}{'FTC'}"
                                        ABC_3TC_1_stk = f"{'FDC'}{' '}{'Tablet'}{' '}{'600mg'}{'/'}{'300mg'}"
                                        ABC_3TC_2_stk = f"{'FDC'}{' '}{'Tablet'}{' '}{'120mg'}{'/'}{'60mg'}"
                                        ISONIZED_300_stk = f"{'Tablet'}{' '}{'300mg'}"
                                        ISONIZED_100_stk = f"{'Tablet'}{' '}{'100mg'}"
                                        # Dolutegravir_3 = ''
                                        # print(row[8])

                                        if row[3] == TLD_Tabs_p_90_stk:
                                            tld_90_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    tld_90_2_stk_exp += row[5]
                                        if row[3] == TLD_Tabs_p_30_stk:
                                            tld_30_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    tld_30_2_stk_exp += row[5]
                                        if row[4] == Dolutegravir_1_stk:
                                            Dolutegravir_1_tbs_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    Dolutegravir_1_tbs_2_stk_exp += row[5]
                                        if row[4] == Dolutegravir_2_stk:
                                            Dolutegravir__tabs_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    Dolutegravir__tabs_2_stk_exp += row[5]
                                        if row[3] == Truvada_str_stk:
                                            truvada_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    truvada_2_stk_exp += row[5]
                                        if row[3] == Truvada_stk:
                                            truvada_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    truvada_2_stk_exp += row[5]
                                        '''if row[4] == Three_hp_stk:
                                            truvada_2_stk += row[5]
                                        if row[4] == Three_hr_stk:
                                            truvada_2_stk += row[5]'''
                                        if row[4] == ABC_3TC_1_stk:
                                            abc_3tc_1_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    abc_3tc_1_2_stk_exp += row[5]
                                        if row[4] == ABC_3TC_2_stk:
                                            abc_3tc_2_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    abc_3tc_2_2_stk_exp += row[5]
                                        if row[4] == ISONIZED_300_stk:
                                            isonized_300_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    isonized_300_2_stk_exp += row[5]
                                        if row[4] == ISONIZED_100_stk:
                                            isonized_100_2_stk += row[5]
                                            if row[10]>0:
                                                if row[11] == 1:
                                                    isonized_100_2_stk_exp += row[5]



                                cur = conn.cursor()
                                #cur.execute("SELECT tblDispenseRecords.PatientID, Round(([tblDispenseRecords].[DispenseDate]-[tblDispenseRecords].[DateOfBirth])/365,0) AS Age, tblDispenseRecords.Weight, tblDispenseRecords.DispenseDate, tblDispenseRecords.PharmacyVisitType, tblSetupStockLocations.LocationName AS DispensingArea_Name, tblSetupSupplies.SupplyDescription AS ARVCode_Combination, tblSetupSupplies.TheForm, tblDispense.Quantity, tblDispenseRecords.IsTransit, tblDispenseRecords.IsHepatitis, tblDispenseRecords.ProphylaxisCode, tblDispenseRecords.BiometricsEnrollmentDate, tblDispense.MSDCode FROM ((tblDispenseRecords INNER JOIN (tblDispense INNER JOIN tblSetupSupplies ON tblDispense.MSDCode = tblSetupSupplies.MSDcode) ON tblDispenseRecords.DispenseRecordId = tblDispense.DispenseRecordId) INNER JOIN tblSetupStockLocations ON tblDispenseRecords.DispensingAreaID = tblSetupStockLocations.LocationID) INNER JOIN tblSetupARVFixedDoseCombinations ON tblDispenseRecords.ARVCode = tblSetupARVFixedDoseCombinations.ARVcode WHERE ((tblDispenseRecords.DispenseDate) BETWEEN "+ld+" AND "+ld_to+") ORDER BY tblDispenseRecords.DispenseDate DESC")
                                cur.execute("SELECT tblDispenseRecords.PatientID, tblDispenseRecords.ProphylaxisCode, tblDispenseRecords.DispenseDate, tblDispense.Quantity, tblSetupSupplies.SupplyDescription, tblSetupSupplies.TheForm, tblSetupSupplies.MSDCode FROM (tblDispenseRecords INNER JOIN tblDispense ON tblDispenseRecords.DispenseRecordId = tblDispense.DispenseRecordId) INNER JOIN tblSetupSupplies ON tblDispense.MSDCode = tblSetupSupplies.MSDCode WHERE (((tblDispenseRecords.DispenseDate) BETWEEN "+ld+" AND "+ld_to+"))")

                                for row in cur.fetchall():
                                    #print(f"{row[0]}{' '}{row[1]}{' '}{row[2]}{' '}{row[3]}")

                                    #print(type(row[3]))


                                    TLD_Tabs_p_90 = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T90'}"
                                    TLD_Tabs_p_30 = f"{'TDF'}{'/'}{'3TC'}{'/'}{'DTG'}{' '}{'T30'}"
                                    Dolutegravir_1 = 'Tablet 50 Mg'
                                    Dolutegravir_2 = 'Dispersible Tablet 10 Mg'
                                    #Three_hp = f"{'300'}{'/'}{'300mg'}{' '}{'Tablets'}"
                                    #Three_hr = f"{'75'}{'/'}{'150mg'}{' '}{'Tablets'}"
                                    Truvada = f"{'TDF'}{'/'}{'FTC'}{' '}{'PrEP'}"
                                    Truvada_str = f"{'TDF'}{'/'}{'FTC'}"
                                    ABC_3TC_1 = f"{'FDC'}{' '}{'Tablet'}{' '}{'600mg'}{'/'}{'300mg'}"
                                    ABC_3TC_2 = f"{'FDC'}{' '}{'Tablet'}{' '}{'120mg'}{'/'}{'60mg'}"
                                    ISONIZED_300 = f"{'Tablet'}{' '}{'300mg'}"
                                    ISONIZED_100 = f"{'Tablet'}{' '}{'100mg'}"
                                    #Dolutegravir_3 = ''
                                    #print(row[8])
                                    if row[4] == TLD_Tabs_p_90:
                                        tld_90 += row[3]
                                    if row[4] == TLD_Tabs_p_30:
                                        tld_30 += row[3]
                                    if row[5] == Dolutegravir_1:
                                        Dolutegravir_1_tbs += row[3]
                                    if row[5] == Dolutegravir_2:
                                        Dolutegravir_2_tabs += row[3]
                                    if row[1] == "PrEP":
                                        if row[4] == Truvada_str:
                                            truvada += row[3]
                                        if row[4] == Truvada:
                                            truvada += row[3]
                                    '''
                                    if row[7] == Three_hp:
                                        truvada += row[8]
                                    if row[7] == Three_hr:
                                        truvada += row[8]
                                    '''
                                    if row[5] == ABC_3TC_1:
                                        abc_3tc_1 += row[3]
                                    if row[5] == ABC_3TC_2:
                                        abc_3tc_2 += row[3]
                                    if row[5] == ISONIZED_300:
                                        isonized_300 += row[3]
                                    if row[5] == ISONIZED_100:
                                        isonized_100 += row[3]


                                #Calculate stock on hand from previous report


                                '''if int(myDate[3:5]) >= 15:
                                    received += tld_90_2_stk
                                    received_6 += abc_3tc_1_2_stk
                                    received_3 += Dolutegravir_1_tbs_2_stk
                                    received_4 += Dolutegravir__tabs_2_stk
                                    received_5 += truvada_2_stk
                                    received_7 += abc_3tc_2_2_stk
                                    received_8 += isonized_300_2_stk
                                    received_9 += isonized_100_2_stk'''
                                

                                global stkOnHand_1
                                stkOnHand_1 = (tld_90_2+received)-tld_90+Damaged+issued
                                global stkOnHand_2
                                stkOnHand_2 = (abc_3tc_1_2+received_6)-abc_3tc_1+Damaged_6+issued_6
                                global stkOnHand_3
                                stkOnHand_3 = (Dolutegravir_1_tbs_2+received_3)-Dolutegravir_1_tbs+Damaged_3+issued_3
                                global stkOnHand_4
                                stkOnHand_4 = (Dolutegravir_2_tabs_2+received_4)-Dolutegravir_2_tabs+Damaged_4+issued_4
                                global stkOnHand_5
                                stkOnHand_5 = (truvada_2+received_5)-truvada+Damaged_5+issued_5
                                global stkOnHand_6
                                stkOnHand_6 = (abc_3tc_2_2+received_7)-abc_3tc_2+Damaged_7+issued_7
                                global stkOnHand_7
                                stkOnHand_7 = (isonized_300_2+received_8)-isonized_300+Damaged_8+issued_8
                                global stkOnHand_8
                                stkOnHand_8 = (isonized_100_2+received_9)-isonized_100+Damaged_9+issued_9



                                

                                
                                #Calculate stock on hand from CTC2 DB 

                                '''global stkOnHand_1
                                stkOnHand_1 = (tld_90_2_stk+received)-tld_90-Damaged+issued
                                global stkOnHand_2
                                stkOnHand_2 = (abc_3tc_1_2_stk+received_6)-abc_3tc_1-Damaged_6+issued_6
                                global stkOnHand_3
                                stkOnHand_3 = (Dolutegravir_1_tbs_2_stk+received_3)-Dolutegravir_1_tbs-Damaged_3+issued_3
                                global stkOnHand_4
                                stkOnHand_4 = (Dolutegravir__tabs_2_stk+received_4)-Dolutegravir_2_tabs-Damaged_4+issued_4
                                global stkOnHand_5
                                stkOnHand_5 = (truvada_2_stk+received_5)-truvada-Damaged_5+issued_5
                                global stkOnHand_6
                                stkOnHand_6 = (abc_3tc_2_2_stk+received_7)-abc_3tc_2-Damaged_7+issued_7
                                global stkOnHand_7
                                stkOnHand_7 = (isonized_300_2_stk+received_8)-isonized_300-Damaged_8+issued_8
                                global stkOnHand_8
                                stkOnHand_8 = (isonized_100_2_stk+received_9)-isonized_100-Damaged_9+issued_9'''

                                #-----NEW CAN BE FINAL------#
                                #Use physical inventory from CTC2 DB as stock on hand
                                '''received = tld_90_2_stk+tld_90+Damaged-issued-tld_90_2
                                received_6 = abc_3tc_1_2_stk+abc_3tc_1+Damaged_6-issued_6-abc_3tc_1_2
                                received_3 = Dolutegravir_1_tbs_2_stk+Dolutegravir_1_tbs+Damaged_3-issued_3-Dolutegravir_1_tbs_2
                                received_4 = Dolutegravir__tabs_2_stk+Dolutegravir_2_tabs+Damaged_4-issued_4-Dolutegravir_2_tabs_2
                                received_5 = truvada_2_stk+truvada+Damaged_5-issued_5-truvada_2
                                received_7 = abc_3tc_2_2_stk+abc_3tc_2+Damaged_7-issued_7-abc_3tc_2_2
                                received_8 = isonized_300_2_stk+isonized_300+Damaged_8-issued_8-isonized_300_2
                                received_9 = isonized_100_2_stk+isonized_100+Damaged_9-issued_9-isonized_100_2'''
                                #-----LAST APROACH

                                '''if received <= 0:
                                    issued = received
                                    received = 0
                                if received_6 <= 0:
                                    issued = received_6
                                    received_6 = 0
                                if received_3 <= 0:
                                    issued = received_3
                                    received_3 = 0
                                if received_4 <= 0:
                                    issued = received_4
                                    received_4 = 0
                                if received_5 <= 0:
                                    issued = received_5
                                    received_5 = 0
                                if received_7 <= 0:
                                    issued = received_7
                                    received_7 = 0
                                if received_8 <= 0:
                                    issued = received_8
                                    received_8 = 0
                                if received_9 <= 0:
                                    issued = received_9
                                    received_9 = 0'''


                                #-----NEW CAN BE FINAL------#
                                #print(int(stkOnHand_1))
                                #compare between calculated stock on hand and stock on hand from enventory
                                #and add the value to received or issued if acceed or reduced

                                if int(myDate[3:5]) >= 15:
                                    if int(stkOnHand_1) < tld_90_2_stk:
                                        received += (tld_90_2_stk - (int(stkOnHand_1)))
                                        stkOnHand_1 = tld_90_2_stk
                                    if int(stkOnHand_1) > tld_90_2_stk:
                                        issued -= int(stkOnHand_1)-tld_90_2_stk
                                        stkOnHand_1 = tld_90_2_stk
                                    if int(stkOnHand_2) < abc_3tc_1_2_stk :
                                        received_6 += (abc_3tc_1_2_stk-(int(stkOnHand_2)))
                                        stkOnHand_2 = abc_3tc_1_2_stk
                                    if int(stkOnHand_2) > abc_3tc_1_2_stk :
                                        issued_6 -= (int(stkOnHand_2)-abc_3tc_1_2_stk)
                                        stkOnHand_2 = abc_3tc_1_2_stk
                                    if int(stkOnHand_3) < Dolutegravir_1_tbs_2_stk :
                                        received_3 += (Dolutegravir_1_tbs_2_stk-(int(stkOnHand_3)))
                                        stkOnHand_3 = Dolutegravir_1_tbs_2_stk
                                    if int(stkOnHand_3) > Dolutegravir_1_tbs_2_stk :
                                        issued_3 -= (int(stkOnHand_3)-Dolutegravir_1_tbs_2_stk)
                                        stkOnHand_3 = Dolutegravir_1_tbs_2_stk
                                    if int(stkOnHand_4) < Dolutegravir__tabs_2_stk :
                                        received_4 += (Dolutegravir__tabs_2_stk-(int(stkOnHand_4)))
                                        stkOnHand_4 = Dolutegravir__tabs_2_stk
                                    if int(stkOnHand_4) > Dolutegravir__tabs_2_stk :
                                        issued_4 -= (int(stkOnHand_4)-Dolutegravir__tabs_2_stk)
                                        stkOnHand_4 = Dolutegravir__tabs_2_stk
                                    if int(stkOnHand_5) < truvada_2_stk :
                                        received_5 += (truvada_2_stk-(int(stkOnHand_5)))
                                        stkOnHand_5 = truvada_2_stk
                                    if int(stkOnHand_5) > truvada_2_stk :
                                        issued_5 -= (int(stkOnHand_5)-truvada_2_stk)
                                        stkOnHand_5 = truvada_2_stk
                                    if int(stkOnHand_6) < abc_3tc_2_2_stk :
                                        received_7 += (abc_3tc_2_2_stk-(int(stkOnHand_6)))
                                        stkOnHand_6 = abc_3tc_2_2_stk
                                    if int(stkOnHand_6) > abc_3tc_2_2_stk :
                                        issued_7 -= (int(stkOnHand_6)-abc_3tc_2_2_stk)
                                        stkOnHand_6 = abc_3tc_2_2_stk
                                    if int(stkOnHand_7) < isonized_300_2_stk :
                                        received_8 += (isonized_300_2_stk-(int(stkOnHand_7)))
                                        stkOnHand_7 = isonized_300_2_stk
                                    if int(stkOnHand_7) > isonized_300_2_stk :
                                        issued_8 -= (int(stkOnHand_7)-isonized_300_2_stk)
                                        stkOnHand_7 = isonized_300_2_stk
                                    if int(stkOnHand_8) < isonized_100_2_stk :
                                        received_9 += (isonized_100_2_stk-(int(stkOnHand_8)))
                                        stkOnHand_8 = isonized_100_2_stk
                                    if int(stkOnHand_8) > isonized_100_2_stk :
                                        issued_9 -= (int(stkOnHand_8)-isonized_100_2_stk)
                                        stkOnHand_8 = isonized_100_2_stk

                                '''if int(stkOnHand_1) < 0:
                                    received += -(int(stkOnHand_1))
                                    stkOnHand_1 = 0
                                if int(stkOnHand_2) < 0:
                                    received_6 += - (int(stkOnHand_2))
                                    stkOnHand_2 = 0
                                if int(stkOnHand_3) < 0:
                                    received_3 += -(int(stkOnHand_3))
                                    stkOnHand_3 = 0
                                if int(stkOnHand_4) < 0:
                                    received_4 += -(int(stkOnHand_4))
                                    stkOnHand_4 = 0
                                if int(stkOnHand_5) < 0:
                                    received_5 += -(int(stkOnHand_5))
                                    stkOnHand_5 = 0
                                if int(stkOnHand_6) < 0:
                                    received_7 += -(int(stkOnHand_6))
                                    stkOnHand_6 = 0
                                if int(stkOnHand_7) < 0:
                                    received_8 += -(int(stkOnHand_7))
                                    stkOnHand_7 = 0
                                if int(stkOnHand_8) < 0:
                                    received_9 += -(int(stkOnHand_8))
                                    stkOnHand_8 = 0'''

                                # add stock on hand to received item if it is less than zero
                                if int(stkOnHand_1) < 0:
                                    received -= (int(stkOnHand_1))
                                    stkOnHand_1 = 0
                                if int(stkOnHand_2) < 0:
                                    received_6 -= (int(stkOnHand_2))
                                    stkOnHand_2 = 0
                                if int(stkOnHand_3) < 0:
                                    received_3 -= (int(stkOnHand_3))
                                    stkOnHand_3 = 0
                                if int(stkOnHand_4) < 0:
                                    received_4 -= (int(stkOnHand_4))
                                    stkOnHand_4 = 0
                                if int(stkOnHand_5) < 0:
                                    received_5 -= (int(stkOnHand_5))
                                    stkOnHand_5 = 0
                                if int(stkOnHand_6) < 0:
                                    received_7 -= (int(stkOnHand_6))
                                    stkOnHand_6 = 0
                                if int(stkOnHand_7) < 0:
                                    received_8 -= (int(stkOnHand_7))
                                    stkOnHand_7 = 0
                                if int(stkOnHand_8) < 0:
                                    received_9 -= (int(stkOnHand_8))
                                    stkOnHand_8 = 0
                                #If stock on hand is taken from CTC2DB run below row data
                                #row_data = (region, council, facility, HFRCode, monthPeriod[3:], dateRange+'-'+dateRange_2, tld_90_2_stk, tld_90, Damaged, str(issued).replace("-", ''), received, stkOnHand_1, 0, abc_3tc_1_2_stk, abc_3tc_1, Damaged_6, str(issued_6).replace("-", ''), received_6, stkOnHand_2, 0, Dolutegravir_1_tbs_2_stk, Dolutegravir_1_tbs, Damaged_3, str(issued_3).replace("-", ''), received_3, stkOnHand_3, 0, Dolutegravir__tabs_2_stk, Dolutegravir_2_tabs, Damaged_4, str(issued_4).replace("-", ''), received_4, stkOnHand_4, 0, truvada_2_stk, truvada, Damaged_5, str(issued_5).replace("-", ''), received_5, stkOnHand_5, 0, abc_3tc_2_2_stk, abc_3tc_2, Damaged_7, str(issued_7).replace("-", ''), received_7, stkOnHand_6, 0, isonized_300_2_stk, isonized_300, Damaged, str(issued_8).replace("-", ''), received_8, stkOnHand_7, 0, isonized_100_2_stk, isonized_100, Damaged_9, str(issued_9).replace("-", ''), received_9, stkOnHand_8, 0)

                                # If stock on hand is taken from previous report run below row data
                                '''row_data = (
                                region, council, facility, HFRCode, monthPeriod[3:], dateRange + '-' + dateRange_2,
                                tld_90_2, tld_90, Damaged, str(issued).replace("-", ''), received, stkOnHand_1,0,
                                abc_3tc_1_2, abc_3tc_1, Damaged_6, str(issued_6).replace("-", ''), received_6,
                                stkOnHand_2,0, Dolutegravir_1_tbs_2, Dolutegravir_1_tbs, Damaged_3,
                                str(issued_3).replace("-", ''), received_3, stkOnHand_3,0, Dolutegravir_2_tabs_2,
                                Dolutegravir_2_tabs, Damaged_4, str(issued_4).replace("-", ''), received_4, stkOnHand_4,0,
                                truvada_2, truvada, Damaged_5, str(issued_5).replace("-", ''), received_5,
                                stkOnHand_5,0, abc_3tc_2_2, abc_3tc_2, Damaged_7, str(issued_7).replace("-", ''),
                                received_7, stkOnHand_6,0, isonized_300_2, isonized_300, Damaged,
                                str(issued_8).replace("-", ''), received_8, stkOnHand_7,0, isonized_100_2,
                                isonized_100, Damaged_9, str(issued_9).replace("-", ''), received_9, stkOnHand_8,0)'''

                                #Stock on hand generated from CTC2 DB but beggining balance from previous report
                                row_data = (region, council, facility, HFRCode, monthPeriod[3:], dateRange + '-' + dateRange_2,
                                tld_90_2, tld_90, int(str(Damaged).replace("-", '')), int(str(issued).replace("-", '')), received, stkOnHand_1, tld_90_2_stk_exp,
                                abc_3tc_1_2, abc_3tc_1, int(str(Damaged_6).replace("-", '')), int(str(issued_6).replace("-", '')), received_6,
                                stkOnHand_2, abc_3tc_1_2_stk_exp, Dolutegravir_1_tbs_2, Dolutegravir_1_tbs, int(str(Damaged_3).replace("-", '')),
                                int(str(issued_3).replace("-", '')), received_3, stkOnHand_3, Dolutegravir_1_tbs_2_stk_exp, Dolutegravir_2_tabs_2,
                                Dolutegravir_2_tabs, int(str(Damaged_4).replace("-",'')), int(str(issued_4).replace("-", '')), received_4,
                                stkOnHand_4, Dolutegravir__tabs_2_stk_exp,
                                truvada_2, truvada, int(str(Damaged_5).replace("-", '')), int(str(issued_5).replace("-", '')), received_5,
                                stkOnHand_5, truvada_2_stk_exp, abc_3tc_2_2, abc_3tc_2, int(str(Damaged_7).replace("-", '')), int(str(issued_7).replace("-", '')),
                                received_7, stkOnHand_6, abc_3tc_2_2_stk_exp, isonized_300_2, isonized_300, int(str(Damaged_8).replace("-", '')),
                                int(str(issued_8).replace("-", '')), received_8, stkOnHand_7, isonized_300_2_stk_exp, isonized_100_2,
                                isonized_100, int(str(Damaged_9).replace("-", '')), int(str(issued_9).replace("-", '')), received_9, stkOnHand_8, isonized_100_2_stk_exp)

                                #Display table using stock on hand from CTC2DB
                                #pathListView.insert('', 'end', iid=csv_file_count, values=(region, council, facility, HFRCode, monthPeriod[3:], dateRange+'-'+dateRange_2, tld_90_2_stk, tld_90, Damaged, str(issued).replace("-", ''), received, stkOnHand_1, abc_3tc_1_2_stk, abc_3tc_1, Damaged_6, str(issued_6).replace("-", ''), received_6, stkOnHand_2, Dolutegravir_1_tbs_2_stk, Dolutegravir_1_tbs, Damaged_3, str(issued_3).replace("-", ''), received_3, stkOnHand_3, Dolutegravir__tabs_2_stk, Dolutegravir_2_tabs, Damaged_4, str(issued_4).replace("-", ''), received_4, stkOnHand_4, truvada_2_stk, truvada, Damaged_5, str(issued_5).replace("-", ''), received_5, stkOnHand_5, abc_3tc_2_2_stk, abc_3tc_2, Damaged_7, str(issued_7).replace("-", ''), received_7, stkOnHand_6, isonized_300_2_stk, isonized_300, Damaged, str(issued_8).replace("-", ''), received_8, stkOnHand_7, isonized_100_2_stk, isonized_100, Damaged_9, str(issued_9).replace("-", ''), received_9, stkOnHand_8))

                                #Display table using stock on hand from previous report attahced
                                pathListView.insert('', 'end', iid=csv_file_count, values=(region, council, facility, HFRCode, monthPeriod[3:], dateRange + '-' + dateRange_2,
                                tld_90_2, tld_90, int(str(Damaged).replace("-", '')), int(str(issued).replace("-", '')), received, stkOnHand_1, 0,
                                abc_3tc_1_2, abc_3tc_1, int(str(Damaged_6).replace("-", '')), int(str(issued_6).replace("-", '')), received_6,
                                stkOnHand_2, 0, Dolutegravir_1_tbs_2, Dolutegravir_1_tbs, int(str(Damaged_3).replace("-", '')),
                                int(str(issued_3).replace("-", '')), received_3, stkOnHand_3, 0, Dolutegravir_2_tabs_2,
                                Dolutegravir_2_tabs, int(str(Damaged_4).replace("-",'')), int(str(issued_4).replace("-", '')), received_4,
                                stkOnHand_4, 0,
                                truvada_2, truvada, int(str(Damaged_5).replace("-", '')), int(str(issued_5).replace("-", '')), received_5,
                                stkOnHand_5, 0, abc_3tc_2_2, abc_3tc_2, int(str(Damaged_7).replace("-", '')), int(str(issued_7).replace("-", '')),
                                received_7, stkOnHand_6, 0, isonized_300_2, isonized_300, int(str(Damaged_8).replace("-", '')),
                                int(str(issued_8).replace("-", '')), received_8, stkOnHand_7, 0, isonized_100_2,
                                isonized_100, int(str(Damaged_9).replace("-", '')), int(str(issued_9).replace("-", '')), received_9, stkOnHand_8, 0))
                                global count
                                count = 0
                                #pathListView
                                for it in row_data:
                                    #previous data stored in Upload_PMD_template templete
                                    '''ws.cell(row=2 + csv_file_count, column=1 + count, value=it)
                                    wb_excel.save(
                                        'C:\\THPS\\Analyzer\\Upload_PMD_template.xlsx')'''
                                    #now data is being stired in new excel
                                    data_cell_format = workbook_upload.add_format()
                                    data_cell_format.set_bg_color('gray')
                                    data_cell_format.bold
                                    data_cell_format.set_font_size(8)
                                    data_cell_format.set_border(1)
                                    data_cell_format_2 = workbook_upload.add_format()
                                    data_cell_format_2.set_border(1)
                                    data_cell_format_2.set_font_size(8)

                                    if count == 0 or count == 1 or count == 2 or count == 3 or count == 4 or count == 5:
                                        worksheet_upload.write(csv_file_count, count, it, data_cell_format)
                                    else:
                                        worksheet_upload.write(csv_file_count, count, it, data_cell_format_2)
                                    count += 1
                                #worksheet_upload.append(row_data)
                                #workbook_upload.save('C:\\THPS\\Analyzer\\new.xlsx')
                                #mb.showinfo('return', 'OK!')
                                n = pathListView_1.get_children()

                                math = (100/len(n))
                                progress_bar['value'] += math
                                window2.update_idletasks()
                                #show_progress = Label(p2)
                                #p2.add(show_progress)
                                #show_progress.config(text=new_name)
                        except Exception as e:
                            res = mb.askquestion('Exit Application', e)
                            if res == 'yes':
                                window2.destroy()
                            else:
                                    mb.showinfo('return', 'EXIT!')


            #----------------------Open report excel file-------------------------------------------#
            workbook_upload.close()
            os.chdir(to_normal_path)
            os.startfile("PMD_data.xlsx")
            #----------------------Open report excel file-------------------------------------------#
            # --------------------------GRAPH------------------------------------------------------#
            #print(to_normal_path)
            excel_data = pd.read_excel(to_normal_path + "\\PMD_data.xlsx")
            all_data = pd.read_excel("C:\\THPS\\Analyzer\\test_excel.xlsx")
            #print(all_data.loc[all_data['Month'] == 'May-2025']['Month'])
            #print(all_data.keys())
            #-------update all excel data---------------------------------------#
            pmd_data_to_be_updated = excel_data.values[2:5]
            all_excel_data_update = all_data.values[2:5]
            #-------update all excel data---------------------------------------#
            PMD_Data_keys = excel_data.keys()[6:12]
            PMD_Data_data_1 = excel_data.values[2][6:12]
            PMD_Data_data_2 = excel_data.values[1][6:12]
            test_data = excel_data.values[2][6:12]
            graph_data_to_be_updated = []
            data_to_updated = []
            count_rows = 0
            count_rows2 = 0
            for new_data in all_data.values:
                graph_data_to_be_updated.append(list(all_data.values[count_rows][2:12]))
                count_rows += 1
            #---------------------------------new loop for excl data to update-----------------------------------------------------------#
            for new_data in excel_data.values:
                data_to_updated.append(list(excel_data.values[count_rows2][2:12]))
                #print(all_data[excel_data.values[count_rows2][2]])
                count_rows2 += 1

            tempData = pd.DataFrame(graph_data_to_be_updated)
            tempData2 = pd.DataFrame(data_to_updated)
            #---------------------------------new loop for excl data to update-----------------------------------------------------------#
            add_row = 0
            for coun_row in range(len(tempData2[0])):
                print(tempData[tempData[0]==tempData2.loc[coun_row,0]])
                add_row +=1
            #print(tempData[tempData[0] == tempData2.loc[0, 0]])
            #print(tempData2.loc())
            wb_new = openpyxl.load_workbook(to_normal_path + "\\PMD_data.xlsx")
            wriet_to_excel_file = wb_new['Sheet1'].values
            all_data.to_clipboard(index=False)
            #print(len(all_data))
            cat = ['muz', 'roja', 'mayuu']
            val = [30, 32, 28]
            #mpl.rcParams['a']
            #fig = Figure(figsize=(6, 4), dpi=100, linewidth=0.0, frameon=False)
            #for spines in mpl.rcParams['axes.spines']:
            dropdown_pane = PanedWindow(grap_window, bg='white')
            dropdown_pane.pack(fill=tkinter.BOTH)
            #------Combo one for selecting facility-------------------------------#
            global current_var
            current_var = tkinter.StringVar(dropdown_pane, '--All--')
            dorpdown_widget = ttk.Combobox(dropdown_pane, textvariable=current_var)
            dorpdown_widget['values'] = list(tempData[0].unique())
            dorpdown_widget['state'] = 'readonly'
            dorpdown_widget.pack(fill=tkinter.X, padx=5, pady=5)
            #------Combo one for selecting facility-------------------------------#
            #------Combo two for selecting month-------------------------------#
            global current_var_1
            current_var_1 = tkinter.StringVar(dropdown_pane, '--select month--')
            dorpdown_widget_1 = ttk.Combobox(dropdown_pane, textvariable=current_var_1)
            dorpdown_widget_1['values'] = list(tempData[2].unique())
            dorpdown_widget['state'] = 'readonly'
            dorpdown_widget_1.pack(fill=tkinter.X, padx=5, pady=5)
            #------Combo two for selecting month-------------------------------#
            #------Combo three for selecting facility-------------------------------#
            global current_var_2
            current_var_2 = tkinter.StringVar(dropdown_pane, '--select reporting period--')
            dorpdown_widget_2 = ttk.Combobox(dropdown_pane, textvariable=current_var_2)
            #dorpdown_widget_2.set('--select reporting period--')
            dorpdown_widget_2['values'] = list(tempData[3].unique())
            dorpdown_widget['state'] = 'readonly'
            dorpdown_widget_2.pack(fill=tkinter.X, padx=5, pady=5)
            #------Combo three for selecting facility-------------------------------#

            #new_selction = tempData
            mpl.rcParams['axes.spines.left'] = False
            mpl.rcParams['axes.spines.top'] = False
            #mpl.rcParams['axes.spines.bottom'] = False
            mpl.rcParams['axes.spines.right'] = False
            plt = mpl.pyplot
            plt.rcParams['figure.constrained_layout.use'] = True
            fig, ax = plt.subplots(1,2)
            canvas = FigureCanvasTkAgg(fig, master=grap_window)
            canvas.get_tk_widget().pack(fill=tkinter.BOTH, expand=True)
            plt.rcParams['font.size'] = 8
            #plt.rcParams.update({'font.size':8})
            plt.xticks(rotation=-30)
            #fig.labe
            #ax = fig.add_subplot(111)
            #print(excel_data['Facility'])
            ax[1].plot(tempData[2], tempData[9], marker='o', label='Stock on hands')

            canvas.draw()
            def text_function(event):
                if current_var == '--All--':
                    ax[1].plot(tempData[2], tempData[9], marker='o', label='Stock on hands')
                    ax[1].legend()
                    ax[0].plot(tempData[2], tempData[4], marker='o', color='red',
                               label='Under stock facilities')
                    ax[0].legend()
                    canvas.draw()
                else:
                    global new_selction
                    new_selction = tempData[tempData[0] == current_var.get()]
                    ax[1].cla()
                    ax[0].cla()
                    ax[1].plot(new_selction[2], new_selction[9], marker='o', label='Stock on hands')
                    ax[1].legend(loc=1)
                    over_repot_facilities = new_selction[new_selction[5] > new_selction[4]]
                    ax[0].plot(over_repot_facilities[2], over_repot_facilities[5], marker='o', color='red',
                               label='Under stock facilities')
                    ax[0].legend(loc=2)
                    '''for i in range(len(new_selction[9])):
                        plt.annotate(f"({new_selction[0][i]}, {new_selction[9][i]})",
                                    xy=(new_selction[0][i], new_selction[9][i]),
                                    xytext=(0, 4),  # 4 points vertical offset.
                                    textcoords='offset points',
                                    ha='center', va='bottom')'''
                    canvas.draw()
            dorpdown_widget.bind('<<ComboboxSelected>>', text_function)
            text_function(Event)

            numCount = 0
            for data in tempData[8]:
                ax[1].text(numCount, data + 1, data)
                numCount += 1

            canvas.draw()



            #------update graph--------------------------------------------------------------------#
            #update_button = Button(dropdown_pane, text='update graph', command=text_function)
            #update_button.pack()
            #------update graph--------------------------------------------------------------------#

            # --------------------------GRAPH------------------------------------------------------#
            window_checks = Tk()
            window_checks.title('Run checks')
            window_checks.resizable(False, False)
            window_checks.update_idletasks()
            width = window_checks.winfo_width()
            height = window_checks.winfo_height()
            screen_width = window_checks.winfo_screenwidth()
            screen_height = window_checks.winfo_screenheight()
            x = (screen_width - width) // 2
            y = (screen_height - height) // 2
            window_checks.geometry(f"{width+200}x{height+50}+{x}+{y}")
            fram1 = Frame(window_checks)
            fram1.pack(ipadx=20, ipady=3, fill=tkinter.BOTH, padx=5)
            pathListView_2 = ttk.Treeview(fram1)
            pathListView_2.pack()
            pathListView_2['columns'] = ('Facility', 'filePath')
            pathListView_2.column("#0", width=0, stretch=NO)
            pathListView_2.column("Facility", anchor=W, width=150)
            pathListView_2.column("filePath", anchor=W, width=560)
            #pathListView_2.heading("#0", text="", anchor=CENTER)
            #pathListView_2.heading("Facility", text="Facility", anchor=CENTER)
            #pathListView_2.heading("filePath", text="File Path", anchor=W)
            fram2 = Frame(window_checks)
            fram2.pack()
            facilityNames = Label(fram2)
            facilityNames.pack()
            commodities = Label(fram2)
            commodities.pack
            excel_df = pd.read_excel("C:\\THPS\\Analyzer\\Upload_PMD_template.xlsx", "PMD Template")
            excel_df.index = excel_df['HFR Code']
            count = 3
            for data in excel_df['HFR Code']:
                facilityNames.config(text=excel_df.loc[data, 'Facility Name'])
                commodities.config(text=data)
                window_checks.update_idletasks()
                #time.sleep(5)
                if int(excel_df.iloc[count-1, 7]) > int(excel_df.iloc[count-1, 6]):
                    pathListView_2.insert('', 'end', iid=count, values=(excel_df.loc[data, 'Facility Name'], 'ERORR'))
                    count += 1
                    window_checks.update_idletasks()
                    #time.sleep(5)
                elif int(excel_df.iloc[count-1, 11]) == 0:
                    pathListView_2.insert('', 'end', iid=count, values=(excel_df.loc[data, 'Facility Name'], 'ERORR'))
                    count += 1
                elif int(excel_df.iloc[count-1, 7]) > 0:
                    pathListView_2.insert('', 'end', iid=count, values=(excel_df.loc[data, 'Facility Name'], 'ERORR'))
                    count += 1
                    window_checks.update_idletasks()

                else:
                    break




            #pathListView_2.insert('', 'end', iid=1, values=('2301-2', 'muzo'))










###--------------------------------------FETCH EXPORT FILE FROM A FOLDER - SUPPLY CHAIN----------------------------------------------#######

        #MATPLOTLIB FUNCTION METHOD
        #plt.plot(x,y)
        #plt.show()
        #p2.add(plt)
        #SEABORN AS SNS
        #CHOROPLETH MAPS================-------------------------------------
        #data = dict(type = 'choropleth',
         #           locations = ['Tanzania'],
          #          locationmode = 'country names',
           #         colorscale = 'Portland',
            #        text = ['text 1', 'text 2', 'text 3'],
             #       z = [1.0,2.0,3.0],
              #      colorbar = {'title':'Colorbar Title Goes Here'})
        #print(data)
        #layout = dict(geo={'scope':'usa'})
        #choromap = go.Figure(data = [data],layout=layout)
        #plot(choromap)

        #print(choromap)
        #plot(choromap)
        #CHOROPLETH MAPS================-------------------------------------
        #tips = sns.load_dataset('tips')
        #sns.displot(tips['total_bill'])
        #print(tips)
        #plt.plot()
        #plt.show()
        #pathListView.insert('', 'end', iid=1, values=('abubakar', 'Raja'))
        def runCheck():
            workbook = openpyxl.Workbook()
            worksheet = workbook.active
            UploadPMDTemp = openpyxl.load_workbook("C:\\THPS\\Analyzer\\Upload_PMD_template.xlsx")
            testDat = UploadPMDTemp['PMD Template']['D']
            #print(testDat.value)
            CDCTemp = openpyxl.load_workbook("C:\\THPS\\Analyzer\\Download_CDC_20250630.xlsx")
            #CDCTemp['THPS']['E']
            worksheet.append([UploadPMDTemp['PMD Template']['A1'].value, UploadPMDTemp['PMD Template']['B1'].value,
                              UploadPMDTemp['PMD Template']['C1'].value, UploadPMDTemp['PMD Template']['D1'].value, 'Beginning balance Prev', 'Cur Stock on hand','Difference'])
            workbook.save('test.xlsx')
            wpd = pandas.read_excel("C:\\THPS\\Analyzer\\Download_CDC_20250630.xlsx")
            global dataUploadCount
            dataUploadCount = 2
            global dataDownloadCount
            dataDownloadCount = 0
            for dataDownload in CDCTemp['THPS']['E']:
                if dataDownload.value is not None:

                    dataDownloadCount += 1
                    #print(dataDownload.value)
                    #dataUploadCount = 2
                    for dataUpload in testDat:
                        if dataUpload.value is not None:
                            dataUploadCount += 1
                            print(dataUpload.value)
                            if dataDownload.value == dataUpload.value:
                                if dataDownload.value == "HFR Code":
                                    continue
                                else:
                                    #dataUploadCount += 1
                                    #print('A'+str(dataDownloadCount))
                                    '''downloadNo = int(CDCTemp['THPS']['R' + str(dataDownloadCount)].value)
                                    uploadNo = int(UploadPMDTemp['PMD Template']['G'+str(dataUploadCount)].value)
                                    #print(uploadNo)
                                    Difference = uploadNo - downloadNo
                                    worksheet.append([CDCTemp['THPS']['A'+str(dataDownloadCount)].value,CDCTemp['THPS']['B'+str(dataDownloadCount)].value,CDCTemp['THPS']['C'+str(dataDownloadCount)].value,CDCTemp['THPS']['E'+str(dataDownloadCount)].value, uploadNo, downloadNo, Difference])
                                    workbook.save('test.xlsx')'''




            #worksheet.cell(row=1, column=1, value="muzo")
            #workbook.save('test.xlsx')
            #workbook = xlsxwriter.Workbook("book1.xlsx")
            #bookwriter = xlsxwriter.workbook()
            #sheet1 = workbook.add_worksheet("sheet1")
            #sheet1.write(0,0,"#")
            #sheet1.write(0,1,"fname")
            #sheet1.write(0,2,"lname")
            #sheet1.write(0,3,"city")
            #print("printed")
            #workbook.close()

        def exitWindow():
            window2.destroy()




        button_checks = Button(p1, text='run check', fg='red', command=runCheck)
        p1.add(button_checks)
        button_checks.config(state='disable')
        exitButton = Button(p1, text='Exit', fg='red', command=exitWindow)
        p1.add(exitButton)
        select_report = Label(p1, text='Select Report', justify="left", fg='green')
        p1.add(select_report)
        p1.add(list_box_main)
        p1.add(list_box_specific)
        button5 = Button(p2, text="Execute", command=g_value, width=200)
        button5.pack(ipadx=20, ipady=3)
        p2.add(button5)
        p2.add(p3)
        #pathListView.pack()
        #p2.add(pathListView)


        #button6 = Button(p2, text="DATA TO BE DISPLAYED")
        ##button6.pack(ipadx=20, ipady=3)
        #p2.add(button6)
        # Function to clear all rows
        window2.mainloop()
    except Exception as e:
        res=mb.askquestion('Exit Application', e)
        if res=='yes':
            window2.destroy()
        else:
            mb.showinfo('Return', 'Returning to main applicaation')

