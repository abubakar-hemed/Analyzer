import shutil
import tkinter
from tkinter import *
from tkinter import filedialog
import os
import pyodbc
import datetime
from tkinter import ttk
import zipfile
import openpyxl
import csv
import pandas
import psutil
import analysis
from tkinter import messagebox as mb
import quickAnalyzer
import sys
from PyQt6.QtWidgets import QApplication
import pandas as pd
from shareplum import Site
from shareplum import Office365
from requests_ntlm import HttpNtlmAuth
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential
from office365.runtime.auth.user_credential import UserCredential

###############################------------main window------------###############################
window = Tk()
window.title('Quick Analyzer')
window.geometry("740x530")
window.resizable(False, False)
window.iconbitmap('Analysis.ico')
#window.iconphoto(False,img)
fram1 = Frame(window)
fram1.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=TOP)
fram2 = Frame(window)
fram2.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=BOTTOM)
fram3 = Frame(window)
fram3.pack(ipadx=20, ipady=100, fill=tkinter.BOTH, padx=5)
#scrollY = Scrollbar(fram3, orient=VERTICAL)
#scrollY.pack(side=RIGHT, fill=Y)
#scrollX = Scrollbar(fram3,orient=HORIZONTAL)
#scrollX.pack(side=BOTTOM,fill=X)
global countOfFac
countOfFac = 0
global facNum
##############################------------main window------------###############################
global pathListView_1
#pathListView_2 = ttk.Scrollbar(fram3, orient=VERTICAL, command=pathListView_1.yview)
#pathListView_2.grid(row=0, column=1, sticky=tkinter.NS)
#pathListView_1['yscrollcommand'] = pathListView_2.set
pathListView_1 = ttk.Treeview(fram3)
pathListView_1.pack(padx=5, pady=5, fill=BOTH, expand=1)
global vsb
vsb = ttk.Scrollbar(pathListView_1, orient="vertical", command=pathListView_1.yview)
vsb.pack(side='right', fill='y')
global hsb
hsb = ttk.Scrollbar(pathListView_1, orient="horizontal", command=pathListView_1.xview)
hsb.pack(side='bottom', fill='x')
# Create vertical scrollbar
pathListView_1.configure(yscrollcommand=vsb.set)
# Create horizontal scrollbar
pathListView_1.configure(xscrollcommand=hsb.set)
t = tkinter.StringVar()
ld = tkinter.StringVar()
lb = tkinter.StringVar
excractData = []
filenames = 0
def open_file():
    global filenames

    filenames = filedialog.askdirectory()
    #shutil.copy('C:\\THPS\\Data\\Upload_PMD_template.xlsx', 'C:\\THPS')
    quickAnalyzer.fname = filenames
    #FacilityNames.filelist = filenames
    #filenames = fi ledialog.askopenfilenames()
    #newfilenames
    os_run(filenames)
    t.set(filenames)
    #more_analysis(filenames, pathListView_1)
    #print(filenames)
    #print(os.listdir(filenames))
    #tupleToStr(filenames)

def more_analysis():
    analysis.analysis(filenames, pathListView_1)

def os_run(path):
    #current working dir bu getcwd() function
    #print(os.getcwd())
    os.chdir(path)
    var=os.listdir(path)
    #num_of_facilities(len(var))
    #print(os.listdir(path))

    global count
    count = 0

    for file in os.listdir():
        try:
            name, ext = os.path.splitext(file)
            splitted = name.split(" ")
            if ext == ".mdb":

                # run strip to remove spaces
                splitted = [s.strip() for s in splitted]
                from_tuple = "".join(path)
                to_normal_path = from_tuple.replace("/", "\\")
                new_name = f"{to_normal_path}{'\\'}{name}{ext}"

                ren = os.renames(file, new_name)

                count += 1
                conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                             f"DBQ={new_name}")
                if new_name:
                    #print(new_name)
                    conn = pyodbc.connect(conn_str1)
                    cur = conn.cursor()
                    cur.execute("SELECT * FROM tblConfig")
                    for row in cur.fetchall():
                        pathListView_1.insert('', 'end', iid=count, values=(row[3], new_name))
                        window.update_idletasks()
                        new_namee = f"{row[4]}_{row[5]}_{row[7]}{ext}"

                    conn.commit()
                    conn.close()

            else:
                continue
        except Exception as e:
            res = mb.askquestion('Exit Application', e)
            if res == 'yes':
                window.destroy()
            else:
                mb.showinfo('return', 'EXIT!')
    #button4 = Button(fram2, text=f"{'facilities #'}{len(pathListView_1.get_children())}", command=ctcToSharepoint)
    #button4.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.LEFT)
    #countOfFac = len(pathListView_1.get_children())
    facNum.config(text=f"{'facilities #'}{len(pathListView_1.get_children())}")
    window.update_idletasks()

#####@@@@@@@-------------CSV FILE DIALOG BOX POPUP-------------------------@@@@@@######
def kill_window():
    window2.destroy()
def csv_file_dialog_popup():
    try:
        file = filedialog.askdirectory()
        #shutil.copy('C:\\THPS\\Integration Council Summary Revised.xlsx', 'C:\\THPS\\Data')
        from_tuple = "".join(file)
        to_normal_path = from_tuple.replace("/", "\\")
        t.set(to_normal_path)

        if rd_exce_and_csv_file(file):
            ps = psutil.Process(eid_sheet(file))
            ps.suspend()
        elif eid_sheet(file):
            # ps2 = psutil.Process(first_to_last_date_sheet(file))
            # ps2.suspend()
            ps3 = psutil.Process(rd_exce_and_csv_file(file))
            ps3.suspend()
        # else:
        #   first_to_last_date_sheet(file)
        #  ps2 = psutil.Process(eid_sheet(file))
        # ps3 = psutil.Process(rd_exce_and_csv_file(file))
        # ps3.suspend()
        # ps2.suspend()
    except Exception as e:
        res=mb.askquestion('Exit Application', e)
        if res=='yes':
            window.destroy()
        else:
            mb.showinfo('Return', 'Returning to main applicaation')





#####@@@@@@@-------------CSV FILE DIALOG BOX POPUP-------------------------@@@@@@######

###########@@@@@@@@@@@@@@@@@@@---------------read CSV file & excel file---------------------@@@@@@@@@@@@@@@@@@@@@@@@@@@##############
def rd_exce_and_csv_file(filepath):
    from_tuple = "".join(filepath)
    to_normal_path = from_tuple.replace("/", "\\")
    global csv_file_count
    csv_file_count = 0
    for csv_names in os.listdir(filepath):
        name, ext = os.path.splitext(csv_names)
        new_name = f"{to_normal_path}{'\\'}{name}{ext}"
        print_names = new_name

        wb_excel = openpyxl.load_workbook(
            'C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
        ws = wb_excel['HIVVL']

#----------------------------VARIABLE FOR HIVVL SHEET--------------------------------#
        global registered_to_etr_module
        registered_to_etr_module = 0
        global received_at_ctc3
        received_at_ctc3 = 0
        global results
        results = 0
        global seven_without_result
        seven_without_result = 0
        global changed_date_status_received_at_ctc3
        changed_date_status_received_at_ctc3 = ''
# ----------------------------END OF VARIABLE FOR HIVVL SHEET--------------------------------#


        if ext == '.CSV':
            print(new_name)
            csv_file_count += 1
            pathListView_1.insert('', 'end', iid=csv_file_count, values=(name, new_name))
            window.update_idletasks()
            with open(f'{new_name}', 'r') as my_csv_file_to_read:
                csv_reader = csv.DictReader(my_csv_file_to_read)
                for line in csv_reader:
                    if line['sampleType'] != 'DBS':
                        date_time_entered_in_ctc2 = line['DateTimeEnteredInCTC2']
                        date_status_received_at_ctc3 = line['DateStatusReceivedAtCTC3']
                        date_formatted = date_status_received_at_ctc3[0:11].strip()
                        date_another_format = date_formatted[3:6]
                        # print(date_status_received_at_ctc3)
                        test_result = line['TestResult']
                        if date_time_entered_in_ctc2 != '':
                            registered_to_etr_module += 1
                        if date_status_received_at_ctc3 != '':
                            received_at_ctc3 += 1
                            if test_result == '':
                                if date_another_format == 'Jan' or date_another_format == 'Feb' or date_another_format == 'Mar' or date_another_format == 'Apr' or date_another_format == 'May' or date_another_format == 'Jun' or date_another_format == 'Jul' or date_another_format == 'Aug' or date_another_format == 'Sep' or date_another_format == 'Oct' or date_another_format == 'Nov' or date_another_format == 'Dec':
                                    changed_date_status_received_at_ctc3 = datetime.datetime.strptime(
                                        date_formatted,
                                        '%d/%b/%Y')
                                    num_days = datetime.datetime.today() - changed_date_status_received_at_ctc3

                                    if num_days.days >= 7:
                                        seven_without_result += 1
                                else:
                                    changed_date_status_received_at_ctc3 = datetime.datetime.strptime(
                                        date_formatted,
                                        '%d/%m/%Y')
                                    num_days = datetime.datetime.today() - changed_date_status_received_at_ctc3

                                    if num_days.days >= 7:
                                        seven_without_result += 1
                        if test_result != '':
                            if test_result != 'Invalid':
                                results += 1
            pending_results = received_at_ctc3 - results
            row_data = (csv_file_count, name, registered_to_etr_module, received_at_ctc3, results, pending_results,
                        seven_without_result)

            global count
            count = 0
            for it in row_data:
                ws.cell(row=2 + csv_file_count, column=1 + count, value=it)
                wb_excel.save('C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
                count += 1
        else:
            print('not ok in HIVVL')




###########@@@@@@@@@@@@@@@@@@@@@@@@---------------read CSV file with excel file---------------------@@@@@@@@@@@@@@@@@##############

######@@@@@@@@@@@@@@@@@@@@@@@--------------------EID SHEET------------------------@@@@@@@@@@@@@@@@@@@#######

def eid_sheet(filepath):
    from_tuple = "".join(filepath)
    to_normal_path = from_tuple.replace("/", "\\")
    global csv_file_count_eid
    csv_file_count_eid = 0
    for csv_names in os.listdir(filepath):
        name, ext = os.path.splitext(csv_names)
        new_name = f"{to_normal_path}{'\\'}{name}{ext}"

        wb_excel = openpyxl.load_workbook(
            'C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
        ws2 = wb_excel['EID']

        # ----------------------------VARIABLE FOR EID SHEET--------------------------------#
        global registered_to_etr_module_eid
        registered_to_etr_module_eid = 0
        global received_at_ctc3_eid
        received_at_ctc3_eid = 0
        global results_eid
        results_eid = 0
        global seven_without_result_eid
        seven_without_result_eid = 0
        global changed_date_status_received_at_ctc3_eid
        changed_date_status_received_at_ctc3_eid = ''
        # ----------------------------END VARIABLE FOR EID SHEET--------------------------------#



        if ext == '.CSV':
            csv_file_count_eid += 1
            with open(f'{new_name}', 'r') as my_csv_file_to_read:
                csv_reader = csv.DictReader(my_csv_file_to_read)
                for line in csv_reader:
                    if line['sampleType'] == 'DBS':
                        date_time_entered_in_ctc2 = line['DateTimeEnteredInCTC2']
                        date_status_received_at_ctc3 = line['DateStatusReceivedAtCTC3']
                        # print(date_status_received_at_ctc3[0:11].strip())
                        date_formatted = date_status_received_at_ctc3[0:11].strip()
                        date_another_format = date_formatted[3:6]
                        test_result = line['TestResult']
                        if date_time_entered_in_ctc2 != '':
                            registered_to_etr_module_eid += 1
                        if date_status_received_at_ctc3 != '':
                            received_at_ctc3_eid += 1
                            if test_result == '':
                                if date_another_format == 'Jan' or date_another_format == 'Feb' or date_another_format == 'Mar' or date_another_format == 'Apr' or date_another_format == 'May' or date_another_format == 'Jun' or date_another_format == 'Jul' or date_another_format == 'Aug' or date_another_format == 'Sep' or date_another_format == 'Oct' or date_another_format == 'Nov' or date_another_format == 'Dec':
                                    changed_date_status_received_at_ctc3 = datetime.datetime.strptime(
                                        date_formatted,
                                        '%d/%b/%Y')
                                    num_days = datetime.datetime.today() - changed_date_status_received_at_ctc3

                                    if num_days.days >= 7:
                                        seven_without_result_eid += 1
                                else:
                                    changed_date_status_received_at_ctc3 = datetime.datetime.strptime(
                                        date_formatted,
                                        '%d/%m/%Y')
                                    num_days = datetime.datetime.today() - changed_date_status_received_at_ctc3

                                    if num_days.days >= 7:
                                        seven_without_result_eid += 1

                        if test_result != '':
                            if test_result != 'Invalid':
                                results_eid += 1
            pending_results_eid = received_at_ctc3_eid - results_eid
            row_data_eid = (csv_file_count_eid, name, registered_to_etr_module_eid, received_at_ctc3_eid, results_eid,
                            pending_results_eid,
                            seven_without_result_eid)


            global count_1
            count_1 = 0
            for it_eid in row_data_eid:
                ws2.cell(row=1 + csv_file_count_eid, column=1 + count_1, value=it_eid)
                wb_excel.save('C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
                count_1 += 1
        else:
            continue


######@@@@@@@@@@@@@@@@@@@@@@@--------------------END EID SHEET------------------------@@@@@@@@@@@@@@@@@@@#######


######@@@@@@@@@@@@@@@@@@@@@@@--------------------FIRST_TO_LAST_DATE SHEET------------------------@@@@@@@@@@@@@@@@@@@#######

def first_to_last_date_sheet(filepath):
    from_tuple = "".join(filepath)
    to_normal_path = from_tuple.replace("/", "\\")
    global csv_file_count_eid
    csv_file_count_eid = 0
    for csv_names in os.listdir(filepath):
        name, ext = os.path.splitext(csv_names)
        new_name = f"{to_normal_path}{'\\'}{name}{ext}"

        wb_excel = openpyxl.load_workbook(
            'C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
        ws2 = wb_excel['FIRST_TO_LAST_DATE']

        # ----------------------------VARIABLE FOR EID SHEET--------------------------------#
        global registered_to_etr_module_eid
        registered_to_etr_module_eid = 0
        global received_at_ctc3_eid
        received_at_ctc3_eid = 0
        global results_eid
        results_eid = 0
        global seven_without_result_eid
        seven_without_result_eid = 0
        global changed_date_status_received_at_ctc3_eid
        changed_date_status_received_at_ctc3_eid = ''
        # ----------------------------END VARIABLE FOR EID SHEET--------------------------------#

        csv_file_count_eid += 1

        with open(f'{new_name}', 'r') as my_csv_file_to_read:
            csv_reader = csv.DictReader(my_csv_file_to_read)
            for line in csv_reader:
                    date_time_entered_in_ctc2 = line['DateTimeEnteredInCTC2']
                    date_status_received_at_ctc3 = line['DateStatusReceivedAtCTC3']
                    # print(date_status_received_at_ctc3[0:11].strip())
                    date_formatted = date_status_received_at_ctc3[0:11].strip()
                    date_another_format = date_formatted[3:6]
                    test_result = line['TestResult']
                    if date_time_entered_in_ctc2 != '':
                        print(date_time_entered_in_ctc2[0:11])
                        registered_to_etr_module_eid += 1

        pending_results_eid = received_at_ctc3_eid - results_eid
        row_data_eid = (name, registered_to_etr_module_eid, received_at_ctc3_eid, results_eid, pending_results_eid,
                        seven_without_result_eid)

        global count_1
        count_1 = 0
        for it_eid in row_data_eid:
            ws2.cell(row=1 + csv_file_count_eid, column=2 + count_1, value=it_eid)
            wb_excel.save('C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx')
            count_1 += 1
######@@@@@@@@@@@@@@@@@@@@@@@--------------------END FIRST_TO_LAST_DATE SHEET------------------------@@@@@@@@@@@@@@@@@@@#######


#####@@@@@@@@@@@@@@@@@@@@@@@------------EXPORT EXCEL------------------------@@@@@@@@@@@@@@@@@@@@#########
def export_excel():
    filepath = filedialog.askdirectory()
    from_tuple = "".join(filepath)
    to_normal_path = from_tuple.replace("/", "\\\\")
    shutil.move('C:\\THPS\\Analyzer\\Integration Council Summary Revised.xlsx', to_normal_path)

def quick_analyzer():
    #quickAnalyzer.qAn()
    if __name__ == '__main__':
        app = QApplication(sys.argv)
        window = quickAnalyzer.MainWindow()
        sys.exit(app.exec())


def tuple_to_str(toStr):
    from_tuple = "".join(toStr)
    to_normal_path = from_tuple.replace("/", "\\\\")
    conn(to_normal_path)
#####@@@@@@@@@@@@@@@@@@@@@@@------------EXPORT EXCEL------------------------@@@@@@@@@@@@@@@@@@@@#########


def ctcToSharepoint():
    newpath = t.get()
    #ld.set(newpath)
    dat(newpath)

def dat(newpath):
    #cred = HttpNtlmAuth('aally@thps.or.tz', 'Roq04744')
    #site = Site('https://thpsor.sharepoint.com/sites/METHPS/', auth=cred)
    #authcookie = Office365('https://thpsor.sharepoint.com', username='aally@thps.or.tz', password='Roq04744').GetCookies()
    #site = Site('https://thpsor.sharepoint.com/sites/METHPS/', authcookie=authcookie)
    #site.AddList('My New List', description='Great List!', templateID='Custom List')

    # SharePoint site and list details
    site_url = "https://thpsor.sharepoint.com/sites/METHPS/"
    list_name = "Your List Name"

    ctx = ClientContext(site_url).with_credentials(UserCredential("aally@thps.or.tz", "Roq04744"))

    sharepoint_list = ctx.web.lists.get_by_title(list_name)
    new_item = {
        "Title": "New Item Title",
        "Status": "Pending"
    }
    item = sharepoint_list.add_item(new_item).execute_query()
    print(f"Added new item with ID: {item.properties['Id']}")

    copyto = filedialog.askdirectory()
    pathListView_1.detach()
    old_to_str = "".join(newpath)
    old_path = old_to_str.replace("/", "\\")
    print(old_path)
    for names in os.listdir(newpath):

        name, ext = os.path.splitext(names)
        tuple_to_str = "".join(copyto)
        toNormalPath = tuple_to_str.replace("/", "\\")
        print(toNormalPath)
        if ext == ".mdb":
            destinationpath = f"{newpath}{'\\'}{name}{ext}"
            conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                         f"DBQ={destinationpath}")
            # pathListView.insert('', 'end', iid=count, values=(name, new_name))

            conn = pyodbc.connect(conn_str1)
            cur = conn.cursor()
            cur.execute("SELECT * FROM tblConfig")
            for row in cur.fetchall():
            #----------------------------------------------------------------------------------------PWANI----------------------------------------------------------------------------------------
                if row[4] == "TZ.ET.PW":
                    if row[5]=="TZ.ET.PW.KH":
                        if row[7]=="108444-1":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Kongowe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"

                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104713-3":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Medewell Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108453-2":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Misugusugu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104993-1":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Miswe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105080-6":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Mkoani Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106001-1":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Mwendapole Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107942-5":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Tumbi Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108459-9":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Vikawe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108270-0":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Visiga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108271-8":
                            new_name1 = f"{'Pwani'}_{'Kibaha TC'}_{'Visiga Seminary Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.ET.PW.KH":
                        if row[7]=="100983-6":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Disunyara Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101267-3":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Gumba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102790-3":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Kikongo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108445-8":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Kwala Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103967-6":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Mkagindu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108260-1":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Vikuge Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105189-5":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Mlandizi Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107186-9":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Ruvu Station Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107530-8":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'Soga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107591-0":
                            new_name1 = f"{'Pwani'}_{'Kibaha DC'}_{'St. Getrude Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.ET.PW.KS":
                        if row[7]=="100873-9":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Chole Dispensary (Kisarawe DC)'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101385-3":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Homboza Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103079-0":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Kisarawe District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104237-3":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Maneromango Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104371-0":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Masaki Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104380-1":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Masanganya Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105431-1":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Msanga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106047-4":
                            new_name1 = f"{'Pwani'}_{'Kisarawe DC'}_{'Mzenga Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.ET.PW.RF":
                        if row[7]=="101136-0":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Faraja Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101700-3":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Ikwiriri Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101701-1":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Ikwiriri Mission Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105266-1":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Mohoro Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106731-3":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Nyaminywili Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106752-9":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Nyamwage Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108211-4":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Utete Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100571-9":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Bungu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102076-7":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Jaribu Mpakani Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102607-9":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Kibiti Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102769-7":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Kikale Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="113869-2":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Kinyanya Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104323-1":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Mariam Consolatha Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104685-3":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Mbwera Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104697-8":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Mchukwi Mission Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106734-7":
                            new_name1 = f"{'Pwani'}_{'Kibiti DC'}_{'Nyamisati Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TTZ.ET.PW.RF":
                        if row[7]=="102839-8":
                            new_name1 = f"{'Pwani'}_{'Rufiji DC'}_{'Kilimani Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.ET.PW.BA":
                        if row[7]=="100221-1":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Bagamoyo Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101157-6":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Fukayosi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102545-1":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Kerege Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103041-0":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Kiromo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104146-6":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Maurunge Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104301-7":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Mapinga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108388-0":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Yombo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108417-7":
                            new_name1 = f"{'Pwani'}_{'Bagamoyo DC'}_{'Zinga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108252-8":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Vigwaza Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100706-1":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Chalinze Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103224-2":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Kiwangwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103389-3":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Kwaruhombo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103643-3":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Lugoba Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104471-8":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Matipwili Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104486-6":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Matuli Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104686-1":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Mbwewe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104955-0":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Miono Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105443-6":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Msata Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105483-2":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Msoga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108502-6":
                            new_name1 = f"{'Pwani'}_{'Chalinze DC'}_{'Ubena Zomozi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.ET.PW.MU":
                        if row[7]=="105898-1":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Mwanambaya Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106492-2":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Njia Nne Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100171-8":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Arafa-Kiparang\'anda Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101852-2":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Irene Kilimahewa Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="111079-0":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Kisemvule Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103107-9":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Kisiju Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103912-2":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Magawa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="111493-3":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Mfurumwambao Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105047-5":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Mkamba Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105143-2":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Mkuranga District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103109-5":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Nyota ya Bahari Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107586-0":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'St. Francis Xavier Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107642-1":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'St. Vicent Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108239-5":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Uzima Mission Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108258-5":
                            new_name1 = f"{'Pwani'}_{'Mkuranga DC'}_{'Vikindu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.ET.PW.MF":
                        if row[7]=="100290-6":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Baleni Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100769-9":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Chemchem Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100889-5":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Chunguruma Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103045-1":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Kirongwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103875-1":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Mafia District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108204-9":
                            new_name1 = f"{'Pwani'}_{'Mafia DC'}_{'Utende Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)

            #------------------------------------------------------------------------------------------------END PWANI----------------------------------------------------------------------------------------------------------#
            # ----------------------------------------------------------------------------------------SHINYANGA----------------------------------------------------------------------------------------
                if row[4] == "TZ.WT.SY":
                    if row[5]=="TZ.WT.SY.KA":
                        if row[7]=="101866-2":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Isagehe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"

                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102041-1":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Iyenze Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102172-4":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Kagongwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102181-5":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Kahama Ditrict Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102807-5":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Kilago Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102922-2":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Kinaga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="111361-2":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Mwendakulima Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106022-7":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Mwime Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="110123-7":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Ngogwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106713-1":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Nyambula Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107342-8":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Seeke Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108427-6":
                            new_name1 = f"{'Shinyanga'}_{'Kahama TC'}_{'Zongomela Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100446-4":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Bugarama Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100536-2":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Bulige Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100587-5":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Busangi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100762-4":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Chela Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101869-6":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Isaka Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102073-4":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Jana Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107887-2":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Kakola Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102434-8":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Kashishi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103722-5":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Lunguya Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="110028-8":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Mwalugulu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="112136-7":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Mwanase Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106364-3":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Ngaya Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106607-5":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Ntobo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106619-0":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Nundu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107349-3":
                            new_name1 = f"{'Shinyanga'}_{'Msalala DC'}_{'Segese Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100512-3":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Bukomela Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100548-7":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Bulungwa Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100594-1":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Busenda Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100718-6":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Chambo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101469-5":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Idahima Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101599-9":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Igwamanoni Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102924-8":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Kinamapula Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103136-8":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Kisuke Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104293-6":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Mapamba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105395-8":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Mpunze Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="110031-2":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Mwabomba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106590-3":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Nsunga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106685-1":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Nyalwelwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="110026-2":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Nyankende Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="111083-2":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Sabasabini Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107987-0":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Ubagwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108063-9":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Ukune Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108080-3":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Ulowa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108173-6":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Ushetu Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108231-2":
                            new_name1 = f"{'Shinyanga'}_{'Ushetu DC'}_{'Uyogo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.WT.SY.KU":
                        if row[7]=="109245-1":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Badi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100424-1":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Bubiki Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100441-5":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Buganika Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100532-1":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Bulekela Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="100561-0":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Bunambiyu Heath Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="111779-5":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Dr. Jakaya Kikwete Ditrict Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101488-5":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Idukilo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="101983-5":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Itilima Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="102861-2":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Kiloleli Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103099-8":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Kishapu Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103444-6":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Lagana Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="103906-4":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Maganzo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="104956-8":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Mipa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105805-6":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Mwadui Williamson Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="105868-4":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Mwamashele Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106303-1":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Negezi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106303-1":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Negezi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106467-4":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Nhobola Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="106818-8":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Nyasamba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107352-7":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Sekebugoro Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107525-8":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Somagedi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="107547-2":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Songwa Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        elif row[7]=="108003-5":
                            new_name1 = f"{'Shinyanga'}_{'Kishapu DC'}_{'Uchunga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    elif row[5]=="TZ.WT.SY.SH":
                        if row[7]=="100455-5":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Bugisi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="101623-7":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Ihugi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103790-2":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Lyabukande Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105833-8":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Mwakitolyo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105843-7":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Mwalukwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105864-3":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Mwamanyunda Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106479-9":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Nindo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107250-3":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Salawe Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107270-1":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Samuye Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107416-0":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Shilabela Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107523-3":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Solwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107827-8":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Tinde Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="108164-5":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga DC'}_{'Usanda Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="100711-1":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Chamaguha Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="100774-9":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Chibe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="101430-7":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Ibadakuli Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102281-3":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Kambarage Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103256-4":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Kizumbi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103280-4":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Kolandoto DDH'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105980-7":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Mwawaza Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106395-7":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Ngokolo RC Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106896-4":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Old Shinyanga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107423-6":
                            new_name1 = f"{'Shinyanga'}_{'Shinyanga MC'}_{'Shinyanga Regional Ref Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
            # ----------------------------------------------------------------------------------------END SHINYANGA----------------------------------------------------------------------------------------
            # ----------------------------------------------------------------------------------------TANGA----------------------------------------------------------------------------------------
                if row[4] == "TZ.NT.TN":
                    if row[5]=="TZ.NT.TN.LS":
                        if row[7]=="100556-0":
                            new_name1 = f"{'Tanga'}_{'Bumbuli DC'}_{'Bumbuli Mission Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104796-8":
                            new_name1 = f"{'Tanga'}_{'Bumbuli DC'}_{'Mgwashi Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105390-9":
                            new_name1 = f"{'Tanga'}_{'Bumbuli DC'}_{'Mponde Mvuga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107550-6":
                            new_name1 = f"{'Tanga'}_{'Bumbuli DC'}_{'Soni Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107731-2":
                            new_name1 = f"{'Tanga'}_{'Bumbuli DC'}_{'Tamota Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102319-1":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Kangagai Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103358-8":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Kwai Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103756-3":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Lushoto Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104178-9":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Malindi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104272-0":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Manolo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105183-8":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Mlalo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105211-7":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Mlola Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105240-6":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Mnazi Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105247-1":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Mng\'aro Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107668-6":
                            new_name1 = f"{'Tanga'}_{'Lushoto DC'}_{'Sunga Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.HD":
                        if row[7]=="102144-3":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Kabuku Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102321-7":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Kang\'ata Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105060-8":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Mkata Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107346-9":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Segera Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103374-5":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'St. Francis Kwamkono Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="113572-2":
                            new_name1 = f"{'Tanga'}_{'Handeni TC'}_{'Chanika Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="101313-5":
                            new_name1 = f"{'Tanga'}_{'Handeni TC'}_{'Handenni District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102656-6":
                            new_name1 = f"{'Tanga'}_{'Handeni TC'}_{'Kideleko Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104978-2":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Misima Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105414-7":
                            new_name1 = f"{'Tanga'}_{'Handeni DC'}_{'Msaje Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.KI":
                        if row[7]=="100287-2":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Balang\'a Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="100723-6":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Chamtui Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102605-3":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kibirashi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102797-8":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kikunde Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102852-1":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kilindi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102853-9":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kilindi Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103396-8":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kwediboma Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103403-2":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kwekivu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103417-2":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Kwinji Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105449-3":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Msente Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105509-4":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Mswaki Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106302-3":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Negero Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106950-9":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Pagwi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107542-3":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Songwe Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107952-4":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Tunguli Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="108290-8":
                            new_name1 = f"{'Tanga'}_{'Kilindi DC'}_{'Vyadigwa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.KO":
                        if row[7]=="100572-7":
                            new_name1 = f"{'Tanga'}_{'Korogwe DC'}_{'Bungu Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="101300-2":
                            new_name1 = f"{'Tanga'}_{'Korogwe DC'}_{'Hale Sisi Kwa Sisi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103975-9":
                            new_name1 = f"{'Tanga'}_{'Korogwe DC'}_{'Magoma Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104529-3":
                            new_name1 = f"{'Tanga'}_{'Korogwe DC'}_{'Mazinde Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105280-2":
                            new_name1 = f"{'Tanga'}_{'Korogwe DC'}_{'Mombo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="109264-2":
                            new_name1 = f"{'Tanga'}_{'Korogwe TC'}_{'Korogwe District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104048-4":
                            new_name1 = f"{'Tanga'}_{'Korogwe TC'}_{'Majengo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104784-4":
                            new_name1 = f"{'Tanga'}_{'Korogwe TC'}_{'Mgombezi Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107603-3":
                            new_name1 = f"{'Tanga'}_{'Korogwe TC'}_{'St. Joseph Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107625-6":
                            new_name1 = f"{'Tanga'}_{'Korogwe TC'}_{'St. Raphael Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.MK":
                        if row[7]=="100946-3":
                            new_name1 = f"{'Tanga'}_{'Mkinga DC'}_{'Daluni Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104309-0":
                            new_name1 = f"{'Tanga'}_{'Mkinga DC'}_{'Maramba Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105024-4":
                            new_name1 = f"{'Tanga'}_{'Mkinga DC'}_{'Mjesani Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105074-9":
                            new_name1 = f"{'Tanga'}_{'Mkinga DC'}_{'Mkinaga Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.MH":
                        if row[7]=="100107-2":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Amani Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="100549-5":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Bulwa Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102660-8":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Kididima Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102719-2":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Kigombe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103351-3":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Kwabada Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103354-7":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Kwafungo Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103966-8":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Magila Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104983-2":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Misozwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105056-6":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Mkanyageni Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105158-0":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Mkuzi Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105568-0":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Mtindiro Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105648-0":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Muheza Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106545-7":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Nkumba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107028-3":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Potwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107531-6":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Songa Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107865-8":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Tongwe Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107999-5":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Ibwari Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="108419-3":
                            new_name1 = f"{'Tanga'}_{'Muheza DC'}_{'Zirai Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.PA":
                        if row[7]=="100601-4":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Bushiri Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102730-9":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Kiguru Simba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102896-8":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Kimang\'a Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103017-0":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Kipumbwi Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105040-0":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Mkalamo Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106008-6":
                            new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Mwera Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        new_name1 = f"{'Tanga'}_{'Pangani DC'}_{'Pangani District Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                        if row[7]=="106967-3":
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                    if row[5]=="TZ.NT.TN.TN":
                        if row[7]=="100966-1":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Depot Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="101032-1":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Duga Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102322-5":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Kange Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="102568-3":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Kibafuta Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103031-1":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Kirare Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103135-0":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Kisosora Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103825-6":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Mabokweni Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="103884-3":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Mafuriko Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104130-0":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Makorora Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104365-2":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Marungu Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104415-5":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Masiwani Shamba Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="104897-4":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Mikanjuni Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="105829-6":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Mwakidila Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106339-5":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Ngamiani Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106450-0":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Nguvumali Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="106961-6":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Pande Dispensary'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107025-9":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Pongwe Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107225-5":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Safi Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107744-5":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Tanga Central Other Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="100405-0":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Tanga Regional Referral Hospital'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
                        if row[7]=="107912-8":
                            new_name1 = f"{'Tanga'}_{'Tanga CC'}_{'Tumaini Health Center'}_{datetime.datetime.now().strftime("%d")}-{datetime.datetime.now().strftime("%b")}-{datetime.datetime.now().strftime("%Y")}{ext}"
                            to_zip_file(names, new_name1, old_path, toNormalPath)
            # ----------------------------------------------------------------------------------------END TANGA----------------------------------------------------------------------------------------

        else:
            continue

def to_zip_file(names, new_name1, old_path, newfolder):
    shutil.copy(names, new_name1)
    #os.remove(new_name1)
    myfile_to_zip = zipfile.ZipFile(f"{new_name1}{'.zip'}", 'w', compression=zipfile.ZIP_DEFLATED)
    newfil = myfile_to_zip.write(new_name1)
    myfile_to_zip.close()
    os.remove(new_name1)
    if old_path!=newfolder:
        shutil.move(f'{new_name1}{'.zip'}', newfolder)




def delete_row():
    for row in pathListView_1.get_children():
        pathListView_1.delete(row)


entry = Entry(fram1, textvariable=t)
entry.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, expand=True, side=tkinter.LEFT)
button = Button(fram1, text="Browse CTC2Export", command=open_file)
button.pack(ipadx=10, ipady=3, fill=tkinter.X, padx=1, expand=True, side=tkinter.LEFT)
button2 = Button(fram1, text="Browse CSV", command=csv_file_dialog_popup)
button2.pack(ipadx=10, ipady=3, fill=tkinter.X, padx=1, expand=True, side=tkinter.LEFT)
button3 = Button(fram1, text="Clear", command=delete_row)
button3.pack(ipadx=10, ipady=3, fill=tkinter.X, padx=1, expand=True, side=tkinter.LEFT)

#TABLEVIEW
pathListView_1['columns'] = ('Facility', 'filePath')
pathListView_1.column("#0", width=0, stretch=NO)
pathListView_1.column("Facility", anchor=CENTER, width=150)
pathListView_1.column("filePath", anchor=W, width=560)
pathListView_1.heading("#0", text="", anchor=CENTER)
pathListView_1.heading("Facility", text="Facility", anchor=CENTER)
pathListView_1.heading("filePath", text="File Path", anchor=W)

#ACCESS CODE - CONNECT FUNCTION
def conn(connect):
    conn_str = (r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
                fr'DBQ=C:\Users\AMOHAMED1\Desktop\new\CHOLEHC_23102023-new-file-01-06-2018.mdb;')
    conn = pyodbc.connect(conn_str)

    cur = conn.cursor()
    cur.execute("SELECT * FROM tblPatients")

    for row in cur.fetchall():
        pathListView_1.insert('', 'end', iid=row[1], values=(row[1], row[2]))
        window.update_idletasks()
        #print(row[1],row[2])

    #print(connect)

num=7
#END OF TABLEVIEW
#entry = Entry(fram3, textvariable=ld)
#entry.pack(ipadx=20, ipady=3, padx=5, fill=tkinter.BOTH, expand=True)
#text = Text(fram2)
#text.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
count_tems_2 = PanedWindow(fram2)
count_tems_2.pack(fill=tkinter.BOTH)
count_tems = PanedWindow(fram2)
count_tems.pack(fill=tkinter.BOTH)
global current_var
current_var = tkinter.StringVar(count_tems, '--All--')
dorpdown_widget = ttk.Combobox(count_tems, textvariable=current_var)
dorpdown_widget['values'] = ['Region', 'COUNCIL NAME', 'Facility Name']
dorpdown_widget['state'] = 'readonly'
dorpdown_widget.pack(fill=tkinter.X, padx=5, pady=5)




#button_count_tems = Button(count_tems, text="count", command=count_folder_items)
#count_tems.add(button_count_tems)

label_count = Label(count_tems_2, text="Counts:")
count_tems_2.add(label_count)
label_count_2 = Label(count_tems_2)
count_tems_2.add(label_count_2)
global store_data_in_array
store_data_in_array = []
location_file = pd.read_excel("C:\\THPS\\Analyzer\\Facility Code.xlsx")
def count_selection(event):
    new_var = current_var.get()
    #print(pathListView_1.get_children().count())
    for table_list in pathListView_1.get_children():
        store_data_in_array.append(pathListView_1.item(table_list)['values'][0])
        #print(pd.DataFrame(pathListView_1.item(table_list)))

    #--------Selected items-------
    #print(store_data_in_array)
    new_HFR_code = pd.DataFrame(store_data_in_array)
    new_HFR_code = new_HFR_code.rename(columns={0:'HFR Code'})
    print(new_var)
    if new_HFR_code.empty:
        print('mim')
    else:
        new_HFR_code_concat_location_file = pd.merge(new_HFR_code,location_file, how='inner', on=['HFR Code'])
        print(location_file.columns)
        print(new_HFR_code_concat_location_file)
        print(new_var)
        #global current_var_1
        #current_var_1 = tkinter.StringVar(count_tems, '--All--')
        global dorpdown_widget_1
        global dorpdown_widget_2
        global dorpdown_widget_3

        if new_var == 'Region':
            if dorpdown_widget_1.winfo_exists() == True:
                print('exist')
            else:
                dorpdown_widget_1 = ttk.Combobox(count_tems, textvariable='Region')
                dorpdown_widget_1['values'] = list(new_HFR_code_concat_location_file[new_var].unique())
                global count_selected
                count_selected = len(list(new_HFR_code_concat_location_file[new_var].unique()))
                dorpdown_widget_1['state'] = 'readonly'
                dorpdown_widget_1.pack(fill=tkinter.X, padx=5, pady=5)
                label_count_2.config(text=new_var+": "+str(count_selected))
        elif new_var == 'COUNCIL NAME':
            if dorpdown_widget_2.winfo_exists():
                print('exist')
            else:
                dorpdown_widget_2 = ttk.Combobox(count_tems, textvariable='COUNCIL NAME')

                dorpdown_widget_2['values'] = list(new_HFR_code_concat_location_file[new_var].unique())
                global count_selected_2
                count_selected_2 = len(list(new_HFR_code_concat_location_file[new_var].unique()))
                dorpdown_widget_2['state'] = 'readonly'
                dorpdown_widget_2.pack(fill=tkinter.X, padx=5, pady=5)
                label_count_2.config(text=new_var+": "+str(count_selected))
        elif new_var == 'Facility Name':
            if dorpdown_widget_3.winfo_exists():
                print('exist')
            else:
                dorpdown_widget_3 = ttk.Combobox(count_tems, textvariable='Facility Name')

                dorpdown_widget_3['values'] = list(new_HFR_code_concat_location_file[new_var].unique())
                global count_selected_3
                count_selected_3 = len(list(new_HFR_code_concat_location_file[new_var].unique()))
                dorpdown_widget_3['state'] = 'readonly'
                dorpdown_widget_3.pack(fill=tkinter.X, padx=5, pady=5)
                label_count_2.config(text=new_var+": "+str(count_selected))


dorpdown_widget.bind('<<ComboboxSelected>>', count_selection)
count_selection(Event)
window.update_idletasks()
def num_of_facilities(num_facilities):
    if num_facilities!='':
        button4 = Button(fram2, text=f"facilities #{num_facilities}", command=ctcToSharepoint)
        button4.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.LEFT)



button5 = Button(fram2, text="CTC2 Db for sharepoint", command=ctcToSharepoint)
button5.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
button6 = Button(fram2, text="Excel Export", command=export_excel)
button6.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
facNum = Label(fram2)
facNum.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.LEFT)
window.update_idletasks()
button7 = Button(fram2, text="More Analysis", command=more_analysis)
button7.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
#button7.config(state='disable')
button8 = Button(fram2, text="Analysis", command=quick_analyzer)
button8.pack(ipadx=20, ipady=3, fill=tkinter.X, padx=5, side=tkinter.RIGHT)
button8.config(state='disable')
window.mainloop()
