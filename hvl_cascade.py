from tkinter import messagebox as mb
import os
import pyodbc
import pandas as pd
from tkinter import *
def hvl_cascade(path, pathListView_1, window2, panel_all_checks_1):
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
                    yes_value = new_def_1[new_def_1['Updated_Pharmacy'] == 'Yes'].groupby('Districts').count().iloc[
                        0, 1]
                    no_value = new_def_1[new_def_1['Updated_Pharmacy'] == 'No'].groupby('Districts').count().iloc[
                        0, 1]
                    fname3_access_file_count_1 = Label(panel_all_checks_1, text=new_def_1.iloc[0, 3])
                    fname3_access_file_count_1.grid(column=0, row=access_file_count_1 + 2, ipadx=2, ipady=2,
                                                    sticky=W)
                    fname3_access_file_count_1 = Label(panel_all_checks_1, text=yes_value)
                    fname3_access_file_count_1.grid(column=1, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                    fname3_access_file_count_1 = Label(panel_all_checks_1, text=no_value)
                    fname3_access_file_count_1.grid(column=2, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                    updated_in_percent = (int(yes_value) / int(yes_value + no_value))
                    fname3_access_file_count_1 = Label(panel_all_checks_1,
                                                       text="{:.1f}".format(updated_in_percent * 100))
                    fname3_access_file_count_1.grid(column=3, row=access_file_count_1 + 2, ipadx=2, ipady=2)
                    access_file_count_1 += 1
                    window2.update_idletasks()
            except Exception as e:
                res = mb.askquestion('Exit Application', e)
                if res == 'yes':
                    window2.destroy()
                else:
                    mb.showinfo('return', 'EXIT!')