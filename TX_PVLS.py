import tkinter
from tkinter import *
from tkinter import messagebox as mb
import os
import pyodbc
import analysis
import calendar
import datetime
import pandas as pd
import openpyxl

def PVLS_Fun(pathList, query, label, list, path, windowUpdate, DispensedDate, labDataPath, progress_bar):
    #fromDate
    lastDate = DispensedDate.get_date().split('/')
    day = int(lastDate[1])
    month = int(lastDate[0])
    year = 2000 + int(lastDate[2])
    dateOne = datetime.datetime(year, month, day, )
    global monthPeriod
    monthPeriod = dateOne.strftime("%d-%b-%Y")
    global myDate
    myDate = dateOne.strftime("%m/%d/%Y")
    #toDate
    lastDate = DispensedDate.get_date().split('/')
    day = int(lastDate[1])
    month = int(lastDate[0])
    year = 2000 + int(lastDate[2])
    date = datetime.datetime(year, month, day, )
    global myDate_to
    myDate_to = date.strftime("%m/%d/%Y")

    pathList['columns'] = ('HVL Eligible Clients', 'Clients with Collected HVL samples', 'Clients with one sample collected',
         'Clients with more than one sample collected', 'Total HVL Samples Collected', 'ClientsWithHVLSampleNotcollected',
                           'ClientsAttendedNotCollected', 'ClientsNotAttendedNotCollected', 'R','S','T','U','V','W','X','Y','Z',
                           'HVLSamplesTestedAtPOC','HVLSamplesReceivedAtHUBAndSentToTestingLab','HVLSamplesNotReceivedAndRejectedAtHUB',
                           'HVLSamplesNotLocatedAtHubAfterTheyWereReceived', 'HVLSamplesSentToATestingLabFromHubs')
    pathList.column("#0", width=0, stretch=NO)
    pathList.column("HVL Eligible Clients", anchor=N, width=80)
    pathList.column("Clients with Collected HVL samples", anchor=N, width=80)
    pathList.column("Clients with one sample collected", anchor=N, width=80)
    pathList.column("Clients with more than one sample collected", anchor=N, width=80)
    pathList.column("Total HVL Samples Collected", anchor=N, width=80)
    pathList.column("ClientsWithHVLSampleNotcollected", anchor=N, width=80)
    pathList.column("ClientsAttendedNotCollected", anchor=N, width=80)
    pathList.column("ClientsNotAttendedNotCollected", anchor=N, width=80)
    pathList.column("R", anchor=N, width=80)
    pathList.column("S", anchor=N, width=80)
    pathList.column("T", anchor=N, width=80)
    pathList.column("U", anchor=N, width=80)
    pathList.column("V", anchor=N, width=80)
    pathList.column("W", anchor=N, width=80)
    pathList.column("X", anchor=N, width=80)
    pathList.column("Y", anchor=N, width=80)
    pathList.column("Z", anchor=N, width=80)
    pathList.column("HVLSamplesTestedAtPOC", anchor=N, width=80)
    pathList.column("HVLSamplesReceivedAtHUBAndSentToTestingLab", anchor=N, width=80)
    pathList.column("HVLSamplesNotReceivedAndRejectedAtHUB", anchor=N, width=80)
    pathList.column("HVLSamplesNotLocatedAtHubAfterTheyWereReceived", anchor=N, width=80)
    pathList.column("HVLSamplesSentToATestingLabFromHubs", anchor=N, width=80)
    pathList.heading("#0", text="", anchor=W)
    pathList.heading("HVL Eligible Clients", text="HVL Eligible Clients", anchor=W)
    pathList.heading("Clients with Collected HVL samples", text="Clients with Collected HVL samples", anchor=W)
    pathList.heading("Clients with one sample collected", text="Clients with one sample collected", anchor=W)
    pathList.heading("Clients with more than one sample collected", text="Clients with more than one sample collected", anchor=W)
    pathList.heading("Total HVL Samples Collected", text="Total HVL Samples Collected", anchor=W)
    pathList.heading("ClientsWithHVLSampleNotcollected",text="ClientsWithHVLSampleNotcollected", anchor=W)
    pathList.heading("ClientsAttendedNotCollected",text="ClientsAttendedNotCollected", anchor=W)
    pathList.heading("ClientsNotAttendedNotCollected",text="ClientsNotAttendedNotCollected", anchor=W)
    pathList.heading("R",text="R", anchor=W)
    pathList.heading("S",text="S", anchor=W)
    pathList.heading("T",text="T", anchor=W)
    pathList.heading("U",text="U", anchor=W)
    pathList.heading("V",text="V", anchor=W)
    pathList.heading("W",text="W", anchor=W)
    pathList.heading("X",text="X", anchor=W)
    pathList.heading("Y",text="Y", anchor=W)
    pathList.heading("Z",text="Z", anchor=W)
    pathList.heading("HVLSamplesTestedAtPOC",text="HVLSamplesTestedAtPOC", anchor=W)
    pathList.heading("HVLSamplesReceivedAtHUBAndSentToTestingLab",text="HVLSamplesReceivedAtHUBAndSentToTestingLab", anchor=W)
    pathList.heading("HVLSamplesNotReceivedAndRejectedAtHUB",text="HVLSamplesNotReceivedAndRejectedAtHUB", anchor=W)
    pathList.heading("HVLSamplesNotLocatedAtHubAfterTheyWereReceived",text="HVLSamplesNotLocatedAtHubAfterTheyWereReceived", anchor=W)
    pathList.heading("HVLSamplesSentToATestingLabFromHubs", text="HVLSamplesSentToATestingLabFromHubs",anchor=W)
    label.config(text=list.get(ANCHOR))

    csv_file_count = 0
    #--------HVL Cascade-------TXPVLS---------------------------#
    global HVLEligibleClients
    HVLEligibleClients=0
    global withCllectedHVLSample
    withCllectedHVLSample=0
    global withOneSampleCollected
    withOneSampleCollected=0
    global withMoreThanOneSampleCollected
    withMoreThanOneSampleCollected=0
    global totalSmapleCollected
    totalSmapleCollected=0
    global ClientsWithHVLSampleNotcollected
    ClientsWithHVLSampleNotcollected=0
    global ClientsAttendedNotCollected
    ClientsAttendedNotCollected=0
    global ClientsNotAttendedNotCollected
    ClientsNotAttendedNotCollected=0
    # --------HVL Cascade-------TXPVLS---------------------------#
    #--------Array Variables----------#
    global temp
    temp = []
    global HVLEligibleClientsIDs
    HVLEligibleClientsIDs = []
    global saveIDs
    saveIDs = []
    # --------Array Variables----------#
    #####---headings------###############
    global region
    region = ' '
    global council
    council = ' '
    global facility
    facility = ' '
    #-------Lab Data Axtraction-------
    global Test_Instrument
    Test_Instrument = ' '
    global Test_Instrument_holder
    Test_Instrument_holder = 0
    global HVLSamplesTestedAtPOC
    HVLSamplesTestedAtPOC = 0
    global HVLSamplesReceivedAtHUBAndSentToTestingLab
    HVLSamplesReceivedAtHUBAndSentToTestingLab = 0
    global HVLSamplesNotReceivedAndRejectedAtHUB
    HVLSamplesNotReceivedAndRejectedAtHUB = 0
    global HVLSamplesNotLocatedAtHubAfterTheyWereReceived
    HVLSamplesNotLocatedAtHubAfterTheyWereReceived = 0
    global HVLSamplesSentToATestingLabFromHubs
    HVLSamplesSentToATestingLabFromHubs = 0
    global HVLSamplesReceivedAttestinglab
    HVLSamplesReceivedAttestinglab = 0
    global HVLSamplesNotReceivedAtTestingLab
    HVLSamplesNotReceivedAtTestingLab = 0
    global HVLSamplesReceivedButNotTested
    HVLSamplesReceivedButNotTested = 0
    global HVLSamplesReceivedAndTested
    HVLSamplesReceivedAndTested = 0
    global HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived
    HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived = 0
    global HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived
    HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived = 0
    global HVLSamplesReceivedAndRejectedAtTestingLab
    HVLSamplesReceivedAndRejectedAtTestingLab = 0
    global ResultsReturnedToheHub
    ResultsReturnedToheHub = 0
    global ResultsNotReturnedToTheHub
    ResultsNotReturnedToTheHub = 0
    global ValidResults
    ValidResults = 0
    global Failed_or_Invalid_results
    Failed_or_Invalid_results = 0
    global csv_file_coun_1
    csv_file_coun_1 = 0
    global countRows
    countRows = 0
    countAndSave = 0
    global disp_2
    disp_2 = 0

    #some heading form tile lab export
    Test_Instrument = f"{'Test Instrument'}"
    Tested_Date = f"{'Tested Date'}"
    Date_Received_Lab = f"{'Date Received Lab'}"
    Results = f"{'Results'}"
    SampleStatus = f"{'SampleStatus'}"

    df_cascade = pd.read_excel('C:\\THPS\\Analyzer\\HVL_CASCADE_AGGREGATE_SUMMARY.xlsx', "HVL CASCADE")
    global HFRCode
    HFRCode = ' '

    wb_excel = openpyxl.load_workbook(
        'C:\\THPS\\Analyzer\\HVL_CASCADE_AGGREGATE_SUMMARY.xlsx')
    ws = wb_excel['HVL CASCADE']

    for file in os.listdir():
        name, ext = os.path.splitext(file)
        splitted = name.split(" ")
        if ext == ".mdb":
            try:
                # run strip to remove spaces
                splitted = [s.strip() for s in splitted]
                from_tuple = "".join(path)
                to_normal_path = from_tuple.replace("/", "\\")
                new_name = f"{to_normal_path}{'\\'}{name}{ext}"
                conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                         f"DBQ={new_name}")
                conn = pyodbc.connect(conn_str1)
                cur_1 = conn.cursor()

                cur_1.execute("SELECT * FROM tblConfig")
                df = pd.read_excel(labDataPath, "HVL")
                #----------------align numbers to the same rows as in the cascade sheet-------#
                HFRCode = df_cascade['HFR Code']

                HVLSamplesTestedAtPOC = 0
                HVLSamplesReceivedAtHUBAndSentToTestingLab = 0
                HVLSamplesNotReceivedAndRejectedAtHUB = 0
                HVLSamplesNotLocatedAtHubAfterTheyWereReceived = 0
                HVLSamplesSentToATestingLabFromHubs = 0
                HVLSamplesReceivedAttestinglab = 0
                HVLSamplesNotReceivedAtTestingLab = 0
                HVLSamplesReceivedButNotTested = 0
                HVLSamplesReceivedAndTested = 0
                HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived = 0
                HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived = 0
                HVLSamplesReceivedAndRejectedAtTestingLab = 0
                ResultsReturnedToheHub = 0
                ResultsNotReturnedToTheHub = 0
                ValidResults = 0
                Failed_or_Invalid_results = 0

                HVLEligibleClients = 0
                withCllectedHVLSample = 0
                withOneSampleCollected = 0
                withMoreThanOneSampleCollected = 0
                totalSmapleCollected = 0
                ClientsWithHVLSampleNotcollected = 0
                ClientsAttendedNotCollected = 0
                ClientsNotAttendedNotCollected = 0
                cur_2 = conn.cursor()
                cur_2.execute(query)
                temp.clear()

                #--------------data exctracted from TX_PVLS query------------------------------#
                for row_2 in cur_2.fetchall():
                    if row_2[6] == 'HVL_Eligible':
                        csv_file_count += 1
                        exportDate = row_2[3].strftime("%m/%d/%Y")
                        if row_2[11] is not None:
                            exportDateLastHVLSampleDate = row_2[11].strftime("%m/%d/%Y")
                            if "01/01/2025" < exportDateLastHVLSampleDate and "03/31/2025" > exportDateLastHVLSampleDate:
                                withCllectedHVLSample += 1
                                HVLEligibleClients += 1
                                HVLEligibleClientsIDs.append(row_2[0])
                                temp.append(row_2[0])
                        else:
                            HVLEligibleClientsIDs.append(row_2[0])
                            HVLEligibleClients += 1
                            ClientsWithHVLSampleNotcollected += 1
                            if "01/01/2025" < exportDate and "03/31/2025" > exportDate:
                                ClientsAttendedNotCollected += 1
                            else:
                                ClientsNotAttendedNotCollected += 1


                    if "01/01/2025" < exportDate and "03/31/2025" > exportDate:
                        totalSmapleCollected += 1
                # --------------data exctracted from TX_PVLS query------------------------------#

                withOneSampleCollected_2 = pd.DataFrame({'id': temp})
                withMoreThanOneSampleCollected_2 = len(temp) - withOneSampleCollected_2['id'].nunique()
                withOneSampleCollected = withOneSampleCollected_2['id'].nunique()
                withMoreThanOneSampleCollected = withMoreThanOneSampleCollected_2
                print(type(withOneSampleCollected_2['id'].nunique()), withMoreThanOneSampleCollected_2)
                for row in cur_1.fetchall():
                    disp_2 = 0
                    countRows = 0
                    for dfCascade in HFRCode:
                        countRows += 1
                        #print(dfCascade)
                        if dfCascade == row[3]:
                            countAndSave = countRows
                    # ---------Tile Lab Export with results---------------------------------#
                    #---------
                    '''for facilityIDtxpvls in HVLEligibleClientsIDs:
                        for facilityID in df['Client ID']:
                            if facilityIDtxpvls == facilityID:
                                print(facilityIDtxpvls, facilityID)
                                saveIDs.append(facilityID)'''
                    for w in df['Facility ID']:
                        disp_2 += 1
                        if row[6] == w:

                            for facilityIDtxpvls in HVLEligibleClientsIDs:
                                if df['Client ID'][disp_2] == facilityIDtxpvls:
                                    #print(df['Client ID'][disp_2], facilityIDtxpvls, w)
                                    disp = disp_2
                                    # print(countAndSave)
                                    # print(row[6])
                                    # print(w)
                                    HVLSamplesSentToATestingLabFromHubs += 1
                                    if df[Test_Instrument][disp - 1] == 'GenExpert':
                                        HVLSamplesTestedAtPOC += 1
                                    if df[Test_Instrument][disp - 1] == 'Cobas8800' or df[Test_Instrument][
                                        disp - 1] == 'Cobas6800':
                                        Test_Instrument_holder += 1
                                    if df[Tested_Date][disp - 1] is None:
                                        HVLSamplesReceivedButNotTested += 1
                                    if df[Tested_Date][disp - 1] is not None:
                                        HVLSamplesReceivedAndTested += 1
                                    if df[Test_Instrument][disp - 1] == 'Cobas8800' or df[Test_Instrument][
                                        disp - 1] == 'Cobas6800':
                                        tempVar = df[Tested_Date][disp - 1] - df[Date_Received_Lab][disp - 1]
                                        tDelta = (int(tempVar.total_seconds())) / 86400
                                        if tDelta < 4:
                                            HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived += 1
                                        else:
                                            HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived += 1
                                    if df[Results][disp - 1] == 'rejected':
                                        HVLSamplesReceivedAndRejectedAtTestingLab += 1
                                    if df[SampleStatus][disp - 1] == 'Result Out':
                                        ResultsReturnedToheHub += 1
                                    if df[SampleStatus][disp - 1] == 'Waiting Result':
                                        ResultsNotReturnedToTheHub += 1
                                    if df[Results][disp - 1] != 'invalid' and df[Results][disp - 1] != 'ERROR' and \
                                            df[Results][
                                                disp - 1] != 'error':
                                        ValidResults += 1
                                    if df[Results][disp - 1] == 'invalid' and df[Results][disp - 1] == 'ERROR' and \
                                            df[Results][
                                                disp - 1] == 'error':
                                        Failed_or_Invalid_results += 1
                                    # ---------Tile Lab Export with results---------------------------------#
                                    # cur_1.close()








                    # print(df['Facility ID'][0])
                csv_file_coun_1 += 1
                global count
                count = 0
                row_data = (HVLEligibleClients, withCllectedHVLSample, withOneSampleCollected,
                            withMoreThanOneSampleCollected, totalSmapleCollected,
                            ClientsWithHVLSampleNotcollected,
                            ClientsAttendedNotCollected, ClientsNotAttendedNotCollected, 0, 0, 0, 0, 0, 0,
                            0, 0, 0, HVLSamplesTestedAtPOC, HVLSamplesReceivedAtHUBAndSentToTestingLab,
                            HVLSamplesNotReceivedAndRejectedAtHUB,
                            HVLSamplesNotLocatedAtHubAfterTheyWereReceived,
                            HVLSamplesSentToATestingLabFromHubs, HVLSamplesReceivedAttestinglab,
                            HVLSamplesNotReceivedAtTestingLab, HVLSamplesReceivedButNotTested,
                            HVLSamplesReceivedAndTested,
                            HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived,
                            HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived,
                            HVLSamplesReceivedAndRejectedAtTestingLab, ResultsReturnedToheHub,
                            ResultsNotReturnedToTheHub, ValidResults, Failed_or_Invalid_results)
                for it in row_data:
                    ws.cell(row=1 + countAndSave, column=10 + count, value=it)
                    wb_excel.save(
                        'C:\\THPS\\Analyzer\\HVL_CASCADE_AGGREGATE_SUMMARY.xlsx')
                    count += 1
                pathList.insert('', 'end', iid=csv_file_count,
                                values=(HVLEligibleClients, withCllectedHVLSample, withOneSampleCollected,
                                        withMoreThanOneSampleCollected, totalSmapleCollected,
                                        ClientsWithHVLSampleNotcollected,
                                        ClientsAttendedNotCollected, ClientsNotAttendedNotCollected, 0, 0, 0, 0, 0, 0,
                                        0, 0, 0, HVLSamplesTestedAtPOC, HVLSamplesReceivedAtHUBAndSentToTestingLab,
                                        HVLSamplesNotReceivedAndRejectedAtHUB,
                                        HVLSamplesNotLocatedAtHubAfterTheyWereReceived,
                                        HVLSamplesSentToATestingLabFromHubs))
                n = pathList.get_children()
                print(len(n))

                math = (100 / len(n))
                progress_bar['value'] += math
                windowUpdate.update_idletasks()




            except Exception as e:
                res = mb.askquestion('Exit Application', e)
                if res == 'yes':
                    print(res)
                    #window2.destroy()
                else:
                    mb.showinfo('Return', 'Returning to main applicaation')




    print(HVLEligibleClientsIDs)
    print(HVLEligibleClients)
    print(withCllectedHVLSample)
    print(withOneSampleCollected)
    print(withMoreThanOneSampleCollected)
    print(totalSmapleCollected)
    print(ClientsWithHVLSampleNotcollected)
    print(ClientsAttendedNotCollected)
    print(ClientsNotAttendedNotCollected)
    #print(Test_Instrument_holder)
    print(HVLSamplesTestedAtPOC)
    print(HVLSamplesReceivedAtHUBAndSentToTestingLab)
    print(HVLSamplesNotReceivedAndRejectedAtHUB)
    print(HVLSamplesNotLocatedAtHubAfterTheyWereReceived)
    print(HVLSamplesSentToATestingLabFromHubs)
    print(HVLSamplesReceivedAttestinglab)
    print(HVLSamplesNotReceivedAtTestingLab)
    print(HVLSamplesReceivedButNotTested)
    print(HVLSamplesReceivedAndTested)
    print(HVLSamplesTested_3_CalendarDaysFromTheDayTheyWereReceived)
    print(HVLSamplesTestedMoreThan_3_CalendarDaysFromTheDayTheyWereReceived)
    print(HVLSamplesReceivedAndRejectedAtTestingLab)
    print(ResultsReturnedToheHub)
    print(ResultsNotReturnedToTheHub)
    print(ValidResults)
    print(Failed_or_Invalid_results)