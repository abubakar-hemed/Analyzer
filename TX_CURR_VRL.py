query = """SELECT HVLEligible.PatientID,HVLEligible.NumDaysDispensed,HVLEligible.DateOfAppointment,HVLEligible.LastVisitDate,HVLEligible.Sex, HVLEligible.AgeGroup,HVLEligible.AgeGroup11, HVLEligible.Age, HVLEligible.DateStartART,HVLEligible.TI, HVLEligible.ARTPeriod, HVLSampleTest.Last_HVL_SampleDate, HVLSampleTest.Last_HVL_Result_TestDate, HVLSampleTest.ResultNumeric, HVLSampleTest.Comments, HVLSampleTest.EAC_Comments, HVLSampleTest.Suppression, HVLSampleTest.NowPregnant, HVLSampleTest.BFeed, TotalHVLSample_WithinQuarter, RegimenTypeGiven.ARVDescription, RegimenTypeGiven.RegimenType,MinOfTestDate,MinOfResultNumeric,MinOfDateInitiatedEAC,MinOfDateCompletedEAC,MaxOfTestDate,MaxOfResultNumeric,MaxOfDateInitiatedEAC,MaxOfDateCompletedEAC, K.[1stHiVRL_WithinPeriodDate], LastHiVRL_WithinPeriodDate,HiVRLEpisode_WithinPeriod, Persistent_HiVRL, DaysBetweenConsecutiveHiVRL, GART_Results,DateStart2ndLine,SecondLineRegimen,SecondLine_ARTPeriod,SecondLine_AgeGroup  FROM ((((((  SELECT TX_CURR.PatientID,TX_CURR.NumDaysDispensedATLastNumDaysDispensedDate as NumDaysDispensed,TX_CURR.DateOfAppointmentATLastDateAppointmentGiven as DateOfAppointment, TX_CURR.LastARVStatusCode as ARVStatusCode,TX_CURR.LastVisitDate, TX_CURR.Sex, TX_CURR.AgeGroup_50Plus as AgeGroup,TX_CURR.Age,DateFirstART.ARTStart_Age, DateFirstART.DateStartART,D.ARVDescription, D.RegimenType, DateFirstART.TI,DateDiff('d',[DateStartART],#31/Mar/2025#) AS ARTPeriod, iif([ARTPeriod]>=180,'HVL_Eligible', 'Not Eligible') AS AgeGroup11,DateStart2ndLine,SecondLineRegimen,DateDiff('d',[DateStart2ndLine],#31/Mar/2025#) AS SecondLine_ARTPeriod, iif([SecondLine_ARTPeriod]>=180,'HVL_Eligible', 'Not Eligible') AS SecondLine_AgeGroup FROM (((SELECT TX_CURR_Final.*, SexID & Ag.FinerAge1 as AgeGroup_65Plus, SexID & Ak.FinerAge1 as AgeGroup_50Plus
FROM (( SELECT Curr.*, FinerAge, Left([Sex],1)As SexID
FROM ( SELECT TX_CURR2.*, p.Sex, DateDiff('yyyy',[DateOfBirth],#31/Mar/2025#)+Int(Format(#31/Mar/2025#,'mmdd')<Format([DateOfBirth],'mmdd')) AS Age, DateOfBirth
FROM ( SELECT DateToBeLost.*, IIF(DateToBeLost.CurrentOnARTAtLastVisit IS NOT NULL AND DateToBeLost>#31/Mar/2025# AND (LastStatus IS NULL OR ExitFromFacilityStatusType NOT IN (2, 6)), 1, NULL) AS TX_CURR
FROM ( SELECT ExpectedNextVisitDate.*, IIF(ExitFromFacilityStatusType=1, DATEADD('d', 0, ExpectedNextVisitDate), DATEADD('d', 28, ExpectedNextVisitDate)) AS DateToBeLost, DATEADD('d', 28, ExpectedNextVisitDate) AS DateToBeLost1
FROM ( SELECT VisitWithinXMonths.*, LastVisitDate.LastVisitdate, LastARVStatusCode_AND_CurrentOnARTAtLastVisit.LastARVStatusCodeDate, LastARVStatusCode_AND_CurrentOnARTAtLastVisit.LastARVStatusCode, LastARVStatusCode_AND_CurrentOnARTAtLastVisit.CurrentOnARTAtLastVisit, iif(EverOnART.PatientID IS NOT NULL, 1,NULL) AS EverOnART, A.LastDateAppointmentGiven, A.DateOfAppointmentATLastDateAppointmentGiven, B.CancelledDateOfAppointmentATLastDateAppointmentGiven, ExpectedAppointmentDate.ExpectedAppointmentDate, C.LastNumDaysDispensedDate, C.NumDaysDispensedATLastNumDaysDispensedDate, ExpectedNumDaysDispensedDate.ExpectedNumDaysDispensedDate, iif(ExpectedAppointmentDate IS NULL AND ExpectedNumDaysDispensedDate IS NOT NULL,ExpectedNumDaysDispensedDate,iif(ExpectedAppointmentDate IS NOT NULL AND ExpectedNumDaysDispensedDate IS NULL,ExpectedAppointmentDate,iif(ExpectedAppointmentDate IS NULL AND ExpectedNumDaysDispensedDate IS NULL, DATEADD('d',28,LastVisitDate),iif(ExpectedAppointmentDate <ExpectedNumDaysDispensedDate,ExpectedNumDaysDispensedDate,iif(ExpectedAppointmentDate >=ExpectedNumDaysDispensedDate,ExpectedAppointmentDate,NULL))))) AS ExpectedNextVisitDate, LastStatus.LastStatus
FROM ((((((((( SELECT tblVisits.PatientID
FROM tblVisits INNER JOIN tblPatients ON tblVisits.PatientID = tblPatients.PatientID
WHERE (((tblVisits.[VisitDate])<=#31/Mar/2025#) AND ((DateAdd('d',-28,#31/Mar/2025#))<=(DateAdd('d',720,[tblVisits].[visitdate]))) AND ((IIf(#31/Mar/2025#>=#01/Jan/2020# And [VerificationStatus]='Unverified',0,1))=1))
GROUP BY tblVisits.PatientID) AS VisitWithinXMonths LEFT JOIN ( SELECT PatientID, MAX(VisitDate) AS LastVisitdate
FROM tblVisits
WHERE VisitDate<=#31/Mar/2025#
GROUP BY PatientID) AS LastVisitDate ON VisitWithinXMonths.PatientID=LastVisitDate.PatientID) LEFT JOIN ( SELECT tblVisits.PatientID, LastARVStatusCodeDate, tblVisits.ARVStatusCode AS LastARVStatusCode, IIF(tblVisits.ARVStatusCode IN (1,5), NULL, 1) AS CurrentOnARTAtLastVisit
FROM tblVisits INNER JOIN ( SELECT tblVisits.PatientID, MAX(tblVisits.visitdate) AS LastARVStatusCodeDate
FROM tblVisits
WHERE tblVisits.VisitDate<=#31/Mar/2025#
		AND tblVisits.ARVStatusCode IS NOT NULL
GROUP BY tblVisits.PatientID) AS LastARVStatusCodeDate ON LastARVStatusCodeDate.PatientID=tblVisits.PatientID AND LastARVStatusCodeDate.LastARVStatusCodeDate=tblVisits.VisitDate) AS LastARVStatusCode_AND_CurrentOnARTAtLastVisit ON VisitWithinXMonths.PatientID=LastARVStatusCode_AND_CurrentOnARTAtLastVisit.PatientID) LEFT JOIN ( SELECT tblVisits.PatientID
FROM tblVisits AS tblVisits INNER JOIN tblSetupARVStatusCodes ON tblVisits.ARVStatusCode=tblSetupARVStatusCodes.ARVStatusCode
WHERE EverOnARV <> 0
GROUP BY tblVisits.PatientID) AS EverOnART ON VisitWithinXMonths.PatientID=EverOnART.PatientID) LEFT JOIN ( SELECT PatientID, DateOfAppointmentAtLastDateAppointmentGiven AS ExpectedAppointmentDate
FROM ( SELECT *
FROM ( SELECT DAG.PatientId, Max(DAG.LastDateAppointmentGiven) AS LastDateAppointmentGiven, DAG.DateOfAppointmentAtLastDateAppointmentGiven
FROM ( SELECT PatientId, LastDateAppointmentGiven, DateOfAppointmentAtLastDateAppointmentGiven FROM ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT MainVisit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits
WHERE VisitDate BETWEEN #00:00# AND #31/Mar/2025#
          AND (NumDaysDispensed IS NULL OR NumDaysDispensed>0)
GROUP BY tblVisits.PatientId) AS MainVisit_LastVisitDate LEFT JOIN tblVisits ON (MainVisit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (MainVisit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY MainVisit_LastVisitDate.PatientId, MainVisit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterMainVisit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterMainVisit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtMainVisit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtMainVisit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtMainVisit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS MainVisit_DateOfAppointmentAtLastDateAppointmentGiven
          UNION SELECT PatientId, LastDateAppointmentGiven, ValidatedDateOfAppointmentAtLastDateAppointmentGiven AS DateOfAppointmentAtLastDateAppointmentGiven FROM ( SELECT IIF(DateOfAppointmentAtLastDateAppointmentGiven>30, 30, DateOfAppointmentAtLastDateAppointmentGiven) AS ValidatedDateOfAppointmentAtLastDateAppointmentGiven, *
FROM ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT d0Visit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits INNER JOIN ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT MainVisit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits
WHERE VisitDate BETWEEN #00:00# AND #31/Mar/2025#
          AND (NumDaysDispensed IS NULL OR NumDaysDispensed>0)
GROUP BY tblVisits.PatientId) AS MainVisit_LastVisitDate LEFT JOIN tblVisits ON (MainVisit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (MainVisit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY MainVisit_LastVisitDate.PatientId, MainVisit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterMainVisit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterMainVisit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtMainVisit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtMainVisit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtMainVisit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS DOP ON tblVisits.PatientID=DOP.PatientID
WHERE VisitDate<=#31/Mar/2025#
              AND DOP.DateOfAppointmentAtLastDateAppointmentGiven<VisitDate
              AND NumDaysDispensed=0
GROUP BY tblVisits.PatientId) AS d0Visit_LastVisitDate LEFT JOIN tblVisits ON (d0Visit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (d0Visit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY d0Visit_LastVisitDate.PatientId, d0Visit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterd0Visit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterd0Visit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtd0Visit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtd0Visit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtd0Visit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS d0Visit_DateOfAppointmentAtLastDateAppointmentGiven) AS  Validatedd0Visit_DateOfAppointmentAtLastDateAppointmentGiven) AS DAG INNER JOIN (SELECT PatientId, Max(DAG.DateOfAppointmentAtLastDateAppointmentGiven) AS DateOfAppointmentAtLastDateAppointmentGiven
              FROM ( SELECT PatientId, LastDateAppointmentGiven, DateOfAppointmentAtLastDateAppointmentGiven FROM ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT MainVisit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits
WHERE VisitDate BETWEEN #00:00# AND #31/Mar/2025#
          AND (NumDaysDispensed IS NULL OR NumDaysDispensed>0)
GROUP BY tblVisits.PatientId) AS MainVisit_LastVisitDate LEFT JOIN tblVisits ON (MainVisit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (MainVisit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY MainVisit_LastVisitDate.PatientId, MainVisit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterMainVisit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterMainVisit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtMainVisit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtMainVisit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtMainVisit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS MainVisit_DateOfAppointmentAtLastDateAppointmentGiven
          UNION SELECT PatientId, LastDateAppointmentGiven, ValidatedDateOfAppointmentAtLastDateAppointmentGiven AS DateOfAppointmentAtLastDateAppointmentGiven FROM ( SELECT IIF(DateOfAppointmentAtLastDateAppointmentGiven>30, 30, DateOfAppointmentAtLastDateAppointmentGiven) AS ValidatedDateOfAppointmentAtLastDateAppointmentGiven, *
FROM ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT d0Visit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits INNER JOIN ( SELECT tblAppointments.PatientId, LastDateAppointmentGiven, Max(DateOfAppointment) AS DateOfAppointmentAtLastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT tblAppointments.PatientId, Max(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM tblAppointments INNER JOIN ( SELECT MainVisit_LastVisitDate.PatientId, LastVisitDate, Min(VisitDate) AS NextVisitDate
FROM ( SELECT tblVisits.PatientId, Max(VisitDate) AS LastVisitDate
FROM tblVisits
WHERE VisitDate BETWEEN #00:00# AND #31/Mar/2025#
          AND (NumDaysDispensed IS NULL OR NumDaysDispensed>0)
GROUP BY tblVisits.PatientId) AS MainVisit_LastVisitDate LEFT JOIN tblVisits ON (MainVisit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (MainVisit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY MainVisit_LastVisitDate.PatientId, MainVisit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterMainVisit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterMainVisit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtMainVisit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtMainVisit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtMainVisit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS DOP ON tblVisits.PatientID=DOP.PatientID
WHERE VisitDate<=#31/Mar/2025#
              AND DOP.DateOfAppointmentAtLastDateAppointmentGiven<VisitDate
              AND NumDaysDispensed=0
GROUP BY tblVisits.PatientId) AS d0Visit_LastVisitDate LEFT JOIN tblVisits ON (d0Visit_LastVisitDate.LastVisitDate<tblVisits.VisitDate) AND (d0Visit_LastVisitDate.PatientId=tblVisits.PatientId)
GROUP BY d0Visit_LastVisitDate.PatientId, d0Visit_LastVisitDate.LastVisitDate) AS NextVisitDateAfterd0Visit_LastVisitDate ON tblAppointments.PatientId=NextVisitDateAfterd0Visit_LastVisitDate.PatientId
WHERE tblAppointments.DateAppointmentGiven<=#31/Mar/2025#
              AND LastVisitDate<=DateAppointmentGiven AND (NextVisitDate IS NULL OR (NextVisitDate IS NOT NULL AND DateAppointmentGiven<NextVisitDate))
              AND (tblAppointments.Cancelled IS NULL OR tblAppointments.Cancelled=0)
              AND DATEDIFF('d', LastVisitDate, tblAppointments.DateAppointmentGiven)<90
              AND LastVisitdate<tblAppointments.DateofAppointment
              AND 0<DATEDIFF('d',tblAppointments.DateAppointmentGiven,DateOfAppointment) AND DATEDIFF('d', tblAppointments.DateAppointmentGiven,DateOfAppointment)<210
GROUP BY tblAppointments.PatientId) AS LastDateAppointmentGivenAtd0Visit_LastVisitDate ON (tblAppointments.DateAppointmentGiven=LastDateAppointmentGivenAtd0Visit_LastVisitDate.LastDateAppointmentGiven) AND (tblAppointments.PatientId=LastDateAppointmentGivenAtd0Visit_LastVisitDate.PatientId)
WHERE (tblAppointments.Cancelled Is Null Or tblAppointments.Cancelled = 0)
GROUP BY tblAppointments.PatientId, LastDateAppointmentGiven) AS d0Visit_DateOfAppointmentAtLastDateAppointmentGiven) AS  Validatedd0Visit_DateOfAppointmentAtLastDateAppointmentGiven) AS DAG
              GROUP BY PatientId
          )  AS qry ON (DAG.DateOfAppointmentAtLastDateAppointmentGiven=qry.DateOfAppointmentAtLastDateAppointmentGiven) AND (DAG.PatientId=qry.PatientId)
GROUP BY DAG.PatientId, DAG.DateOfAppointmentAtLastDateAppointmentGiven) AS DateOfAppointmentAtLastDateAppointmentGiven) AS fnGetLastAppointments12) AS ExpectedAppointmentDate ON VisitWithinXMonths.PatientID=ExpectedAppointmentDate.PatientID) LEFT JOIN ( SELECT LNDD.PatientID, IIf([PatientID] Is Not Null,DateAdd('d',[LNDD].[ValidatedLastNumDaysDispensedDate],[LNDD].[LastNumDaysDispensedDate]),Null) AS ExpectedNumDaysDispensedDate
FROM ( SELECT tblVisits.PatientID, LastNumDaysDispensedDate.LastNumDaysDispensedDate, MAX(tblVisits.NumDaysDispensed) AS NumDaysDispensedATLastNumDaysDispensedDate, MAX(IIF(tblVisits.NumDaysDispensed>210, 210, tblVisits.NumDaysDispensed)) AS ValidatedLastNumDaysDispensedDate
FROM tblVisits INNER JOIN ( SELECT T.PatientID, MAX(T.VisitDate) AS LastNumDaysDispensedDate
FROM (SELECT tblVisits.PatientID, tblVisits.NumDaysDispensed, tblVisits.VisitDate 
		FROM tblVisits
		WHERE tblVisits.VisitDate<= #31/Mar/2025# 
		AND tblVisits.NumDaysDispensed IS NOT NULL AND tblVisits.NumDaysDispensed>0
	)  AS T
GROUP BY T.PatientID) AS LastNumDaysDispensedDate ON LastNumDaysDispensedDate.PatientID=tblVisits.PatientID AND LastNumDaysDispensedDate.LastNumDaysDispensedDate=tblVisits.VisitDate
GROUP BY tblVisits.PatientID, LastNumDaysDispensedDate.LastNumDaysDispensedDate) AS LNDD) AS ExpectedNumDaysDispensedDate ON VisitWithinXMonths.PatientID=ExpectedNumDaysDispensedDate.PatientID) LEFT JOIN ( SELECT t.PatientID, t.LastStatusDate, MAX(F.[Status]) AS LastStatus
FROM (SELECT tblStatus.PatientID, MAX(tblstatus.StatusDate) AS LastStatusDate
        , Max(IIf(StatusDate<=DATEADD('d', -720, #31/Mar/2025#), StatusDate,NULL)) AS LatestStatusDateBeforeEndOfLastPeriod
        FROM tblStatus
        WHERE tblStatus.StatusDate<=#31/Mar/2025#
        AND tblStatus.Status IS NOT NULL
        GROUP BY tblStatus.PatientID
    )  AS T INNER JOIN tblStatus AS F ON T.PatientID=F.PatientID AND T.LastStatusDate=F.StatusDate
GROUP BY t.PatientID, t.LastStatusDate) AS LastStatus ON VisitWithinXMonths.PatientID=LastStatus.PatientID) LEFT JOIN ( SELECT tblAppointments.PatientID, LastDateAppointmentGiven.LastDateAppointmentGiven, MAX(tblAppointments.DateOfAppointment) AS DateOfAppointmentATLastDateAppointmentGiven
FROM ( SELECT PatientID, MAX(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM (SELECT tblAppointments.PatientID,DateAppointmentGiven,DateofAppointment
		FROM tblAppointments
		WHERE 
			tblAppointments.DateAppointmentGiven<=#31/Mar/2025# 
			AND DateAppointmentGiven IS NOT NULL 
			AND DateofAppointment IS NOT NULL
	)  AS T
GROUP BY PatientID) AS LastDateAppointmentGiven INNER JOIN tblAppointments ON (LastDateAppointmentGiven.LastDateAppointmentGiven=tblAppointments.DateAppointmentGiven) AND (LastDateAppointmentGiven.PatientID=tblAppointments.PatientID)
GROUP BY tblAppointments.PatientID, LastDateAppointmentGiven.LastDateAppointmentGiven) AS A ON VisitWithinXMonths.PatientID=A.PatientID) LEFT JOIN ( SELECT tblVisits.PatientID, LastNumDaysDispensedDate.LastNumDaysDispensedDate, MAX(tblVisits.NumDaysDispensed) AS NumDaysDispensedATLastNumDaysDispensedDate, MAX(IIF(tblVisits.NumDaysDispensed>210, 210, tblVisits.NumDaysDispensed)) AS ValidatedLastNumDaysDispensedDate
FROM tblVisits INNER JOIN ( SELECT T.PatientID, MAX(T.VisitDate) AS LastNumDaysDispensedDate
FROM (SELECT tblVisits.PatientID, tblVisits.NumDaysDispensed, tblVisits.VisitDate 
		FROM tblVisits
		WHERE tblVisits.VisitDate<= #31/Mar/2025# 
		AND tblVisits.NumDaysDispensed IS NOT NULL AND tblVisits.NumDaysDispensed>0
	)  AS T
GROUP BY T.PatientID) AS LastNumDaysDispensedDate ON LastNumDaysDispensedDate.PatientID=tblVisits.PatientID AND LastNumDaysDispensedDate.LastNumDaysDispensedDate=tblVisits.VisitDate
GROUP BY tblVisits.PatientID, LastNumDaysDispensedDate.LastNumDaysDispensedDate) AS C ON VisitWithinXMonths.PatientID=C.PatientID) LEFT JOIN ( SELECT L.PatientID, MAX(iif(L.LastDateAppointmentGiven IS NOT NULL,'Yes',NULL)) AS CancelledDateOfAppointmentATLastDateAppointmentGiven
FROM ( SELECT PatientID, MAX(DateAppointmentGiven) AS LastDateAppointmentGiven
FROM (SELECT tblAppointments.PatientID,DateAppointmentGiven,DateofAppointment
		FROM tblAppointments
		WHERE 
			tblAppointments.DateAppointmentGiven<=#31/Mar/2025# 
			AND DateAppointmentGiven IS NOT NULL 
			AND DateofAppointment IS NOT NULL
	)  AS T
GROUP BY PatientID) AS L INNER JOIN tblAppointments AS A ON L.PatientID=A.PatientID AND L.LastDateAppointmentGiven=A.DateAppointmentGiven
WHERE (Cancelled=1 OR Cancelled=-1)
GROUP BY L.PatientID) AS B ON VisitWithinXMonths.PatientID=B.PatientID) ExpectedNextVisitDate LEFT JOIN tblSetupStatus ON ExpectedNextVisitDate.LastStatus=tblSetupStatus.Status) AS DateToBeLost LEFT JOIN tblSetupStatus ON DateToBeLost.LastStatus=tblSetupStatus.Status) AS TX_CURR2 INNER JOIN tblpatients AS p ON p.PatientID = TX_CURR2.PatientID
WHERE TX_CURR2.TX_CURR=1) AS Curr INNER JOIN tblSetupAgeGroups AS Ag ON (Ag.FinerAgelower<=curr.Age) AND (curr.Age<= Ag.FinerAgeupper)) AS TX_CURR_Final INNER JOIN (Select * from tblSetupAgeGroup where Finer=1) AS Ag ON (Ag.FinerAgelower<=TX_CURR_Final.Age) AND (TX_CURR_Final.Age<= Ag.FinerAgeupper)) INNER JOIN (Select * from tblSetupAgeGroup where Finer1=1) AS Ak ON (Ak.FinerAgelower<=TX_CURR_Final.Age) AND (TX_CURR_Final.Age<= Ak.FinerAgeupper)) AS TX_CURR LEFT JOIN (SELECT AgeAtStartART.PatientID, AgeAtStartART.ReferredFromID, AgeAtStartART.Age AS ARTStart_Age, Switch([Age]<1,[Sexshort] & 'LT1',[Age] Between 1 And 4,[Sexshort] & '1to4',[Age] Between 5 And 9,[Sexshort] & '5to9',[Age] Between 10 And 14,[Sexshort] & '10to14',[Age] Between 15 And 19,[Sexshort] & '15to19',[Age] Between 20 And 24,[Sexshort] & '20to24',[Age] Between 25 And 29,[Sexshort] & '25to29',[Age] Between 30 And 34,[Sexshort] & '30to34',[Age] Between 35 And 39,[Sexshort] & '35to39',[Age] Between 40 And 44,[Sexshort] & '40to44',[Age] Between 45 And 49,[Sexshort] & '45to49',[Age]>=50,[Sexshort] & '50Plus') AS AgeGroup1, Switch([Age]<50,NULL,[Age] Between 50 And 54,[Sexshort] & '50to54',[Age] Between 55 And 59,[Sexshort] & '55to59',[Age] Between 60 And 64,[Sexshort] & '60to64',[Age]>=65,[Sexshort] & '65Plus') as AgeGroup2, IIF(AgeGroup2 is null,AgeGroup1,AgeGroup2) as AgeGroup, AgeAtStartART.FirstVisitDate AS DateStartART, AgeAtStartART.FirstVisitDate1 as FirstARVAtThisFacility,WhoStage1, AgeAtStartART.Sex,DateOfBirth, AgeAtStartART.TI, DatePart('ww',[DateStartART]) AS WeekNumber, DateAdd('d',-Weekday(DateStartART)+0,DateStartART) AS start_of_week, DateAdd('d',-Weekday(DateStartART)+6,DateStartART) AS End_of_week, DatePart('m',[DateStartART]) AS [Month], DatePart('yyyy',[DateStartART]) AS [Year], IIf(DateDiff('m',[FirstVisitDate],#31/Mar/2025#)>5,'AlreadyART','NewART') AS New_Already_ART,VerificationStatus, VerificationStatusDate FROM (SELECT tblPatients.PatientID, tblPatients.ReferredFromID, DateDiff('yyyy',[DateOfBirth],[FirstVisitDate])+Int(Format([FirstVisitDate],'mmdd')<Format([DateOfBirth],'mmdd')) AS Age,WhoStage1, FirstVisitART1.FirstVisitDate, tblPatients.Sex,DateOfBirth,VerificationStatus, VerificationStatusDate,  'TX_NEW_' & Left([Sex],1) AS Sexshort, tblPatients.TransferInID, FirstVisitART1.TI, FirstVisitART1.FirstVisitDate1 FROM tblPatients INNER JOIN (SELECT FirstVisitART.PatientID, FirstVisitART.FirstVisitDate1, tblStartARTanotherClinic.DateStartARTAtAnotherClinic, IIf([DateStartARTAtAnotherClinic]<[FirstVisitdate1],[DateStartARTAtAnotherClinic],[FirstVisitdate1]) AS FirstVisitDate, IIf([DateStartARTAtAnotherClinic]<[FirstVisitdate1],'Yes','No') AS TI,WhoStage1 FROM (SELECT OnARTVisits.PatientID, Min(OnARTVisits.VisitDate) AS FirstVisitDate1, Max(WhoStage) as WhoStage1 FROM (SELECT tblVisits.PatientID, tblVisits.VisitDate, tblVisits.ARVStatusCode,WhoStage FROM tblVisits WHERE (((tblVisits.ARVStatusCode) not In (1,5))))  AS OnARTVisits GROUP BY OnARTVisits.PatientID)  AS FirstVisitART LEFT JOIN tblStartARTanotherClinic ON FirstVisitART.PatientID = tblStartARTanotherClinic.PatientID)  AS FirstVisitART1 ON tblPatients.PatientID = FirstVisitART1.PatientID)  AS AgeAtStartART) AS  DateFirstART ON TX_CURR.PatientID = DateFirstART.PatientID) LEFT JOIN (SELECT SecondlineStartDate.PatientID, SecondlineStartDate.DateStart2ndLine, Visits.ARVDescription AS SecondLineRegimen
FROM (SELECT A.PatientID, A.VisitDate, A.ARVCode, tblSetupARVFixedDoseCombinations.ARVDescription, tblSetupARVFixedDoseCombinations.RegimenType
FROM (SELECT  tblVisits.PatientID, tblVisits.VisitDate, tblVisits.ARVCode from tblVisits 
UNION
SELECT tblStartARTanotherClinic.PatientID, tblStartARTanotherClinic.ARVCodeDate,tblStartARTanotherClinic.ARVCode
FROM tblStartARTanotherClinic
WHERE (((tblStartARTanotherClinic.ARVCode) Is Not Null) AND ((tblStartARTanotherClinic.ARVCodeDate) Is Not Null))
UNION
SELECT tblReturningClients.PatientID, tblReturningClients.ARVCodeDate,tblReturningClients.ARVCode
FROM tblReturningClients
WHERE (((tblReturningClients.ARVCode) Is Not Null) AND ((tblReturningClients.ARVCodeDate) Is Not Null))
)  AS A INNER JOIN tblSetupARVFixedDoseCombinations ON A.ARVCode = tblSetupARVFixedDoseCombinations.ARVcode
WHERE (((tblSetupARVFixedDoseCombinations.RegimenType)='Second line'))
)  AS Visits INNER JOIN (SELECT Visits.PatientID, Min(Visits.VisitDate) AS DateStart2ndLine
FROM (SELECT A.PatientID, A.VisitDate, A.ARVCode, tblSetupARVFixedDoseCombinations.ARVDescription, tblSetupARVFixedDoseCombinations.RegimenType
FROM (SELECT  tblVisits.PatientID, tblVisits.VisitDate, tblVisits.ARVCode from tblVisits 
UNION
SELECT tblStartARTanotherClinic.PatientID, tblStartARTanotherClinic.ARVCodeDate,tblStartARTanotherClinic.ARVCode
FROM tblStartARTanotherClinic
WHERE (((tblStartARTanotherClinic.ARVCode) Is Not Null) AND ((tblStartARTanotherClinic.ARVCodeDate) Is Not Null))
UNION
SELECT tblReturningClients.PatientID, tblReturningClients.ARVCodeDate,tblReturningClients.ARVCode
FROM tblReturningClients
WHERE (((tblReturningClients.ARVCode) Is Not Null) AND ((tblReturningClients.ARVCodeDate) Is Not Null))
)  AS A INNER JOIN tblSetupARVFixedDoseCombinations ON A.ARVCode = tblSetupARVFixedDoseCombinations.ARVcode
WHERE (((tblSetupARVFixedDoseCombinations.RegimenType)='Second line'))
)  AS Visits
GROUP BY Visits.PatientID)  AS SecondlineStartDate ON (Visits.PatientID = SecondlineStartDate.PatientID) AND (Visits.VisitDate = SecondlineStartDate.DateStart2ndLine)
WHERE (((SecondlineStartDate.DateStart2ndLine)<=#31/Mar/2025#))
) AS  C ON TX_CURR.PatientID = C.PatientID) LEFT JOIN (SELECT A.PatientID, B.ARVDescription, B.RegimenType
FROM (tblVisits INNER JOIN (SELECT PatientID, Max(VisitDate) AS LastVisitDate
FROM (SELECT PatientID, VisitDate from tblVisits 
WHERE ((VisitDate)<=#31/Mar/2025#) and ARVCode is not null)  AS K
GROUP BY PatientID) A ON (tblVisits.VisitDate = A.LastVisitDate) AND (tblVisits.PatientID = A.PatientID)) INNER JOIN tblSetupARVFixedDoseCombinations AS B ON tblVisits.ARVCode = B.ARVcode
) AS  D ON TX_CURR.PatientID = D.PatientID  WHERE ((DateDiff('d',[DateStartART],#31/Mar/2025#))>=0)) AS HVLEligible LEFT JOIN ( SELECT HVLSample1.PatientID, HVLSample1.Last_HVL_SampleDate, HVLTest2.Last_HVL_Result_TestDate, HVLTest2.ResultNumeric, IIf([Last_HVL_Result_TestDate] Is Null,'This client have never tested for HVL for the period starting ' & DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) & ' to ' & DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0),IIf([Last_HVL_SampleDate]>[Last_HVL_Result_TestDate],'Results for ' & [Last_HVL_SampleDate] & ' are not yet back')) AS Comments, IIf(DateDiff('d',[Last_HVL_Result_TestDate],#31/Mar/2025#)>=90 And [ResultNumeric]>=1000,'HVL sample for high HVL required') AS EAC_Comments, IIf([ResultNumeric] Is Null,'No HVL results',IIf([ResultNumeric]<1000,'Suppressed','Not Suppressed')) AS Suppression, Preg.NowPregnant, BFeeding.BFeed FROM (((SELECT HVLSample.PatientID, Max(HVLSample.TestDate) AS Last_HVL_SampleDate FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) And (tblTests.TestDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0) And (tblTests.TestDate) Is Not Null))
UNION (SELECT tblStartARTanotherClinic.PatientID, 'VRL' AS TestTypeID,  tblStartARTanotherClinic.HVLDate FROM tblStartARTanotherClinic  WHERE ((tblStartARTanotherClinic.HVLDate) Is Not Null and (tblStartARTanotherClinic.HVL) Is Not Null) AND ((tblStartARTanotherClinic.HVLDate)>=DateSerial(Year(DateAdd('m',-11,#29/Feb/2024#)),Month(DateAdd('m',-11,#29/Feb/2024#)),1) And (tblStartARTanotherClinic.HVLDate)<=DateSerial(Year(DateAdd('m',0,#29/Feb/2024#)),Month(DateAdd('m',0,#29/Feb/2024#))+1,0)))) AS HVLSample GROUP BY HVLSample.PatientID) AS HVLSample1 LEFT JOIN (SELECT HVLTest.PatientID, Max(HVLTest1.Last_HVL_Result_TestDate) AS Last_HVL_Result_TestDate, Last(HVLTest.ResultNumeric) AS ResultNumeric FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) And (tblTests.TestDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0) And (tblTests.TestDate) Is Not Null) AND ((tblTests.ResultNumeric) Is Not Null)) UNION SELECT tblStartARTanotherClinic.PatientID, 'VRL' AS TestTypeID,  tblStartARTanotherClinic.HVLDate, tblStartARTanotherClinic.HVL FROM tblStartARTanotherClinic  WHERE ((tblStartARTanotherClinic.HVLDate) Is Not Null and (tblStartARTanotherClinic.HVL) Is Not Null) AND ((tblStartARTanotherClinic.HVLDate)>=DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) And (tblStartARTanotherClinic.HVLDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0))) AS HVLTest INNER JOIN (SELECT HVLTest.PatientID, Max(HVLTest.TestDate) AS Last_HVL_Result_TestDate FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) And (tblTests.TestDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0) And (tblTests.TestDate) Is Not Null) AND ((tblTests.ResultNumeric) Is Not Null)) UNION SELECT tblStartARTanotherClinic.PatientID, 'VRL' AS TestTypeID,  tblStartARTanotherClinic.HVLDate, tblStartARTanotherClinic.HVL FROM tblStartARTanotherClinic  WHERE ((tblStartARTanotherClinic.HVLDate) Is Not Null and (tblStartARTanotherClinic.HVL) Is Not Null) AND ((tblStartARTanotherClinic.HVLDate)>=DateSerial(Year(DateAdd('m',-11,#31/Mar/2025#)),Month(DateAdd('m',-11,#31/Mar/2025#)),1) And (tblStartARTanotherClinic.HVLDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0))) AS HVLTest GROUP BY HVLTest.PatientID) AS HVLTest1 ON (HVLTest.PatientID = HVLTest1.PatientID) AND (HVLTest.TestDate = HVLTest1.Last_HVL_Result_TestDate) GROUP BY HVLTest.PatientID) AS HVLTest2 ON HVLSample1.PatientID = HVLTest2.PatientID) LEFT JOIN (SELECT tblVisits.PatientID, tblVisits.VisitDate, tblVisits.NowPregnant FROM tblVisits WHERE (((tblVisits.NowPregnant)='Yes'))
) AS Preg ON (HVLTest2.Last_HVL_Result_TestDate = Preg.VisitDate) AND (HVLTest2.PatientID = Preg.PatientID)) LEFT JOIN (SELECT Left([ExposedInfantID],17) AS PatientID, tblExposedInfantVisits.VisitDate, IIf(Not [ExposedInfantID] Is Null,'Yes') AS BFeed FROM tblExposedInfantVisits) AS BFeeding ON (HVLTest2.Last_HVL_Result_TestDate = BFeeding.VisitDate) AND (HVLTest2.PatientID = BFeeding.PatientID)) AS HVLSampleTest ON HVLEligible.PatientID = HVLSampleTest.PatientID) LEFT JOIN ( SELECT HVLSample.PatientID, count(HVLSample.TestDate) AS TotalHVLSample_WithinQuarter FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=DateSerial(Year(DateAdd('m',-2,#31/Mar/2025#)),Month(DateAdd('m',-2,#31/Mar/2025#)),1) And (tblTests.TestDate)<=DateSerial(Year(DateAdd('m',0,#31/Mar/2025#)),Month(DateAdd('m',0,#31/Mar/2025#))+1,0) And (tblTests.TestDate) Is Not Null))) AS HVLSample GROUP BY HVLSample.PatientID) AS QuarterlyHVLSample1 ON HVLEligible.PatientID = QuarterlyHVLSample1.PatientID) LEFT JOIN ( SELECT A.PatientID, B.ARVDescription, B.RegimenType
FROM (tblVisits INNER JOIN (SELECT PatientID, Max(VisitDate) AS LastVisitDate
FROM (SELECT PatientID, VisitDate from tblVisits 
WHERE ((VisitDate)<=#31/Mar/2025#) and ARVCode is not null)  AS K
GROUP BY PatientID) A ON (tblVisits.VisitDate = A.LastVisitDate) AND (tblVisits.PatientID = A.PatientID)) INNER JOIN tblSetupARVFixedDoseCombinations AS B ON tblVisits.ARVCode = B.ARVcode
) AS RegimenTypeGiven ON HVLEligible.PatientID = RegimenTypeGiven.PatientID) LEFT JOIN ( SELECT ViralLoadTesting_Min1.PatientID, ViralLoadTesting_Min1.MinOfTestDate, ViralLoadTesting_Min1.MinOfResultNumeric, ViralLoadTesting_Min1.MinOfDateInitiatedEAC,ViralLoadTesting_Min1.MinOfDateCompletedEAC, ViralLoadTesting_Max1.MaxOfTestDate, ViralLoadTesting_Max1.MaxOfResultNumeric, ViralLoadTesting_Max1.MaxOfDateInitiatedEAC,ViralLoadTesting_Max1.MaxOfDateCompletedEAC
FROM (SELECT ViralLoadTesting_Min.PatientID, ViralLoadTesting_Min.MinOfTestDate, Min(tblTests.ResultNumeric) AS MinOfResultNumeric, Min(tblTests.DateInitiatedEAC) AS MinOfDateInitiatedEAC, Min(tblTests.DateCompletedEAC) AS MinOfDateCompletedEAC
FROM tblTests INNER JOIN (SELECT HVLTestBetween.PatientID, Min(HVLTestBetween.TestDate) AS MinOfTestDate
FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate
FROM tblTests
WHERE (((tblTests.TestTypeID)='VRL') AND [ResultNumeric] is not null AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#)))  AS HVLTestBetween
GROUP BY HVLTestBetween.PatientID)  AS ViralLoadTesting_Min ON (tblTests.PatientID = ViralLoadTesting_Min.PatientID) AND (tblTests.TestDate = ViralLoadTesting_Min.MinOfTestDate)
GROUP BY ViralLoadTesting_Min.PatientID, ViralLoadTesting_Min.MinOfTestDate
) as ViralLoadTesting_Min1 INNER JOIN (SELECT ViralLoadTesting_Max.PatientID, ViralLoadTesting_Max.MaxOfTestDate, Max(tblTests.ResultNumeric) AS MaxOfResultNumeric, Max(tblTests.DateInitiatedEAC) AS MaxOfDateInitiatedEAC, Max(tblTests.DateCompletedEAC) AS MaxOfDateCompletedEAC
FROM tblTests INNER JOIN (SELECT HVLTestBetween.PatientID, Max(HVLTestBetween.TestDate) AS MaxOfTestDate
FROM (SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate
FROM tblTests
WHERE (((tblTests.TestTypeID)='VRL') AND [ResultNumeric] is not null AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#)))  AS HVLTestBetween
GROUP BY HVLTestBetween.PatientID)  AS ViralLoadTesting_Max ON (tblTests.PatientID = ViralLoadTesting_Max.PatientID) AND (tblTests.TestDate = ViralLoadTesting_Max.MaxOfTestDate)
GROUP BY ViralLoadTesting_Max.PatientID, ViralLoadTesting_Max.MaxOfTestDate
) as ViralLoadTesting_Max1 ON ViralLoadTesting_Min1.PatientID = ViralLoadTesting_Max1.PatientID) AS ViralLoad_Testing_Between_Dates ON HVLEligible.PatientID = ViralLoad_Testing_Between_Dates.PatientID) LEFT JOIN ( SELECT A.PatientID, A.[1stHiVRL_WithinPeriodDate], B.LastHiVRL_WithinPeriodDate,HiVRLEpisode_WithinPeriod, Persistent_HiVRL, DaysBetweenConsecutiveHiVRL FROM ((( SELECT HiVRL.PatientID, Min(HiVRL.TestDate) AS 1stHiVRL_WithinPeriodDate FROM ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS HiVRL GROUP BY HiVRL.PatientID) AS A INNER JOIN ( SELECT HiVRL.PatientID, Max(HiVRL.TestDate) AS LastHiVRL_WithinPeriodDate FROM ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS HiVRL GROUP BY HiVRL.PatientID) AS B ON A.PatientID = B.PatientID) INNER JOIN ( SELECT HiVRL.PatientID, Count(HiVRL.PatientID) AS HiVRLEpisode_WithinPeriod FROM ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS HiVRL GROUP BY HiVRL.PatientID) AS C ON A.PatientID = C.PatientID) LEFT JOIN ( SELECT A.PatientID, A.RecordNumber, IIF([RecordNumber] is not null,1,NULL) as Persistent_HiVRL,A.DateDifference as DaysBetweenConsecutiveHiVRL FROM ( SELECT t.PatientID, t.TestDate, t.ResultNumeric, COUNT(t2.TestDate) AS RecordNumber, DATEDIFF('d', (SELECT MAX(t3.TestDate) FROM ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS t3 WHERE t3.PatientID = t.PatientID AND t3.TestDate < t.TestDate), t.TestDate) AS DateDifference FROM ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS t LEFT JOIN ( SELECT tblTests.PatientID, tblTests.TestTypeID, tblTests.TestDate, tblTests.ResultNumeric
FROM tblTests WHERE (((tblTests.TestTypeID)='VRL') AND ((tblTests.TestDate)>=#01/Jan/2025# And (tblTests.TestDate)<=#31/Mar/2025#) AND ((tblTests.ResultNumeric)>=1000))) AS t2 ON (t2.TestDate <= t.TestDate) AND (t.PatientID = t2.PatientID) GROUP BY t.PatientID, t.TestDate, t.ResultNumeric ORDER BY t.PatientID, t.TestDate) AS A WHERE (((A.RecordNumber)=2)) group by A.PatientID, A.RecordNumber,A.DateDifference) AS D ON A.PatientID = D.PatientID) AS K ON HVLEligible.PatientID = K.PatientID) LEFT JOIN ( SELECT A.* from (SELECT PatientID,TestTypeID,TestDate,ResultNumeric, IIF([ResultNumeric]=1,'NNRTI Mutation',IIF([ResultNumeric]=2,'NRTI Mutation',IIF([ResultNumeric]=3,'PI Mutation',IIF([ResultNumeric]=4,'INSTI Mutation',IIF([ResultNumeric]=5,'No Mutation','Sample taken'))))) as GART_Results from tblTests where TestTypeID='GAR') as A inner Join (Select PatientID,TestTypeID,Max(TestDate)as TestDate1 from (SELECT PatientID,TestTypeID,TestDate from tblTests where TestTypeID='GAR' and TestDate>=#01/Jan/2025# and TestDate<=#31/Mar/2025#) group by PatientID,TestTypeID) as B ON A.PatientID=B.PatientID and A.TestTypeID=B.TestTypeID and A.TestDate=B.TestDate1) AS GART_Test ON HVLEligible.PatientID = GART_Test.PatientID
group by 
HVLEligible.PatientID,HVLEligible.NumDaysDispensed,HVLEligible.DateOfAppointment,HVLEligible.LastVisitDate,HVLEligible.Sex, HVLEligible.AgeGroup,HVLEligible.AgeGroup11, HVLEligible.Age, HVLEligible.DateStartART,HVLEligible.TI, HVLEligible.ARTPeriod, HVLSampleTest.Last_HVL_SampleDate, HVLSampleTest.Last_HVL_Result_TestDate, HVLSampleTest.ResultNumeric, HVLSampleTest.Comments, HVLSampleTest.EAC_Comments, HVLSampleTest.Suppression, HVLSampleTest.NowPregnant, HVLSampleTest.BFeed, TotalHVLSample_WithinQuarter,RegimenTypeGiven.ARVDescription, RegimenTypeGiven.RegimenType,MinOfTestDate,MinOfResultNumeric,MinOfDateInitiatedEAC,MinOfDateCompletedEAC,MaxOfTestDate,MaxOfResultNumeric,MaxOfDateInitiatedEAC,MaxOfDateCompletedEAC, K.[1stHiVRL_WithinPeriodDate], LastHiVRL_WithinPeriodDate,HiVRLEpisode_WithinPeriod, Persistent_HiVRL, DaysBetweenConsecutiveHiVRL, GART_Results,DateStart2ndLine,SecondLineRegimen,SecondLine_ARTPeriod,SecondLine_AgeGroup
"""
