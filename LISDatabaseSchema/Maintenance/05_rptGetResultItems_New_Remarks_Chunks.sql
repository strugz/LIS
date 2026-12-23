/* =====================================================================
   05_rptGetResultItems_New_Remarks_Chunks.sql   (2026-12-11)
   After 04_Remarks_Length_1000.sql, tbLabRequestLog.Remarks is varchar(1000).
   sp_rptGetResultItems_New returned it as-is, and Crystal Reports cannot take
   a string field longer than 255 (the reports were built on varchar(255)).

   Fix: return Remarks in 255-character pieces.
     Remarks   = characters    1-255  (same name and type as before, so the
                                       ~100 existing reports keep working)
     Remarks2  = characters  256-510  (new, appended at the end)
     Remarks3  = characters  511-765  (new)
     Remarks4  = characters  766-1020 (new)
   A report that needs the full text places Remarks..Remarks4 one under
   another (or in one text object). Do not join them in a formula:
   Crystal 8 formula strings are limited to 254 characters.

   Target : the LIS database (LABCLMMRH / client DB). Pick it in SSMS first.
   Run after 04_Remarks_Length_1000.sql.
   Server : SQL Server 2012 (ALTER PROCEDURE, no CREATE OR ALTER).
   Before : script out the current sp_rptGetResultItems_New (rollback copy).
   Change only: the REQLOG.Remarks line and the three appended columns.
   The rest of the body is the current one, unchanged.
   ===================================================================== */

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
ALTER PROCEDURE [dbo].[sp_rptGetResultItems_New]
	@mRVSampleID varchar(25),
	@mUserIDPrint varchar(25)
AS
BEGIN
		SELECT	DISTINCT HOSP.HospitalName,
			HOSP.HospitalAddress1,
			HOSP.HospitalAddress2,
			reqval.RVRequestID AS RequestID,
			reqval.RVSampleID AS SampleID,
			reqval.RVStatus AS SampleStatus,
			reqval.RVSectionID AS SectionID,
			SECTION.SECTIONNAME AS SectionName,
			reqmaster.RequestDate AS RequestDate,
			LabUsers.UserDisplay AS RequestBy,
			reqmaster.RequestLocation AS Location,
			(CASE WHEN LEN(ISNULL(REQWARDS.WardName,'')) > 0 THEN REQWARDS.WardName ELSE REQMASTER.RequestWard END) AS Ward,
			(CASE WHEN LEN(ISNULL(REQROOMS.RoomNo,'')) > 0 THEN REQROOMS.RoomNo ELSE REQMASTER.RequestRoom END) AS Room,
			(CASE WHEN LEN(ISNULL(REQRATE.ExamClassName,'')) > 0 THEN REQRATE.ExamClassName ELSE '' END) AS Rate,
			(CASE WHEN LEN(ISNULL(REQDEPTR.Department,'')) > 0 THEN REQDEPTR.Department ELSE REQDEPTW.Department END) AS Department,
			(CASE WHEN LEN(ISNULL(REQDEPTR.Description,'')) > 0 THEN REQDEPTR.Description ELSE REQDEPTW.Description END) AS [Description],

			--reqmaster.RequestWard AS Ward,
			--reqmaster.RequestRoom AS Room,
			reqmaster.RequestBed,
			reqmaster.RequestAge AS Age,
			reqmaster.RequestPriority AS Priority,
			(CASE WHEN LEN(ISNULL(reqmaster.RequestHospReqID,'')) > 0 THEN reqmaster.RequestHospReqID ELSE reqmaster.RequestPType END) AS PatientType,
			reqmaster.RequestComment AS Comment,
			reqmaster.RequestStatus AS RequestStatus,
			CAST(Doctor.drName as NCHAR(100)) AS Physician,
			reqmaster.Reserve1 AS Reserve1,
			reqmaster.Reserve2 AS Reserve2,
			reqmaster.Reserve3 AS Reserve3,
			reqmaster.Reserve4 AS Reserve4,
			reqmaster.Reserve5 AS Reserve5,
			PATDATA.PID AS PatientID,
			PATDATA.PHOSTPID AS PatientHospitalID,
			PATDATA.PLNAME ,
			PATDATA.PFNAME ,
			ISNULL(PATDATA.PMNAME,'') AS PMNAME,
			PATDATA.PGENDER AS Gender,
			PATDATA.PDOB AS DateOfBirth,
			PATDATA.PCIVILSTATUS AS CivilStatus,
			PATDATA.PADDRESS1 AS Address1,
			PATDATA.PADDRESS2 AS Address2,
			PATDATA.PPHICID AS PhicID,
			PATDATA.PEMAIL AS Email,
			PATDATA.PPHONE AS Phone,
			REQLOG.CheckInDate AS CheckInDate,
			CheckInUser.UserDisplay AS CheckInUser,
			REQLOG.ProcessDate AS ProcessDate,
			ProcessUser.UserDisplay AS ProcessUser,
			REQLOG.SaveDate AS SaveDate,
			SaveUser.UserDisplay AS SaveUser,
			REQLOG.VerifyDate AS VerifyDate,
			VerifyUser.UserDisplay AS VerifyUser,
			--verifyuser.[Signature] AS [Signature],
			REQLOG.PrintDate AS PrintDate,
			PrintUser.UserDisplay AS PrintUser,
			REQLOG.Pathologist,
			REQEXAM.ExamRequestName,
			PATVAL.ExamID,
			PATVAL.NValuesDisplay,
			PATVAL.Unit,
			PATVAL.[Status],
			PATVAL.Recheck,
			PATVAL.InstrumentResult,
			PATVAL.Result,
			PATVAL.DisplayName,
			PATVAL.SortNum,
			PATVAL.NValuesSIDisplay,
			PATVAL.UnitSI,
			PATVAL.[Profile],
			PATVAL.ResultSI,
			LEFT(PATVAL.ExamNotes,100) AS ExamNotes1,
			RTRIM(RIGHT(PATVAL.ExamNotes,101)) AS ExamNotes2,
			REQEXAM.LabExamType,
			REQEXAM.Specimen,
			REQEXAM.ExamRequestID,
			CAST(LEFT(REQLOG.Remarks,255) AS varchar(255)) AS Remarks,
			VerifyUser.UserID,
			VerifyUser.UserLicenseNo,
			VerifyUser.UserLicenseValidity,
			PrintingUser.UserID as PrintingUserID,
			PrintingUser.UserRights as PrintingUserRights,
			PrintingUser.UserLname  as PrintingUserLName,
			PrintingUser.UserFname  as PrintingUserFName,
			PrintingUser.UserMname  as PrintingUserMName,
			PrintingUser.UserDisplay  as PrintingUserDisplay,
			PATHO.LicenseNo AS PathoLicenseNo ,
			PATHO.LicenseValidity AS PathoLicenseValidity,
			PATVALADD.Reserve1Value AS ResidentPathologist,
			PATVALADD.Reserve3Value AS DateTimeTaken,
			VerifyUser.HISLinkID,
			CAST(ISNULL(SUBSTRING(REQLOG.Remarks,256,255),'') AS varchar(255)) AS Remarks2,
			CAST(ISNULL(SUBSTRING(REQLOG.Remarks,511,255),'') AS varchar(255)) AS Remarks3,
			CAST(ISNULL(SUBSTRING(REQLOG.Remarks,766,255),'') AS varchar(255)) AS Remarks4
	FROM tbLabRequestValues  as REQVAL left outer join tbLabRequestMaster as REQMASTER ON reqval.RVRequestID =reqmaster.RequestID
	left outer join tbPatientData as PATDATA ON REQMASTER.RequestPID = 	PATDATA.PID
	left outer join tbPatientValues2 as PATVAL ON REQVAL.RVSampleID = PATVAL.SampleID
	LEFT outer join tbLabSection as SECTION ON REQVAL.RVSectionID = SECTION.SECTIONID
	LEFT outer join tbLabUsers as LABUSERS ON REQMASTER.RequestBy = LABUSERS.UserID
	left outer join tbLabRequestLog as REQLOG ON REQVAL.RVSampleID =	REQLOG.SampleID
	LEFT OUTER JOIN tbLabUsers AS CheckInUser ON REQLOG.CheckInUser = 	CheckInUser.UserID
	LEFT OUTER JOIN tbLabUsers AS ProcessUser ON REQLOG.ProcessUser =ProcessUser.UserID
	LEFT OUTER JOIN tbLabUsers AS SaveUser ON REQLOG.SaveUser = SaveUser.UserID
	LEFT OUTER JOIN tbLabUsers AS VerifyUser ON REQLOG.VerifyUser =VerifyUser.UserID
	LEFT OUTER JOIN tbLabUsers AS PrintUser ON REQLOG.PrintUser =PrintUser.UserID
	LEFT OUTER JOIN tbLabUsers as PrintingUser on PrintingUser.UserID  = @mUserIDPrint
	LEFT OUTER JOIN tbPhysician as Doctor ON REQMASTER .RequestPhysicianID = doctor.drID

	LEFT OUTER JOIN  (SELECT ExamRequestName,LabExamType,LabExamCode,Specimen,ExamRequestID,
						SectionID, InstrumentID  FROM  tbCoLabRequestExam)
						 AS REQEXAM ON REQVAL.RVTestID = REQEXAM.ExamRequestID
	and REQEXAM.SectionID = REQVAL.RVSectionID and REQEXAM.InstrumentID = Section.SECTIONCODE and
	((PATVAL.ExamID = REQEXAM.LabExamCode and REQEXAM.LabExamType ='T')
	or (PATVAL.ProfileID  = REQEXAM.LabExamCode  and REQEXAM.LabExamType ='P'))

	--LEFT OUTER JOIN  tbCoLabRequestExam AS REQEXAM ON REQVAL.RVTestID = REQEXAM.ExamRequestID
	--and REQEXAM.SectionID = REQVAL.RVSectionID and
	--((PATVAL.ExamID = REQEXAM.LabExamCode and REQEXAM.LabExamType ='T')
	--or (PATVAL.ProfileID  = REQEXAM.LabExamCode  and REQEXAM.LabExamType ='P'))

	LEFT OUTER JOIN tbHospWards AS REQWARDS ON (CASE WHEN ISNUMERIC(REQMASTER.RequestWard) > 0 THEN
	REQMASTER.RequestWard ELSE 0 END) = REQWARDS.WardID
	LEFT OUTER JOIN tbWardRooms AS REQROOMS ON (CASE WHEN ISNUMERIC(REQMASTER.RequestRoom) > 0 THEN
	REQMASTER.RequestRoom ELSE 0 END) = REQROOMS.RoomID
	LEFT OUTER JOIN tbLabExamRatesClass AS REQRATE ON (CASE WHEN ISNUMERIC(REQMASTER.RequestExamRateClassID) > 0 THEN
	REQMASTER.RequestExamRateClassID ELSE 0 END) = REQRATE.ExamClassID
	LEFT OUTER JOIN tbHospDepartment AS REQDEPTW ON REQWARDS.Department = REQDEPTW.DeptID
	LEFT OUTER JOIN tbHospDepartment AS REQDEPTR ON REQROOMS.Department = REQDEPTR.DeptID


	LEFT OUTER JOIN tbLabPathologists AS PATHO ON REQLOG.Pathologist = PATHO.Pathologist

	LEFT OUTER JOIN (SELECT * FROM tbPatientValuesAdditional WHERE Supplementary= 0) AS PATVALADD
	ON PATVAL.SampleID = PATVALADD.SampleID

	CROSS JOIN tbHospitalInfo as HOSP
	WHERE REQVAL.RVSampleID = @mRVSampleID AND HOSP.Active = '1' and REQEXAM.ExamRequestName is not null
	--ORDER BY PatVal.SortNum


END
GO

/* Check: Remarks..Remarks4 should each be varchar(255). Replace the sample ID. */
-- EXEC sp_describe_first_result_set N'EXEC dbo.sp_rptGetResultItems_New @mRVSampleID = ''<sample id>'', @mUserIDPrint = ''''';

/* Rollback: re-run the scripted-out old sp_rptGetResultItems_New (step "Before"). */
