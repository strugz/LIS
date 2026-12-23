/* =====================================================================
   06_Rollback_sp_Searchlist2.sql   (2026-12-23)
   Puts back the original sp_Searchlist2 and removes tbSearchListSettings.

   Target : the database where 06_Search_Timeout_sp_Searchlist2.sql was run.
            Pick it in SSMS first.
   Server : SQL Server 2012, compatibility level 100 or higher.
   Before : no backup is needed for this step. Get the lab's approval.
   ===================================================================== */
SET NOCOUNT ON;
SET LOCK_TIMEOUT 5000;
GO

IF ISNULL(CHARINDEX('tbSearchListSettings', OBJECT_DEFINITION(OBJECT_ID('dbo.sp_Searchlist2'))), 0) = 0
BEGIN
    RAISERROR('STOPPED: the 06 script is not installed in this database. Nothing was changed.', 16, 1);
    SET NOEXEC ON;
END
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
ALTER PROCEDURE [dbo].[sp_Searchlist2]
	(
		@mTop varchar(15),
		@mCriteria varchar(max),
		@mSectionName varchar(50) = '',
		@mSearchDate varchar(25),
		@mSearchDateHdr varchar(50) = '[REQUEST DATE]'
	)
AS
BEGIN
DECLARE @sqlCommand nvarchar(max)
DECLARE @mSortDate nvarchar(max)
DECLARE @mPriority nvarchar(max)
IF (SELECT CHARINDEX('where Hdr.RequestID =', @mCriteria)) = 0 
	begin
		set @mPriority = '(CASE WHEN isnull(max(Dtl.RVPriority),''0'')=''1'' THEN ''STAT'' ELSE ''ROUTINE'' END) as PRIORITY '
	end
	else
	begin
	set @mPriority = '(CASE WHEN isnull(Dtl.RVPriority,''0'')=''1'' THEN ''STAT'' ELSE ''ROUTINE'' END) as PRIORITY '
	end
SET @mSortDate  = 'CONVERT(VARCHAR(10), ' + @mSearchDate  + ', 112) + '' '' + CONVERT(VARCHAR(5), ' + @mSearchDate  + ', 108)'
SET @sqlCommand = 'Select Distinct ' + @mTop  +  ' CONVERT(VARCHAR(10), ' + @mSearchDate  + ', 101) + '' '' + CONVERT(VARCHAR(5),' + 
@mSearchDate + ', 108) as ' + @mSearchDateHdr + ', Hdr.RequestPID,Pat.PDISPLAYNAME  ,' +
'Dtl.RVSampleID,dtl.rvstatus, Hdr.RequestID, ' +
@mSortDate + ' as [DateSort] , Exm.Specimen , Exm.SectionID  ' + @mSectionName + ' ,isnull(Supp.Supplementary,''0'') as Supplementary,  ' +
'isnull(SpecLog.Location,'''') as CheckInSpecimen ' + ', isnull(HDR.RequestHospReqID,'''') as [HISLINK] ' + ', isnull(Dtl.RVReleaseStatus,''X'') as Released ,' +
@mPriority +
'from tbLabRequestMaster as Hdr ' +
'left outer join tbLabRequestValues as Dtl on Hdr.RequestID = Dtl.RVRequestID ' +
'left outer join tbPatientData as Pat on Pat.PID = Hdr.RequestPID ' +
'left outer join tbCoLabRequestExam as Exm on Exm.ExamRequestID = Dtl.RVTestID and Exm.SectionID  = Dtl.RVSectionID ' +
'left outer join tbLabSection as Sec on Sec.SECTIONID = Exm.SectionID ' +
'OUTER APPLY (SELECT TOP 1 * FROM tbLabInstrumentResults2 WHERE SampleNumber  = Dtl.RVSampleID) as iResult ' +
'left outer join tbLabRequestLog as ReqLog on Dtl.RVSampleID = ReqLog.SampleID ' +
'left outer join tbLabSpecimenLog as SpecLog on SpecLog.Trans = ''CHECKIN'' and Dtl.RVSampleID = SpecLog.SampleID and SpecLog.Location =  (Select top 1 WSLocation from tbWorkStations where WSNAME = HOST_NAME())' +
'OUTER APPLY (Select distinct max(supplementary) as Supplementary from tbPatientValuesSupplementary where SampleID = Dtl.RVSampleID) as Supp ' + 
@mCriteria 

--select @sqlCommand 
EXECUTE sp_executesql @sqlCommand

END
GO

/* Only after the original procedure is back. */
IF CHARINDEX('tbSearchListSettings', OBJECT_DEFINITION(OBJECT_ID('dbo.sp_Searchlist2'))) = 0
   AND OBJECT_ID('dbo.tbSearchListSettings') IS NOT NULL
    DROP TABLE dbo.tbSearchListSettings;
GO
SET NOEXEC OFF;
GO
