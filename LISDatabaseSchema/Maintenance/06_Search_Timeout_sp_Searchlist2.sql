/* =====================================================================
   06_Search_Timeout_sp_Searchlist2.sql   (2026-12-23)
   Result Search shows TIMEOUT on busy sections (Chemistry, Hematology).
   Cause: with "From" unticked, sp_Searchlist2 joins, groups and sorts the
   section's full history before it takes the newest 50. With a date, the
   date is compared as text, so the RequestDate index cannot be used.

   Target : the LIS database (client DB). Pick it in SSMS first.
   Server : SQL Server 2012, compatibility level 100 or higher.
   Before : take a backup (03a_Backup_Before_Changes.sql). Try it on a
            restored copy first. Run it only with the lab's approval.
   Impact : one new 1-row table and one ALTER PROCEDURE. No existing table
            or index is changed and no data is moved. No EXE update.
   Safe   : installs switched OFF. While it is off, the original query runs.
   Stops  : if the live procedure is not the version this was written for.
   Undo   : turn it off (step 5) or run 06_Rollback_sp_Searchlist2.sql.

   When it is on:
     UseRequestDate = 1  a search with From/To ticked uses the date index.
                         Same results.
     UndatedDays = 30    a search with no date, patient or sample number
                         covers only the last 30 days. Older pending requests
                         then need a date or sample number. 0 = full history.
   Searches by patient, sample number, Verify Date or Check-in Date use the
   original query.
   ===================================================================== */
SET NOCOUNT ON;
SET LOCK_TIMEOUT 5000;
GO

/* 1. Stop unless this is the expected procedure (or this script already ran). */
DECLARE @def nvarchar(max), @ok bit;
SET @def = OBJECT_DEFINITION(OBJECT_ID('dbo.sp_Searchlist2'));
SET @ok = 0;
IF CHARINDEX('tbSearchListSettings', @def) > 0 SET @ok = 1;
ELSE IF @def IS NOT NULL
BEGIN
    SET @def = REPLACE(REPLACE(REPLACE(REPLACE(@def, CHAR(13), ''), CHAR(10), ''), CHAR(9), ''), ' ', '');
    SET @def = SUBSTRING(@def, CHARINDEX('(@mTop', @def), LEN(@def));
    IF LEN(@def) = 1983 AND HASHBYTES('SHA1', CONVERT(nvarchar(4000), @def)) = 0xE51E905FB5D7D42064F3614733F6678DD5A23A90 SET @ok = 1;
END
IF @ok = 0
BEGIN
    RAISERROR('STOPPED: sp_Searchlist2 is missing or is a different version in this database. Nothing was changed.', 16, 1);
    SET NOEXEC ON;
END
GO

/* 2. Settings table: one row for all PCs, switched off. */
IF OBJECT_ID('dbo.tbSearchListSettings') IS NULL
BEGIN
    CREATE TABLE dbo.tbSearchListSettings
    (
        WSName         varchar(50) NOT NULL CONSTRAINT PK_tbSearchListSettings PRIMARY KEY CLUSTERED, -- PC name, or * for all
        UseRequestDate bit         NOT NULL CONSTRAINT DF_tbSearchListSettings_Use  DEFAULT (0),
        UndatedDays    int         NOT NULL CONSTRAINT DF_tbSearchListSettings_Days DEFAULT (0)
    );
    INSERT INTO dbo.tbSearchListSettings (WSName) VALUES ('*');
END
GO

/* 3. The procedure. Parameters, columns and the original query are unchanged. */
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
-- 2026-12-23: optional request date filter, see tbSearchListSettings
DECLARE @mMaster nvarchar(200) = 'tbLabRequestMaster'
DECLARE @mUseDate bit = 0
DECLARE @mDays int = 0
DECLARE @mWhere nvarchar(max)
DECLARE @mKey nvarchar(100) = 'CONVERT(VARCHAR(5), HDR.REQUESTDATE, 108) BETWEEN '''
DECLARE @mPos int
DECLARE @mText1 varchar(14)
DECLARE @mText2 varchar(14)
DECLARE @mFrom datetime
DECLARE @mTo datetime
IF UPPER(@mSearchDate) = 'HDR.REQUESTDATE' and CHARINDEX(' GROUP BY ', UPPER(@mCriteria)) > 0
	begin
		-- the row for this PC wins over the '*' row
		select top 1 @mUseDate = UseRequestDate, @mDays = UndatedDays
		from dbo.tbSearchListSettings where WSName in (HOST_NAME(), '*')
		order by case when WSName = '*' then 1 else 0 end

		set @mWhere = UPPER(LEFT(@mCriteria, CHARINDEX(' GROUP BY ', UPPER(@mCriteria)) - 1))
		set @mPos = CHARINDEX(@mKey, @mWhere)
		if @mPos > 0 and @mUseDate = 1
			begin
				-- dated search: same dates, as a range the RequestDate index can use
				set @mText1 = SUBSTRING(@mWhere, @mPos + LEN(@mKey), 14)
				set @mText2 = SUBSTRING(@mWhere, @mPos + LEN(@mKey) + 21, 14)
				if @mText1 like '[0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9] [0-9][0-9]:[0-9][0-9]' and ISDATE(@mText1) = 1
				and @mText2 like '[0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9] [0-9][0-9]:[0-9][0-9]' and ISDATE(@mText2) = 1
					begin
						set @mFrom = CONVERT(datetime, @mText1)
						set @mTo = DATEADD(minute, 1, CONVERT(datetime, @mText2))
						set @mMaster = '(select * from tbLabRequestMaster where RequestDate >= @mFrom and RequestDate < @mTo)'
					end
			end
		else if @mPos = 0 and @mDays > 0
		-- a search for one patient, sample or request still covers the full history
		and CHARINDEX('HDR.REQUESTID =', @mWhere) = 0 and CHARINDEX('HDR.REQUESTPID =', @mWhere) = 0
		and CHARINDEX('HDR.REQUESTHOSPREQID =', @mWhere) = 0 and CHARINDEX('DTL.RVSAMPLEID LIKE', @mWhere) = 0
		and CHARINDEX('PAT.', @mWhere) = 0
			begin
				-- undated search: only the last @mDays days
				set @mFrom = DATEADD(day, -@mDays, DATEADD(day, DATEDIFF(day, 0, GETDATE()), 0))
				set @mMaster = '(select * from tbLabRequestMaster where RequestDate >= @mFrom)'
			end
	end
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
'from ' + @mMaster + ' as Hdr ' +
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
IF @mFrom is null
	EXECUTE sp_executesql @sqlCommand
ELSE
	EXECUTE sp_executesql @sqlCommand, N'@mFrom datetime, @mTo datetime', @mFrom, @mTo

END
GO

/* 4. Check: expect one row, * / 0 / 0 on a first install. */
SELECT WSName, UseRequestDate, UndatedDays FROM dbo.tbSearchListSettings;
GO
SET NOEXEC OFF;
GO

/* 5. Turn it on or off. Nothing here runs by itself: select a statement and run it.
      It applies to the next search; no restart is needed.

   One PC first (use its Windows computer name):
     INSERT INTO dbo.tbSearchListSettings (WSName, UseRequestDate, UndatedDays) VALUES ('PC-NAME', 1, 30);

   Then all PCs:
     UPDATE dbo.tbSearchListSettings SET UseRequestDate = 1, UndatedDays = 30 WHERE WSName = '*';

   Off again, for every PC:
     UPDATE dbo.tbSearchListSettings SET UseRequestDate = 0, UndatedDays = 0;
*/
