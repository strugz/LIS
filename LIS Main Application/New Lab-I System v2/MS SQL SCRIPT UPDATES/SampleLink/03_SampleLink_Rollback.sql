/* =====================================================================================
   SampleLink - 03 Rollback
   -------------------------------------------------------------------------------------
   1. Restores every procedure changed by 02_* to its ORIGINAL text (verbatim from
      LIS Database Schema.sql, CREATE -> ALTER).
   2. Drops the new view and procedure.
   3. The new tables are kept (they hold the link history). Drop them manually if wanted.
   Quick off-switch without rollback:  UPDATE dbo.tbLabSectionLinkConfig SET Active = 0
   ===================================================================================== */

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

/* ---------------------------------------------------------------- sp_GetInstRequestInfo2 (original) */
ALTER PROCEDURE [dbo].[sp_GetInstRequestInfo2]
	@HostID varchar(15),
	@SampleNumber varchar (25),
	@InstrumentID varchar(25)
AS
BEGIN
Declare @SampleType varchar(2)
set @SampleType = isnull((Select top 1 isnull(SampleType,'P') as mSampleType from tbLabInstrumentRequest2 where SampleNumber = @SampleNumber ),'P')
if @SampleType = 'P' --IF REQUEST IS PATIENT SPECIMEN
	Begin
		IF @SampleNumber = 'ALL' 
			BEGIN
				select distinct 
				a.InstrumentID, a.HostID,a.SampleNumber , a.Rack,a.CassPos ,a.TestReq ,a.[Status],
				c.RequestDate , c.RequestBy ,c.RequestLocation,c.RequestWard ,c.RequestRoom ,c.RequestAge ,
				c.RequestPriority ,c.RequestPType ,c.RequestComment,c.RequestStatus,c.RequestPhysicianID, 
				c.Reserve1, c.Reserve2 ,c.Reserve3 ,c.Reserve4 ,c.Reserve5 ,
				d.PID, d.PDISPLAYNAME,d.PGENDER , d.PDOB,d.PLNAME ,d.PFNAME , d.PMNAME,a.Specimen, a.Dilution,
				b.RVStatus,a.Specimen as 'SpecimenRun', a.Runcount, a.SID2, isnull(e.PeriodRun,'0') as 'PeriodRun'  
				from tbLabInstrumentRequest2 as a 
				left outer join tbLabRequestValues as b on a.SampleNumber = b.RVSampleID 
				left outer join tbLabRequestMaster as c on b.RVRequestID  = c.RequestID
				left outer join tbPatientData as d on c.RequestPID = d.PID 
				left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID 
				where a.HostID = @HostID and a.[Status] = 0 and a.InstrumentID = @InstrumentID

				union

				select distinct 
				a.InstrumentID, a.HostID,a.SampleNumber , a.Rack,a.CassPos ,a.TestReq ,a.[Status],
				c.RequestDate , c.RequestBy ,c.RequestLocation,c.RequestWard ,c.RequestRoom ,c.RequestAge ,
				c.RequestPriority ,c.RequestPType ,c.RequestComment,c.RequestStatus,c.RequestPhysicianID, 
				c.Reserve1, c.Reserve2 ,c.Reserve3 ,c.Reserve4 ,c.Reserve5 ,
				d.PID, d.PDISPLAYNAME,d.PGENDER , d.PDOB,d.PLNAME ,d.PFNAME , d.PMNAME,a.Specimen,
				a.Dilution,b.RVStatus,a.Specimen as 'SpecimenRun', a.Runcount,  a.SID2, isnull(e.PeriodRun,'0' ) as 'PeriodRun'
				from tbLabInstrumentRequest2 as a 
				left outer join tbLabRequestValues as b on a.SampleNumber   = b.RVSampleID
				left outer join tbLabRequestMaster as c on b.RVRequestID  = c.RequestID
				left outer join tbPatientData as d on c.RequestPID = d.PID 
				left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID 
				where a.HostID = @HostID and a.[Status] = 0 and a.InstrumentID = @InstrumentID
			END
		else
			BEGIN
				select distinct 
				a.InstrumentID, a.HostID,a.SampleNumber , a.Rack,a.CassPos ,a.TestReq ,a.[Status],
				c.RequestDate , c.RequestBy ,c.RequestLocation,c.RequestWard ,c.RequestRoom ,c.RequestAge ,
				c.RequestPriority ,c.RequestPType ,c.RequestComment,c.RequestStatus,c.RequestPhysicianID, 
				c.Reserve1, c.Reserve2 ,c.Reserve3 ,c.Reserve4 ,c.Reserve5 ,
				d.PID, d.PDISPLAYNAME,d.PGENDER , d.PDOB,d.PLNAME ,d.PFNAME , d.PMNAME,a.Specimen, a.Dilution,
				b.RVStatus,a.Specimen as 'SpecimenRun', a.Runcount, a.SID2, isnull(e.PeriodRun,'0') as 'PeriodRun'  
				from tbLabInstrumentRequest2 as a 
				left outer join tbLabRequestValues as b on a.SampleNumber = b.RVSampleID 
				left outer join tbLabRequestMaster as c on b.RVRequestID  = c.RequestID
				left outer join tbPatientData as d on c.RequestPID = d.PID 
				left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID 
				where a.HostID = @HostID and a.SampleNumber = @SampleNumber 

				union

				select distinct 
				a.InstrumentID, a.HostID,a.SampleNumber , a.Rack,a.CassPos ,a.TestReq ,a.[Status],
				c.RequestDate , c.RequestBy ,c.RequestLocation,c.RequestWard ,c.RequestRoom ,c.RequestAge ,
				c.RequestPriority ,c.RequestPType ,c.RequestComment,c.RequestStatus,c.RequestPhysicianID, 
				c.Reserve1, c.Reserve2 ,c.Reserve3 ,c.Reserve4 ,c.Reserve5 ,
				d.PID, d.PDISPLAYNAME,d.PGENDER , d.PDOB,d.PLNAME ,d.PFNAME , d.PMNAME,a.Specimen,
				a.Dilution,b.RVStatus,a.Specimen as 'SpecimenRun', a.Runcount,  a.SID2, isnull(e.PeriodRun,'0' ) as 'PeriodRun'
				from tbLabInstrumentRequest2 as a 
				left outer join tbLabRequestValues as b on a.SampleNumber   = b.RVSampleID
				left outer join tbLabRequestMaster as c on b.RVRequestID  = c.RequestID
				left outer join tbPatientData as d on c.RequestPID = d.PID 
				left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID 
				where a.HostID = @HostID and  a.SID2 = @SampleNumber  and a.SampleNumber  <> @SampleNumber
			END
	End
Else --IF REQUEST IS QC
	Begin
		select distinct 
		a.InstrumentID, a.HostID,a.SampleNumber , a.Rack,a.CassPos ,a.TestReq ,a.[Status],
		b.RequestDate , b.UserInitial as RequestBy  ,'' as RequestLocation,'' as RequestWard ,'' as RequestRoom ,'' as RequestAge ,
		'' as RequestPriority ,'' as RequestPType ,'' as RequestComment,'' as RequestStatus,'' as RequestPhysicianID, 
		'' as Reserve1, '' as Reserve2 ,'' as Reserve3 ,'' as Reserve4 ,'' as Reserve5 ,
		b.LotNum  as PID,b.UserFullName as  DISPLAYNAME,'' as PGENDER , '' as PDOB,'' as PLNAME ,'' as PFNAME , '' as PMNAME,a.Specimen, a.Dilution,
		'' as RVStatus,a.Specimen as 'SpecimenRun', a.Runcount, a.SID2, isnull(e.PeriodRun,'0') as 'PeriodRun'  
		from tbLabInstrumentRequest2 as a 
		left outer join tbLabInstrumentControl as b on a.SampleNumber = b.SampleNumber and a.InstrumentID =b.InstrumentID 
		left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID 
		where a.HostID = @HostID and a.SampleNumber = @SampleNumber 	
	End
END
GO

/* ---------------------------------------------------------------- sp_GetInstRequestValidate (original) */
ALTER PROCEDURE [dbo].[sp_GetInstRequestValidate]
	@HostID varchar(15),
	@SampleNumber varchar (200)
AS
BEGIN
DECLARE @sqlCommand nvarchar(max)

SET @sqlCommand = 'select distinct a.SampleNumber, a.SID2, b.PeriodRun ' +
  'from tbLabInstrumentRequest2 a left outer join ' + 
  'tbcolabexam b on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID ' + 
  'where HostID = ' + @HostID  + '  and [status] in (0,1,2,4) and SampleNumber in (' + 
  @SampleNumber + ') or SID2 in (' + @SampleNumber + ')' +''

EXECUTE sp_executesql @sqlCommand;
END
GO

/* ---------------------------------------------------------------- sp_SetInstRequestInfo4 (original) */
ALTER PROCEDURE [dbo].[sp_SetInstRequestInfo4]
	@HostID varchar(20),
	@SampleNumber varchar(16),
	@Rack varchar(15),
	@CPoss varchar(15),
	@mStatus varchar(5),
	@mPeriodRun varchar(3)
AS
BEGIN

IF @SampleNumber = 'ALL' 
	BEGIN
		Update a

		set a.[Status] = 1, a.Rack = '' , a.CassPos  = ''

		from tbLabInstrumentRequest2 a left outer join tbCoLabExam b

		on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID

		where a.HostID = @HostID and a.[Status] = 0
	END
ELSE
	if @mStatus = '3'
		begin
			Update a
			set a.[Status] = @mStatus, a.Rack = @Rack , a.CassPos  = @CPoss
			from tbLabInstrumentRequest2 a left outer join tbCoLabExam b 
			on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID 
			where (a.SampleNumber = @sampleNumber or a.SID2 = @SampleNumber) and isnull(b.PeriodRun,'0') = @mPeriodRun and a.[Status] in ('0','1','2')	
		end
	else
		begin
			Update a
			set a.[Status] = @mStatus, a.Rack = @Rack , a.CassPos  = @CPoss
			from tbLabInstrumentRequest2 a left outer join tbCoLabExam b 
			on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID 
			where (a.SampleNumber = @sampleNumber or a.SID2 = @SampleNumber) and isnull(b.PeriodRun,'0') = @mPeriodRun and a.HostID = @HostID and a.[Status] in ('0','1','2')
		end
END
GO

/* ---------------------------------------------------------------- sp_SetInstRequestInfo5 (original) */
ALTER PROCEDURE [dbo].[sp_SetInstRequestInfo5]
	@HostID varchar(20),
	@SampleNumber varchar(16),
	@TestReq varchar(15),
	@mStatus varchar(5),
	@mPeriodRun varchar(3)
AS
BEGIN

Update a
set a.[Status] = @mStatus
from tbLabInstrumentRequest2 a left outer join tbCoLabExam b 
on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID 
where (a.SampleNumber = @sampleNumber or a.SID2 = @SampleNumber) and b.PeriodRun = @mPeriodRun and a.HostID = @HostID and a.Status in ('0','1','2','3','4') and a.TestReq  = @TestReq 

/*
Update a
set a.Rack = @Rack , a.CassPos  = @CPoss
from tbLabInstrumentRequest2 a left outer join tbCoLabExam b 
on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID 
where a.HostID = @HostID and (a.SampleNumber = @sampleNumber or a.SID2 = @SampleNumber)
*/
END
GO

/* ---------------------------------------------------------------- sp_InstrumentRequestStatus_Update3 (original) */
ALTER PROCEDURE [dbo].[sp_InstrumentRequestStatus_Update3]
	@SampleNumber as varchar(25),
	@InstrumentID as varchar(25),
	@HostID as varchar(20),
	@InstExamID as varchar(20),
	@mStatus as varchar(1),
	@mPeriodRun as varchar(3),
	@TestReq as varchar(15)
AS
BEGIN
Update a
set a.Runcount = Runcount +1
from tbLabInstrumentRequest2 a left outer join tbCoLabExam b 
on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID 
where (a.SampleNumber = @sampleNumber or a.SID2 = @SampleNumber) and b.PeriodRun = @mPeriodRun and a.HostID = @HostID and a.Status in ('0','1','2','3') and a.TestReq  = @TestReq 

END
GO

/* ---------------------------------------------------------------- sp_RequestValuesInst_Update (original) */
ALTER PROCEDURE [dbo].[sp_RequestValuesInst_Update]
	(
		@SampleID varchar(50)
	)
AS
BEGIN
	select Distinct RVStatus from  tbLabRequestValues where (RVSampleID = @SampleID or RVSampleID = (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )) and RVStatus in('1','2')
	if @@ROWCOUNT > 0
		Begin
			Update tbLabRequestValues set RVStatus ='3'  where RVSampleID = @SampleID or RVSampleID = (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID );
		end
END
GO

/* ---------------------------------------------------------------- sp_InstrumentResults_Select (original) */
ALTER PROCEDURE [dbo].[sp_InstrumentResults_Select]
	@SampleNumber as varchar(30)
AS
BEGIN
	SELECT distinct '                              0' as ' ','' as [Run Date], '' as [Machine ID], iMaster.ResultDate, iMaster.HostID + '(' + ltrim(rtrim(isnull(iMaster.RackNum,'0'))) + '-' + ltrim(rtrim(isnull(iMaster.CassNum,'0'))) + ')' as [tHostid] , iDetails.ExamName,iDetails.Result,iDetails.Used, iDetails.SortNum, '',iDetails.PeriodRun 
	from tbLabInstrumentResults2 as iMaster
	left outer join tbLabInstrumentRValues2 as iDetails on /*iMaster.SampleNumber = iDetails.SampleNumber and iMaster.ResultDate = iDetails.ResultDate*/ iMaster.ResultID = iDetails.ResultID 
	where 
	iMaster.SampleNumber = @SampleNumber or 
	iMaster.SampleNumber in (select  SID2  from tbLabInstrumentRequest2 where SampleNumber  = @SampleNumber )
	order by tHostid ,iMaster.ResultDate desc, iDetails.SortNum 
END
GO

/* ---------------------------------------------------------------- sp_InstResult2Used_Update2 (original) */
ALTER PROCEDURE [dbo].[sp_InstResult2Used_Update2]
	@Trans as Varchar(3),
	@SampleNumber as Varchar(30),
	@Resultdate as datetime,
	@ExamName as varchar(20),
	@HostID as varchar(20),
	@PeriodRun as varchar(3)
AS
BEGIN
	SET NOCOUNT ON;
if @Trans = '1'
	Update tbLabInstrumentRValues2 set Used = 0 where SampleNumber = @SampleNumber 
else if @Trans = '2'
	Update det 
	set det.Used = 1
	from
		tbLabInstrumentResults2 as mas 
		left outer join 
		tbLabInstrumentRValues2 as det on mas.SampleNumber =det.SampleNumber and mas.ResultID = det.ResultID 
	where
	mas.SampleNumber = @SampleNumber  and det.ResultDate = @Resultdate  and det.ExamName = @ExamName and mas.HostID = @HostID and det.PeriodRun = @PeriodRun 
end
GO

/* ---------------------------------------------------------------- sp_GetInstRequestRerun (original) */
ALTER PROCEDURE [dbo].[sp_GetInstRequestRerun] 
	@InstrumentID varchar(25),
	@HostID varchar(15)
AS
BEGIN
	SELECT distinct SampleNumber  from tbLabInstrumentRequest2 as a 
	left outer join tbLabRequestValues as b on a.SampleNumber = b.RVSampleID 
	left outer join tbLabRequestMaster as c on b.RVRequestID = c.RequestID 
	where [Status] = '4' and InstrumentID = @InstrumentID and HostID = @HostID and datediff(Hour, c.RequestDate ,getdate()) <= 24
END
GO

/* ---------------------------------------------------------------- sp_CheckInByReq_update (original) */





ALTER PROCEDURE [dbo].[sp_CheckInByReq_update]
	(
		@mRVRequestID VARCHAR(15),
		@mRequestDate AS VARCHAR(10),
		@mUserID int
	)
AS
BEGIN
	SET NOCOUNT ON;
	
	DECLARE @mSampleID VARCHAR(11)
	DECLARE @mTmpRVRequestID AS VARCHAR(15)
	DECLARE @mTmpRVSectionID AS VARCHAR(5)
	DECLARE @mTmpRVSpecimen AS VARCHAR(20)

	DECLARE @mLogDescription AS VARCHAR(255)

	DECLARE ReqToProcess_Curs CURSOR 
	FOR (SELECT DISTINCT a.RVRequestID,a.RVSectionID,b.Specimen
		FROM tbLabRequestValues as a INNER JOIN 
		(SELECT DISTINCT ExamRequestID,SectionID,Specimen FROM tbCoLabRequestExam) as b ON
		a.RVTestID = b.ExamRequestID AND a.RVSectionID = b.SectionID WHERE a.RVRequestID = @mRVRequestID
		and a.RVStatus = 0 and LEN(ISNULL(a.RVSampleID,'')) = 0)ORDER BY a.RVRequestID
		
	OPEN ReqToProcess_Curs

	FETCH NEXT FROM ReqToProcess_Curs INTO @mTmpRVRequestID,@mTmpRVSectionID,@mTmpRVSpecimen
	
	
	WHILE @@FETCH_STATUS = 0
		BEGIN 
			SELECT @mSampleID = ISNULL((SELECT TOP 1 a.RVSampleID FROM tbLabRequestValues AS a 
										INNER JOIN (SELECT DISTINCT ExamRequestID,SectionID,Specimen 
													FROM tbCoLabRequestExam) as b ON
											a.RVTestID = b.ExamRequestID AND a.RVSectionID =  b.SectionID
										WHERE a.RVRequestID = @mTmpRVRequestID AND 
											a.RVSectionID = @mTmpRVSectionID AND b.Specimen = @mTmpRVSpecimen),'')

			IF LEN(RTRIM(@mSampleID)) = 0 
				BEGIN
					EXEC sp_getRVSampleID_select @mTmpRVSectionID,@mRequestDate,@mSampleID OUTPUT	
					WHILE EXISTS (SELECT RVSampleID FROM tbLabRequestValues WHERE RVSampleID=@mSampleID)
						BEGIN
							SELECT @mSampleID = ''
							EXEC sp_getRVSampleID_select @mTmpRVSectionID,@mRequestDate,@mSampleID OUTPUT
						END
				END
					
			UPDATE tbLabRequestValues SET RVStatus = '1', RVSampleID = @mSampleID 
			WHERE RVRequestID = @mTmpRVRequestID AND RVTestID IN 
			(SELECT a.RVTestID FROM tbLabRequestValues AS a INNER JOIN 
			(SELECT DISTINCT ExamRequestID,SectionID,Specimen FROM tbCoLabRequestExam WHERE Specimen = @mTmpRVSpecimen) AS b ON 
			a.RVTestID = b.ExamRequestID and a.RVSectionID = b.SectionID where RVRequestID = @mTmpRVRequestID and RVSectionID = @mTmpRVSectionID) and RVSectionID = @mTmpRVSectionID
			
			FETCH NEXT FROM ReqToProcess_Curs INTO @mTmpRVRequestID,@mTmpRVSectionID,@mTmpRVSpecimen
		END
		
	IF LEN(ISNULL(@mTmpRVRequestID,'')) > 0
		BEGIN
			SELECT @mLogDescription =  'RequestID=' + RTRIM(@mRVRequestID)
			EXEC sp_SaveLog 'CHECKIN',@mRVRequestID,@mLogDescription,@mUserID
		
			DECLARE @mTempRVTestID AS VARCHAR(15)
			DECLARE	@mTempRVSectionID VARCHAR(15)
			DECLARE @mTempPriority VARCHAR(15)
			DECLARE ReqTestToProcess_Curs CURSOR 
			FOR (SELECT RVTestID,RVSectionID,RVSampleID,RVPriority 
					FROM tbLabRequestValues WHERE RVRequestID = @mRVRequestID)ORDER BY RVID
			
			OPEN ReqTestToProcess_Curs
			
			FETCH NEXT FROM ReqTestToProcess_Curs INTO @mTempRVTestID,@mTempRVSectionID,@mSampleID,@mTempPriority
			WHILE @@FETCH_STATUS = 0
				BEGIN
					EXEC sp_tbLabInstrumentRequest2_Insert @mTempRVTestID,@mTempRVSectionID,@mSampleID,@mUserID,@mTempPriority
					EXEC sp_RequestLog_Update 'CHECK-IN', @mSampleID,@mUserID					
					FETCH NEXT FROM ReqTestToProcess_Curs INTO @mTempRVTestID,@mTempRVSectionID,@mSampleID,@mTempPriority
				END
	
			CLOSE ReqTestToProcess_Curs
			DEALLOCATE ReqTestToProcess_Curs
			
			EXEC sp_SID2_update @mRVRequestID
			
		END
		
	CLOSE ReqToProcess_Curs
	DEALLOCATE ReqToProcess_Curs
	EXEC sp_NotifyValues_Insert @mRVRequestID
END
GO

/* ---------------------------------------------------------------- sp_CheckInBySmpl_update (original) */
ALTER PROCEDURE [dbo].[sp_CheckInBySmpl_update]
	(
		@mRVRequestID VARCHAR(15),	
		@mRVSectionID VARCHAR(15),
		@mSpecimen VARCHAR(20),
		@mRequestDate AS VARCHAR(10),
		@mUserID int
	)
AS
BEGIN

	SET NOCOUNT ON;

	DECLARE @mSampleID VARCHAR(11)
	
	DECLARE @mLogDescription AS VARCHAR(255)
	
	DECLARE @mDefaultReport AS VARCHAR(100)
	
	EXEC sp_getRVSampleID_select @mRVSectionID,@mRequestDate,@mSampleID OUTPUT
	
	WHILE EXISTS (SELECT RVSampleID FROM tbLabRequestValues WHERE RVSampleID=@mSampleID)
		BEGIN
			SELECT @mSampleID = ''
			EXEC sp_getRVSampleID_select @mRVSectionID,@mRequestDate,@mSampleID OUTPUT
		END 
	
	UPDATE tbLabRequestValues SET RVStatus = '1', RVSampleID = @mSampleID 
			WHERE RVRequestID = @mRVRequestID AND RVTestID IN 
			(SELECT a.RVTestID FROM tbLabRequestValues AS a INNER JOIN 
			(SELECT DISTINCT ExamRequestID,SectionID,Specimen FROM tbCoLabRequestExam 
			WHERE Specimen = @mSpecimen) AS b ON 
			a.RVTestID = b.ExamRequestID and a.RVSectionID = b.SectionID 
			WHERE RVRequestID = @mRVRequestID) and RVSectionID = @mRVSectionID
			
	SELECT @mLogDescription = 'Section=' + RTRIM(@mRVSectionID) + ' Specimen=' + RTRIM(@mSpecimen)
	EXEC sp_SaveLog 'CHECKIN',@mRVRequestID,@mLogDescription,@mUserID
	
	DECLARE @mTempRVTestID AS VARCHAR(15)
	DECLARE ReqTestToProcess_Curs CURSOR 
	FOR (SELECT RVTestID,RVSampleID 
			FROM tbLabRequestValues WHERE RVRequestID = @mRVRequestID AND LEN(RVSampleID) > 0
			AND RVSectionID = @mRVSectionID )ORDER BY RVID
	
	OPEN ReqTestToProcess_Curs
	
	FETCH NEXT FROM ReqTestToProcess_Curs INTO @mTempRVTestID,@mSampleID
	WHILE @@FETCH_STATUS = 0
		BEGIN
			EXEC sp_tbLabInstrumentRequest2_Insert @mTempRVTestID,@mRVSectionID,@mSampleID,@mUserID, ''
			FETCH NEXT FROM ReqTestToProcess_Curs INTO @mTempRVTestID,@mSampleID
		END

	CLOSE ReqTestToProcess_Curs
	DEALLOCATE ReqTestToProcess_Curs
	
	
	
	SET @mDefaultReport = ISNULL((SELECT TOP 1 b.RptTemplate FROM tbLabRequestValues AS a INNER JOIN 
			(SELECT DISTINCT ExamRequestID,SectionID,RptTemplate 
				FROM tbCoLabRequestExam) AS b ON a.RVTestID = b.ExamRequestID AND
				a.RVSectionID = b.SectionID
			WHERE RVSampleID = @mSampleID),'')
			
	EXEC sp_RequestLog_Update 'CHECK-IN', @mSampleID,@mUserID,'',''
	EXEC sp_RequestLog_Update 'SAVEREPORT',@mSampleID,@mUserID,'',@mDefaultReport
	
	SELECT 'SampleID' = @mSampleID
END
GO

/* ---------------------------------------------------------------- sp_tbLabRequestValues_insert (original) */

ALTER PROCEDURE [dbo].[sp_tbLabRequestValues_insert]
	(
		@mRVRequestID	VARCHAR(15),
		@mRVSectionID	VARCHAR(15),
		@mRVTestID	VARCHAR(15),
		@mRVStatus	VARCHAR(5),
		@mRVSampleID VARCHAR(25),
		@mUserID VARCHAR(5),
		@mRVPriority VARCHAR(15),
		@mRVPanelID VARCHAR(15)
	)
AS
BEGIN
	SET NOCOUNT ON;

    DECLARE @logDesc nchar(255)

	IF NOT EXISTS (SELECT * FROM tbLabRequestValues WHERE RVRequestID = @mRVRequestID AND
					RVSectionID = @mRVSectionID AND RVTestID = @mRVTestID)
	BEGIN
		INSERT INTO tbLabRequestValues(RVRequestID,RVSectionID,RVTestID,RVStatus,RVSampleID,RVPriority,RVPanelID)
		VALUES(@mRVRequestID,@mRVSectionID,
				@mRVTestID,@mRVStatus,@mRVSampleID,@mRVPriority,@mRVPanelID)
											
		SELECT @logDesc = 'RequestID=' + @mRVRequestID
						+ ',Section=' + @mRVSectionID 
						+ ',TestID=' + @mRVTestID
						+ ',Status=' + @mRVStatus
						+ ',SampleID=' + CASE WHEN LEN(@mRVSampleID) = 0 THEN 
											'NOTCHECKIN' ELSE @mRVSampleID END
		SET @logDesc = RTRIM(@logDesc)								
		EXEC sp_SaveLog 'NEWEXAM',@mRVRequestID,@logdesc,@mUserID
		
		IF LEN(ISNULL(@mRVSampleID,'')) > 0
			BEGIN
				EXEC sp_tbLabInstrumentRequest2_Insert @mRVTestID, @mRVSectionID,@mRVSampleID,@mUserID,@mRVPriority
			END
	END
END
GO

IF OBJECT_ID('dbo.sp_LabSampleLink_Build', 'P') IS NOT NULL DROP PROCEDURE dbo.sp_LabSampleLink_Build
GO
IF OBJECT_ID('dbo.vw_LabSampleLinkPairs', 'V') IS NOT NULL DROP VIEW dbo.vw_LabSampleLinkPairs
GO
/* Optional - removes the link history:
DROP TABLE dbo.tbLabSampleLinkLog
DROP TABLE dbo.tbLabSampleLink
DROP TABLE dbo.tbLabSectionLinkConfig
*/
