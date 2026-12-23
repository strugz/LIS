/* =====================================================================================
   SampleLink - 02 Additive changes to existing procedures
   -------------------------------------------------------------------------------------
   Run AFTER 01_SampleLink_NewObjects.sql.
   Every procedure below is the ORIGINAL text (generated from LIS Database Schema.sql),
   with CREATE changed to ALTER and one or more blocks marked

       -- [SampleLink] BEGIN ... -- [SampleLink] END

   inserted. Each block is guarded by vw_LabSampleLinkPairs, so for a sample number that is
   not linked (or when every tbLabSectionLinkConfig row is inactive) the procedure runs
   exactly the original statements.
   Rollback: 03_SampleLink_Rollback.sql restores every original procedure.
   IMPORTANT: compare each original with the live server first:
       EXEC sp_helptext 'sp_GetInstRequestInfo2'
   If the live text differs from the schema dump, regenerate from the live text.
   ===================================================================================== */

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

/* ---------------------------------------------------------------- sp_GetInstRequestInfo2 */
ALTER PROCEDURE [dbo].[sp_GetInstRequestInfo2]
	@HostID varchar(15),
	@SampleNumber varchar (25),
	@InstrumentID varchar(25)
AS
BEGIN
Declare @SampleType varchar(2)
set @SampleType = isnull((Select top 1 isnull(SampleType,'P') as mSampleType from tbLabInstrumentRequest2 where SampleNumber = @SampleNumber ),'P')
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF @SampleType = 'P' AND @SampleNumber <> 'ALL' AND EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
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

				union

				-- tests of the LINKED sample(s) that are routed to THIS host.
				-- SampleNumber is returned as the scanned number, because the plugins
				-- put field 1 into the order sent back to the analyzer.
				select distinct
				a.InstrumentID, a.HostID, @SampleNumber as SampleNumber, a.Rack,a.CassPos ,a.TestReq ,a.[Status],
				c.RequestDate , c.RequestBy ,c.RequestLocation,c.RequestWard ,c.RequestRoom ,c.RequestAge ,
				c.RequestPriority ,c.RequestPType ,c.RequestComment,c.RequestStatus,c.RequestPhysicianID,
				c.Reserve1, c.Reserve2 ,c.Reserve3 ,c.Reserve4 ,c.Reserve5 ,
				d.PID, d.PDISPLAYNAME,d.PGENDER , d.PDOB,d.PLNAME ,d.PFNAME , d.PMNAME,a.Specimen,
				a.Dilution,b.RVStatus,a.Specimen as 'SpecimenRun', a.Runcount,  a.SID2, isnull(e.PeriodRun,'0' ) as 'PeriodRun'
				from tbLabInstrumentRequest2 as a
				inner join dbo.vw_LabSampleLinkPairs as lk on lk.PartnerSampleNumber = a.SampleNumber and lk.SampleNumber = @SampleNumber
				left outer join tbLabRequestValues as b on a.SampleNumber   = b.RVSampleID
				left outer join tbLabRequestMaster as c on b.RVRequestID  = c.RequestID
				left outer join tbPatientData as d on c.RequestPID = d.PID
				left outer join tbCoLabExam e on a.ExamID = e.ExamID and a.InstrumentID = e.InstrumentID
				where a.HostID = @HostID
		RETURN
	END
-- [SampleLink] END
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

/* ---------------------------------------------------------------- sp_GetInstRequestValidate */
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

-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
DECLARE @slNoCount int, @slHas int, @slCheck nvarchar(max)
SET @slNoCount = @@OPTIONS & 512
SET @slHas = 0
IF EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs)
	BEGIN
		SET NOCOUNT ON
		BEGIN TRY
			SET @slCheck = N'select @h = count(*) from dbo.vw_LabSampleLinkPairs where SampleNumber in (' + @SampleNumber + N')'
			EXECUTE sp_executesql @slCheck, N'@h int output', @h = @slHas OUTPUT
		END TRY
		BEGIN CATCH
			SET @slHas = 0
		END CATCH
		IF @slNoCount = 0 SET NOCOUNT OFF
	END
IF @slHas > 0
	SET @sqlCommand = @sqlCommand +
	  ' union select distinct lk.SampleNumber, a.SID2, b.PeriodRun ' +
	  'from tbLabInstrumentRequest2 a ' +
	  'inner join dbo.vw_LabSampleLinkPairs lk on lk.PartnerSampleNumber = a.SampleNumber ' +
	  'left outer join tbcolabexam b on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID ' +
	  'where a.HostID = ' + @HostID + ' and a.[status] in (0,1,2,4) and lk.SampleNumber in (' + @SampleNumber + ')'
-- [SampleLink] END
EXECUTE sp_executesql @sqlCommand;
END
GO

/* ---------------------------------------------------------------- sp_SetInstRequestInfo4 */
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
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF @SampleNumber <> 'ALL' AND EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	BEGIN
		BEGIN TRY
			-- linked sample rows on THIS host only (never another analyzer's rows)
			Update a
			set a.[Status] = @mStatus, a.Rack = @Rack , a.CassPos  = @CPoss
			from tbLabInstrumentRequest2 a left outer join tbCoLabExam b
			on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID
			inner join dbo.vw_LabSampleLinkPairs lk on lk.PartnerSampleNumber = a.SampleNumber and lk.SampleNumber = @SampleNumber
			where isnull(b.PeriodRun,'0') = @mPeriodRun and a.HostID = @HostID and a.[Status] in ('0','1','2')

			-- "sent to analyzer" for the linked section, same rule as sp_RequestValues_Update status 2
			IF @mStatus = '2'
				Update rv set rv.RVStatus = '2'
				from tbLabRequestValues rv
				where rv.RVStatus in ('0','1','2','3')
				and rv.RVSampleID in (select distinct a.SampleNumber from tbLabInstrumentRequest2 a
					inner join dbo.vw_LabSampleLinkPairs lk on lk.PartnerSampleNumber = a.SampleNumber and lk.SampleNumber = @SampleNumber
					where a.HostID = @HostID)

			-- The app calls the unchanged sp_RequestValues_Update with the SCANNED number just before
			-- this proc, which sets the scanned section to 2 even when only the partner's tests were sent.
			-- When the scanned sample has no tests on this host, put back "has result" (3) if that
			-- section already has results from one of its own hosts (same rule as sp_RequestValuesInst_Update).
			IF @mStatus = '2'
				AND NOT EXISTS (SELECT 1 FROM tbLabInstrumentRequest2 WHERE SampleNumber = @SampleNumber AND HostID = @HostID)
				Update tbLabRequestValues set RVStatus = '3'
				where RVSampleID = @SampleNumber and RVStatus = '2'
				and exists (select 1 from tbLabInstrumentResults2 r
							where (r.SampleNumber = @SampleNumber
								   or r.SampleNumber in (select PartnerSampleNumber from dbo.vw_LabSampleLinkPairs where SampleNumber = @SampleNumber))
							and r.HostID in (select a.HostID from tbLabInstrumentRequest2 a where a.SampleNumber = @SampleNumber))

			INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, HostID, Detail)
			VALUES ('sp_SetInstRequestInfo4', @SampleNumber, @HostID, 'Linked rows set to status ' + @mStatus)
		END TRY
		BEGIN CATCH
			-- a doomed transaction (deadlock / XACT_ABORT) must reach the caller, like the original would
			IF XACT_STATE() = -1
				BEGIN
					DECLARE @slErr nvarchar(2048)
					SET @slErr = ERROR_MESSAGE()
					RAISERROR('%s', 16, 1, @slErr)
					RETURN
				END
			BEGIN TRY
				INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, HostID, Detail)
				VALUES ('sp_SetInstRequestInfo4 ERROR', @SampleNumber, @HostID, LEFT(ERROR_MESSAGE(), 1000))
			END TRY
			BEGIN CATCH
			END CATCH
		END CATCH
	END
-- [SampleLink] END
END
GO

/* ---------------------------------------------------------------- sp_SetInstRequestInfo5 */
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
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	BEGIN
		BEGIN TRY
			Update a
			set a.[Status] = @mStatus
			from tbLabInstrumentRequest2 a left outer join tbCoLabExam b
			on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID
			inner join dbo.vw_LabSampleLinkPairs lk on lk.PartnerSampleNumber = a.SampleNumber and lk.SampleNumber = @SampleNumber
			where b.PeriodRun = @mPeriodRun and a.HostID = @HostID and a.Status in ('0','1','2','3','4') and a.TestReq  = @TestReq
		END TRY
		BEGIN CATCH
			-- a doomed transaction (deadlock / XACT_ABORT) must reach the caller, like the original would
			IF XACT_STATE() = -1
				BEGIN
					DECLARE @slErr nvarchar(2048)
					SET @slErr = ERROR_MESSAGE()
					RAISERROR('%s', 16, 1, @slErr)
					RETURN
				END
			BEGIN TRY
				INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, HostID, Detail)
				VALUES ('sp_SetInstRequestInfo5 ERROR', @SampleNumber, @HostID, LEFT(ERROR_MESSAGE(), 1000))
			END TRY
			BEGIN CATCH
			END CATCH
		END CATCH
	END
-- [SampleLink] END
END
GO

/* ---------------------------------------------------------------- sp_InstrumentRequestStatus_Update3 */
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
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	BEGIN
		BEGIN TRY
			-- run count of the linked sample's test on THIS host
			Update a
			set a.Runcount = Runcount +1
			from tbLabInstrumentRequest2 a left outer join tbCoLabExam b
			on a.InstrumentID = b.InstrumentID and a.ExamID = b.ExamID
			inner join dbo.vw_LabSampleLinkPairs lk on lk.PartnerSampleNumber = a.SampleNumber and lk.SampleNumber = @SampleNumber
			where b.PeriodRun = @mPeriodRun and a.HostID = @HostID and a.Status in ('0','1','2','3') and a.TestReq  = @TestReq

			-- "has analyzer result" (3) per exam: the section (scanned OR partner) that requested THIS
			-- test on THIS host. Works when one analyzer runs both sections, because the test decides.
			Update rv set rv.RVStatus = '3'
			from tbLabRequestValues rv
			where rv.RVStatus in ('1','2')
			and rv.RVSampleID in (select distinct a.SampleNumber from tbLabInstrumentRequest2 a
				where a.HostID = @HostID and a.TestReq = @TestReq
				and (a.SampleNumber = @SampleNumber
					 or a.SampleNumber in (select lk.PartnerSampleNumber from dbo.vw_LabSampleLinkPairs lk where lk.SampleNumber = @SampleNumber)))
		END TRY
		BEGIN CATCH
			-- a doomed transaction (deadlock / XACT_ABORT) must reach the caller, like the original would
			IF XACT_STATE() = -1
				BEGIN
					DECLARE @slErr nvarchar(2048)
					SET @slErr = ERROR_MESSAGE()
					RAISERROR('%s', 16, 1, @slErr)
					RETURN
				END
			BEGIN TRY
				INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, HostID, Detail)
				VALUES ('sp_InstrumentRequestStatus_Update3 ERROR', @SampleNumber, @HostID, LEFT(ERROR_MESSAGE(), 1000))
			END TRY
			BEGIN CATCH
			END CATCH
		END CATCH
	END
-- [SampleLink] END

END
GO

/* ---------------------------------------------------------------- sp_RequestValuesInst_Update */
ALTER PROCEDURE [dbo].[sp_RequestValuesInst_Update]
	(
		@SampleID varchar(50)
	)
AS
BEGIN
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleID)
	BEGIN
		select Distinct RVStatus from  tbLabRequestValues where RVSampleID = @SampleID and RVStatus in('1','2')
		-- Only when the result's host runs THIS sample's tests and NOT the partner's (separate analyzers).
		-- When one analyzer runs both sections, the result header alone cannot say which section it is
		-- for, so sp_InstrumentRequestStatus_Update3 sets "has result" per exam instead.
		IF EXISTS (SELECT 1 FROM tbLabInstrumentResults2 r
					WHERE r.SampleNumber = @SampleID
					AND EXISTS (SELECT 1 FROM tbLabInstrumentRequest2 a
								WHERE a.SampleNumber = @SampleID AND a.HostID = r.HostID)
					AND NOT EXISTS (SELECT 1 FROM tbLabInstrumentRequest2 p
									INNER JOIN dbo.vw_LabSampleLinkPairs lk ON lk.PartnerSampleNumber = p.SampleNumber AND lk.SampleNumber = @SampleID
									WHERE p.HostID = r.HostID))
			Update tbLabRequestValues set RVStatus ='3'  where RVSampleID = @SampleID and RVStatus in('1','2')
		RETURN
	END
-- [SampleLink] END
	select Distinct RVStatus from  tbLabRequestValues where (RVSampleID = @SampleID or RVSampleID = (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )) and RVStatus in('1','2')
	if @@ROWCOUNT > 0
		Begin
			Update tbLabRequestValues set RVStatus ='3'  where RVSampleID = @SampleID or RVSampleID = (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID );
		end
END
GO

/* ---------------------------------------------------------------- sp_InstrumentResults_Select */
ALTER PROCEDURE [dbo].[sp_InstrumentResults_Select]
	@SampleNumber as varchar(30)
AS
BEGIN
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	BEGIN
	SELECT distinct '                              0' as ' ','' as [Run Date], '' as [Machine ID], iMaster.ResultDate, iMaster.HostID + '(' + ltrim(rtrim(isnull(iMaster.RackNum,'0'))) + '-' + ltrim(rtrim(isnull(iMaster.CassNum,'0'))) + ')' as [tHostid] , iDetails.ExamName,iDetails.Result,iDetails.Used, iDetails.SortNum, '',iDetails.PeriodRun 
	from tbLabInstrumentResults2 as iMaster
	left outer join tbLabInstrumentRValues2 as iDetails on iMaster.ResultID = iDetails.ResultID
	where
	(iMaster.SampleNumber = @SampleNumber
	 or iMaster.SampleNumber in (select  SID2  from tbLabInstrumentRequest2 where SampleNumber  = @SampleNumber )
	 or iMaster.SampleNumber in (select PartnerSampleNumber from dbo.vw_LabSampleLinkPairs where SampleNumber = @SampleNumber))
	and exists (select 1 from tbLabInstrumentRequest2 rq
				where rq.SampleNumber = @SampleNumber
				and rq.HostID = iMaster.HostID
				and (not exists (select 1 from tbLabInstrumentRequest2 rp
								 inner join dbo.vw_LabSampleLinkPairs lp on lp.PartnerSampleNumber = rp.SampleNumber and lp.SampleNumber = @SampleNumber
								 where rp.HostID = iMaster.HostID)
					 or exists (select 1 from tbCoLabExam ex
								where ex.InstrumentID = rq.InstrumentID and ex.ExamID = rq.ExamID
								and charindex('<' + iDetails.ExamName + '>', dbo.fx_GetInstExamCode(ex.InstExamName)) > 0)
					 or (iMaster.SampleNumber = @SampleNumber and not exists (select 1 from tbLabInstrumentRequest2 rp2
								inner join dbo.vw_LabSampleLinkPairs lp2 on lp2.PartnerSampleNumber = rp2.SampleNumber and lp2.SampleNumber = @SampleNumber
								inner join tbCoLabExam ex2 on ex2.InstrumentID = rp2.InstrumentID and ex2.ExamID = rp2.ExamID
								where rp2.HostID = iMaster.HostID
								and charindex('<' + iDetails.ExamName + '>', dbo.fx_GetInstExamCode(ex2.InstExamName)) > 0))))
	order by tHostid ,iMaster.ResultDate desc, iDetails.SortNum
	RETURN
	END
-- [SampleLink] END
	SELECT distinct '                              0' as ' ','' as [Run Date], '' as [Machine ID], iMaster.ResultDate, iMaster.HostID + '(' + ltrim(rtrim(isnull(iMaster.RackNum,'0'))) + '-' + ltrim(rtrim(isnull(iMaster.CassNum,'0'))) + ')' as [tHostid] , iDetails.ExamName,iDetails.Result,iDetails.Used, iDetails.SortNum, '',iDetails.PeriodRun 
	from tbLabInstrumentResults2 as iMaster
	left outer join tbLabInstrumentRValues2 as iDetails on /*iMaster.SampleNumber = iDetails.SampleNumber and iMaster.ResultDate = iDetails.ResultDate*/ iMaster.ResultID = iDetails.ResultID 
	where 
	iMaster.SampleNumber = @SampleNumber or 
	iMaster.SampleNumber in (select  SID2  from tbLabInstrumentRequest2 where SampleNumber  = @SampleNumber )
	order by tHostid ,iMaster.ResultDate desc, iDetails.SortNum 
END
GO

/* ---------------------------------------------------------------- sp_InstResult2Used_Update2 */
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
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF @Trans = '1' AND EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	BEGIN
		-- reset only THIS section's analyzer results (stored under its own or the partner number)
		Update det set det.Used = 0
		from tbLabInstrumentResults2 as mas
		inner join tbLabInstrumentRValues2 as det on mas.SampleNumber = det.SampleNumber and mas.ResultID = det.ResultID
		where (mas.SampleNumber = @SampleNumber
			   or mas.SampleNumber in (select PartnerSampleNumber from dbo.vw_LabSampleLinkPairs where SampleNumber = @SampleNumber))
		and exists (select 1 from tbLabInstrumentRequest2 rq
				where rq.SampleNumber = @SampleNumber
				and rq.HostID = mas.HostID
				and (not exists (select 1 from tbLabInstrumentRequest2 rp
								 inner join dbo.vw_LabSampleLinkPairs lp on lp.PartnerSampleNumber = rp.SampleNumber and lp.SampleNumber = @SampleNumber
								 where rp.HostID = mas.HostID)
					 or exists (select 1 from tbCoLabExam ex
								where ex.InstrumentID = rq.InstrumentID and ex.ExamID = rq.ExamID
								and charindex('<' + det.ExamName + '>', dbo.fx_GetInstExamCode(ex.InstExamName)) > 0)
					 or (mas.SampleNumber = @SampleNumber and not exists (select 1 from tbLabInstrumentRequest2 rp2
								inner join dbo.vw_LabSampleLinkPairs lp2 on lp2.PartnerSampleNumber = rp2.SampleNumber and lp2.SampleNumber = @SampleNumber
								inner join tbCoLabExam ex2 on ex2.InstrumentID = rp2.InstrumentID and ex2.ExamID = rp2.ExamID
								where rp2.HostID = mas.HostID
								and charindex('<' + det.ExamName + '>', dbo.fx_GetInstExamCode(ex2.InstExamName)) > 0))))
		RETURN
	END
-- [SampleLink] END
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
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF @Trans = '2' AND EXISTS (SELECT 1 FROM dbo.vw_LabSampleLinkPairs WHERE SampleNumber = @SampleNumber)
	Update det
	set det.Used = 1
	from
		tbLabInstrumentResults2 as mas
		left outer join
		tbLabInstrumentRValues2 as det on mas.SampleNumber =det.SampleNumber and mas.ResultID = det.ResultID
	where
	mas.SampleNumber in (select PartnerSampleNumber from dbo.vw_LabSampleLinkPairs where SampleNumber = @SampleNumber)
	and det.ResultDate = @Resultdate  and det.ExamName = @ExamName and mas.HostID = @HostID and det.PeriodRun = @PeriodRun
	and exists (select 1 from tbLabInstrumentRequest2 rq
				where rq.SampleNumber = @SampleNumber
				and rq.HostID = mas.HostID
				and (not exists (select 1 from tbLabInstrumentRequest2 rp
								 inner join dbo.vw_LabSampleLinkPairs lp on lp.PartnerSampleNumber = rp.SampleNumber and lp.SampleNumber = @SampleNumber
								 where rp.HostID = mas.HostID)
					 or exists (select 1 from tbCoLabExam ex
								where ex.InstrumentID = rq.InstrumentID and ex.ExamID = rq.ExamID
								and charindex('<' + det.ExamName + '>', dbo.fx_GetInstExamCode(ex.InstExamName)) > 0)
					 or (mas.SampleNumber = @SampleNumber and not exists (select 1 from tbLabInstrumentRequest2 rp2
								inner join dbo.vw_LabSampleLinkPairs lp2 on lp2.PartnerSampleNumber = rp2.SampleNumber and lp2.SampleNumber = @SampleNumber
								inner join tbCoLabExam ex2 on ex2.InstrumentID = rp2.InstrumentID and ex2.ExamID = rp2.ExamID
								where rp2.HostID = mas.HostID
								and charindex('<' + det.ExamName + '>', dbo.fx_GetInstExamCode(ex2.InstExamName)) > 0))))
-- [SampleLink] END
end
GO

/* ---------------------------------------------------------------- sp_GetInstRequestRerun */
ALTER PROCEDURE [dbo].[sp_GetInstRequestRerun] 
	@InstrumentID varchar(25),
	@HostID varchar(15)
AS
BEGIN
-- [SampleLink] BEGIN additive block - only runs when the sample is linked (see vw_LabSampleLinkPairs)
IF EXISTS (SELECT 1 FROM tbLabInstrumentRequest2 a
			INNER JOIN dbo.vw_LabSampleLinkPairs lk ON lk.SampleNumber = a.SampleNumber
			WHERE a.[Status] = '4' AND a.InstrumentID = @InstrumentID AND a.HostID = @HostID)
	BEGIN
	SELECT distinct cast(isnull(kn.KnownAs, a.SampleNumber) as varchar(20)) as SampleNumber  from tbLabInstrumentRequest2 as a
	left outer join tbLabRequestValues as b on a.SampleNumber = b.RVSampleID
	left outer join tbLabRequestMaster as c on b.RVRequestID = c.RequestID
	outer apply (select top 1 r.SampleNumber as KnownAs from tbLabInstrumentResults2 r
				 where r.HostID = @HostID
				 and r.SampleNumber in (select lk.PartnerSampleNumber from dbo.vw_LabSampleLinkPairs lk where lk.SampleNumber = a.SampleNumber)
				 order by r.ResultDate desc) as kn
	where a.[Status] = '4' and a.InstrumentID = @InstrumentID and a.HostID = @HostID and datediff(Hour, c.RequestDate ,getdate()) <= 24
	RETURN
	END
-- [SampleLink] END
	SELECT distinct SampleNumber  from tbLabInstrumentRequest2 as a 
	left outer join tbLabRequestValues as b on a.SampleNumber = b.RVSampleID 
	left outer join tbLabRequestMaster as c on b.RVRequestID = c.RequestID 
	where [Status] = '4' and InstrumentID = @InstrumentID and HostID = @HostID and datediff(Hour, c.RequestDate ,getdate()) <= 24
END
GO

/* ---------------------------------------------------------------- sp_CheckInByReq_update */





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
			-- [SampleLink] build the Chemistry/Immunology link (does nothing unless a section pair is active)
			EXEC dbo.sp_LabSampleLink_Build @mRVRequestID
			
		END
		
	CLOSE ReqToProcess_Curs
	DEALLOCATE ReqToProcess_Curs
	EXEC sp_NotifyValues_Insert @mRVRequestID
END
GO

/* ---------------------------------------------------------------- sp_CheckInBySmpl_update */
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
	
	-- [SampleLink] build the Chemistry/Immunology link (does nothing unless a section pair is active)
	EXEC dbo.sp_LabSampleLink_Build @mRVRequestID
	SELECT 'SampleID' = @mSampleID
END
GO

/* ---------------------------------------------------------------- sp_tbLabRequestValues_insert */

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
				-- [SampleLink] build the Chemistry/Immunology link (does nothing unless a section pair is active)
				EXEC dbo.sp_LabSampleLink_Build @mRVRequestID
			END
	END
END
GO
