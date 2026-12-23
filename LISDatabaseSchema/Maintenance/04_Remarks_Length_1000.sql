/* =====================================================================
   04_Remarks_Length_1000.sql   (2026-12-11)
   Result remarks longer than 255 characters are cut off / rejected.
   Cause: tbLabRequestLog.Remarks and tbLabRequestLogSupplementary.Remarks
   are varchar(255), and both save procs declare @Remarks varchar(255).
   Path: Results Entry (frmResultEntry2) -> sp_RequestValues_Update
         -> sp_RequestLog_Update (SAVE / VERIFY / UNAPPROVE).

   Target : the LIS database (LABCLMMRH / client DB). Pick it in SSMS first.
   Server : SQL Server 2012 (no CREATE OR ALTER; ALTER PROCEDURE used).
   Before : take a backup (see 03a_Backup_Before_Changes.sql) and script out
            the current sp_RequestLog_Update and sp_RequestValues_Update.
   Impact : widening varchar(255) -> varchar(1000) on a NULL column is a
            metadata-only change (no table rewrite). Procs are recompiled.
            No VB6 change needed: txtRemarks is a RichTextBox with no limit
            and the text is passed in the EXEC string.
   Change only: the length 255 -> 1000 on @Remarks and the two columns.
   The proc bodies below are the current ones, unchanged otherwise.
   ===================================================================== */

SET NOCOUNT ON;
GO

/* 1. Check current sizes (expect 255 / 255). Stop if they differ. */
SELECT t.name AS TableName, c.name AS ColumnName, ty.name AS TypeName, c.max_length, c.is_nullable
FROM sys.columns c
JOIN sys.tables t  ON t.object_id = c.object_id
JOIN sys.types  ty ON ty.user_type_id = c.user_type_id
WHERE t.name IN ('tbLabRequestLog','tbLabRequestLogSupplementary') AND c.name = 'Remarks';
GO

/* 2. Widen the columns. */
ALTER TABLE dbo.tbLabRequestLog              ALTER COLUMN Remarks varchar(1000) NULL;
GO
ALTER TABLE dbo.tbLabRequestLogSupplementary ALTER COLUMN Remarks varchar(1000) NULL;
GO

/* 3. Procs: @Remarks varchar(255) -> varchar(1000). */
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
ALTER PROCEDURE [dbo].[sp_RequestLog_Update]
	@Trans varchar(20),
	@SampleID varchar(30),
	@User varchar(20),
	@Pathologist varchar(150)='',
	@Remarks as varchar(1000)='',
	@Supplementary as varchar(10)='0'
AS
Declare @mTrans varchar(20) = ''
Declare @mLocation varchar(50) = ''
BEGIN
	if @Trans = 'CHECK-IN'
		Begin		
			set @mTrans = 'BARCODED'
			set @mLocation = 'SPECIMEN SORTING'
			if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
				begin
					Update tbLabRequestLog set Checkindate = getdate(), checkinuser = @User where SampleID = @SampleID 				
				end
			else 
				begin
					Insert Into tbLabRequestLog(SampleID, CheckinDate, CheckINUser)
					Values(@SampleID,getdate(), @User )				
				end
		End
	else if @Trans = 'SAVE'
		Begin
			set @mTrans = ''
			set @mLocation = ''
			if @Supplementary = '0'
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLog set SaveDate = getdate(), SaveUser = @User, Pathologist = @Pathologist, Remarks = @Remarks    where SampleID = @SampleID
						end
				end
			else
				begin
					if Exists(Select SampleID from tbLabRequestLogSupplementary where sampleid = @SampleID and Supplementary = @supplementary)
						begin
							Update tbLabRequestLogSupplementary 
								set SaveDate = getdate(), 
								SaveUser = @User, 
								Pathologist = @Pathologist, 
								Remarks = @Remarks    
							where SampleID = @SampleID  and Supplementary = @supplementary
						end
					else
						begin
							Insert Into tbLabRequestLogSupplementary(SampleID, SaveDate, SaveUser, Pathologist, Remarks, Supplementary)
							Values(@SampleID,getdate(), @User, @Pathologist , @Remarks , @Supplementary )		
						end
				end
		End
	else if @Trans = 'VERIFY'
		Begin
			set @mTrans = 'APPROVED'
			set @mLocation = 'VALIDATION'
			if @Supplementary = '0' 
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLog set VerifyDate = getdate(), VerifyUser = @User, Pathologist = @Pathologist, Remarks = @Remarks      where SampleID = @SampleID
							
							Insert Into tbPatientDataForms([SampleID],[ReportName],[SectionCode],[ReportVersion],[ReportID]) 
							SELECT distinct a.RVSampleID, b.RptTemplate, c.SECTIONCODE, d.ReportVersion, d.ReportID from tbLabRequestValues a 
							left outer join tbCoLabRequestExam  b on b.ExamRequestID = a.RVTestID and b.SectionID = a.RVSectionID  
							left outer join tbLabSection c on c.SECTIONID = b.SectionID 
							left outer join
							(	Select distinct a.ReportID, a.ReportSection, c.SECTIONNAME  , a.ReportName, a.ReportDescription, b.RVersion as [ReportVersion]
								from tblabreports a
								inner join (Select ReportName, max(cast(ReportVersion AS int)) as RVersion from tblabReports group by ReportName) as b on b.RVersion = a.ReportVersion and b.ReportName = a.ReportName
								left outer join tbLabSection c on c.SECTIONCODE = a.ReportSection) d  on d.ReportSection = c.SECTIONCODE and d.ReportName =b.RptTemplate 	
							left outer join tbPatientDataForms e on e.sampleID = a.RVSampleID and e.ReportName = b.RptTemplate and e.SectionCode = c.SECTIONCODE
							where isnull(d.ReportVersion,'') <> '' and isnull(e.ReportVersion,'') = '' and a.RVSampleID = @SampleID 							
						end
				end
			else
				begin
					if Exists(Select SampleID from tbLabRequestLogSupplementary where sampleid = @SampleID and Supplementary = @supplementary)
						begin
							Update tbLabRequestLogSupplementary 
								set VerifyDate = getdate(), 
								VerifyUser = @User, 
								Pathologist = @Pathologist, 
								Remarks = @Remarks    
							where SampleID = @SampleID  and Supplementary = @supplementary
						end
					else
						begin
							Insert Into tbLabRequestLogSupplementary(SampleID, VerifyDate, VerifyUser, Pathologist, Remarks, Supplementary)
							Values(@SampleID,getdate(), @User, @Pathologist , @Remarks , @Supplementary )		
						end
				end
		End
	else if @Trans = 'PROCESS'
		Begin
			set @mTrans = 'SPECIMEN LOADED'
			set @mLocation = 'INSTRUMENT'
			if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
				Update tbLabRequestLog set ProcessDate = getdate(), ProcessUser = @User  where SampleID = @SampleID
		End
	else if @Trans = 'RELEASE'
		Begin
			set @mTrans = 'RELEASED'
			set @mLocation = 'VALIDATION'			
			if @Supplementary = '0' 
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLog set ReleaseDate = getdate(), ReleasingUser  = @User where SampleID = @SampleID
						end
				end
			
		End
	else if @Trans = 'UNAPPROVE'
		Begin
			set @mTrans = 'UNAPPROVED'
			set @mLocation = 'REVIEW'
			if @Supplementary = '0'
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLog set Unapprovedate = getdate(), UnapproveUser = @User, 
							PrintDate= null,PrintUser = null, VerifyDate=null,VerifyUser =null, Pathologist = @Pathologist, Remarks = @Remarks 
							where SampleID = @SampleID
							
							update tbLabRequestValues set RVReleaseStatus = '0' where RVSampleID = @SampleID 
							
							delete tbPatientDataForms where SampleID = @SampleID 
						end
				end
			else
				begin
					if Exists(Select SampleID from tbLabRequestLogSupplementary where sampleid = @SampleID  and Supplementary = @Supplementary)
						begin
							Update tbLabRequestLogSupplementary set Unapprovedate = getdate(), UnapproveUser = @User, 
							PrintDate= null,PrintUser = null, VerifyDate=null,VerifyUser =null, Pathologist = @Pathologist
							where SampleID = @SampleID and Supplementary = @Supplementary 			
						end
				end
		End
	else if @Trans = 'SAVEREPORT'
		Begin
			if @Supplementary = '0'
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLog set DefaultReport = @Remarks    where SampleID = @SampleID
						end
				end
			else
				begin
					if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
						begin
							Update tbLabRequestLogSupplementary  set DefaultReport = @Remarks    where SampleID = @SampleID and Supplementary = @Supplementary 
						end				
				end
		End
	else if @Trans = 'PRINT'
		Begin
			set @mTrans = 'PRINT REPORT'
			set @mLocation = 'PRINT LOG'
			if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
				Update tbLabRequestLog set PrintDate = getdate(), PrintUser = @User where SampleID = @SampleID
		End		
	else if @Trans = 'SAVENV'
		Begin
			if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
				Update tbLabRequestLog set NormalRange = @User where SampleID = @SampleID
		End			
	else if @Trans = 'CANCEL'
		Begin
			set @mTrans = 'CANCELLED'
			set @mLocation = 'SPECIMEN SORTING'
			if Exists(Select SampleID from tbLabRequestLog where sampleid = @SampleID )
				Update tbLabRequestLog set CancelDate = getdate(), CancelUser = @User, CancelRemarks = @Remarks ,
				PrintDate= null,PrintUser = null, VerifyDate=null,VerifyUser =null
				where SampleID = @SampleID
		End

	if @mTrans <> ''
	begin
		if @mTrans = 'BARCODED'
			begin
				select top 1 * from tbLabSpecimenLog where SampleID = @SampleID and Trans = @mTrans and Location = @mLocation and Supplementary = @Supplementary   
				if @@ROWCOUNT =0 
					begin
						INSERT INTO tbLabSpecimenLog (SampleID,Trans,TransDate,Location,UserID,PeriodRun,Supplementary)
						values (@SampleID,@mTrans ,getdate(),@mLocation,@User,'0',@Supplementary );			
					end
			end
		else if @mTrans = 'CANCELLED'
			begin
				INSERT INTO tbLabSpecimenLog (SampleID,Trans,TransDate,Location,UserID,PeriodRun,Supplementary,Remarks )
				values (@SampleID,@mTrans ,getdate(),@mLocation,@User,'0',@Supplementary, left(@Remarks,50)  );			
			end
		else
			begin
				INSERT INTO tbLabSpecimenLog (SampleID,Trans,TransDate,Location,UserID,PeriodRun,Supplementary)
				values (@SampleID,@mTrans ,getdate(),@mLocation,@User,'0',@Supplementary );			
			end
	end
END




GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
ALTER PROCEDURE [dbo].[sp_RequestValues_Update]
	(
		@SampleID varchar(50),
		@Status as varchar(10),
		@User as varchar(10),
		@Pathologist as varchar(150),
		@Remarks as varchar(1000),
		@Supplementary as varchar(10) = '0',
		@ReleaseStatus as varchar(1) = '0'
	)
AS
BEGIN
	if @Supplementary = '0' and @Status in ('0','1','2','3')
		begin
			if @Status = '2'
				begin
					IF EXISTS (SELECT top 1 SampleNumber  FROM tbLabInstrumentRequest2 WHERE SampleNumber = @SampleID )
						begin
							Update tbLabRequestValues set RVStatus =@Status  
							where (RVSampleID = @SampleID or  RVSampleID in (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )) and RVStatus in ('0','1','2','3');
						end
					else
						begin 
							set @Status = '0'
						end
				end
			else
				begin
					Update tbLabRequestValues set RVStatus =@Status  
					where RVSampleID = @SampleID or  RVSampleID in (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID ) and RVStatus in ('0','1','2','3');
				end
		end
	else if @Supplementary = '0' and @Status in ('4','5','6','7')
		begin
			Update tbLabRequestValues set RVStatus =@Status  
			where RVSampleID = @SampleID or RVSampleID in (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )
			if @Status = '5'
			begin
				Update tbLabRequestValues set RVReleaseStatus = @ReleaseStatus  
				where RVSampleID = @SampleID or RVSampleID in (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )
			end
		end
	if @Status = '4'
		begin
			exec sp_RequestLog_Update 'SAVE', @sampleid, @User,@Pathologist, @Remarks, @Supplementary  
			if @Supplementary ='0'
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Saved Result' ,@User ;
				end
			else
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Saved Initial Result',@User ;
				end
		end
	else if  @Status = '5'
		begin
			exec sp_RequestLog_Update 'VERIFY', @sampleid, @User,@Pathologist, @Remarks,@Supplementary 
			if @Supplementary ='0'
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Approved Result' ,@User ;
				end
			else
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Approved Initial Result' ,@User ;
				end
		end
	else if  @Status = '2'
		begin
			exec sp_RequestLog_Update 'PROCESS', @sampleid, @User, '',''	
			exec sp_SaveLog 'RESUPD',@SampleID,'On Going Test' ,@User;
		end
	else if  @Status = '6'
		begin
			exec sp_RequestLog_Update 'UNAPPROVE', @sampleid, @User, @Pathologist,@Remarks,@Supplementary 
			/*if @Supplementary = '0'
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Unapproved Result' ,@User;
				end
			else
				begin
					exec sp_SaveLog 'RESUPD',@SampleID,'Unapproved Initial Result' ,@User;
				end*/
		end
	else if  @Status = '7'
		begin
			exec sp_RequestLog_Update 'CANCEL', @sampleid, @User, '',@Remarks 
			exec sp_SaveLog 'SPCMN_CANCEL',@SampleID,'Cancelled Specimen' ,@User;
			Update tbLabInstrumentRequest2 set [Status] = @Status  where SampleNumber = @SampleID 
		end
	else if  @Status = '8'
		begin
			Update tbLabRequestValues set RVReleaseStatus = @ReleaseStatus  
			where RVSampleID = @SampleID or RVSampleID in (select distinct top 1 SampleNumber  from tbLabInstrumentRequest2 where SID2 = @SampleID )

			exec sp_RequestLog_Update 'RELEASE', @sampleid, @User, '',@Remarks 
			exec sp_SaveLog 'RESUPD',@SampleID,'Released Result' ,@User;
		end
	
	UPDATE tbLabNotificationValues SET REQUESTSTATUS = @STATUS 
	WHERE SAMPLEID = @SAMPLEID 
END







GO

/* 4. Check: both should show 1000. */
SELECT OBJECT_NAME(p.object_id) AS ProcName, p.name AS ParamName, p.max_length
FROM sys.parameters p
WHERE p.name = '@Remarks'
  AND p.object_id IN (OBJECT_ID('dbo.sp_RequestLog_Update'), OBJECT_ID('dbo.sp_RequestValues_Update'));
GO

/* Rollback: re-run the scripted-out old procs (step "Before").
   Leave the columns at 1000; narrowing back fails once longer remarks exist. */
