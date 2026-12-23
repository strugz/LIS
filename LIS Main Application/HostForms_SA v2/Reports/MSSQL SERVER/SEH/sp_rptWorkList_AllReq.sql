/****** Object:  StoredProcedure [dbo].[sp_rptWorkList_AllReq]    Script Date: 02/26/2016 16:51:20 ******/
IF  EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'[dbo].[sp_rptWorkList_AllReq]') AND type in (N'P', N'PC'))
DROP PROCEDURE [dbo].[sp_rptWorkList_AllReq]
GO


/****** Object:  StoredProcedure [dbo].[sp_rptWorkList_AllReq]    Script Date: 02/26/2016 16:51:20 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO







CREATE PROCEDURE [dbo].[sp_rptWorkList_AllReq]
	(
		@mStartDate VARCHAR(50),
		@mEndDate VARCHAR(50)
	)
AS
BEGIN

	SET NOCOUNT ON;
	
	DECLARE @RequestID AS BIGINT
	DECLARE @RequestIDTemp AS BIGINT
	DECLARE @SampleID AS VARCHAR(11)
	DECLARE @SampleIDTemp AS VARCHAR(11)
	DECLARE @SectionID AS VARCHAR(15)
	DECLARE @SectionIDTemp AS VARCHAR(15)
	DECLARE @TestRequested AS VARCHAR(255)
	DECLARE @TestRequestedTemp AS VARCHAR(255)
	DECLARE @RequestDateTemp AS DATETIME 
	DECLARE @RequestDate AS DATETIME

	DECLARE @TempTable TABLE (
			mRequestID  BIGINT,
			mSampleID VARCHAR(11), 
			mSectionID VARCHAR(15),
			mRequestDate DATETIME,
			mTestRequested VARCHAR(255) 
			)

	SELECT @mStartDate =  CONVERT(DATETIME, @mStartDate)
	SELECT @mEndDate = CONVERT(DATETIME, @mEndDate)
			
	DECLARE Test_Cursor CURSOR FOR  
	 (SELECT tbLabRequestMaster.RequestID,tbLabRequestValues.RVSampleID,tbLabRequestValues.RVSectionID,
		tbLabRequestLog.VerifyDate,tbCoLabRequestExam.ExamRequestName 
		FROM tbLabRequestMaster INNER JOIN tbLabRequestValues ON tbLabRequestMaster.RequestID = tbLabRequestValues.RVRequestID 
			INNER JOIN (SELECT ExamRequestID,ExamRequestName,SectionID,Specimen FROM tbCoLabRequestExam 
			GROUP BY ExamRequestID,ExamRequestName,SectionID,Specimen) AS tbCoLabRequestExam ON 
			tbLabRequestValues.RVTestID = tbCoLabRequestExam.ExamRequestID AND 
			tbLabRequestValues.RVSectionID = tbCoLabRequestExam.SectionID
			INNER JOIN tbLabRequestLog ON tbLabRequestValues.RVSampleID = tbLabRequestLog.SampleID
			WHERE   --tbLabRequestValues.RVStatus = 5 AND
			(DATEDIFF(mi,RequestDate,@mStartDate)<= 0 AND
			DATEDIFF(mi,RequestDate,@mEndDate)>= 0))
			ORDER BY CONVERT(BIGINT,tbLabRequestMaster.RequestID)
	OPEN  Test_Cursor
	FETCH NEXT FROM Test_Cursor INTO @RequestIDTemp,@SampleIDTemp,@SectionIDTemp,@RequestDateTemp,@TestRequestedTemp
	SELECT @RequestID = @RequestIDTemp
	SELECT @SampleID = @SampleIDTemp
	SELECT @SectionID = @SectionIDTemp
	SELECT @RequestDate = @RequestDateTemp
	SELECT @TestRequested = @TestRequestedTemp
	WHILE @@FETCH_STATUS = 0
		BEGIN
			SELECT @TestRequestedTemp = ''
			FETCH NEXT FROM Test_Cursor INTO @RequestIDTemp,@SampleIDTemp,@SectionIDTemp,@RequestDateTemp,@TestRequestedTemp
			IF @SampleID = @SampleIDTemp
				BEGIN
					IF LEN(@TestRequestedTemp) > 0
						BEGIN
							SELECT @TestRequested = @TestRequested + ',' +  @TestRequestedTemp
						END
				END
			ELSE
				BEGIN
					INSERT INTO @TempTable VALUES(@RequestID,@SampleID,@SectionID,@RequestDate,@TestRequested)
					SELECT @RequestID = @RequestIDTemp
					SELECT @SampleID = @SampleIDTemp
					SELECT @SectionID = @SectionIDTemp
					SELECT @RequestDate = @RequestDateTemp
					SELECT @TestRequested = @TestRequestedTemp
				END
		END
	CLOSE Test_Cursor
	DEALLOCATE Test_Cursor

	INSERT INTO @TempTable VALUES(@RequestID,@SampleID,@SectionID,@RequestDate,@TestRequested)
	
	SELECT HOSP.*, 
			tbPatientData.PID,
			tbPatientData.PHOSTPID,
			tbLabRequestMaster.RequestID, 
			tbPatientData.PDISPLAYNAME, 
			(CASE WHEN LEN(ISNULL(a.WardName,'')) > 0 THEN a.WardName ELSE
			 tbLabRequestMaster.RequestWard END) AS FORWARDINGADDRESS,
			(CASE WHEN LEN(ISNULL(b.RoomNo,'')) > 0 THEN b.RoomNo ELSE
			tbLabRequestMaster.RequestRoom END) AS FORWARDINGADDRESS2,
			tbLabRequestMaster.RequestAge,
			tbPatientData.PGENDER,
			CONVERT(VARCHAR(10),tbPatientData.PDOB,101) AS PDOB,
			c.ExamClassName,
			tbLabRequestMaster.Reserve1,
			tbLabRequestMaster.Reserve2,
			tbLabRequestMaster.RequestComment,
			tbLabRequestMaster.RequestDate AS mRequestDate,
			TempTable.mTestRequested,
			TempTable.mRequestID,
			TempTable.mSampleID,
			temptable.mSectionID,
			tbLabSection.SECTIONNAME,
			TempTable.mRequestDate AS VerifyDate,
			tbLabRequestLog.PrintDate,
			tbLabRequestLog.UnapproveDate,
			tbLabUsers.UserLname ,
			p.drName,
			tbLabRequestMaster.RequestLocation
	FROM tbPatientData INNER JOIN tbLabRequestMaster ON tbPatientData.PID = tbLabRequestMaster.RequestPID INNER JOIN
			(SELECT * FROM @TempTable) AS TempTable ON tbLabRequestMaster.RequestID = TempTable.mRequestID
			INNER JOIN tbLabRequestLog ON TempTable.mSampleID = tbLabrequestlog.SampleID
			INNER JOIN tbLabSection ON TempTable.mSectionID = tbLabSection.SECTIONID
			INNER JOIN tbLabUsers ON tbLabRequestMaster.RequestBy = tbLabUsers.UserID
			LEFT OUTER JOIN tbHospWards AS a ON (CASE WHEN ISNUMERIC(tbLabRequestMaster.RequestWard) > 0
			THEN tbLabRequestMaster.RequestWard ELSE 0 END) = a.WardID
			LEFT OUTER JOIN tbWardRooms AS b ON (CASE WHEN ISNUMERIC(tbLabRequestMaster.RequestRoom) >  0
			THEN tbLabRequestMaster.RequestRoom ELSE 0 END) = b.RoomID
			LEFT OUTER JOIN tbLabExamRatesClass as c ON tbLabRequestMaster.RequestExamRateClassID = c.ExamClassID
			LEFT OUTER JOIN tbPhysician as P ON tbLabRequestMaster.RequestPhysicianID = p.drID
			CROSS JOIN tbHospitalInfo as HOSP
	WHERE HOSP.Active = 1 
	ORDER BY CONVERT(BIGINT,TempTable.mRequestID)
		
END




GO


