/* =====================================================================================
   SampleLink - 01 New objects (additive only)
   -------------------------------------------------------------------------------------
   Purpose : Let ONE tube label (the Chemistry OR the Immunology sample number) run the
             tests of BOTH sections. Each analyzer only receives the tests routed to its
             own HostID.
   Safety  : - This script only CREATES new objects. It does not touch any existing
               table, view or procedure.
             - tbLabSectionLinkConfig rows are created with Active = 0. While no config
               row is active, no link is built and every existing procedure behaves
               exactly as before.
             - Kill switch: UPDATE tbLabSectionLinkConfig SET Active = 0
   Target  : SQL Server 2008 R2 or later. Run on a TEST copy of the database first.
   ===================================================================================== */

SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

/* -------------------------------------------------------------------------------------
   1. Which sections may share one tube label (e.g. Chemistry + Immunology)
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.tbLabSectionLinkConfig', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.tbLabSectionLinkConfig (
        ConfigID     INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_tbLabSectionLinkConfig PRIMARY KEY,
        SectionIDA   VARCHAR(15) NOT NULL,          -- tbLabSection.SECTIONID as stored in tbLabRequestValues.RVSectionID
        SectionIDB   VARCHAR(15) NOT NULL,
        Specimen     VARCHAR(20) NULL,              -- NULL = any specimen, but both sections must share the same specimen
        Active       BIT NOT NULL CONSTRAINT DF_tbLabSectionLinkConfig_Active DEFAULT (0),
        Remarks      VARCHAR(150) NULL,
        CreatedDate  DATETIME NOT NULL CONSTRAINT DF_tbLabSectionLinkConfig_Created DEFAULT (GETDATE())
    )
END
GO

/* -------------------------------------------------------------------------------------
   2. The link itself: pairs the two sample numbers of one request + specimen
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.tbLabSampleLink', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.tbLabSampleLink (
        LinkID         INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_tbLabSampleLink PRIMARY KEY,
        ConfigID       INT NOT NULL,
        RVRequestID    VARCHAR(20) NOT NULL,
        Specimen       VARCHAR(20) NULL,
        SampleNumberA  VARCHAR(25) NOT NULL,
        SectionIDA     VARCHAR(15) NOT NULL,
        SampleNumberB  VARCHAR(25) NOT NULL,
        SectionIDB     VARCHAR(15) NOT NULL,
        Active         BIT NOT NULL CONSTRAINT DF_tbLabSampleLink_Active DEFAULT (1),
        CreatedDate    DATETIME NOT NULL CONSTRAINT DF_tbLabSampleLink_Created DEFAULT (GETDATE()),
        CONSTRAINT UQ_tbLabSampleLink_Pair UNIQUE (SampleNumberA, SampleNumberB)
    )
    CREATE INDEX IX_tbLabSampleLink_B   ON dbo.tbLabSampleLink (SampleNumberB) INCLUDE (SampleNumberA, Active, ConfigID)
    CREATE INDEX IX_tbLabSampleLink_Req ON dbo.tbLabSampleLink (RVRequestID)
END
GO

/* -------------------------------------------------------------------------------------
   3. Small log for the additive blocks (never read by the LIS application)
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.tbLabSampleLinkLog', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.tbLabSampleLinkLog (
        LogID        BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_tbLabSampleLinkLog PRIMARY KEY,
        LogDate      DATETIME NOT NULL CONSTRAINT DF_tbLabSampleLinkLog_Date DEFAULT (GETDATE()),
        Source       VARCHAR(60) NULL,
        SampleNumber VARCHAR(25) NULL,
        HostID       VARCHAR(20) NULL,
        Detail       VARCHAR(1000) NULL
    )
END
GO

/* -------------------------------------------------------------------------------------
   4. Both directions of every ACTIVE link whose section pair is ACTIVE.
      Every additive block in 02_* starts with EXISTS (... vw_LabSampleLinkPairs ...),
      so an empty / inactive view means "behave exactly like today".
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.vw_LabSampleLinkPairs', 'V') IS NOT NULL
    DROP VIEW dbo.vw_LabSampleLinkPairs
GO
CREATE VIEW dbo.vw_LabSampleLinkPairs
AS
    SELECT L.SampleNumberA AS SampleNumber, L.SampleNumberB AS PartnerSampleNumber,
           L.SectionIDA AS SectionID, L.SectionIDB AS PartnerSectionID, L.LinkID, L.RVRequestID
    FROM dbo.tbLabSampleLink AS L
    INNER JOIN dbo.tbLabSectionLinkConfig AS C ON C.ConfigID = L.ConfigID
    WHERE L.Active = 1 AND C.Active = 1
    UNION ALL
    SELECT L.SampleNumberB, L.SampleNumberA,
           L.SectionIDB, L.SectionIDA, L.LinkID, L.RVRequestID
    FROM dbo.tbLabSampleLink AS L
    INNER JOIN dbo.tbLabSectionLinkConfig AS C ON C.ConfigID = L.ConfigID
    WHERE L.Active = 1 AND C.Active = 1
GO

/* -------------------------------------------------------------------------------------
   5. Builds the links of one request. Called (one added line) at the end of check-in.
      - Does nothing when no section pair is active.
      - Never returns a result set and never raises an error to the caller.
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.sp_LabSampleLink_Build', 'P') IS NOT NULL
    DROP PROCEDURE dbo.sp_LabSampleLink_Build
GO
CREATE PROCEDURE dbo.sp_LabSampleLink_Build
    @RVRequestID VARCHAR(20)
AS
BEGIN
    SET NOCOUNT ON;

    IF NOT EXISTS (SELECT 1 FROM dbo.tbLabSectionLinkConfig WHERE Active = 1)
        RETURN;

    BEGIN TRY
        /* a. Deactivate links of this request whose sample numbers are no longer used by it
              (sample number re-assigned or tests removed). */
        UPDATE L SET L.Active = 0
        FROM dbo.tbLabSampleLink AS L
        WHERE L.RVRequestID = @RVRequestID AND L.Active = 1
          AND (NOT EXISTS (SELECT 1 FROM dbo.tbLabRequestValues r
                           WHERE r.RVRequestID = @RVRequestID AND RTRIM(r.RVSampleID) = L.SampleNumberA)
            OR NOT EXISTS (SELECT 1 FROM dbo.tbLabRequestValues r
                           WHERE r.RVRequestID = @RVRequestID AND RTRIM(r.RVSampleID) = L.SampleNumberB))

        /* b. Link the two sections' sample numbers when they are the SAME TUBE: the specimen is
              taken from the tube's own instrument-request rows (tbLabInstrumentRequest2.Specimen),
              exactly as check-in created them - not from the exam definitions. */
        INSERT INTO dbo.tbLabSampleLink
               (ConfigID, RVRequestID, Specimen, SampleNumberA, SectionIDA, SampleNumberB, SectionIDB)
        SELECT DISTINCT C.ConfigID, @RVRequestID, sa.Specimen,
               sa.SampleNumber, a.RVSectionID, sb.SampleNumber, b.RVSectionID
        FROM dbo.tbLabSectionLinkConfig AS C
        INNER JOIN (SELECT DISTINCT RVSectionID, RTRIM(RVSampleID) AS RVSampleID FROM dbo.tbLabRequestValues
                    WHERE RVRequestID = @RVRequestID AND LEN(ISNULL(RVSampleID, '')) > 0) AS a
                ON RTRIM(a.RVSectionID) = RTRIM(C.SectionIDA)
        INNER JOIN (SELECT DISTINCT RVSectionID, RTRIM(RVSampleID) AS RVSampleID FROM dbo.tbLabRequestValues
                    WHERE RVRequestID = @RVRequestID AND LEN(ISNULL(RVSampleID, '')) > 0) AS b
                ON RTRIM(b.RVSectionID) = RTRIM(C.SectionIDB)
        INNER JOIN (SELECT DISTINCT RTRIM(SampleNumber) AS SampleNumber, Specimen FROM dbo.tbLabInstrumentRequest2) AS sa
                ON sa.SampleNumber = a.RVSampleID
        INNER JOIN (SELECT DISTINCT RTRIM(SampleNumber) AS SampleNumber, Specimen FROM dbo.tbLabInstrumentRequest2) AS sb
                ON sb.SampleNumber = b.RVSampleID AND sb.Specimen = sa.Specimen
        WHERE C.Active = 1
          AND a.RVSampleID <> b.RVSampleID
          AND (C.Specimen IS NULL OR C.Specimen = sa.Specimen)
          -- an existing pair (active OR manually deactivated) is never re-created
          AND NOT EXISTS (SELECT 1 FROM dbo.tbLabSampleLink AS x
                          WHERE (x.SampleNumberA = sa.SampleNumber AND x.SampleNumberB = sb.SampleNumber)
                             OR (x.SampleNumberA = sb.SampleNumber AND x.SampleNumberB = sa.SampleNumber))

        IF @@ROWCOUNT > 0
            INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, Detail)
            VALUES ('sp_LabSampleLink_Build', NULL, 'Linked samples created for RequestID=' + @RVRequestID)
    END TRY
    BEGIN CATCH
        -- a doomed transaction (deadlock / XACT_ABORT) must reach the caller instead of being hidden
        IF XACT_STATE() = -1
            BEGIN
                DECLARE @slErr NVARCHAR(2048)
                SET @slErr = ERROR_MESSAGE()
                RAISERROR('%s', 16, 1, @slErr)
                RETURN
            END
        BEGIN TRY
            INSERT INTO dbo.tbLabSampleLinkLog (Source, SampleNumber, Detail)
            VALUES ('sp_LabSampleLink_Build ERROR', NULL, LEFT('RequestID=' + ISNULL(@RVRequestID, '') + ' : ' + ERROR_MESSAGE(), 1000))
        END TRY
        BEGIN CATCH
        END CATCH
    END CATCH
END
GO

/* -------------------------------------------------------------------------------------
   6. Example configuration (edit the section IDs, then set Active = 1 when ready)
   -------------------------------------------------------------------------------------
   SELECT SECTIONID, SECTIONCODE, SECTIONNAME FROM tbLabSection ORDER BY SECTIONID

   INSERT INTO dbo.tbLabSectionLinkConfig (SectionIDA, SectionIDB, Specimen, Active, Remarks)
   VALUES ('<ChemistrySectionID>', '<ImmunologySectionID>', NULL, 0, 'Chemistry + Immunology one tube')

   -- go live:      UPDATE dbo.tbLabSectionLinkConfig SET Active = 1 WHERE ConfigID = <id>
   -- kill switch:  UPDATE dbo.tbLabSectionLinkConfig SET Active = 0
   -- unlink one:   UPDATE dbo.tbLabSampleLink SET Active = 0 WHERE SampleNumberA = '<no>' OR SampleNumberB = '<no>'
   -- backfill requests checked in BEFORE the pair was activated (e.g. today's open requests):
   --   DECLARE @r VARCHAR(20)
   --   DECLARE c CURSOR LOCAL FAST_FORWARD FOR
   --       SELECT DISTINCT RVRequestID FROM tbLabRequestValues
   --       WHERE RVStatus IN ('1','2') AND LEN(ISNULL(RVSampleID,'')) > 0
   --   OPEN c FETCH NEXT FROM c INTO @r
   --   WHILE @@FETCH_STATUS = 0 BEGIN EXEC dbo.sp_LabSampleLink_Build @r FETCH NEXT FROM c INTO @r END
   --   CLOSE c DEALLOCATE c
   ------------------------------------------------------------------------------------- */
