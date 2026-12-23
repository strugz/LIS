/* =====================================================================
   03_Rollback_Server_Settings.sql
   Puts the server settings back to what was measured on 10 Nov 2026,
   before 03b / 03c were run.

   HOW TO USE
     1. Set the database name in the box below. The file names are
        looked up automatically: a database's logical file names can
        differ from the database name (e.g. database LABCLMMRH has files
        named LABCGH / LABCGH_log).
     2. To undo one part only, highlight the box plus that section and
        press F5. F5 on the whole file undoes everything. That is still
        safe: it only restores the original values.

     Section A undoes 03b (memory cap and file growth).
     Section B undoes 03c (parallelism).

   COST: seconds. It may clear cached query plans (short CPU bump).

   Original values (from 02_Phase0_Server_Checks.sql, 10 Nov 2026):
     max server memory (MB)          2147483647
     data file growth                1 MB
     log file growth                 10 percent
     max degree of parallelism       0
     cost threshold for parallelism  5
   ===================================================================== */

USE [master];
GO
SET NOCOUNT ON;
GO

/* =========================  SET THE DATABASE  ========================= */
IF OBJECT_ID('tempdb..#Target') IS NOT NULL DROP TABLE #Target;
CREATE TABLE #Target (Db SYSNAME NOT NULL);
INSERT #Target VALUES (N'LABCGH');          -- <<< database name on THIS server
GO
/* ====================================================================== */


/* =====================  SECTION A: undo 03b  ========================== */
DECLARE @adv INT = (SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE name = 'show advanced options');
IF @adv = 0 BEGIN EXEC sp_configure 'show advanced options', 1; RECONFIGURE; END

EXEC sp_configure 'max server memory (MB)', 2147483647;
RECONFIGURE;

IF @adv = 0 BEGIN EXEC sp_configure 'show advanced options', 0; RECONFIGURE; END
GO

DECLARE @Db SYSNAME = (SELECT Db FROM #Target);
DECLARE @DataFile SYSNAME, @LogFile SYSNAME, @sql NVARCHAR(MAX);

IF DB_ID(@Db) IS NULL
    RAISERROR('Database %s not found. File growth was not changed.', 16, 1, @Db);
ELSE
BEGIN
    -- the main data file (file_id 1) and the log file
    SELECT @DataFile = name FROM sys.master_files WHERE database_id = DB_ID(@Db) AND file_id = 1;
    SELECT TOP 1 @LogFile = name FROM sys.master_files WHERE database_id = DB_ID(@Db) AND type_desc = 'LOG' ORDER BY file_id;

    SET @sql = N'SET LOCK_TIMEOUT 5000;
ALTER DATABASE ' + QUOTENAME(@Db) + N' MODIFY FILE (NAME = ' + QUOTENAME(@DataFile, '''') + N', FILEGROWTH = 1MB);
ALTER DATABASE ' + QUOTENAME(@Db) + N' MODIFY FILE (NAME = ' + QUOTENAME(@LogFile,  '''') + N', FILEGROWTH = 10%);';
    PRINT @sql;
    EXEC (@sql);
END
GO
/* ===================  END SECTION A  ================================== */


/* =====================  SECTION B: undo 03c  ========================== */
DECLARE @adv INT = (SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE name = 'show advanced options');
IF @adv = 0 BEGIN EXEC sp_configure 'show advanced options', 1; RECONFIGURE; END

EXEC sp_configure 'max degree of parallelism', 0;
EXEC sp_configure 'cost threshold for parallelism', 5;
RECONFIGURE;

IF @adv = 0 BEGIN EXEC sp_configure 'show advanced options', 0; RECONFIGURE; END
GO
/* ===================  END SECTION B  ================================== */


/* ---- check ------------------------------------------------------------- */
SELECT name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max server memory (MB)', 'max degree of parallelism', 'cost threshold for parallelism');

SELECT DB_NAME(database_id) AS DatabaseName, name AS LogicalName, type_desc AS FileType,
       CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' percent'
            ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS GrowthBy
FROM sys.master_files
WHERE database_id = DB_ID((SELECT Db FROM #Target));
GO
