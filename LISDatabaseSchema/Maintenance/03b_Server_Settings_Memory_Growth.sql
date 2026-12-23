/* =====================================================================
   03b_Server_Settings_Memory_Growth.sql
   Plan step 1 (part 1): memory cap and file growth.

   HOW TO USE
     Set the database name in the box below, then press F5.
     The data and log file names are looked up automatically. A
     database's logical file names can differ from the database name
     (e.g. database LABCLMMRH has files named LABCGH / LABCGH_log).

   WHAT IT CHANGES
     1. max server memory   2147483647 (unlimited) -> 6144 MB
        Leaves about 2 GB of the 8 GB for Windows, so the OS stops paging.
     2. Data file growth    1 MB       -> 256 MB
     3. Log file growth     10 percent -> 256 MB
   It does not touch tables, procedures, or data.

   COST ON THE SERVER
     Seconds. No data moves and no restart.
     SQL Server gives memory back gradually after the cap is lowered.
     It may clear cached query plans (short CPU bump), so run it in the
     quiet window.

   SAFETY GUARDS (the script stops and changes nothing if any fail)
     - The database must exist.
     - A FULL backup of it must exist from the last 48 hours
       (run 03a_Backup_Before_Changes.sql first).
     - The server must have between 7.5 and 9 GB of RAM; otherwise the
       6144 MB figure is wrong for it and must be recalculated.

   ROLLBACK
     03_Rollback_Server_Settings.sql, section A.

   NEEDS THE CLIENT'S APPROVAL. These are server settings, not .exe changes.
   ===================================================================== */

USE [master];
GO
SET NOCOUNT ON;
SET NOEXEC OFF;
GO

/* =========================  SET THE DATABASE  ========================= */
IF OBJECT_ID('tempdb..#Target') IS NOT NULL DROP TABLE #Target;
CREATE TABLE #Target (Db SYSNAME NOT NULL);
INSERT #Target VALUES (N'LABCGH');          -- <<< database name on THIS server
GO
/* ====================================================================== */

/* ---- guard 1: database exists, with one data file and one log file --- */
DECLARE @Db SYSNAME = (SELECT Db FROM #Target);
IF DB_ID(@Db) IS NULL
   OR NOT EXISTS (SELECT 1 FROM sys.master_files WHERE database_id = DB_ID(@Db) AND file_id = 1)
   OR NOT EXISTS (SELECT 1 FROM sys.master_files WHERE database_id = DB_ID(@Db) AND type_desc = 'LOG')
BEGIN
    RAISERROR('Database %s (or its data/log file) was not found on this server. Nothing was changed.', 16, 1, @Db);
    SET NOEXEC ON;
END
GO

/* ---- guard 2: recent full backup -------------------------------------- */
DECLARE @Db SYSNAME = (SELECT Db FROM #Target);
IF NOT EXISTS (SELECT 1 FROM msdb.dbo.backupset
               WHERE database_name = @Db AND type = 'D'
                 AND backup_finish_date >= DATEADD(HOUR, -48, GETDATE()))
BEGIN
    RAISERROR('No FULL backup of %s in the last 48 hours. Run 03a_Backup_Before_Changes.sql first. Nothing was changed.', 16, 1, @Db);
    SET NOEXEC ON;
END
GO

/* ---- guard 3: RAM is what the plan assumed ---------------------------- */
IF NOT EXISTS (SELECT 1 FROM sys.dm_os_sys_info
               WHERE physical_memory_kb / 1024 BETWEEN 7680 AND 9216)
BEGIN
    RAISERROR('This server does not have about 8 GB of RAM. Recalculate max server memory before running. Nothing was changed.', 16, 1);
    SET NOEXEC ON;
END
GO

/* ---- before ------------------------------------------------------------ */
SELECT 'BEFORE' AS [When], name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max server memory (MB)', 'show advanced options');

SELECT 'BEFORE' AS [When], DB_NAME(database_id) AS DatabaseName, name AS LogicalName, type_desc AS FileType,
       CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' percent'
            ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS GrowthBy
FROM sys.master_files
WHERE database_id = DB_ID((SELECT Db FROM #Target));
GO

/* ---- 1. max server memory ---------------------------------------------- */
DECLARE @adv INT = (SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE name = 'show advanced options');

IF @adv = 0
BEGIN
    EXEC sp_configure 'show advanced options', 1;
    RECONFIGURE;
END

EXEC sp_configure 'max server memory (MB)', 6144;
RECONFIGURE;

IF @adv = 0          -- put 'show advanced options' back the way it was
BEGIN
    EXEC sp_configure 'show advanced options', 0;
    RECONFIGURE;
END
GO

/* ---- 2 and 3. file growth (file names looked up, not typed) ----------- */
DECLARE @Db SYSNAME = (SELECT Db FROM #Target);
DECLARE @DataFile SYSNAME, @LogFile SYSNAME, @sql NVARCHAR(MAX);

SELECT @DataFile = name FROM sys.master_files WHERE database_id = DB_ID(@Db) AND file_id = 1;
SELECT TOP 1 @LogFile = name FROM sys.master_files WHERE database_id = DB_ID(@Db) AND type_desc = 'LOG' ORDER BY file_id;

SET @sql = N'SET LOCK_TIMEOUT 5000;   -- give up after 5 s instead of waiting behind live work
ALTER DATABASE ' + QUOTENAME(@Db) + N' MODIFY FILE (NAME = ' + QUOTENAME(@DataFile, '''') + N', FILEGROWTH = 256MB);
ALTER DATABASE ' + QUOTENAME(@Db) + N' MODIFY FILE (NAME = ' + QUOTENAME(@LogFile,  '''') + N', FILEGROWTH = 256MB);';
PRINT @sql;
EXEC (@sql);
GO

/* ---- after ------------------------------------------------------------- */
SELECT 'AFTER' AS [When], name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max server memory (MB)', 'show advanced options');

SELECT 'AFTER' AS [When], DB_NAME(database_id) AS DatabaseName, name AS LogicalName, type_desc AS FileType,
       CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' percent'
            ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS GrowthBy
FROM sys.master_files
WHERE database_id = DB_ID((SELECT Db FROM #Target));
GO

/* ---- OPTIONAL: pre-grow the data file once, inside the window ----------
   The live data file has only about 941 MB free inside it, so it will
   grow during lab hours. Growing it now by 4 GB moves that pause into
   the window. Without "instant file initialization" Windows writes zeros
   to the new 4 GB, which can take a minute and slows writes meanwhile.
   It can't be undone without DBCC SHRINKFILE. Remove the markers to run.

DECLARE @Db SYSNAME = (SELECT Db FROM #Target);
DECLARE @DataFile SYSNAME, @NewMB BIGINT, @sql NVARCHAR(MAX);
SELECT @DataFile = name, @NewMB = CAST(size AS BIGINT) * 8 / 1024 + 4096
FROM sys.master_files WHERE database_id = DB_ID(@Db) AND file_id = 1;
SET @sql = N'SET LOCK_TIMEOUT 5000; ALTER DATABASE ' + QUOTENAME(@Db)
         + N' MODIFY FILE (NAME = ' + QUOTENAME(@DataFile, '''') + N', SIZE = '
         + CAST(@NewMB AS NVARCHAR(20)) + N'MB);';
PRINT @sql;
EXEC (@sql);
GO
------------------------------------------------------------------------- */

SET NOEXEC OFF;
GO
