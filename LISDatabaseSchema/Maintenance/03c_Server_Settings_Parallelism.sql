/* =====================================================================
   03c_Server_Settings_Parallelism.sql
   Plan step 1 (part 2): parallelism. Run SEVERAL DAYS AFTER 03b, as its
   own change, so the effect of each change can be seen separately.

   WHAT IT CHANGES
     max degree of parallelism       0 (all 8 CPUs) -> 4
     cost threshold for parallelism  5              -> 50
   With the old values, even small queries are split across all CPUs.
   That wastes CPU and makes queries wait on each other.

   COST ON THE SERVER
     Seconds. This CLEARS THE CACHED QUERY PLANS, so CPU goes up for a
     short time while queries recompile. Run it in the quiet window.

   SAFETY GUARDS (the script stops and changes nothing if any fail)
     - 03b must already be applied (max server memory = 6144).
     - A FULL backup of LABCGH must exist from the last 7 days.
     - The server must have 8 logical CPUs, as measured.

   ROLLBACK
     03_Rollback_Server_Settings.sql, section B.

   NEEDS THE CLIENT'S APPROVAL. These are server settings, not .exe changes.
   ===================================================================== */

USE [master];
GO
SET NOCOUNT ON;
SET NOEXEC OFF;
GO

/* ---- guard 1: 03b applied --------------------------------------------- */
IF NOT EXISTS (SELECT 1 FROM sys.configurations
               WHERE name = 'max server memory (MB)' AND CAST(value_in_use AS BIGINT) = 6144)
BEGIN
    RAISERROR('03b has not been applied yet (max server memory is not 6144). Run 03b first and wait a few days. Nothing was changed.', 16, 1);
    SET NOEXEC ON;
END
GO

/* ---- guard 2: backup within 7 days ------------------------------------ */
DECLARE @Db SYSNAME = N'LABCGH';            -- <<< database name on THIS server
IF NOT EXISTS (SELECT 1 FROM msdb.dbo.backupset
               WHERE database_name = @Db AND type = 'D'
                 AND backup_finish_date >= DATEADD(DAY, -7, GETDATE()))
BEGIN
    RAISERROR('No FULL backup of %s in the last 7 days. Fix the backup first. Nothing was changed.', 16, 1, @Db);
    SET NOEXEC ON;
END
GO

/* ---- guard 3: CPU count as measured ----------------------------------- */
IF NOT EXISTS (SELECT 1 FROM sys.dm_os_sys_info WHERE cpu_count = 8)
BEGIN
    RAISERROR('This server does not have 8 logical CPUs. Recalculate MAXDOP before running. Nothing was changed.', 16, 1);
    SET NOEXEC ON;
END
GO

/* ---- before ------------------------------------------------------------ */
SELECT 'BEFORE' AS [When], name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max degree of parallelism', 'cost threshold for parallelism');
GO

/* ---- change ------------------------------------------------------------ */
DECLARE @adv INT = (SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE name = 'show advanced options');

IF @adv = 0
BEGIN
    EXEC sp_configure 'show advanced options', 1;
    RECONFIGURE;
END

EXEC sp_configure 'max degree of parallelism', 4;
EXEC sp_configure 'cost threshold for parallelism', 50;
RECONFIGURE;

IF @adv = 0
BEGIN
    EXEC sp_configure 'show advanced options', 0;
    RECONFIGURE;
END
GO

/* ---- after ------------------------------------------------------------- */
SELECT 'AFTER' AS [When], name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max degree of parallelism', 'cost threshold for parallelism');
GO

SET NOEXEC OFF;
GO
