/* =====================================================================
   02_Phase0_Server_Checks.sql
   LIS - Phase 0 of PLAN_Split_Large_Tables: facts about the server.

   READ-ONLY. Only SELECTs from system views and msdb history.
   Changes nothing. Light enough to run during lab hours.
   Works on SQL Server 2008 and later (newer-only checks fall back safely).

   HOW TO RUN
     1. In SSMS, connect to the LIVE server.
     2. Change the USE line below if the database name is different.
     3. Press F5. Each numbered section returns its own result set.
     4. Right-click the results > "Save Results As..." or copy them
        into Excel (one sheet per section is fine).

   The results contain no patient data: only server settings,
   file sizes, backup dates and job names.

   Sections
     1. Summary verdict (edition, online index builds, recovery model)
     2. Server version, edition, CPU and memory
     3. Database settings (recovery model, log reuse, compatibility)
     4. Database files: size, used, growth, drive
     5. Free disk space per drive
     6. Backup history: last FULL / DIFF / LOG
     7. Backup history: last 30 days, one row per backup
     8. SQL Agent jobs (backups, maintenance) and their schedules
     9. tempdb files
   ===================================================================== */

USE [LABCLMMRH];   -- <<< change if the live database has another name
GO

SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;

/* ---------------------------------------------------------------------
   1. Summary verdict
   --------------------------------------------------------------------- */
DECLARE @engine INT = CAST(SERVERPROPERTY('EngineEdition') AS INT);
DECLARE @lastFull DATETIME, @lastLog DATETIME;

SELECT @lastFull = MAX(CASE WHEN type = 'D' THEN backup_finish_date END),
       @lastLog  = MAX(CASE WHEN type = 'L' THEN backup_finish_date END)
FROM msdb.dbo.backupset
WHERE database_name = DB_NAME();

SELECT
    @@SERVERNAME                                       AS ServerName,
    DB_NAME()                                          AS DatabaseName,
    CAST(SERVERPROPERTY('Edition') AS VARCHAR(128))    AS Edition,
    CAST(SERVERPROPERTY('ProductVersion') AS VARCHAR(30)) AS Version,
    CASE @engine
        WHEN 3 THEN 'YES - Enterprise/Developer: indexes can be built ONLINE'
        ELSE        'NO - Standard/Express: index builds block the table'
    END                                                AS OnlineIndexBuild,
    CASE WHEN CAST(SERVERPROPERTY('Edition') AS VARCHAR(128)) LIKE '%Express%'
         THEN 'WARNING - Express: 10 GB data limit per database, no SQL Agent'
         ELSE 'OK' END                                 AS EditionLimits,
    d.recovery_model_desc                              AS RecoveryModel,
    d.log_reuse_wait_desc                              AS LogWaitingOn,
    @lastFull                                          AS LastFullBackup,
    @lastLog                                           AS LastLogBackup,
    CASE
        WHEN @lastFull IS NULL THEN 'WARNING - no FULL backup recorded'
        WHEN @lastFull < DATEADD(DAY, -7, GETDATE()) THEN 'WARNING - last FULL backup older than 7 days'
        WHEN d.recovery_model_desc = 'FULL' AND (@lastLog IS NULL OR @lastLog < DATEADD(DAY, -1, GETDATE()))
             THEN 'WARNING - FULL recovery but no LOG backup in 24 h (log file keeps growing)'
        ELSE 'OK'
    END                                                AS BackupCheck
FROM sys.databases AS d
WHERE d.database_id = DB_ID();

/* ---------------------------------------------------------------------
   2. Server version, edition, CPU and memory
   --------------------------------------------------------------------- */
SELECT
    CAST(SERVERPROPERTY('MachineName') AS VARCHAR(128))     AS MachineName,
    CAST(SERVERPROPERTY('Edition') AS VARCHAR(128))         AS Edition,
    CAST(SERVERPROPERTY('ProductVersion') AS VARCHAR(30))   AS ProductVersion,
    CAST(SERVERPROPERTY('ProductLevel') AS VARCHAR(30))     AS ServicePack,
    CAST(SERVERPROPERTY('EngineEdition') AS INT)            AS EngineEdition,
    CAST(SERVERPROPERTY('Collation') AS VARCHAR(128))       AS ServerCollation,
    @@VERSION                                               AS FullVersionText;

-- CPU / memory (column names changed in SQL 2012, so try both)
BEGIN TRY
    EXEC ('SELECT cpu_count AS LogicalCPUs, hyperthread_ratio,
                  CAST(physical_memory_kb / 1024.0 / 1024 AS DECIMAL(10,1)) AS ServerRAM_GB,
                  sqlserver_start_time AS SqlStartedAt
           FROM sys.dm_os_sys_info');
END TRY
BEGIN CATCH
    EXEC ('SELECT cpu_count AS LogicalCPUs, hyperthread_ratio,
                  CAST(physical_memory_in_bytes / 1024.0 / 1024 / 1024 AS DECIMAL(10,1)) AS ServerRAM_GB,
                  sqlserver_start_time AS SqlStartedAt
           FROM sys.dm_os_sys_info');
END CATCH;

SELECT name AS Setting, CAST(value_in_use AS BIGINT) AS ValueInUse
FROM sys.configurations
WHERE name IN ('max server memory (MB)', 'min server memory (MB)',
               'max degree of parallelism', 'cost threshold for parallelism',
               'backup compression default');

/* ---------------------------------------------------------------------
   3. Database settings
   --------------------------------------------------------------------- */
SELECT
    name                            AS DatabaseName,
    recovery_model_desc             AS RecoveryModel,
    log_reuse_wait_desc             AS LogWaitingOn,
    compatibility_level             AS CompatLevel,
    page_verify_option_desc         AS PageVerify,
    is_auto_create_stats_on         AS AutoCreateStats,
    is_auto_update_stats_on         AS AutoUpdateStats,
    is_auto_shrink_on               AS AutoShrink,      -- 1 is bad for performance
    is_auto_close_on                AS AutoClose,       -- 1 is bad for performance
    is_read_committed_snapshot_on   AS ReadCommittedSnapshot,
    state_desc                      AS State,
    create_date                     AS CreatedOn
FROM sys.databases
WHERE database_id = DB_ID();

/* ---------------------------------------------------------------------
   4. Database files
   --------------------------------------------------------------------- */
SELECT
    name                                                                  AS LogicalName,
    type_desc                                                             AS FileType,
    LEFT(physical_name, 3)                                                AS Drive,
    physical_name                                                         AS FilePath,
    CAST(CAST(size AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2))             AS SizeMB,
    CAST(CAST(FILEPROPERTY(name, 'SpaceUsed') AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS UsedMB,
    CAST(CAST(size - FILEPROPERTY(name, 'SpaceUsed') AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS FreeInsideFileMB,
    CASE WHEN max_size = -1 THEN 'Unlimited'
         ELSE CAST(CAST(CAST(max_size AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS VARCHAR(30)) END AS MaxMB,
    CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' percent'
         ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS GrowthBy
FROM sys.database_files;

/* ---------------------------------------------------------------------
   5. Free disk space per drive
      sys.dm_os_volume_stats needs SQL 2008 R2 SP1+; older servers fall
      back to xp_fixeddrives (free MB only).
   --------------------------------------------------------------------- */
BEGIN TRY
    EXEC ('SELECT DISTINCT
               vs.volume_mount_point                                       AS Drive,
               vs.logical_volume_name                                      AS VolumeName,
               CAST(vs.total_bytes     / 1073741824.0 AS DECIMAL(18, 2))   AS TotalGB,
               CAST(vs.available_bytes / 1073741824.0 AS DECIMAL(18, 2))   AS FreeGB,
               CAST(100.0 * vs.available_bytes / vs.total_bytes AS DECIMAL(5, 1)) AS FreePct
           FROM sys.master_files AS mf
           CROSS APPLY sys.dm_os_volume_stats(mf.database_id, mf.file_id) AS vs');
END TRY
BEGIN CATCH
    EXEC ('EXEC master.dbo.xp_fixeddrives');
END CATCH;

/* ---------------------------------------------------------------------
   6. Last backup of each type
   --------------------------------------------------------------------- */
SELECT
    CASE bs.type WHEN 'D' THEN 'FULL' WHEN 'I' THEN 'DIFFERENTIAL' WHEN 'L' THEN 'LOG' ELSE bs.type END AS BackupType,
    MAX(bs.backup_finish_date)                                                AS LastFinished,
    DATEDIFF(HOUR, MAX(bs.backup_finish_date), GETDATE())                     AS HoursAgo,
    COUNT(*)                                                                   AS BackupsInHistory
FROM msdb.dbo.backupset AS bs
WHERE bs.database_name = DB_NAME()
GROUP BY bs.type;

/* ---------------------------------------------------------------------
   7. Backups in the last 30 days (schedule, duration, size, target)
   --------------------------------------------------------------------- */
SELECT TOP (300)
    CASE bs.type WHEN 'D' THEN 'FULL' WHEN 'I' THEN 'DIFFERENTIAL' WHEN 'L' THEN 'LOG' ELSE bs.type END AS BackupType,
    bs.backup_start_date                                                       AS StartedAt,
    DATEDIFF(MINUTE, bs.backup_start_date, bs.backup_finish_date)              AS Minutes,
    CAST(bs.backup_size / 1048576.0 AS DECIMAL(18, 1))                         AS SizeMB,
    bmf.physical_device_name                                                   AS BackupFile,
    bs.user_name                                                               AS RunBy,
    bs.is_copy_only                                                            AS CopyOnly
FROM msdb.dbo.backupset AS bs
JOIN msdb.dbo.backupmediafamily AS bmf ON bmf.media_set_id = bs.media_set_id
WHERE bs.database_name = DB_NAME()
  AND bs.backup_start_date >= DATEADD(DAY, -30, GETDATE())
ORDER BY bs.backup_start_date DESC;

/* ---------------------------------------------------------------------
   8. SQL Agent jobs and schedules (backup, maintenance, index jobs)
      Empty result = SQL Agent not used (or Express edition).
   --------------------------------------------------------------------- */
BEGIN TRY
    SELECT
        j.name                                              AS JobName,
        j.enabled                                           AS JobEnabled,
        c.name                                              AS Category,
        s.name                                              AS ScheduleName,
        s.enabled                                           AS ScheduleEnabled,
        CASE s.freq_type
            WHEN 1 THEN 'Once' WHEN 4 THEN 'Daily' WHEN 8 THEN 'Weekly'
            WHEN 16 THEN 'Monthly' WHEN 32 THEN 'Monthly (relative)'
            WHEN 64 THEN 'When Agent starts' WHEN 128 THEN 'When idle'
            ELSE CAST(s.freq_type AS VARCHAR(10)) END       AS Frequency,
        STUFF(STUFF(RIGHT('000000' + CAST(s.active_start_time AS VARCHAR(6)), 6), 5, 0, ':'), 3, 0, ':') AS StartsAt,
        (SELECT MAX(msdb.dbo.agent_datetime(h.run_date, h.run_time))
           FROM msdb.dbo.sysjobhistory AS h
          WHERE h.job_id = j.job_id AND h.step_id = 0)      AS LastRun,
        (SELECT TOP 1 CASE h.run_status WHEN 1 THEN 'Succeeded' WHEN 0 THEN 'FAILED'
                                        WHEN 3 THEN 'Cancelled' ELSE 'Other' END
           FROM msdb.dbo.sysjobhistory AS h
          WHERE h.job_id = j.job_id AND h.step_id = 0
          ORDER BY h.instance_id DESC)                      AS LastOutcome
    FROM msdb.dbo.sysjobs AS j
    LEFT JOIN msdb.dbo.syscategories   AS c  ON c.category_id = j.category_id
    LEFT JOIN msdb.dbo.sysjobschedules AS js ON js.job_id = j.job_id
    LEFT JOIN msdb.dbo.sysschedules    AS s  ON s.schedule_id = js.schedule_id
    ORDER BY j.name;

    -- which job steps run backups / index work (step text only, no data)
    SELECT
        j.name          AS JobName,
        st.step_id      AS Step,
        st.step_name    AS StepName,
        st.subsystem    AS StepType,
        st.database_name AS RunsInDatabase,
        LEFT(REPLACE(REPLACE(st.command, CHAR(13), ' '), CHAR(10), ' '), 300) AS CommandStart
    FROM msdb.dbo.sysjobs AS j
    JOIN msdb.dbo.sysjobsteps AS st ON st.job_id = j.job_id
    WHERE st.command LIKE '%BACKUP%' OR st.command LIKE '%INDEX%'
       OR st.command LIKE '%Maintenance%' OR st.subsystem = 'SSIS'
    ORDER BY j.name, st.step_id;
END TRY
BEGIN CATCH
    SELECT 'SQL Agent tables not readable: ' + ERROR_MESSAGE() AS AgentJobs;
END CATCH;

/* ---------------------------------------------------------------------
   9. tempdb files (index rebuilds and big moves use tempdb)
   --------------------------------------------------------------------- */
SELECT
    name                                                        AS LogicalName,
    type_desc                                                   AS FileType,
    physical_name                                               AS FilePath,
    CAST(CAST(size AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2))   AS SizeMB,
    CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' percent'
         ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS GrowthBy
FROM tempdb.sys.database_files;
