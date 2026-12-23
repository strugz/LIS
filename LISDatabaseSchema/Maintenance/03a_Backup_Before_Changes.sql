/* =====================================================================
   03a_Backup_Before_Changes.sql
   Plan step 0: take a verified full backup of LABCGH before any change.

   WHAT IT DOES
     1. Checks that drive D: has room for the backup.
     2. Creates the backup folder if it is missing.
     3. BACKUP DATABASE ... WITH COPY_ONLY, COMPRESSION, CHECKSUM
        - COPY_ONLY: does not disturb the client's own backup chain.
        - COMPRESSION: allowed on Standard edition 2012, roughly 1/3 the size.
        - CHECKSUM: catches damaged pages while backing up.
     4. RESTORE VERIFYONLY: proves the file is readable.
   It changes no data and no settings.

   COST ON THE SERVER
     Reads the whole 34 GB database and uses CPU for compression.
     Run it AFTER HOURS. The lab can keep working, but it will be slower.
     The backup's progress (percent done) shows in the Messages tab.

   AFTER IT FINISHES
     Copy the .bak file OFF this server (it sits on the same D: drive as
     the database, so a disk failure would lose both).
   ===================================================================== */

USE [master];
GO
SET NOCOUNT ON;

DECLARE @Db        SYSNAME       = N'LABCGH';
DECLARE @Folder    NVARCHAR(260) = N'D:\Backup\';   -- <<< change if needed (keep the trailing \)
DECLARE @MinFreeGB INT           = 40;              -- refuse to start with less free space

DECLARE @File NVARCHAR(400) =
    @Folder + @Db + N'_PrePlan_' + CONVERT(NVARCHAR(8), GETDATE(), 112) + N'_'
    + REPLACE(CONVERT(NVARCHAR(8), GETDATE(), 108), N':', N'') + N'.bak';

/* ---- guard: database exists ------------------------------------------ */
IF DB_ID(@Db) IS NULL
BEGIN
    RAISERROR('Database %s not found on this server. Nothing was done.', 16, 1, @Db);
    RETURN;
END

/* ---- guard: free space on the target drive ---------------------------- */
DECLARE @FreeGB DECIMAL(18, 1) =
(
    SELECT TOP 1 CAST(vs.available_bytes / 1073741824.0 AS DECIMAL(18, 1))
    FROM sys.master_files AS mf
    CROSS APPLY sys.dm_os_volume_stats(mf.database_id, mf.file_id) AS vs
    WHERE vs.volume_mount_point = LEFT(@Folder, 3)
);
IF @FreeGB IS NULL
    PRINT 'Note: could not read free space for ' + LEFT(@Folder, 3) + ' (no database file on that drive). Check it by hand.';
ELSE IF @FreeGB < @MinFreeGB
BEGIN
    DECLARE @FreeTxt VARCHAR(20) = CAST(@FreeGB AS VARCHAR(20));   -- RAISERROR can't take DECIMAL
    RAISERROR('Only %s GB free on the backup drive. Free up space or change @Folder. Nothing was done.', 16, 1, @FreeTxt);
    RETURN;
END
ELSE
    PRINT 'Free space on ' + LEFT(@Folder, 3) + ': ' + CAST(@FreeGB AS VARCHAR(20)) + ' GB';

/* ---- create the folder if missing ------------------------------------- */
EXEC master.dbo.xp_create_subdir @Folder;

/* ---- backup ------------------------------------------------------------ */
PRINT 'Backing up ' + @Db + ' to ' + @File + ' ...';
PRINT 'Started at ' + CONVERT(VARCHAR(19), GETDATE(), 120);

BACKUP DATABASE @Db
    TO DISK = @File
    WITH COPY_ONLY, COMPRESSION, CHECKSUM, INIT, STATS = 5,
         NAME = N'LABCGH pre-plan copy-only backup';

PRINT 'Backup finished at ' + CONVERT(VARCHAR(19), GETDATE(), 120);

/* ---- verify ------------------------------------------------------------ */
PRINT 'Verifying the backup file ...';
RESTORE VERIFYONLY FROM DISK = @File WITH CHECKSUM;
PRINT 'Verify finished at ' + CONVERT(VARCHAR(19), GETDATE(), 120);

/* ---- result ------------------------------------------------------------ */
SELECT TOP 1
    bs.database_name                                        AS DatabaseName,
    bs.backup_start_date                                    AS StartedAt,
    bs.backup_finish_date                                   AS FinishedAt,
    DATEDIFF(MINUTE, bs.backup_start_date, bs.backup_finish_date) AS Minutes,
    CAST(bs.backup_size / 1048576.0 AS DECIMAL(18, 1))      AS DataMB,
    CAST(bs.compressed_backup_size / 1048576.0 AS DECIMAL(18, 1)) AS FileMB,
    bs.is_copy_only                                         AS CopyOnly,
    bs.has_backup_checksums                                 AS HasChecksums,
    bmf.physical_device_name                                AS BackupFile
FROM msdb.dbo.backupset AS bs
JOIN msdb.dbo.backupmediafamily AS bmf ON bmf.media_set_id = bs.media_set_id
WHERE bs.database_name = @Db AND bs.type = 'D'
ORDER BY bs.backup_finish_date DESC;
