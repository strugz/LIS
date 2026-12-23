/* =====================================================================
   01_Check_Table_Sizes.sql
   LIS database - list every user table with its row count and size.

   READ-ONLY: this script only SELECTs from system views.
   It does not change data, indexes or settings.

   Works on SQL Server 2008 and later.
   Run it in SSMS against the LIS database (e.g. LABCLMMRH).

   Result sets:
     1. Every table, biggest first (rows, MB, heap or not, last use)
     2. Database file sizes (data / log)
     3. OPTIONAL fragmentation check - commented out, see bottom
   ===================================================================== */

SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;   -- don't block the live app

SELECT DB_NAME() AS DatabaseName, @@SERVERNAME AS ServerName, GETDATE() AS CheckedAt;

/* ---------------------------------------------------------------------
   1. Tables by size
   --------------------------------------------------------------------- */
;WITH sizes AS (
    SELECT
        ps.object_id,
        SUM(CASE WHEN ps.index_id IN (0, 1) THEN ps.row_count ELSE 0 END)           AS RowCnt,
        SUM(ps.reserved_page_count)                                                AS ReservedPages,
        SUM(CASE WHEN ps.index_id IN (0, 1)
                 THEN ps.in_row_data_page_count + ps.lob_used_page_count + ps.row_overflow_used_page_count
                 ELSE 0 END)                                                       AS DataPages,
        SUM(ps.used_page_count)                                                    AS UsedPages
    FROM sys.dm_db_partition_stats AS ps
    GROUP BY ps.object_id
),
idx AS (
    SELECT
        i.object_id,
        MAX(CASE WHEN i.index_id = 0 THEN 1 ELSE 0 END)    AS IsHeap,
        SUM(CASE WHEN i.index_id > 1 THEN 1 ELSE 0 END)    AS NonClusteredIndexes
    FROM sys.indexes AS i
    GROUP BY i.object_id
),
usage AS (
    SELECT
        us.object_id,
        SUM(us.user_seeks)   AS Seeks,
        SUM(us.user_scans)   AS Scans,
        SUM(us.user_lookups) AS Lookups,
        SUM(us.user_updates) AS Writes,
        MAX(CASE WHEN us.last_user_update > ISNULL(us.last_user_seek, '19000101')
                  AND us.last_user_update > ISNULL(us.last_user_scan, '19000101')
                 THEN us.last_user_update
                 ELSE ISNULL(CASE WHEN ISNULL(us.last_user_seek,'19000101') > ISNULL(us.last_user_scan,'19000101')
                                  THEN us.last_user_seek ELSE us.last_user_scan END, us.last_user_update)
            END)             AS LastUsed
    FROM sys.dm_db_index_usage_stats AS us
    WHERE us.database_id = DB_ID()
    GROUP BY us.object_id
)
SELECT
    s.name                                                         AS SchemaName,
    t.name                                                         AS TableName,
    z.RowCnt                                                       AS [Rows],
    CAST(CAST(z.ReservedPages AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2))           AS ReservedMB,
    CAST(CAST(z.DataPages AS BIGINT)     * 8 / 1024.0 AS DECIMAL(18, 2))           AS DataMB,
    CAST(CAST(z.UsedPages - z.DataPages AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS IndexMB,
    CAST(CAST(z.ReservedPages - z.UsedPages AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS UnusedMB,
    CAST(100.0 * z.ReservedPages
         / NULLIF(SUM(z.ReservedPages) OVER (), 0) AS DECIMAL(5, 2)) AS PctOfDB,
    CASE WHEN x.IsHeap = 1 THEN 'HEAP (no clustered index)' ELSE 'Clustered' END AS Storage,
    x.NonClusteredIndexes,
    ISNULL(u.Seeks, 0)   AS Seeks,      -- usage counters reset when SQL Server restarts
    ISNULL(u.Scans, 0)   AS Scans,
    ISNULL(u.Lookups, 0) AS Lookups,
    ISNULL(u.Writes, 0)  AS Writes,
    u.LastUsed,
    t.create_date        AS CreatedOn
FROM sys.tables  AS t
JOIN sys.schemas AS s ON s.schema_id = t.schema_id
JOIN sizes       AS z ON z.object_id = t.object_id
JOIN idx         AS x ON x.object_id = t.object_id
LEFT JOIN usage  AS u ON u.object_id = t.object_id
WHERE t.is_ms_shipped = 0
ORDER BY z.ReservedPages DESC;

/* ---------------------------------------------------------------------
   2. Database files
   --------------------------------------------------------------------- */
SELECT
    name                                                    AS LogicalName,
    type_desc                                               AS FileType,
    -- file columns are INT pages; cast to BIGINT before * 8 or large files overflow (Msg 8115)
    CAST(CAST(size AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2))               AS SizeMB,
    CAST(CAST(FILEPROPERTY(name, 'SpaceUsed') AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS UsedMB,
    CASE WHEN max_size = -1 THEN 'Unlimited'
         ELSE CAST(CAST(CAST(max_size AS BIGINT) * 8 / 1024.0 AS DECIMAL(18, 2)) AS VARCHAR(30)) END AS MaxMB,
    CASE WHEN is_percent_growth = 1 THEN CAST(growth AS VARCHAR(10)) + ' %'
         ELSE CAST(CAST(growth AS BIGINT) * 8 / 1024 AS VARCHAR(20)) + ' MB' END AS Growth,
    physical_name                                           AS FilePath
FROM sys.database_files;

/* ---------------------------------------------------------------------
   3. OPTIONAL - fragmentation and forwarded records for ONE table.
      Reads the table, so run it outside lab peak hours.
      Replace <TableName> and remove the comment markers.
   ---------------------------------------------------------------------
SELECT
    OBJECT_NAME(ps.object_id)                    AS TableName,
    i.name                                       AS IndexName,
    ps.index_type_desc,
    ps.page_count,
    CAST(ps.avg_fragmentation_in_percent AS DECIMAL(5,2)) AS FragPct,
    ps.forwarded_record_count                    -- high number on a HEAP = slow scans
FROM sys.dm_db_index_physical_stats(DB_ID(), OBJECT_ID('dbo.<TableName>'), NULL, NULL, 'SAMPLED') AS ps
LEFT JOIN sys.indexes AS i ON i.object_id = ps.object_id AND i.index_id = ps.index_id
ORDER BY ps.index_id;
--------------------------------------------------------------------- */
