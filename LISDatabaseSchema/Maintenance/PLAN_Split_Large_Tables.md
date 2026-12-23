# Plan: speed up the LIS database without changing the .exe

**Live database:** `LABCGH` on SQL Server 2012 SP1 **Standard**. 8 GB RAM, 8 CPUs, 34.2 GB of data in 120 tables, and **every table is a heap** (no clustered index).

**Status:** plan only, nothing run yet. Measured on 10 Nov 2026 with `01_Check_Table_Sizes.sql` and `02_Phase0_Server_Checks.sql`. SQL Server started at 07:42 that day, so the usage counts below cover about 9.5 hours.

## Ground rules

1. **Database only.** No new `.exe`/`.dll`. Server settings (step 1) also need the client's approval.
2. **The server is already slow.** Every step must cost as little as possible.
   - Heavy steps run only in an agreed low-traffic window.
   - `sp_rename` is used instead of copying data.
   - Data moves in small batches (2,000 rows, then `WAITFOR DELAY`), and the job can stop and resume.
   - Every DDL statement starts with `SET LOCK_TIMEOUT 5000`, so it gives up instead of blocking the lab.
3. **Standard edition limits.** There are no online index builds and no partitioning. A clustered index build locks its table until it finishes, so each one runs alone in a window, smallest tables first.
4. **Running instruments must behave exactly as they do today.**
   - Procedure changes are opt-in, switched on per table.
   - Each original statement is kept word for word.
5. **Rehearse on a restored copy, and have a rollback for every step.**
6. **Measure again after each step** by re-running script 01 and comparing reads, writes and size.

## What the live numbers show

| Table | Rows | Size | Activity in about 9.5 h | Problem |
|---|---|---|---|---|
| tbLabInstrumentRValues2 | 83 k | 70 MB (45 MB index) | **62,320 writes**, 6,849 full scans | Work-queue table. Deleted rows leave empty pages in a heap, so it bloats. This is what the disabled `Rebuilding_Results2_RValues2` job keeps rebuilding. |
| tbLabInstrumentResults2 | 8 k | 6 MB | 3,244 writes, 30 k lookups | Same pattern, and the same rebuild job |
| tbCoLabRequestExam | 970 | 0.3 MB | **2,089,386 full scans** | About 60 full scans a second, wasting CPU |
| tbColabExam | 1.4 k | 0.3 MB | **1,054,715 full scans** | Same |
| tbLabRequestValues | 3.8 M | 1.7 GB (1.47 GB index, 8 indexes) | 2.1 M searches + 2.06 M row lookups | Almost every search needs a second lookup to fetch its row |
| tbLabRequestMaster | 1.5 M | 0.5 GB | 2.06 M searches | Same |
| tbLabSpecimenLog | 11.1 M | 1.1 GB | 2.05 M searches + 2.05 M row lookups | Same |
| **tbLabInstrumentRequest2** | **15.0 M** | **7.2 GB (6.0 GB index, 9 indexes)** | 117,676 writes, 64 k searches | Largest active table. Every write updates 9 indexes, and its indexes alone are about the size of the server's RAM. |
| tbPatientValues2 | 17.1 M | 2.6 GB | 17 k writes, 12 k searches | Moderate. Later step. |
| tbLog | 18.2 M | 5.1 GB, no index | 12 k writes, 0 reads | Insert-only. Fine until someone opens a sample's log. |
| Unused archives | — | **≈ 13 GB** | 0 reads | `tbLog_History` 8.7 GB, `tbLabInstrumentRValuesArchive` 3.0 GB, `tbLabInstrumentRequest2Archive` 0.9 GB, `tbLabInstrumentResultsArchive` 0.4 GB. They only make backups bigger. |
| tbLabReports | 85 | 148 MB | 9,741 full scans | Probably report files stored in rows and re-read often. Investigate. |

**Server findings**

- **No full backup of LABCGH since 24 Sep 2026**, even though the `DailyBackup` job reports success every night.
- `max server memory` is unlimited on an 8 GB machine, so SQL Server can starve Windows.
- MAXDOP 0 with a cost threshold of 5: even small queries run in parallel.
- The data file grows 1 MB at a time while only 941 MB is free inside it.
- A disabled **`Archiving`** job last ran on 10 Dec 2024.
- Recovery model is SIMPLE. D: has 421 GB free.

## Step 0: safety first (blocker; read-only, plus one backup after hours)

- [ ] Find out why the `DailyBackup` maintenance plan isn't backing up LABCGH, and fix it.
- [ ] Take a manual backup: `BACKUP DATABASE [LABCGH] ... WITH COPY_ONLY, COMPRESSION, CHECKSUM`. Then run `RESTORE VERIFYONLY` on the file.
- [ ] Restore that backup on another machine. That copy is the rehearsal database for every later step.
- [ ] Read the step text of the disabled jobs `Archiving` and `Rebuilding_Results2_RValues2`. Ask the client why `Archiving` was switched off in Dec 2024.

## Step 1: instant settings (window, seconds, no data moves)

- [ ] `max server memory` → **6144 MB**, leaving about 2 GB for Windows. No restart needed.
- [ ] Data file growth from 1 MB → **256 MB**, and log growth from 10 % → 256 MB.
- [ ] After a few days of watching: MAXDOP → **4**, cost threshold → **50**. Do this as a separate change, so its effect can be seen on its own.
- Rollback: set each value back. Each change takes effect at once.

## Step 2: clustered index on the small busy tables (window, seconds each)

All are under 100 k rows, so each build takes seconds even on this server.

- [ ] tbLabInstrumentRValues2, tbLabInstrumentResults2. This should end the need for the manual rebuild job.
- [ ] tbCoLabRequestExam, tbColabExam, tbLabProfileExams, tbLabClassExams
- [ ] tbLabRequestLockInfo, tbLabUsers, tbPhysician
- [ ] `LabUnprocessed_*` buffer tables (CHEM, HEMA, IMMU, COAG, MCRO)
- The key column for each table is chosen from the procedures and inline SQL that read it (script 04).
- Watch for one week. If tbLabInstrumentRValues2 stays small, retire the rebuild job.
- Rollback: `DROP INDEX`. The table becomes a heap again, which also takes only seconds.

## Step 3: clustered index on the busy mid-size tables (one table per night)

Each build locks its table and also rebuilds that table's nonclustered indexes. Time each one on the rehearsal copy first.

| Order | Table | Proposed key | Note |
|---|---|---|---|
| 1 | tbLabRequestMaster (1.5 M) | `RequestID` | Smallest of the three |
| 2 | tbLabRequestValues (3.8 M) | `RVID` (identity) | Then drop duplicate indexes. 1.47 GB of index on 0.22 GB of data. Decide from a full week of usage stats. |
| 3 | tbLabSpecimenLog (11.1 M) | `SampleID, TransDate` | Largest of the three. Needs the longest window. |

## Step 4: split tbLabInstrumentRequest2 (window, interfaces paused about 10 min)

The live table keeps only what instruments need. History stays readable through a view.

1. Start from what the disabled `Archiving` job did. Note that `tbLabInstrumentRequest2Archive` already holds 11.8 M rows from 2023.
2. `sp_rename 'tbLabInstrumentRequest2', 'tbLabInstrumentRequest2_Arc'`. Instant, nothing copied.
3. Create a new, empty `tbLabInstrumentRequest2`: same columns, a clustered index, and about 3 nonclustered indexes instead of 9.
4. Move back **every pending row** plus the last N days, 2,000 rows per batch.
5. Create `vw_tbLabInstrumentRequest2_All` (live UNION ALL archive). Search procedures switch to it one at a time, opt-in.
6. A nightly job moves aged, finished rows to `_Arc` in small batches, inside the window only.

**Needs the lab's OK.** Result Search (`frmSearchResult2`) won't find `SID2` for samples older than the retention window, because the .exe queries this table directly.

Rollback: move the live rows back, drop the new table, rename `_Arc` back, drop the view.

## Step 5: later, only if still needed

- **tbPatientValues2:** split it the same way. `sp_ResultValues_Delete` gets a guard that moves an archived sample back to the live table before it is edited.
- **tbLog:** add an index on `LOGREFNUM` if the sample log screen is slow.
- **About 13 GB of unused archive tables:** move them to a separate archive database after a verified backup. This shrinks the nightly backup.
- **tbLabReports:** find out what is stored there and why it is read in full so often.

## Outside "database only" (recommend to the client)

- Patch SQL Server 2012 from SP1 to SP4. SP1 is many years of fixes behind.
- More RAM. 8 GB is small for a 34 GB database where one table's indexes alone take 6 GB.

## Scripts

| # | Script | When | Status |
|---|---|---|---|
| 01 | Table sizes | any time, read-only | done |
| 02 | Server checks | any time, read-only | done |
| 03 | `03a` backup, `03b` memory + growth, `03c` parallelism, `03_Rollback` | window; 03c a few days after 03b | written, not run |
| - | `06_Search_Timeout_sp_Searchlist2.sql` + `06_Rollback_sp_Searchlist2.sql`: Result Search TIMEOUT, date filter, installs off | backup first, quiet time | written 2026-12-23, works on the dev laptop's database, not run at the client |
| 04 | Clustered indexes on small tables (+ rollback) | window | to write |
| 05 | Clustered indexes on mid-size tables, one file each (+ rollback) | window, one per night | to write |
| 06 | tbLabInstrumentRequest2 split, view and aging job (+ rollback) | window, after the lab's OK | to write |

## Questions for the client

1. Why isn't LABCGH in the nightly backup? Who maintains the maintenance plan?
2. What did the `Archiving` job do, and why was it disabled in Dec 2024?
3. Is there a daily low-traffic window, and can instrument interfaces pause for about 10 minutes in it?
4. How many months of instrument requests must stay live for Result Search?
5. Do they approve the server setting changes in step 1?
