# SampleLink: one tube label for Chemistry and Immunology

This is a database-only change. It does not modify the LIS application or any instrument plugin.

## The problem it fixes

The **DXC500** runs both Chemistry and Immunology tests on one machine and one HostID. The LIS splits requests by section, so one serum tube gets **two sample numbers and two barcodes**. Scanning the Chemistry barcode returns only the Chemistry tests, and the Immunology tests need the second barcode.

## What SampleLink does

When a request has tests in two linked sections on the same specimen, check-in pairs the two sample numbers. Then:
- **One barcode runs everything.** Scanning either barcode on the DXC500 returns the tests of both sections in one order, under the number on the tube.
- **Results go to the right section.** The DXC500 reports everything under that one number. Each result is credited to the section that requested that test.
- **Separate analyzers also work.** If the two sections ever run on separate analyzers, each analyzer receives only the tests routed to its own HostID.

## Files

| File | What it does |
|---|---|
| `01_SampleLink_NewObjects.sql` | Creates the new objects: 3 tables, 1 view and 1 procedure. It does not touch any existing object. The config table starts empty, so the feature is off. |
| `02_SampleLink_AlterExisting.sql` | Regenerates 12 existing procedures from their original text. Each one keeps its original statements unchanged and gets added `-- [SampleLink]` blocks that only run for linked samples. |
| `03_SampleLink_Rollback.sql` | Restores the 12 original procedures exactly and drops the new view and procedure. |
| `04_SampleLink_TestChecks.sql` | Checks for the test database: the regression snapshot and the feature walkthrough. |

`02` and `03` were generated from `LISDatabaseSchema/LIS Database Schema.sql` (dated 10/28/2026). A check confirmed that removing the `[SampleLink]` blocks from `02` gives back every original procedure character for character.

On 11/06/2026 they were checked against the schema extracted from the DXC500 hospital (`LISDatabaseSchema/LIS Database Schema 2.sql`, database `LABCLMMRH`, compatibility level 100 = SQL Server 2008). That schema is identical to the 10/28 dump apart from the "Script Date" comments. Regenerating `02` and `03` from it gives byte-identical files, and none of the new object names already exist there.

## Safety model

1. Every added block starts with `EXISTS (SELECT 1 FROM vw_LabSampleLinkPairs WHERE SampleNumber = ...)`. The view only shows active links of active section pairs.
2. A sample number with no link runs the original statements unchanged.
3. Kill switch: `UPDATE tbLabSectionLinkConfig SET Active = 0`. The view empties and every procedure goes back to its original behaviour, without a redeploy.
4. Every added write is wrapped in `TRY/CATCH`, and errors go to `tbLabSampleLinkLog`. An ordinary error inside an added block never stops check-in or result saving.
   - **Exception:** if the caller's transaction is already doomed (a deadlock or `XACT_ABORT`), the error is re-raised so the caller can roll back, exactly as the original procedure would. iResult saves results inside a transaction, so this matters.

## Deploy order (test database first)

1. Run `EXEC sp_helptext '<proc>'` on the live server for each procedure in `02`, and compare it with the schema dump. If any differ, regenerate `02` and `03` from the live text.
2. Back up the database.
3. Take the regression snapshot from `04`, section A ("before").
4. Run `01`, then `02`. Nothing changes yet, because no config row is active.
5. Take the regression snapshot from `04`, section A ("after"). Expect 0 differences.
6. Insert the Chemistry and Immunology row into `tbLabSectionLinkConfig` and set `Active = 1`.
7. Walk through `04`, section B, with the LIS Simulator.

## What the procedures do for a linked sample

| Procedure | Called by | Added behaviour |
|---|---|---|
| `sp_LabSampleLink_Build` (new) | check-in | Pairs the request's sample numbers for each active section pair, when both are the same tube. The specimen comes from each tube's own `tbLabInstrumentRequest2` rows. It also deactivates links whose sample numbers the request no longer uses, and never re-creates a pair you deactivated by hand. |
| `sp_CheckInByReq_update`, `sp_CheckInBySmpl_update`, `sp_tbLabRequestValues_insert` | Registration, check-in | One added line: `EXEC sp_LabSampleLink_Build` |
| `sp_GetInstRequestInfo2` | Host query (`GetSampleRequest`) | Adds the linked sample's tests on **this HostID**, returned under the **scanned** number, because plugins send field 1 as the order ID |
| `sp_GetInstRequestValidate` | `frmReceiveData.GetAvailableRequests` | Treats a linked number as valid on the partner's host |
| `sp_SetInstRequestInfo4` | After an order is sent | Marks the linked rows on this host as sent, and sets the linked section's `RVStatus` to 2. When the scanned sample has no tests on this host, it also restores the scanned section to 3 (has result) if that section already has results from its own hosts. This undoes the drop that the unchanged `sp_RequestValues_Update` causes just before. |
| `sp_SetInstRequestInfo5` | Instrument Run screen | Same status change for the linked rows on this host |
| `sp_InstrumentRequestStatus_Update3` | iResult (once per exam) | Increments the run count of the matching test, and sets `RVStatus` 3 for whichever section requested **this test** on this host (scanned or partner). On the DXC500 this is what credits each section separately. |
| `sp_RequestValuesInst_Update` | iResult (per result) | Sets "has result" from the result header only when that host runs this section alone (separate analyzers). On a shared analyzer like the DXC500 it leaves the decision to `Update3`, because the header alone can't tell which section a result is for. |
| `sp_InstrumentResults_Select` | Result Entry | Shows each section its own results, even when they are stored under the partner number. On a host that runs only this section, every result shows, as today. On a shared host (DXC500), a result belongs to the section that requested that exam (matched on `InstExamName`, or any name sharing its `GlobalExamCode`). An extra or calculated analyte nobody requested stays with the number the DXC500 reported, as it does today. |
| `sp_InstResult2Used_Update2` | Result Entry save | Sets or clears the "used" flags only on this section's results, using the same rule |
| `sp_GetInstRequestRerun` | Rerun download | Returns the number the analyzer already knows |

## Known limits

- **The DXC500 must use host-query mode** (it asks the LIS for orders when it reads a barcode). In batch "ALL" download mode, orders still go out under each section's own number.
- **Test codes must match.** On a shared analyzer, crediting a result to a section relies on the exam name the DXC500 reports matching `TestReq` in `tbLabInstrumentRequest2`. The existing run-count update already relies on this. Check it once with `04`, section B, step 7.
- `sp_RequestValues_Update` was left untouched, so it keeps its logs. When a tube is scanned on the partner's analyzer:
  - **Scanned section already has results:** `sp_SetInstRequestInfo4` puts it straight back to 3 in the same send.
  - **Scanned section has no results yet:** it shows "on going" (2) instead of "checked in" (1) until its own analyzer runs it.
  - **Logs:** it also gets a "PROCESS / On Going Test" log entry.
- Raw analyzer results are stored under the number the analyzer reported. Screens that read `tbLabInstrumentResults2` with inline SQL (iResult Monitor viewer) show them under that number. Final results and reports are unaffected.
- Links are built at check-in.
  - **Requests checked in before the pair was activated:** run the backfill example at the end of `01`.
  - **A sample number changed after check-in** (`sp_tbLabRequestValuesSampleID_Update` does not call the builder): run `EXEC sp_LabSampleLink_Build '<RequestID>'`. It deactivates the old link and creates the new one.
