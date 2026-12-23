/* =====================================================================================
   SampleLink - 04 Test checks (run on the TEST database only)
   -------------------------------------------------------------------------------------
   A. Regression: unlinked samples must return EXACTLY what they returned before 02_*.
   B. Feature: a linked tube runs both sections, each on its own host.
   Replace every <...> placeholder before running.
   ===================================================================================== */

/* ---------------- A. Regression snapshot --------------------------------------------
   1. BEFORE running 02_*, capture the output for a few ordinary (unlinked) samples.
   2. AFTER running 02_*, run the same EXECs into #after and compare.
      Both EXCEPT queries must return 0 rows.
   ------------------------------------------------------------------------------------- */
IF OBJECT_ID('tempdb..#gi2') IS NULL
    SELECT TOP 0 a.InstrumentID, a.HostID, a.SampleNumber, a.Rack, a.CassPos, a.TestReq, a.[Status],
           c.RequestDate, c.RequestBy, c.RequestLocation, c.RequestWard, c.RequestRoom, c.RequestAge,
           c.RequestPriority, c.RequestPType, c.RequestComment, c.RequestStatus, c.RequestPhysicianID,
           c.Reserve1, c.Reserve2, c.Reserve3, c.Reserve4, c.Reserve5,
           d.PID, d.PDISPLAYNAME, d.PGENDER, d.PDOB, d.PLNAME, d.PFNAME, d.PMNAME, a.Specimen, a.Dilution,
           b.RVStatus, a.Specimen AS SpecimenRun, a.Runcount, a.SID2, CAST('0' AS VARCHAR(3)) AS PeriodRun
    INTO #gi2
    FROM tbLabInstrumentRequest2 a
    LEFT JOIN tbLabRequestValues b ON a.SampleNumber = b.RVSampleID
    LEFT JOIN tbLabRequestMaster c ON b.RVRequestID = c.RequestID
    LEFT JOIN tbPatientData d ON c.RequestPID = d.PID

-- run once BEFORE 02 into #before, once AFTER 02 into #after:
-- SELECT * INTO #before FROM #gi2 WHERE 1 = 0
-- INSERT INTO #before EXEC sp_GetInstRequestInfo2 '<HostID>', '<UnlinkedSampleNo>', '<InstrumentID>'
-- SELECT * INTO #after FROM #gi2 WHERE 1 = 0
-- INSERT INTO #after  EXEC sp_GetInstRequestInfo2 '<HostID>', '<UnlinkedSampleNo>', '<InstrumentID>'
-- SELECT * FROM #before EXCEPT SELECT * FROM #after   -- expect 0 rows
-- SELECT * FROM #after  EXCEPT SELECT * FROM #before  -- expect 0 rows

/* ---------------- B. Feature check ---------------------------------------------------- */

-- 1. Objects exist and the feature is still OFF
SELECT name, type_desc FROM sys.objects
WHERE name IN ('tbLabSectionLinkConfig','tbLabSampleLink','tbLabSampleLinkLog','vw_LabSampleLinkPairs','sp_LabSampleLink_Build')
SELECT * FROM dbo.tbLabSectionLinkConfig
SELECT COUNT(*) AS ActivePairs FROM dbo.vw_LabSampleLinkPairs      -- 0 until a config row is Active

-- 2. Turn on the Chemistry + Immunology pair (TEST DB)
-- UPDATE dbo.tbLabSectionLinkConfig SET Active = 1 WHERE ConfigID = <id>

-- 3. Register a request with Chemistry AND Immunology tests on the same specimen, check it in
--    from the LIS, then:
DECLARE @Req VARCHAR(20) = '<RequestID>'
SELECT RVSectionID, RVSampleID, RVTestID, RVStatus FROM tbLabRequestValues WHERE RVRequestID = @Req
SELECT * FROM dbo.tbLabSampleLink WHERE RVRequestID = @Req           -- expect 1 row (Chem no. <-> Immuno no.)
SELECT InstrumentID, HostID, SampleNumber, TestReq, [Status]
FROM tbLabInstrumentRequest2
WHERE SampleNumber IN (SELECT RVSampleID FROM tbLabRequestValues WHERE RVRequestID = @Req)

-- 4. ONE barcode on the DXC500 (Chemistry and Immunology on the same host):
-- EXEC sp_GetInstRequestInfo2 '<DXC500HostID>', '<ChemSampleNo>',   'DXC500'   -- ALL tests (Chem + Immuno),
--                                                                               -- every row's SampleNumber = Chem no.
-- EXEC sp_GetInstRequestInfo2 '<DXC500HostID>', '<ImmunoSampleNo>', 'DXC500'   -- same tests, under the Immuno no.
--    Compare with an UNLINKED Chemistry-only request: its output must not change (section A).

-- 5. "Sent" on the DXC500 - the LIS runs these two in this order:
-- EXEC sp_RequestValues_Update '<ChemSampleNo>', '2', '<UserID>', '<DXC500HostID>', ''
-- EXEC sp_SetInstRequestInfo4 '<DXC500HostID>', '<ChemSampleNo>', '', '', '2', '0'
-- SELECT RVSectionID, RVSampleID, RVStatus FROM tbLabRequestValues WHERE RVRequestID = @Req
--    expect Chemistry = 2 and Immunology = 2; every DXC500 row of both numbers marked sent

-- 6. Results: send results for the tube from the LIS Simulator (DXC500 reports them all under the
--    Chemistry number), then check that each section was credited by its own tests:
-- SELECT RVSectionID, RVSampleID, RVStatus FROM tbLabRequestValues WHERE RVRequestID = @Req
--    expect both = 3. If ONLY Immunology results were sent first, Chemistry must still be 2.

-- 7. Test codes must match: the exam names the DXC500 reports must equal TestReq of the rows.
-- SELECT d.ExamName, r.TestReq
-- FROM tbLabInstrumentResults2 m
-- INNER JOIN tbLabInstrumentRValues2 d ON d.ResultID = m.ResultID
-- LEFT JOIN tbLabInstrumentRequest2 r ON r.HostID = m.HostID AND r.TestReq = d.ExamName
--      AND r.SampleNumber IN ('<ChemSampleNo>', '<ImmunoSampleNo>')
-- WHERE m.SampleNumber = '<ChemSampleNo>'                -- any NULL TestReq = a test that will not be credited

-- 8. Result Entry: open each section, or run:
-- EXEC sp_InstrumentResults_Select '<ChemSampleNo>'     -- Chemistry exams (+ any unrequested extras)
-- EXEC sp_InstrumentResults_Select '<ImmunoSampleNo>'   -- Immunology exams only, read from the Chem no.

-- 9. Edge cases worth one test request each:
--    a. Chemistry on SERUM + Immunology on a different specimen  -> NO link row expected
--    b. DXC500 reports an extra/calculated analyte (e.g. GFR)     -> shown under the tube number's section
--    c. Deactivate one link by hand, check in again               -> the link is NOT re-created
--    d. Feature switched off (Active = 0) with links in the table -> both tubes behave like today

-- 10. Anything that went wrong inside an additive block:
SELECT TOP 50 * FROM dbo.tbLabSampleLinkLog ORDER BY LogID DESC
