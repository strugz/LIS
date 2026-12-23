# LIS — Laboratory Information System (legacy workspace)

This is the source workspace for Marsman Drysdale's **Laboratory Management System / Lab-I**. The LIS
connects clinical laboratory analyzers to a SQL Server database. It receives and sends orders and results,
manages specimens, QC and results entry, and prints reports with Crystal Reports.

| | |
|---|---|
| Language | Visual Basic 6 (88 projects: 19 EXE, 68 ActiveX DLL, 1 OCX), plus one C# service |
| Database | SQL Server (`LABCLMMRH`): 126 tables, 353 stored procedures, 8 views |
| Reporting | Crystal Reports (`.rpt`, around 470 templates) |
| Protocols | ASTM, HL7, and vendor-specific serial and TCP framings |
| Status | Legacy, in maintenance. A C#/.NET rebuild of instrument communication is planned. |

## Projects

```
LIS/
├── LIS Main Application/
│   ├── New Lab-I System v2/     Main EXE "Laboratory Management System" (HostInterface.vbp → Interface.exe)
│   ├── Host Plugins/            ~55 analyzer plugins, Host_<Instrument>.dll, each exposing MessageDef
│   ├── ComSet/                  Comm-port settings DLLs (ComSet, ComSetLMS)
│   ├── HostForms_SA v2/         Sample/registration forms + Crystal report templates
│   ├── HostFomrs_RE/ HostForms_QC/ HostForms_RS/   Results-entry, QC, result-search form DLLs
│   ├── BCSET/ HostCAL/ HostDBCon/ HostSTKS/ vbGraph/   Barcode, calc formulas, DB connection, STKS, graph OCX
│   ├── TCPIPConnector/          C# Windows service: TCP↔serial bridge
│   └── LIS Simulator/           Instrument simulators and test tools
├── iResult Monitor/             LMS Director (result monitor), PROC_iResult.dll, LMSwebservices.dll
├── PDFprint/                    Tray app that renders approved results to PDF
├── LISDatabaseSchema/           Full SQL Server schema script (UTF-16)
├── ReportingSample/             Sample Crystal report
├── tools/vb6_graph_extract.py   VB6/SQL/Crystal → knowledge-graph extractor
└── graphify-out/                Generated knowledge graph (graph.html, GRAPH_REPORT.md, graph.json)
```

## Architecture in one picture

```
 Analyzer ──serial/TCP──▶ MSComm / Winsock / TCPIPConnector
                              │
                              ▼
            Interface.exe (HostInterface.vbp, modMain.bas)
              │  CreateObject("<Host_X>.MessageDef")      ← plugin per analyzer
              │  CreateObject("HostForms2_SA.ClassForms") ← form DLLs
              │  CreateObject("BCSET.Barcode"), ComSet.ComSettings, PROC_iResult ...
              ▼
        SQL Server (sp_* procedures) ◀── Crystal Reports (sp_rpt*) ◀── PDFPrint / LMS Director
```

## Knowledge graph

The workspace is indexed with [graphify](https://github.com/safishamsi/graphify). Open
`graphify-out/graph.html` in a browser, or read `graphify-out/GRAPH_REPORT.md`.

Rebuild the graph after changing code (Windows PowerShell, from this folder):

```powershell
python tools/vb6_graph_extract.py . graphify-out/.graphify_vb6.json
```

Then run `/graphify` in Claude Code. The `lis-graph` skill handles the merge. Query the graph:

```powershell
graphify query "which instrument plugins write results through sp_SetInstRequestInfo?"
graphify path "Host_ACLTOP" "sp_GetInstRequestInfo2"
```

## Building (VB6)

Open the `.vbp` file in the Visual Basic 6 IDE. Use `Group1.vbg` for project groups. Compile with
**binary compatibility** for plugin DLLs, then register them with `regsvr32`. The main app finds plugins
through the registry (`HKCU\Software\VB and VBA Program Settings\ComSet\Control n\Plug-Ins`).

## Computed exams

Formulas, including eGFR (CKD-EPI 2021), are set in **Program Setup > Computation Settings**. The eGFR code is in
`HostForms_SA v2/modEGFR.bas`; other `FORMULA(...)` entries use `HostCAL`. Update every workstation in a site
before saving an eGFR formula. Details are in `CLAUDE.md`.

## Data handling

The spooler, log and message folders hold real patient results. Don't commit, share or upload them. See
`.claude/rules/data-safety.md`.
