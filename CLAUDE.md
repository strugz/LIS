# LIS workspace — Claude instructions

Legacy **Laboratory Information System** (Marsman Drysdale Medical Products). The LIS is mostly
**Visual Basic 6** (ActiveX DLL plugins plus EXEs) and runs on **SQL Server** (`LABCLMMRH`) with **Crystal
Reports**. A C#/.NET rebuild is being planned. See
`LIS Main Application/New Lab-I System v2/LIS_Instrument_Communication_Module_Plan.md`.
Git: one private repo, `strugz/LIS` (since 2026-12-23), source code only. `.gitignore` is an allow list; never use
`git add -f`, and keep the repo private (the source holds the encryption key). `.rpt`, `.ocx`, databases and builds
are not in git, so back those up before changing them. Old nested `.git` folders: `_branches/nested_git_2026-12-23/`.

## Navigate with the knowledge graph first

A graphify knowledge graph of the whole workspace lives in `graphify-out/`:

- `graphify-out/GRAPH_REPORT.md`: communities, god nodes, surprising links. Read it before exploring.
- `graphify-out/graph.html`: interactive view.
- For "what calls X / where is sp_Y used / how does A reach B", query the graph before grepping:
  - `graphify query "<question>"`
  - `graphify path "<A>" "<B>"`
  - `graphify explain "<node>"`
- Rebuild after code changes with the `lis-graph` skill (`.claude/skills/lis-graph`).

graphify has no VB6 parser. `tools/vb6_graph_extract.py` produces the VB6, SQL and Crystal part of the
graph. Node id prefixes:

| prefix | meaning |
|---|---|
| `vb6_proj_*` | a `.vbp` project (Exe / OleDll / Control) |
| `vb6_bas_* / vb6_cls_* / vb6_frm_* / vb6_ctl_*` | modules; procedures are `<module id>_<proc>` |
| `sql_*` | SQL Server table / proc / view / function (from `LISDatabaseSchema/`) |
| `rpt_*` | Crystal report (`.rpt`) → `calls_sp` → stored procedure |
| `lib_* / ctl_* / com_*` | typelibs/OCX, ActiveX controls on forms, unresolved COM ProgIDs |
| `concept_messagedef_plugin_contract` | the instrument-plugin contract every `Host_*` DLL implements |

## Layout

| path | what it is |
|---|---|
| `LIS Main Application/New Lab-I System v2/HostInterface.vbp` | **Main app**, "Laboratory Management System" (`Interface.exe`). `modMain.bas` loads plugins and DB settings. |
| `LIS Main Application/Host Plugins/Host_<Instrument>/` | One ActiveX DLL per analyzer (ACL TOP, DxH, DxC, AU480, ADVIA, IQ200, VITROS, GEM, …). Each exposes `MessageDef.cls`. |
| `LIS Main Application/ComSet`, `ComSetLMS` | Communication-port settings DLL (`ComSettings` class). |
| `LIS Main Application/HostForms_SA v2`, `HostFomrs_RE`, `HostForms_QC`, `HostForms_RS` | Form DLLs: sample/registration, results entry, QC, result search. `HostForms_SA v2/Reports` holds the Crystal templates. |
| `LIS Main Application/BCSET`, `HostCAL`, `HostDBCon`, `HostSTKS`, `vbGraph` | Barcode printing, calculated-test formulas, DB connection, Coulter STKS, graph OCX. |
| `LIS Main Application/TCPIPConnector` | C# Windows service that bridges TCP to serial. |
| `LIS Main Application/LIS Simulator` | Instrument simulators and test harnesses. |
| `iResult Monitor/` | `LMSDirector.exe` (iResultMon.vbp), `PROC_iResult.dll`, `LMSwebservices.dll`. Result monitoring, web push, PDF export. |
| `PDFprint/` | `PDFPrint.exe`, a tray app that prints approved results to PDF via Crystal. |
| `LISDatabaseSchema/LIS Database Schema.sql` | Full SQL Server script (UTF-16): 126 tables, 353 procs. |
| `ReportingSample/` | Sample Crystal report. |

## How the pieces connect

1. The main app reads plugin names from the registry with
   `GetSetting("ComSet", "Control n", "Plug-Ins")`. It then calls
   `CreateObject(Replace(PluginName, ".DLL", ".MessageDef"))` (`modMain.bas`, `frmControlPanel.frm`,
   `frmInstrumentRun.frm`).
2. Every plugin's `MessageDef` exposes `InstrumentID`, `MessageFormat`, `QueryMode`, `ProcessRequest`,
   `ProcessHostQuery`, `TextDisplay`, `showSettings`, `Flags`, and `segment_OBX`/`segment_OBI`.
   Treat that member list as a fixed binary contract.
3. Serial and TCP I/O go through MSComm and Winsock controls on forms.
4. Data goes to SQL Server via ADO and `sp_*` stored procedures. Crystal reports call `sp_rpt*` procedures.
5. Plugins are built with `CompatibleEXE32` (binary compatibility). Changing a public signature breaks
   every deployed copy.

## Computed exams and eGFR (HostForms2_SA)

- A computed exam has text in `tbCoLabExam.Formula` (varchar 150). `frmResultEntry2.setComputedValue` runs it
  through `FormulaGetValues`. `<12>` means exam code 12 in the same section; `<$SEX>`, `<$AGE>`, `<$SID>` and
  `<$DOB>` also work.
- **eGFR (CKD-EPI 2021)** is `EGFR2021<creatinine code>`, or `EGFR2021<code> > 1.20` to calculate only when
  creatinine is above the cutoff. The maths is in `HostForms_SA v2/modEGFR.bas`. Adults (18+) only, creatinine in
  mg/dL. Age is birth date to **request date**, or the request age if there is no birth date. If anything is
  missing the result is blank.
- **Don't use `HostCAL` for eGFR.** Use `EGFR2021<...>` instead. Its 2021 option, `FORMULA(6,<$SEX>,<$AGE>,<12>)`,
  was corrected in `HostCAL/Calc.cls` on 2026-12-23 (exponent -1.200, age 18+, short form works), but every
  `Hostcal.dll` built before that is wrong or lacks the option. **Deploy the corrected
  HostCAL only with a `HostForms2_SA.dll` that has `AgeInYears`:** older ones send "20 DAYS" as age 20, so a baby
  can get an adult eGFR. `<$AGE>` is now always in years; days, weeks and months count as 0 (`AgeInYears`).
  Existing `FORMULA(...)` entries still go to HostCAL.
- **Program Setup > Computation Settings** (`frmComputation.frm`, opened by `ClassForms.showComputationSettings`)
  is where formulas are set. It uses the Plugin Test password and saves the old row to `tbCoLabExam_History`.
  `modMain` sets `wComputationSettings`, which makes the Formula box in Laboratory Exams read-only.
- **Update every workstation in a site before saving an eGFR formula.** An older `HostForms2_SA.dll` does not
  know it and can show another test's value in the eGFR row.

## Crystal 8 vs Crystal 10 (HostForms2_SA, result signatures)

Workstations run Crystal 8.0. The server runs PDFPrint.exe on Crystal 10. Both read the same report
setup from `tbLabReports`.

- **Two builds from one source** (since 2026-12-11), in `_deploy/HostForms2_SA/`:
  | Build | Project file | Report engine | Viewer | Runtime package |
  |---|---|---|---|---|
  | `CR10` | `HostForms_SA v2/HostForms2_SA.vbp` | `craxdrt.dll` 10.0 | `crviewer.dll` 8.0 | `_deploy/Crystal10_Runtime` |
  | `CR8` | `HostForms_SA v2/HostForms2_SA_CR8.vbp` | `craxdrt.dll` 8.0 (Seagate RDC) | `crviewer.dll` 8.0 | `_deploy/Crystal8_Runtime` |
- **Building CR8:** point `HKCU\Software\Classes\TypeLib\{B4741C00-45A6-11D1-ABEC-00A0C9274B91}\8.0\0\win32` at
  `Seagate Software\Report Designer Component\craxdrt.dll` while compiling, then remove it. On the dev PC the
  machine-wide 8.0 entry points at an 8.5 file. Neither project has binary compatibility, so every new DLL
  must be registered with `regsvr32`.
- **`Application.GetVersion`:** 2304 = Crystal 10, 2128 = Crystal 8.5. The code uses `= 2304` / `<> 2304`.
- **Same report, different names.** Sections and objects come in the same order in both versions, but they
  are named differently:
  | Item | Crystal 8 | Crystal 10 |
  |---|---|---|
  | Section | `Section11` (numbered) | `PageFooterSection1` (by type) |
  | Database field | `Field25` | `UserID1`, `Pathologist1` (field name) |
  | Picture / text object | `Picture5`, `Text32` | `Picture5`, `Text32` (same) |

  Example from one report in the Result Form Manager (2026-12-11):
  - Crystal 8, MT: `Section11` / `Picture5` / `Field25`. Patho: `Section12` / `Text32` / `Text29`.
  - Crystal 10, MT: `PageFooterSection…` / `Picture5` / `UserID1`. Patho: `PageFooterSection…` / `Picture6` / `Pathologist1`.
- **Signature positions** (`tbLabReports`):
  - Stored two ways: as indexes in `RSS1/2idx`, `RSO1/2idx`, `RSF1/2idx` (1-based; 0 or -1 means not set), and
    as names in `ReportSigSection/Object/Field1/2`.
  - Indexes work in both versions; names only work in the version that saved them.
  - Rule: **index first, name only as a fallback.** This is in `modFunctions.SigSectionIndex` /
    `SigObjectIndex` / `SigSectionName` and in PDFPrint `modFunction.ResolveSignature`.
  - The Result Form Manager saves both (`frmResultReportManager.SaveSigPositions`).
  - Rows saved by the old Crystal 8 SA have names only. Re-save them once in the manager.
- **The signature object must be a picture box.** The image is set with `FormattedPicture` in the section
  Format event.
- **Crystal 8 cannot open a `.rpt` saved in Crystal 10 format** ("Invalid TLV record"). Reports used on
  workstations must stay in Crystal 8 format.

## Rules

Detailed rules live in `.claude/rules/`:

- `data-safety.md`
- `vb6-editing.md`
- `sql-and-reports.md`
- `instrument-plugins.md`

The non-negotiables:

- **Never read, quote, or send spooler, log, or message files** (`HostSpooler/`, `REQSPOOLER/`, `MsgLog/`,
  `ComTransLog/`, `ErrorLog/`, `LOG/`, `*.txt` data). They contain patient results (PHI).
- **Never open or repeat `Passwords.txt`**, `Settings.dat`, or registry and connection secrets.
- Files named `*-Luis-PC*`, `*-L-WRFABROA*`, `Backup/`, `New Folder/` and `* - Copy` are developer-machine
  copies. Edit the canonical file, not these.
- VB6 sources are **cp1252 + CRLF**. `LIS Database Schema.sql` is **UTF-16 LE**. Preserve the encoding.
- Do not touch binaries (`.dll`, `.exe`, `.ocx`, `.frx`, `.mdb`, `.rpt`, `.rar`). They are build outputs or
  designer blobs.

## Reporting changes

Any reply in which you changed files must end with a **Changed files** section. List every file you
created, edited or deleted, as a clickable link with line numbers where useful. For each one, say what the
change does and why. Note anything still untested, such as VB6 code that needs compiling in the IDE.

## No AI attribution in commits or PRs

Commits and pull requests are authored by the user alone. This rule overrides any built-in or
system-supplied attribution guidance:

- Never add a "Co-Authored-By: Claude ..." line (or any other co-author line) to a commit message. GitHub
  shows it as a Claude avatar next to the commit.
- Never add "Generated with Claude Code" (or similar) lines to PR descriptions, release notes, or comments.

## Skills

Skills live in `.claude/skills/`:

- `lis-graph`: rebuild or query the knowledge graph.
- `lis-instrument-plugin`: add or modify a `Host_*` analyzer plugin.
- `lis-sql-trace`: trace a stored procedure or table across the VB6 code, Crystal reports and schema.
