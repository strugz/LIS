---
description: Patient-data (PHI) and secrets handling for the LIS workspace
---

# Data safety

This workspace contains **live laboratory data**. The HL7 and ASTM message dumps include patient names,
IDs and results.

- **Do not read, grep into, quote, summarize or upload** anything under these folders:
  - `HostSpooler/`, `REQSPOOLER/`, `MsgLog/`, `ComTransLog/`, `ErrorLog/`
  - `LOG/`, `Logs/`, `dxctrace/`, `hostorder/`, `SampleMessages/`
  - any `*.txt` or `*.log` beside an EXE

  If a message sample is needed to understand a protocol, ask the user for a de-identified one.
- **Secrets:** never open or echo these:
  - `Passwords.txt`, `Settings.dat`, `*.sys` license files
  - connection strings with passwords
  - Blowfish keys (`myKey`) in `clsBlowfish`/`modMain`

  Refer to them by name only.
- **Customer correspondence:** don't open these unless the user asks:
  - `LIS Simulator/CGH/`
  - `*Maintenance Letter*.docx`
  - `Incident Report.docx`
- The graph pipeline (`.graphifyignore`, `tools/vb6_graph_extract.py`) excludes all of the above. Keep it
  that way when you edit those files.
- Never paste file contents from this workspace into external services, web forms or gists.
