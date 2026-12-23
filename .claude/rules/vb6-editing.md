---
description: Conventions for editing Visual Basic 6 sources (.bas .cls .frm .ctl .vbp .vbg)
paths:
  - "**/*.bas"
  - "**/*.cls"
  - "**/*.frm"
  - "**/*.ctl"
  - "**/*.vbp"
  - "**/*.vbg"
---

# VB6 editing rules

- **Encoding:** VB6 files are Windows-1252 with CRLF line endings. Never write UTF-8 BOMs or LF-only
  lines, or the IDE will corrupt the file. After an edit, check with `file <path>` and expect "CRLF".
- **Designer header:** in a `.frm` or `.ctl`, everything above the last `Attribute VB_*` line is
  designer data. It pairs with the binary `.frx`/`.ctx`. Don't hand-edit control blocks or `OleObjectBlob`
  offsets. Change UI in the IDE, or tell the user it needs the IDE.
- **Canonical files:** edit the file that the `.vbp` lists. The copies are dead:
  - `*-Luis-PC.*`, `*-L-WRFABROA*.*`
  - `Backup/`, `New Folder/`, `* - Copy/`
- **Shared modules:** `clsBlowfish.cls`, `modCreateDNS.bas` and others exist as identical copies in many
  projects. Check the graph (`identical_copy` edges) and decide with the user whether a fix goes in one
  copy or all of them.
- **Public members of OleDll classes** (`MessageDef`, `ClassForms`, `ComSettings`, `Barcode`,
  `ClassProcess`) form a binary-compatible COM interface. Don't rename, reorder or retype them. Add new
  members at the end only.
- Keep `Option Explicit`. Match the existing style: Hungarian-ish prefixes, `On Error GoTo` handlers, and
  `GetSetting`/`SaveSetting` for config.
- You cannot compile or run VB6 here. Say so plainly and don't claim a change is tested. Suggest how the
  user can verify it in the IDE or the LIS Simulator.
- After non-trivial changes, rebuild the graph with the `lis-graph` skill.
