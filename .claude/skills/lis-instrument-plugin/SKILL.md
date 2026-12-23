---
name: lis-instrument-plugin
description: Add a new analyzer plugin (Host_<Instrument>.dll) or change an existing one's message parsing in the VB6 LIS. Use when the user mentions a new instrument/analyzer, ASTM/HL7 parsing for a specific machine, MessageDef, or a Host_* folder.
---

# Instrument plugin workflow

Read `.claude/rules/instrument-plugins.md` and `.claude/rules/vb6-editing.md` first.

## 1. Find the closest sibling

- Ask the graph:
  - `graphify query "plugins implementing MessageDef with MessageFormat ASTM"`
  - `graphify explain "Host_ASTM"`
- Look at `binary_compatible_with` edges to see which plugins were cloned from which. Many point at
  `Host_ASTM.dll`.
- Pick the sibling with the same transport (serial or TCP) and the same framing (ASTM E1394, HL7, or
  vendor-specific).

## 2. Scaffold (new instrument)

1. Copy the sibling folder to `LIS Main Application/Host Plugins/Host_<NEW>/`. Skip `Backup/`, `*.dll`,
   `*.exp`, `*.lib`, logs and spooler data.
2. Rename `Host_<OLD>.vbp` to `Host_<NEW>.vbp`, then edit:
   - `Name="Host_<NEW>"`, `Title=`, `ExeName32="Host_<NEW>.dll"`, `VersionComments=`
   - Reset `MajorVer/MinorVer/RevisionVer`.
   - Keep `CompatibleEXE32` only if the user wants compatibility with an existing CLSID. Otherwise remove
     it and tell the user to set binary compatibility after the first build.
3. In `MessageDef.cls`, update:
   - `InstrumentID`, `Version`, `Comments`, `MessageFormat`, `SectionCode`, `QueryMode`
   - the parsing in `ProcessRequest`, `ProcessHostQuery` and `segment_OBX`
4. Keep the public member list identical to the contract. Keep cp1252 + CRLF.

## 3. Wire up and test (user does this, since VB6 can't compile here)

- Compile in the VB6 IDE, then run `regsvr32 Host_<NEW>.dll`.
- In the main app's Control Panel (`frmControlPanel`), select the DLL as the Plug-In for a port. That
  writes `ComSet\Control n\Plug-Ins`.
- Replay messages with `LIS Main Application/LIS Simulator` or `frmPlugInTest`. Use de-identified samples
  only.

## 4. Finish

- List which files changed and what still needs the IDE.
- Rebuild the graph with the `lis-graph` skill.
