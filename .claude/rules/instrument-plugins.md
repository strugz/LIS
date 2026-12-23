---
description: Rules for Host_* analyzer plugin DLLs and the MessageDef contract
paths:
  - "LIS Main Application/Host Plugins/**"
  - "LIS Main Application/HostSTKS/**"
---

# Instrument plugins

- Each analyzer has its own `Host_<Instrument>/Host_<Instrument>.vbp`, built as an OleDll. The usual
  files are:
  - `MessageDef.cls`, the contract class
  - `modHost.bas`, the parsing helpers
  - `frmSettings.frm`, the per-instrument settings UI
- The main app loads the plugin dynamically with
  `CreateObject(Replace(PluginName, ".DLL", ".MessageDef"))`. The plugin name comes from the registry key
  `ComSet\Control n\Plug-Ins`. The ProgID `<ProjectName>.MessageDef` must therefore match the DLL name.
- **Contract members:** don't change their signatures.
  - `InstrumentID`, `Version`, `Comments`, `CompanyName`, `MessageFormat`, `SectionCode`, `QueryMode`
  - `ProcessRequest(myMessage, [OpTrans1], [OpTrans2])`, `ProcessHostQuery(AllMessage)`
  - `TextDisplay`, `showSettings`, `Flags`, `segment_OBX`, `segment_OBI`
- Plugins use `CompatibleEXE32`, for example `Host_ACLTOP` is compatible with `Host_ASTM.dll`. Keep binary
  compatibility unless the user explicitly wants a new CLSID.
- Start a new analyzer from the closest protocol sibling. Use `Host_ASTM` for generic ASTM, and `Host_DxH`
  or `Host_ACLTOP` for HL7-ish framing. Use the `lis-instrument-plugin` skill.
- Use the protocol specs in `LIS Simulator/` (for example the FURUNO host-interface PDF) and the
  simulators to test.
