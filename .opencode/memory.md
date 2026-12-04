# Project Memory

## Overview

- Name: `excel-mcp`
- Excel VSTO add-in (`ExcelMcpServer`) exposing an MCP server on `127.0.0.1:5102`.
- Architecture mirrors `F:\word-plugin-mcp` / `F:\office-plugin-mcp`, plus:
  - progressive disclosure (`list_tool_groups` → `describe_tools` → `call_tool`/`call_tools`)
  - human-in-the-loop (`ask_user`, destructive-operation approval, preview, select/highlight, capture image)
- 88 tools; default `tools/list` exposes 14. Full design in `SPEC.md`.

## Commands

```powershell
# Build / register / start Excel (stops Excel first; unsaved docs are lost)
powershell -ExecutionPolicy Bypass -File build.ps1 -StopExcel -Register -StartExcel

# Build only (close/save Excel first)
powershell -ExecutionPolicy Bypass -File build.ps1

# Auto-mode E2E (requires InteractionMode=auto, AutoApproveDestructive=true)
powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1

# Real-dialog UI automation (requires InteractionMode=dialog)
powershell -ExecutionPolicy Bypass -File tests\run_ui_interaction_test.ps1

# Manual MSBuild
& "H:\visualStudioCommunity\MSBuild\Current\Bin\MSBuild.exe" ExcelMcpServer.sln /p:Configuration=Debug
```

## Notes

- VSTO cannot hot-reload; restart Excel after rebuild. Save documents first.
- Registration: `HKCU\Software\Microsoft\Office\Excel\Addins\ExcelMcpServer` with
  `Manifest=file:///F:/excel-mcp/ExcelMcpServer/bin/Debug/ExcelMcpServer.vsto|vstolocal`, `LoadBehavior=3`.
- Self-signed cert (`.pfx`, thumbprint `7C729D282CA2C64E18E4A1CD13A554698E56ADBD`) must be in
  CurrentUser Root + TrustedPublisher; `build.ps1 -Register` does this.
- Logs: `%APPDATA%\ExcelMcpServer\Logs\excelmcp.log`.
- `mcp.config.json` lives in `ExcelMcpServer\bin\<Configuration>`; auto mode is only for tests.
- All COM calls must run on the Excel UI thread via `OfficeThreadMarshaller`; services use `Invoke`/`WithSuspended`.
- `WithSuspended` tolerates the "no workbook / start screen" state (Calculation is unavailable).
- PowerShell 5.1 scripts containing Chinese must be saved as UTF-8 **with BOM**.
- E2E test log evidence: auto mode 192/192 PASS; real-dialog UI 17/17 PASS.
