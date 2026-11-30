# ============================================================================
# ExcelMcpServer 人机协作 UI 自动化测试（真实模态对话框，Win32 BM_CLICK）
#
# 前置：
#   1. mcp.config.json：InteractionMode="dialog"、ApprovalMode="destructive"、
#      AutoApproveDestructive=false；重启 Excel。
#   2. ExcelMcpServer 已加载，/health 返回 ok。
#
# 覆盖：
#   - ask_user：选择“选项B”并提交，验证 answered_by=user + answer=选项B。
#   - 破坏性审批：拒绝 -> USER_DENIED；允许 -> 执行成功。
#
# 用法：
#   powershell -ExecutionPolicy Bypass -File tests\run_ui_interaction_test.ps1
# ============================================================================
param(
    [string]$BaseUrl = "http://127.0.0.1:5102/mcp"
)

$ErrorActionPreference = "Stop"
$script:PassCount = 0
$script:FailCount = 0
$script:RequestId = 2000

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
using System.Collections.Generic;
public static class Win32Ui {
  public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
  [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
  public class Info { public IntPtr Handle; public string Text; public string Class; public int Top; public int Bottom; }
  public static List<Info> TopWindows() { var list = new List<Info>(); EnumWindows((h,l) => { var i = GetInfo(h); if (i.Class.StartsWith("WindowsForms10.Window")) list.Add(i); return true; }, IntPtr.Zero); return list; }
  public static List<Info> Children(IntPtr parent) { var list = new List<Info>(); EnumChildWindows(parent, (h,l) => { list.Add(GetInfo(h)); return true; }, IntPtr.Zero); return list; }
  public static Info GetInfo(IntPtr h) { var sb = new StringBuilder(1024); GetWindowText(h, sb, sb.Capacity); var cb = new StringBuilder(256); GetClassName(h, cb, cb.Capacity); RECT r; GetWindowRect(h, out r); return new Info { Handle=h, Text=sb.ToString(), Class=cb.ToString(), Top=r.Top, Bottom=r.Bottom }; }
  public static void Click(IntPtr h) { SendMessage(h, 0x00F5, IntPtr.Zero, IntPtr.Zero); }
}
'@ -Language CSharp

function Assert-True([string]$Label, [bool]$Condition, [string]$Detail = "") {
    if ($Condition) {
        $script:PassCount++
        Write-Host "  [PASS] $Label" -ForegroundColor Green
    }
    else {
        $script:FailCount++
        Write-Host "  [FAIL] $Label  $Detail" -ForegroundColor Red
    }
}

function Send-Mcp([string]$body) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    return (Invoke-WebRequest -Uri $BaseUrl -Method Post -Body $bytes `
            -ContentType "application/json; charset=utf-8" -TimeoutSec 120 -UseBasicParsing).Content
}

function Invoke-ToolRaw([string]$name, [string]$argsJson) {
    $script:RequestId++
    $body = '{"jsonrpc":"2.0","id":' + $script:RequestId + ',"method":"tools/call","params":{"name":"' +
        $name + '","arguments":' + $argsJson + '}}'
    return Send-Mcp $body | ConvertFrom-Json
}

function Start-McpJob([string]$name, [string]$argsJson) {
    $script:RequestId++
    $body = '{"jsonrpc":"2.0","id":' + $script:RequestId + ',"method":"tools/call","params":{"name":"' +
        $name + '","arguments":' + $argsJson + '}}'
    return Start-Job -ScriptBlock {
        param($url, $payload)
        try {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($payload)
            return (Invoke-WebRequest -Uri $url -Method Post -Body $bytes `
                    -ContentType "application/json; charset=utf-8" -TimeoutSec 180 -UseBasicParsing).Content
        }
        catch {
            return $_.Exception.Message
        }
    } -ArgumentList $BaseUrl, $body
}

function Complete-Job($job) {
    $null = Wait-Job $job -Timeout 60
    $raw = Receive-Job $job
    Remove-Job $job -Force
    if ($null -eq $raw) { return $null }
    if ($raw -is [array]) { $raw = $raw[0] }
    try { return $raw | ConvertFrom-Json } catch { return $null }
}

function Get-ToolText($response) {
    if ($null -eq $response -or $null -eq $response.result) { return $null }
    $content = @($response.result.content)
    if ($content.Count -eq 0) { return $null }
    return $content[0].text
}

function Find-Dialog([string]$titlePart, [int]$timeoutSeconds = 30) {
    for ($i = 0; $i -lt ($timeoutSeconds * 10); $i++) {
        $dialogs = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*$titlePart*" })
        if ($dialogs.Count -gt 0) { return $dialogs[0] }
        Start-Sleep -Milliseconds 100
    }
    return $null
}

function Get-ChildrenByText($dialog, [string]$text) {
    return @([Win32Ui]::Children($dialog.Handle) | Where-Object { $_.Text -eq $text })
}

function Test-DialogExists([string]$titlePart) {
    $dialogs = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*$titlePart*" })
    return ($dialogs.Count -gt 0)
}

function Close-AllDialogs {
    for ($round = 0; $round -lt 5; $round++) {
        $dialogs = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*Excel MCP*" })
        if ($dialogs.Count -eq 0) { return }
        foreach ($w in $dialogs) {
            if ($w.Text -like "*回答*") {
                $btn = @(Get-ChildrenByText $w "取消" | Select-Object -First 1)
            }
            else {
                $btn = @(Get-ChildrenByText $w "拒绝" | Sort-Object Top -Descending | Select-Object -First 1)
            }
            if ($btn) {
                [Win32Ui]::Click($btn.Handle)
                Start-Sleep -Milliseconds 400
            }
        }
        Start-Sleep -Milliseconds 600
    }
}

function Answer-AskDialog($dialog, [string]$titlePart = "需要你的回答") {
    for ($i = 0; $i -lt 5; $i++) {
        $radio = @(Get-ChildrenByText $dialog "选项B" | Select-Object -First 1)
        if ($radio) {
            [Win32Ui]::Click($radio.Handle)
            Start-Sleep -Milliseconds 250
        }
        $submit = @(Get-ChildrenByText $dialog "提交" | Select-Object -First 1)
        if ($submit) {
            [Win32Ui]::Click($submit.Handle)
            Start-Sleep -Milliseconds 900
        }
        if (-not (Test-DialogExists $titlePart)) { return $true }
        $dialog = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*$titlePart*" } | Select-Object -First 1)
        if ($null -eq $dialog) { return $true }
    }
    return $false
}

function Approve-Dialog($dialog, [string]$titlePart = "需要你批准操作") {
    # Radio buttons sit near the top; action buttons near the bottom.
    $clicked = $false
    for ($i = 0; $i -lt 5; $i++) {
        $radios = @(Get-ChildrenByText $dialog "允许" | Sort-Object Top)
        if ($radios.Count -gt 0) {
            [Win32Ui]::Click($radios[0].Handle)
            $clicked = $true
            Start-Sleep -Milliseconds 250
        }
        $buttons = @(Get-ChildrenByText $dialog "允许" | Sort-Object Top -Descending)
        if ($buttons.Count -gt 0) {
            [Win32Ui]::Click($buttons[0].Handle)
            $clicked = $true
            Start-Sleep -Milliseconds 900
        }
        if (-not (Test-DialogExists $titlePart)) { return $true }
        $dialog = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*$titlePart*" } | Select-Object -First 1)
        if ($null -eq $dialog) { return $true }
    }
    return $clicked
}

function Deny-Dialog($dialog, [string]$titlePart = "需要你批准操作") {
    $clicked = $false
    for ($i = 0; $i -lt 5; $i++) {
        $buttons = @(Get-ChildrenByText $dialog "拒绝" | Sort-Object Top -Descending)
        if ($buttons.Count -gt 0) {
            [Win32Ui]::Click($buttons[0].Handle)
            $clicked = $true
            Start-Sleep -Milliseconds 900
        }
        if (-not (Test-DialogExists $titlePart)) { return $true }
        $dialog = @([Win32Ui]::TopWindows() | Where-Object { $_.Text -like "*$titlePart*" } | Select-Object -First 1)
        if ($null -eq $dialog) { return $true }
    }
    return $clicked
}

Write-Host "=== ExcelMcpServer UI interaction tests (Win32) ===" -ForegroundColor Cyan

$configPath = Join-Path $PSScriptRoot "..\ExcelMcpServer\bin\Debug\mcp.config.json"
if (Test-Path $configPath) {
    $cfg = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
    if ($cfg.InteractionMode -ne "dialog") {
        Write-Host "  [SKIP] mcp.config.json 不是 dialog 模式（当前：$($cfg.InteractionMode)）。" -ForegroundColor Yellow
        exit 0
    }
}

$health = (Invoke-WebRequest -Uri ($BaseUrl -replace "/mcp$", "/health") -UseBasicParsing -TimeoutSec 10).Content
Assert-True "health 返回 ok" ($health.Trim() -eq "ok")
Close-AllDialogs

# 准备测试工作簿
$new = Invoke-ToolRaw "new_workbook" '{}'
Assert-True "new_workbook 成功" ($new.result.isError -eq $false)
$add = Invoke-ToolRaw "add_worksheet" '{"name":"UiApprovalTest"}'
Assert-True "add_worksheet 成功" ($add.result.isError -eq $false)

# ---------------------------------------------------------------------------
Write-Host "`n--- ask_user 真实弹窗 ---" -ForegroundColor Yellow
$askJob = Start-McpJob "ask_user" '{"question":"UI 自动化：请选择 B","options":["选项A","选项B"],"allow_free_text":false}'
$askDialog = Find-Dialog "需要你的回答" 30
Assert-True "ask_user 对话框出现" ($askDialog -ne $null)
if ($askDialog -ne $null) {
    Start-Sleep -Milliseconds 600
    Assert-True "选择选项B并提交" (Answer-AskDialog $askDialog)
}
$askResponse = Complete-Job $askJob
$askText = Get-ToolText $askResponse
$askJson = $null
if ($askText) { try { $askJson = $askText | ConvertFrom-Json } catch { } }
Assert-True "ask_user 未报错" ($askResponse -and $askResponse.result.isError -eq $false -and $askJson)
Assert-True "ask_user answered_by=user" ($askJson -and $askJson.answered_by -eq "user") "actual=$($askJson.answered_by)"
Assert-True "ask_user answer=选项B" ($askJson -and $askJson.answer -eq "选项B") "actual=$($askJson.answer)"

# ---------------------------------------------------------------------------
Write-Host "`n--- 破坏性审批：拒绝 ---" -ForegroundColor Yellow
$denyJob = Start-McpJob "delete_worksheet" '{"sheet":"UiApprovalTest"}'
$denyDialog = Find-Dialog "需要你批准操作" 30
Assert-True "审批对话框出现（拒绝）" ($denyDialog -ne $null)
if ($denyDialog -ne $null) {
    Start-Sleep -Milliseconds 600
    Assert-True "点击拒绝并关闭对话框" (Deny-Dialog $denyDialog)
}
$denyResponse = Complete-Job $denyJob
$denyText = Get-ToolText $denyResponse
$denyJson = $null
if ($denyText) { try { $denyJson = $denyText | ConvertFrom-Json } catch { } }
Assert-True "拒绝后工具报错" ($denyResponse -and $denyResponse.result.isError -eq $true)
Assert-True "拒绝错误码 USER_DENIED" ($denyJson -and $denyJson.error.code -eq "USER_DENIED") "actual=$($denyJson.error.code)"

# ---------------------------------------------------------------------------
Write-Host "`n--- 破坏性审批：允许 ---" -ForegroundColor Yellow
$allowJob = Start-McpJob "delete_worksheet" '{"sheet":"UiApprovalTest"}'
$allowDialog = Find-Dialog "需要你批准操作" 30
Assert-True "审批对话框出现（允许）" ($allowDialog -ne $null)
if ($allowDialog -ne $null) {
    Start-Sleep -Milliseconds 600
    Assert-True "选择并点击允许" (Approve-Dialog $allowDialog)
}
$allowResponse = Complete-Job $allowJob
$allowText = Get-ToolText $allowResponse
$allowJson = $null
if ($allowText) { try { $allowJson = $allowText | ConvertFrom-Json } catch { } }
Assert-True "允许后工具成功" ($allowResponse -and $allowResponse.result.isError -eq $false)
Assert-True "允许后返回 deleted=true" ($allowJson -and $allowJson.deleted -eq $true) "raw=$allowText"

# ---------------------------------------------------------------------------
Write-Host "`n--- 收尾：关闭测试工作簿（审批允许）---" -ForegroundColor Yellow
$closeJob = Start-McpJob "close_workbook" '{"save_changes":false}'
$closeDialog = Find-Dialog "需要你批准操作" 30
if ($closeDialog -ne $null) {
    $null = Approve-Dialog $closeDialog
}
$closeResponse = Complete-Job $closeJob
Assert-True "close_workbook 成功" ($closeResponse -and $closeResponse.result.isError -eq $false)

Write-Host ""
Write-Host "=== UI 测试完成：PASS=$script:PassCount FAIL=$script:FailCount ===" `
    -ForegroundColor ($(if ($script:FailCount -eq 0) { "Green" } else { "Red" }))

if ($script:FailCount -gt 0) { exit 1 }
exit 0
