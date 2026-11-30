<#
.SYNOPSIS
    ExcelMcpServer 一键构建脚本：还原 -> 构建 -> 注册 -> 启动 Excel -> 健康检查 -> 可选 E2E。

.DESCRIPTION
    构建输出写入 ExcelMcpServer\bin\<Configuration>。Excel 正在运行时请先保存文档，
    使用 -StopExcel 会强制结束 EXCEL.EXE，未保存内容会丢失。

.PARAMETER Configuration
    Debug（默认）或 Release。

.PARAMETER Clean
    构建前清理 bin/<Configuration> 与 obj/<Configuration>。

.PARAMETER NoRestore
    跳过 NuGet 还原（packages 已存在时可用）。

.PARAMETER Register
    注册插件（HKCU\Software\Microsoft\Office\Excel\Addins\ExcelMcpServer，|vstolocal），
    导入自签名证书，并清除 Excel 禁用项。

.PARAMETER StopExcel
    构建前强制结束 EXCEL.EXE（会丢失未保存文档）。

.PARAMETER StartExcel
    构建后启动 Excel 并等待 http://127.0.0.1:5102/health 就绪。

.PARAMETER Test
    启动后运行 tests\run_tests.ps1。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build.ps1 -StopExcel -Register -StartExcel -Test

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build.ps1 -Configuration Release -Clean -Register
#>
param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Debug",

    [switch]$Clean,
    [switch]$NoRestore,
    [switch]$Register,
    [switch]$StopExcel,
    [switch]$StartExcel,
    [switch]$Test
)

$ErrorActionPreference = "Stop"

$root = $PSScriptRoot
$projectDir = Join-Path $root "ExcelMcpServer"
$solution = Join-Path $root "ExcelMcpServer.sln"
$addinName = "ExcelMcpServer"
$outDir = Join-Path $projectDir ("bin\" + $Configuration)
$vstoPath = Join-Path $outDir ($addinName + ".vsto")
$vstoUrl = "file:///" + ($vstoPath -replace "\\", "/")
$configPath = Join-Path $outDir "mcp.config.json"
$port = 5102
if (Test-Path $configPath) {
    try {
        $cfg = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
        if ($cfg.Port) { $port = [int]$cfg.Port }
    } catch { }
}

function Write-Step([string]$Text) {
    Write-Host ""
    Write-Host "=== $Text ===" -ForegroundColor Cyan
}

function Write-Ok([string]$Text) { Write-Host "  [OK] $Text" -ForegroundColor Green }
function Write-Warn2([string]$Text) { Write-Host "  [WARN] $Text" -ForegroundColor Yellow }
function Write-Err([string]$Text) { Write-Host "  [ERROR] $Text" -ForegroundColor Red }

function Find-MSBuild {
    $candidates = @()
    $vswhere = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $vswhere) {
        try {
            $found = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" 2>$null |
                Select-Object -First 1
            if ($found) { $candidates += $found }
        } catch { }
    }

    $candidates += @(
        "H:\visualStudioCommunity\MSBuild\Current\Bin\MSBuild.exe",
        "D:\VisualStudioCommunity\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe",
        "C:\Program Files (x86)\Microsoft Visual Studio\2019\Community\MSBuild\Current\Bin\MSBuild.exe"
    )

    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path $candidate)) { return $candidate }
    }

    throw "未找到 MSBuild.exe。请安装 Visual Studio 或 Office/SharePoint 开发工作负载。"
}

function Stop-ExcelProcess {
    $procs = Get-Process EXCEL -ErrorAction SilentlyContinue
    if ($procs) {
        Write-Warn2 "正在结束 EXCEL.EXE（未保存文档会丢失）"
        $procs | Stop-Process -Force
        Start-Sleep -Seconds 2
        Write-Ok "EXCEL.EXE 已结束"
    } else {
        Write-Ok "Excel 未运行"
    }
}

function Register-Addin {
    $key = "HKCU:\Software\Microsoft\Office\Excel\Addins\$addinName"
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty $key -Name "Description" -Value $addinName
    Set-ItemProperty $key -Name "FriendlyName" -Value $addinName
    Set-ItemProperty $key -Name "LoadBehavior" -Value 3 -Type DWord
    Set-ItemProperty $key -Name "Manifest" -Value ($vstoUrl + "|vstolocal")
    Write-Ok "已注册：$key"

    # 导入自签名证书（当前用户 Root + TrustedPublisher）
    $pfx = Join-Path $projectDir ($addinName + "_TemporaryKey.pfx")
    if (Test-Path $pfx) {
        try {
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($pfx, "")
            $thumb = $cert.Thumbprint
            $inRoot = Get-ChildItem Cert:\CurrentUser\Root -ErrorAction SilentlyContinue |
                Where-Object Thumbprint -eq $thumb
            $inTrusted = Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue |
                Where-Object Thumbprint -eq $thumb
            if (-not $inRoot -or -not $inTrusted) {
                $cer = Join-Path $outDir ($addinName + "_TemporaryKey.cer")
                [System.IO.File]::WriteAllBytes($cer, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
                certutil -addstore -user Root $cer | Out-Null
                certutil -addstore -user TrustedPublisher $cer | Out-Null
                Write-Ok "已导入自签名证书到当前用户证书存储"
            } else {
                Write-Ok "自签名证书已受信任"
            }
        } catch {
            Write-Warn2 "证书导入失败（可能已存在或权限不足）：$($_.Exception.Message)"
        }
    }

    # 清除 Excel 禁用项（插件加载失败后会被写入）
    $resiliency = "HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems"
    if (Test-Path $resiliency) {
        (Get-Item $resiliency).Property | ForEach-Object {
            Remove-ItemProperty -Path $resiliency -Name $_ -ErrorAction SilentlyContinue
        }
        Write-Ok "已清除 Excel 禁用项"
    }
}

function Wait-Health([int]$TimeoutSeconds = 60) {
    for ($i = 0; $i -lt $TimeoutSeconds; $i++) {
        try {
            $response = Invoke-WebRequest -Uri "http://127.0.0.1:$port/health" -UseBasicParsing -TimeoutSec 2
            if ($response.StatusCode -eq 200) {
                Write-Ok "MCP 服务已就绪：http://127.0.0.1:$port/mcp"
                return $true
            }
        } catch { }
        Start-Sleep -Seconds 1
    }

    Write-Err "等待 MCP /health 超时（$TimeoutSeconds 秒）"
    return $false
}

Write-Step "ExcelMcpServer 构建"

if ($StopExcel) {
    Stop-ExcelProcess
}

$excelRunning = Get-Process EXCEL -ErrorAction SilentlyContinue
if ($excelRunning) {
    Write-Warn2 "Excel 正在运行。构建后需要重启 Excel 才能加载新版本；如无法构建请先保存并关闭。"
}

if ($Clean) {
    Write-Step "清理"
    foreach ($dir in @(
        (Join-Path $projectDir ("bin\" + $Configuration)),
        (Join-Path $projectDir ("obj\" + $Configuration))
    )) {
        if (Test-Path $dir) {
            Remove-Item -LiteralPath $dir -Recurse -Force
            Write-Ok "已删除 $dir"
        }
    }
}

$packagesDir = Join-Path $root "packages"
if (-not $NoRestore) {
    $nuget = Join-Path $root "tools\nuget.exe"
    if (Test-Path $nuget) {
        Write-Step "NuGet 还原"
        & $nuget restore $solution | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "NuGet 还原失败（退出码 $LASTEXITCODE）" }
    } elseif (-not (Test-Path $packagesDir)) {
        Write-Warn2 "未找到 tools\nuget.exe 或 packages，跳过还原（构建可能失败）"
    }
}

$msbuild = Find-MSBuild
Write-Step "构建（$Configuration）"
& $msbuild $solution /p:Configuration=$Configuration /v:m /nologo | Out-Host
if ($LASTEXITCODE -ne 0) { throw "构建失败（退出码 $LASTEXITCODE）" }
Write-Ok "构建完成：$outDir"

if ($Register) {
    Write-Step "注册插件"
    if (-not (Test-Path $vstoPath)) { throw "未找到 $vstoPath，请先构建。" }
    Register-Addin
    if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
        Write-Warn2 "插件已注册；请重启 Excel 使新版本生效。"
    }
}

$originalConfig = $null
if ($Test) {
    if (Test-Path $configPath) {
        $originalConfig = [System.IO.File]::ReadAllText($configPath)
    }

    $testConfig = @{
        Host = "127.0.0.1"
        Port = $port
        LogDirectory = $null
        ExposureMode = "gateway"
        EnabledToolGroups = @("core")
        InteractionMode = "auto"
        ApprovalMode = "destructive"
        InteractionTimeoutSeconds = 300
        AutoAnswer = "测试回答"
        AutoApproveDestructive = $true
        MaxToolCallsPerBatch = 20
    } | ConvertTo-Json -Depth 5
    [System.IO.File]::WriteAllText($configPath, $testConfig, (New-Object System.Text.UTF8Encoding($false)))
    Write-Warn2 "E2E 测试模式：已临时将 mcp.config.json 设置为 InteractionMode=auto"
    if (-not $StartExcel) {
        Write-Warn2 "测试需要 Excel 以 auto 配置启动；建议同时使用 -StartExcel（或先手动重启 Excel）。"
    }
}

if ($StartExcel) {
    Write-Step "启动 Excel"
    $excelExe = $null
    $regPath = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe" -ErrorAction SilentlyContinue
    if ($regPath -and $regPath.'(default)') { $excelExe = $regPath.'(default)' }
    if (-not $excelExe) {
        $candidates = @(
            "C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
            "C:\Program Files (x86)\Microsoft Office\Root\Office16\EXCEL.EXE"
        )
        $excelExe = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
    }
    if (-not $excelExe) { throw "未找到 EXCEL.EXE" }

    Start-Process -FilePath $excelExe | Out-Null
    Write-Ok "已启动 Excel：$excelExe"
    if (-not (Wait-Health)) { throw "Excel 已启动但 MCP 服务未就绪，请查看日志。" }
}

if ($Test) {
    Write-Step "E2E 回归测试"
    try {
        $testScript = Join-Path $root "tests\run_tests.ps1"
        if (-not (Test-Path $testScript)) { throw "未找到 $testScript" }
        & powershell -NoProfile -ExecutionPolicy Bypass -File $testScript
        if ($LASTEXITCODE -ne 0) { throw "E2E 测试失败（退出码 $LASTEXITCODE）" }
    }
    finally {
        if ($null -ne $originalConfig) {
            [System.IO.File]::WriteAllText($configPath, $originalConfig, (New-Object System.Text.UTF8Encoding($false)))
            Write-Ok "已恢复测试前的 mcp.config.json"
        } else {
            Remove-Item -LiteralPath $configPath -Force -ErrorAction SilentlyContinue
        }
        Write-Warn2 "当前 Excel 仍运行在测试所用配置；重启 Excel 后按 mcp.config.json 重新生效。"
    }
}

Write-Step "完成"
Write-Host "  日志：$env:APPDATA\ExcelMcpServer\Logs\excelmcp.log" -ForegroundColor Gray
Write-Host "  MCP ：http://127.0.0.1:$port/mcp" -ForegroundColor Gray
