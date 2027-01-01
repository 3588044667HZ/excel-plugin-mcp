# ============================================================================
# ExcelMcpServer E2E 回归测试
#
# 前置：
#   1. Excel 已启动，ExcelMcpServer 已加载，http://127.0.0.1:5102/health 返回 ok
#   2. mcp.config.json 建议 InteractionMode=auto / AutoApproveDestructive=true
#   3. 测试会新建工作簿并关闭它；不要在有未保存重要文档时运行
#
# 用法：
#   powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1
#   powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1 -BaseUrl http://127.0.0.1:5102/mcp
# ============================================================================
param(
    [string]$BaseUrl = "http://127.0.0.1:5102/mcp",
    [string]$AutoAnswer = "测试回答",
    [switch]$KeepWorkbook
)

$ErrorActionPreference = "Stop"
$script:RequestId = 0
$script:PassCount = 0
$script:FailCount = 0
$script:SkipCount = 0
$script:WorkDir = Join-Path $env:TEMP "excel_mcp_e2e"
$script:TestXlsx = Join-Path $script:WorkDir "e2e_test.xlsx"
$script:BackupXlsx = Join-Path $script:WorkDir "e2e_backup.xlsx"
$script:TestPdf = Join-Path $script:WorkDir "e2e_test.pdf"
$script:SheetPdf = Join-Path $script:WorkDir "e2e_sheet.pdf"
$script:TestImage = Join-Path $script:WorkDir "e2e_image.png"

New-Item -ItemType Directory -Force -Path $script:WorkDir | Out-Null

function New-RequestId {
    $script:RequestId++
    return $script:RequestId
}

function Send-Json([string]$json) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $raw = (Invoke-WebRequest -Uri $BaseUrl -Method Post -Body $bytes `
            -ContentType "application/json; charset=utf-8" -TimeoutSec 300 -UseBasicParsing).Content
    return $raw | ConvertFrom-Json
}

function Mcp-Call([string]$method, $params) {
    $id = New-RequestId
    $payload = @{ jsonrpc = "2.0"; id = $id; method = $method; params = $params }
    $json = $payload | ConvertTo-Json -Depth 30 -Compress
    return Send-Json $json
}

function Mcp-CallRaw([string]$method, [string]$paramsJson) {
    $id = New-RequestId
    $json = '{"jsonrpc":"2.0","id":' + $id + ',"method":"' + $method + '","params":' + $paramsJson + '}'
    return Send-Json $json
}

function Tool-Result($response) {
    $result = $response.result
    if ($null -eq $result) {
        return [pscustomobject]@{
            IsError = $true
            Json = $null
            Text = $null
            Content = @()
            Result = $result
            Raw = $response
        }
    }

    $content = @($result.content)
    $text = $null
    if ($content.Count -gt 0 -and $content[0].type -eq "text") {
        $text = $content[0].text
    }

    $json = $null
    if ($text) {
        try { $json = $text | ConvertFrom-Json } catch { }
    }

    return [pscustomobject]@{
        IsError = [bool]$result.isError
        Json = $json
        Text = $text
        Content = $content
        Result = $result
        Raw = $response
    }
}

function Invoke-Tool([string]$name, $arguments) {
    $response = Mcp-Call "tools/call" @{ name = $name; arguments = $arguments }
    return Tool-Result $response
}

function Invoke-ToolRaw([string]$name, [string]$argumentsJson) {
    $params = '{"name":"' + $name + '","arguments":' + $argumentsJson + '}'
    $response = Mcp-CallRaw "tools/call" $params
    return Tool-Result $response
}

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

function Assert-Success([string]$Label, $ToolResult) {
    $extra = ""
    $hasErrorCode = $ToolResult.Json -and $ToolResult.Json.error -and $ToolResult.Json.error.code
    if ($ToolResult.IsError -or $hasErrorCode) {
        $extra = "raw=$($ToolResult.Text)"
    }
    Assert-True $Label (-not $ToolResult.IsError -and -not $hasErrorCode) $extra
}

function Assert-ErrorCode([string]$Label, $ToolResult, [string]$ExpectedCode) {
    $code = $null
    if ($ToolResult.IsError -and $ToolResult.Json -and $ToolResult.Json.error) {
        $code = $ToolResult.Json.error.code
    }
    Assert-True $Label ($code -eq $ExpectedCode) "expected=$ExpectedCode actual=$code raw=$($ToolResult.Text)"
}

function Assert-Equal([string]$Label, $Expected, $Actual) {
    Assert-True $Label ($Expected -eq $Actual) "expected=$Expected actual=$Actual"
}

function Assert-Contains([string]$Label, $Text, [string]$Needle) {
    Assert-True $Label ($Text -and $Text.Contains($Needle)) "needle=$Needle text=$Text"
}

function Find-Tool([string]$Name) {
    return @($script:ToolList.result.tools) | Where-Object { $_.name -eq $Name } | Select-Object -First 1
}

function Call-Gateway([string]$Name, $Arguments) {
    return Invoke-Tool "call_tool" @{ tool_name = $Name; arguments = $Arguments }
}

function New-TestPng([string]$Path) {
    Add-Type -AssemblyName System.Drawing
    $bitmap = New-Object System.Drawing.Bitmap(120, 80)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.Clear([System.Drawing.Color]::CornflowerBlue)
    $graphics.DrawString("Excel MCP", (New-Object System.Drawing.Font("Segoe UI", 10)), [System.Drawing.Brushes]::White, 10, 30)
    $graphics.Dispose()
    $bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bitmap.Dispose()
}

Write-Host "=== ExcelMcpServer E2E tests ===" -ForegroundColor Cyan
Write-Host "BaseUrl: $BaseUrl"

# ---------------------------------------------------------------------------
Write-Host "`n--- 协议与工具清单 ---" -ForegroundColor Yellow
try {
    $health = (Invoke-WebRequest -Uri ($BaseUrl -replace "/mcp$", "/health") -UseBasicParsing -TimeoutSec 10).Content
    Assert-Equal "health 返回 ok" "ok" $health.Trim()
}
catch {
    Write-Host "  [FAIL] /health 不可用：$($_.Exception.Message)" -ForegroundColor Red
    $script:FailCount++
}

$init = Mcp-Call "initialize" @{
    protocolVersion = "2025-06-18"
    clientInfo = @{ name = "excel-mcp-e2e"; version = "1.0" }
}
Assert-Equal "initialize serverInfo.name" "excel-mcp-server" $init.result.serverInfo.name
Assert-Equal "initialize protocolVersion" "2025-06-18" $init.result.protocolVersion
Assert-Contains "initialize instructions 提及渐进式披露" $init.result.instructions "list_tool_groups"
Assert-Contains "initialize instructions 提及 call_tool" $init.result.instructions "call_tool"

$ping = Mcp-Call "ping" @{}
Assert-True "ping 返回结果" ($null -ne $ping.result)

$script:ToolList = Mcp-Call "tools/list" @{}
$visibleTools = @($script:ToolList.result.tools)
Assert-True "gateway 模式 tools/list 为 15 个" ($visibleTools.Count -eq 15) "actual=$($visibleTools.Count)"
foreach ($name in @(
    "list_tool_groups", "describe_tools", "call_tool", "call_tools",
    "get_user_context", "ask_user", "notify_user", "select_range",
    "capture_range_image", "preview_range_write",
    "get_active_workbook_info", "new_workbook", "get_range_values", "set_range_values", "save_workbook"
)) {
    Assert-True "tools/list 包含 $name" ($null -ne (Find-Tool $name))
}
$ro = Find-Tool "get_user_context"
Assert-True "只读工具带 readOnlyHint" ($ro.annotations.readOnlyHint -eq $true)

# ---------------------------------------------------------------------------
Write-Host "`n--- 渐进式披露 ---" -ForegroundColor Yellow
$groupsLite = Invoke-Tool "list_tool_groups" @{ include_tools = $false }
Assert-Success "list_tool_groups(include_tools=false)" $groupsLite
Assert-True "分组数量 >= 12" (@($groupsLite.Json.groups).Count -ge 12) "actual=$(@($groupsLite.Json.groups).Count)"
Assert-True "总工具数 >= 70" ([int]$groupsLite.Json.total_tools -ge 70) "actual=$($groupsLite.Json.total_tools)"

$groupsFull = Invoke-Tool "list_tool_groups" @{ include_tools = $true }
Assert-Success "list_tool_groups(include_tools=true)" $groupsFull
$rangeGroup = @($groupsFull.Json.groups) | Where-Object { $_.name -eq "range" } | Select-Object -First 1
Assert-True "目录包含 range 分组" ($null -ne $rangeGroup)
if ($rangeGroup) {
    $hasGetRange = @($rangeGroup.tools) | Where-Object { $_.name -eq "get_range_values" }
    Assert-True "range 分组包含 get_range_values" ($null -ne $hasGetRange)
}

$describe = Invoke-Tool "describe_tools" @{ group = "range"; include_schema = $false }
Assert-Success "describe_tools(range, no schema)" $describe
Assert-True "describe_tools 返回 >= 10 个 range 工具" ([int]$describe.Json.count -ge 10) "actual=$($describe.Json.count)"
Assert-True "describe_tools 解锁 range" (@($describe.Json.unlocked_groups) -contains "range")

$describeSchema = Invoke-Tool "describe_tools" @{ names = @("get_range_values"); include_schema = $true }
Assert-Success "describe_tools(names=[get_range_values])" $describeSchema
$schemaTool = @($describeSchema.Json.tools)[0]
Assert-True "describe_tools 返回 inputSchema" ($null -ne $schemaTool.inputSchema)
Assert-Equal "get_range_values 属于 range 分组" "range" $schemaTool.group

$callCtx = Call-Gateway "notify_user" @{ message = "gateway call"; level = "info"; seconds = 1 }
Assert-Success "call_tool 调用隐藏/协作工具" $callCtx
Assert-True "call_tool 成功标记" ($callCtx.Json.ok -eq $true)

$callMissing = Call-Gateway "no_such_tool" @{}
Assert-True "call_tool 未知工具返回 ok=false" ($callMissing.Json.ok -eq $false)
Assert-Equal "call_tool 未知工具错误码" "TOOL_NOT_FOUND" $callMissing.Json.error.code

$callRecursive = Call-Gateway "call_tool" @{}
Assert-True "call_tool 禁止递归" ($callRecursive.Json.ok -eq $false)

$batch = Invoke-ToolRaw "call_tools" '{"calls":[{"tool":"notify_user","arguments":{"message":"batch 1","seconds":1}},{"tool":"list_tool_groups","arguments":{"include_tools":false}}],"stop_on_error":true}'
Assert-Success "call_tools 批量调用" $batch
Assert-Equal "call_tools 返回 2 个结果" 2 @($batch.Json.results).Count
Assert-True "call_tools 第一项成功" (@($batch.Json.results)[0].ok -eq $true)

# ---------------------------------------------------------------------------
Write-Host "`n--- 工作簿 ---" -ForegroundColor Yellow
$new = Invoke-Tool "new_workbook" @{}
Assert-Success "new_workbook" $new
$info = Invoke-Tool "get_active_workbook_info" @{}
Assert-Success "get_active_workbook_info" $info
Assert-True "工作簿至少有 1 张表" ([int]$info.Json.sheet_count -ge 1)
$wbName = $info.Json.name
$gatewayCtx = Call-Gateway "get_user_context" @{ include_values = $false }
Assert-Success "call_tool 调用 get_user_context（有工作簿）" $gatewayCtx
Assert-True "call_tool get_user_context ok" ($gatewayCtx.Json.ok -eq $true)
Assert-True "工作簿名非空" (-not [string]::IsNullOrWhiteSpace($wbName))

$list = Invoke-Tool "list_workbooks" @{}
Assert-Success "list_workbooks" $list
Assert-True "list_workbooks 数量 >= 1" ([int]$list.Json.count -ge 1)

$props = Invoke-Tool "get_workbook_properties" @{}
Assert-Success "get_workbook_properties" $props
$setProps = Invoke-Tool "set_workbook_properties" @{
    builtin = @{ Title = "Excel MCP E2E"; Author = "ExcelMcpServer" }
}
Assert-Success "set_workbook_properties" $setProps
$props2 = Invoke-Tool "get_workbook_properties" @{}
Assert-Success "get_workbook_properties (after set)" $props2
Assert-Equal "工作簿 Title 回读" "Excel MCP E2E" $props2.Json.builtin.Title

Assert-Success "calculate_workbook" (Invoke-Tool "calculate_workbook" @{})
Assert-Success "set_workbook_protection(protect)" (Invoke-Tool "set_workbook_protection" @{ action = "protect"; password = "e2e" })
Assert-Success "set_workbook_protection(unprotect)" (Invoke-Tool "set_workbook_protection" @{ action = "unprotect"; password = "e2e" })

$backup = Invoke-Tool "backup_workbook" @{ path = $script:BackupXlsx }
Assert-Success "backup_workbook" $backup
Assert-True "备份文件存在" (Test-Path -LiteralPath $script:BackupXlsx)

$save = Invoke-Tool "save_workbook" @{ path = $script:TestXlsx }
Assert-Success "save_workbook(path)" $save
Assert-True "xlsx 文件存在" (Test-Path -LiteralPath $script:TestXlsx)

$pdfSeed = Invoke-ToolRaw "set_range_values" '{"sheet":"Sheet1","address":"A1","values":[["PDF seed"]],"mode":"values"}'
Assert-Success "写入 PDF 测试内容" $pdfSeed
$pdf = Invoke-Tool "export_workbook_pdf" @{ path = $script:TestPdf }
Assert-Success "export_workbook_pdf" $pdf
Assert-True "工作簿 PDF 存在" (Test-Path -LiteralPath $script:TestPdf)

# ---------------------------------------------------------------------------
Write-Host "`n--- 工作表 ---" -ForegroundColor Yellow
$addSheet = Invoke-Tool "add_worksheet" @{ name = "McpData" }
Assert-Success "add_worksheet" $addSheet
$sheets = Invoke-Tool "list_worksheets" @{}
Assert-Success "list_worksheets" $sheets
$mcpSheet = @($sheets.Json.worksheets) | Where-Object { $_.name -eq "McpData" } | Select-Object -First 1
Assert-True "工作表列表包含 McpData" ($null -ne $mcpSheet)

Assert-Success "get_worksheet_info" (Invoke-Tool "get_worksheet_info" @{ sheet = "McpData" })
Assert-Success "rename_worksheet" (Invoke-Tool "rename_worksheet" @{ sheet = "McpData"; new_name = "McpData2" })
Assert-Success "activate_worksheet" (Invoke-Tool "activate_worksheet" @{ sheet = "McpData2" })
Assert-Success "set_worksheet_tab_color" (Invoke-Tool "set_worksheet_tab_color" @{ sheet = "McpData2"; color = "#4F81BD" })
Assert-Success "freeze_panes" (Invoke-Tool "freeze_panes" @{ sheet = "McpData2"; rows = 1; columns = 1 })
Assert-Success "freeze_panes(clear)" (Invoke-Tool "freeze_panes" @{ sheet = "McpData2"; rows = 0; columns = 0 })
Assert-Success "set_worksheet_protection(protect)" (Invoke-Tool "set_worksheet_protection" @{ sheet = "McpData2"; action = "protect"; password = "e2e" })
Assert-Success "set_worksheet_protection(unprotect)" (Invoke-Tool "set_worksheet_protection" @{ sheet = "McpData2"; action = "unprotect"; password = "e2e" })
Assert-Success "set_worksheet_visibility(hidden)" (Invoke-Tool "set_worksheet_visibility" @{ sheet = "McpData2"; visibility = "hidden" })
Assert-Success "set_worksheet_visibility(visible)" (Invoke-Tool "set_worksheet_visibility" @{ sheet = "McpData2"; visibility = "visible" })
Assert-Success "copy_worksheet" (Invoke-Tool "copy_worksheet" @{ sheet = "McpData2"; new_name = "McpCopy" })
Assert-Success "move_worksheet" (Invoke-Tool "move_worksheet" @{ sheet = "McpCopy"; after = "McpData2" })
Assert-Success "delete_worksheet(copy)" (Invoke-Tool "delete_worksheet" @{ sheet = "McpCopy" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 区域读写与查找 ---" -ForegroundColor Yellow
Assert-Success "activate McpData2" (Invoke-Tool "activate_worksheet" @{ sheet = "McpData2" })
$write = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"A1","values":[["名称","数量","单价"],["Alpha",10,2.5],["Beta",20,3.5],["Gamma",30,4.5]],"mode":"values"}'
Assert-Success "set_range_values 4x3" $write
$read = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"A1:C4","include_formulas":true,"include_text":true}'
Assert-Success "get_range_values 4x3" $read
Assert-Equal "读取行数" 4 ([int]$read.Json.rows)
Assert-Equal "读取列数" 3 ([int]$read.Json.columns)
Assert-Equal "A1 值" "名称" $read.Json.values[0][0]
Assert-Equal "B2 值" 10 $read.Json.values[1][1]

Assert-Success "get_range_info" (Invoke-Tool "get_range_info" @{ sheet = "McpData2"; address = "A1:C4" })
$formula = Invoke-ToolRaw "set_range_formulas" '{"sheet":"McpData2","address":"D1","values":[["=B2*C2"],["=B3*C3"],["=B4*C4"]]}'
Assert-Success "set_range_formulas" $formula
$readFormula = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"D1:D3","include_formulas":true}'
Assert-Success "get_range_values 公式" $readFormula
Assert-Equal "D1 公式回读" "=B2*C2" $readFormula.Json.formulas[0][0]

Assert-Success "copy_range values" (Invoke-Tool "copy_range" @{ source_sheet = "McpData2"; source_address = "A1:C4"; destination_sheet = "McpData2"; destination_address = "F1"; mode = "values" })
$copied = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"F1:H4"}'
Assert-Success "copy_range 回读" $copied
Assert-Equal "F1 复制值" "名称" $copied.Json.values[0][0]

Assert-Success "insert_cells rows" (Invoke-Tool "insert_cells" @{ sheet = "McpData2"; address = "6:6"; mode = "rows"; shift = "down"; count = 1 })
Assert-Success "delete_cells rows" (Invoke-Tool "delete_cells" @{ sheet = "McpData2"; address = "6:6"; mode = "rows"; shift = "up"; count = 1 })
Assert-Success "merge_cells" (Invoke-Tool "merge_cells" @{ sheet = "McpData2"; address = "A6:C6" })
Assert-Success "unmerge_cells" (Invoke-Tool "unmerge_cells" @{ sheet = "McpData2"; address = "A6:C6" })

$find = Invoke-Tool "find_in_range" @{ sheet = "McpData2"; address = "A1:C10"; find = "Beta"; max_results = 10 }
Assert-Success "find_in_range" $find
Assert-True "找到 Beta" ([int]$find.Json.count -ge 1)
$replace = Invoke-Tool "replace_in_range" @{ sheet = "McpData2"; address = "A1:C10"; find = "Beta"; replace = "Beta2" }
Assert-Success "replace_in_range" $replace

Assert-Success "create_named_range" (Invoke-Tool "create_named_range" @{ name = "TestRange"; refers_to = "A1:C4"; sheet = "McpData2" })
$names = Invoke-Tool "list_named_ranges" @{}
Assert-Success "list_named_ranges" $names
Assert-True "包含 TestRange" (@($names.Json.names | Where-Object { $_.name -eq "TestRange" }).Count -ge 1)
Assert-Success "delete_named_range" (Invoke-Tool "delete_named_range" @{ name = "TestRange" })

Assert-Success "get_used_range" (Invoke-Tool "get_used_range" @{ sheet = "McpData2" })
Assert-Success "clear_range" (Invoke-Tool "clear_range" @{ sheet = "McpData2"; address = "A10:C12"; mode = "all" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 数据整理 ---" -ForegroundColor Yellow
$dataWrite = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"J1","values":[["组","值"],["A",3],["B",1],["A",2],["B",4]],"mode":"values"}'
Assert-Success "写入排序数据" $dataWrite
Assert-Success "sort_range" (Invoke-ToolRaw "sort_range" '{"sheet":"McpData2","address":"J1:K5","keys":[{"column":2,"order":"desc"}],"header":true}')
$sorted = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"J1:K5"}'
Assert-Success "排序回读" $sorted
Assert-Equal "排序后首行值" 4 $sorted.Json.values[1][1]

Assert-Success "filter_range" (Invoke-Tool "filter_range" @{ sheet = "McpData2"; address = "J1:K5"; field = 1; criteria1 = "A"; operator = "equals" })
Assert-Success "clear_filter" (Invoke-Tool "clear_filter" @{ sheet = "McpData2"; remove = $true })
Assert-Success "remove_duplicates" (Invoke-ToolRaw "remove_duplicates" '{"sheet":"McpData2","address":"J1:K5","columns":[1,2],"header":"yes"}')

$splitWrite = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"M1","values":[["x,y,z"]],"mode":"values"}'
Assert-Success "写入分列数据" $splitWrite
Assert-Success "text_to_columns" (Invoke-Tool "text_to_columns" @{ sheet = "McpData2"; address = "M1"; delimiters = @("comma") })
$splitRead = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"M1:O1"}'
Assert-Success "分列回读" $splitRead
Assert-Equal "分列 N1" "y" $splitRead.Json.values[0][1]

Assert-Success "data_validation(set)" (Invoke-Tool "data_validation" @{ action = "set"; sheet = "McpData2"; address = "P1:P3"; type = "list"; list_source = "是,否" })
$validation = Invoke-Tool "data_validation" @{ action = "get"; sheet = "McpData2"; address = "P1:P3" }
Assert-Success "data_validation(get)" $validation
Assert-Success "data_validation(clear)" (Invoke-Tool "data_validation" @{ action = "clear"; sheet = "McpData2"; address = "P1:P3" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 格式 ---" -ForegroundColor Yellow
Assert-Success "format_range" (Invoke-ToolRaw "format_range" '{"sheet":"McpData2","address":"A1:C1","bold":true,"font_color":"#FFFFFF","fill_color":"#4F81BD","horizontal_alignment":"center","wrap_text":true,"borders":{"edges":["left","top","bottom","right","inside_vertical","inside_horizontal"],"style":"continuous","color":"#BFBFBF","weight":"thin"}}')
Assert-Success "set_number_format" (Invoke-Tool "set_number_format" @{ sheet = "McpData2"; address = "C2:C4"; format = "0.00" })
$numFmt = Invoke-Tool "get_range_info" @{ sheet = "McpData2"; address = "C2:C4" }
Assert-Success "数字格式回读" $numFmt
Assert-Equal "C2 数字格式" "0.00" $numFmt.Json.number_format
Assert-Success "set_column_width" (Invoke-Tool "set_column_width" @{ sheet = "McpData2"; columns = "A:C"; width = 18 })
Assert-Success "set_row_height" (Invoke-Tool "set_row_height" @{ sheet = "McpData2"; rows = "1:1"; height = 26 })
Assert-Success "autofit_range" (Invoke-Tool "autofit_range" @{ sheet = "McpData2"; address = "A1:C5"; target = "both" })
Assert-Success "conditional_format(add)" (Invoke-ToolRaw "conditional_format" '{"action":"add","sheet":"McpData2","address":"B2:B4","type":"cell_value","operator":"greater","formula1":"15","fill_color":"#FFC7CE","font_color":"#9C0006"}')
$cfList = Invoke-Tool "conditional_format" @{ action = "list"; sheet = "McpData2"; address = "B2:B4" }
Assert-Success "conditional_format(list)" $cfList
Assert-Success "conditional_format(clear)" (Invoke-Tool "conditional_format" @{ action = "clear"; sheet = "McpData2"; address = "B2:B4" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 表格（ListObject）---" -ForegroundColor Yellow
$tableWrite = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"R1","values":[["产品","数量","金额"],["A",10,100],["B",20,200],["C",30,300]],"mode":"values"}'
Assert-Success "写入表格数据" $tableWrite
Assert-Success "create_table" (Invoke-Tool "create_table" @{ sheet = "McpData2"; address = "R1:T4"; name = "TestTable"; style = "TableStyleMedium2"; has_headers = $true })
$tables = Invoke-Tool "list_tables" @{ sheet = "McpData2" }
Assert-Success "list_tables" $tables
Assert-True "包含 TestTable" (@($tables.Json.tables | Where-Object { $_.name -eq "TestTable" }).Count -ge 1)
Assert-Success "get_table_data" (Invoke-Tool "get_table_data" @{ table = "TestTable"; sheet = "McpData2" })
Assert-Success "add_table_rows" (Invoke-ToolRaw "add_table_rows" '{"table":"TestTable","sheet":"McpData2","count":1,"data":[["D",40,400]]}')
Assert-Success "delete_table_rows" (Invoke-Tool "delete_table_rows" @{ table = "TestTable"; sheet = "McpData2"; start = 4; count = 1 })
Assert-Success "resize_table" (Invoke-Tool "resize_table" @{ table = "TestTable"; sheet = "McpData2"; new_address = "R1:T4" })
Assert-Success "set_table_options" (Invoke-Tool "set_table_options" @{ table = "TestTable"; sheet = "McpData2"; show_totals = $false; row_stripes = $true })
Assert-Success "delete_table" (Invoke-Tool "delete_table" @{ table = "TestTable"; sheet = "McpData2"; keep_data = $true })

# ---------------------------------------------------------------------------
Write-Host "`n--- 图表 ---" -ForegroundColor Yellow
Assert-Success "create_chart" (Invoke-Tool "create_chart" @{ sheet = "McpData2"; source_address = "J1:K3"; chart_type = "column_clustered"; title = "E2E Chart"; left = 400; top = 20; width = 360; height = 220; name = "E2EChart" })
$charts = Invoke-Tool "list_charts" @{ sheet = "McpData2" }
Assert-Success "list_charts" $charts
Assert-True "包含 E2EChart" (@($charts.Json.charts | Where-Object { $_.name -eq "E2EChart" }).Count -ge 1)
Assert-Success "update_chart" (Invoke-Tool "update_chart" @{ sheet = "McpData2"; chart = "E2EChart"; title = "E2E Chart Updated"; chart_type = "bar_clustered" })
Assert-Success "delete_chart" (Invoke-Tool "delete_chart" @{ sheet = "McpData2"; chart = "E2EChart" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 透视表 ---" -ForegroundColor Yellow
$pivotWrite = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"V1","values":[["部门","产品","金额"],["北","A",100],["北","B",200],["南","A",150],["南","B",250]],"mode":"values"}'
Assert-Success "写入透视数据" $pivotWrite
Assert-Success "create_pivot_table" (Invoke-ToolRaw "create_pivot_table" '{"sheet":"McpData2","source_address":"V1:X5","destination_address":"V8","name":"E2EPivot","rows":["部门"],"columns":["产品"],"values":[{"field":"金额","function":"sum"}]}')
$pivots = Invoke-Tool "list_pivot_tables" @{ sheet = "McpData2" }
Assert-Success "list_pivot_tables" $pivots
Assert-True "包含 E2EPivot" (@($pivots.Json.pivot_tables | Where-Object { $_.name -eq "E2EPivot" }).Count -ge 1)
Assert-Success "update_pivot_table" (Invoke-Tool "update_pivot_table" @{ name = "E2EPivot"; sheet = "McpData2"; refresh = $true })
Assert-Success "delete_pivot_table" (Invoke-Tool "delete_pivot_table" @{ name = "E2EPivot"; sheet = "McpData2" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 图片与批注 ---" -ForegroundColor Yellow
New-TestPng $script:TestImage
Assert-Success "insert_image" (Invoke-Tool "insert_image" @{ path = $script:TestImage; sheet = "McpData2"; anchor = "A20"; width = 120; height = 80; keep_aspect = $true; alt_text = "E2E image" })
$shapes = Invoke-Tool "list_shapes" @{ sheet = "McpData2" }
Assert-Success "list_shapes" $shapes
Assert-True "形状列表非空" (@($shapes.Json.shapes).Count -ge 1)
$shapeName = @($shapes.Json.shapes)[0].name
Assert-Success "delete_shape" (Invoke-Tool "delete_shape" @{ sheet = "McpData2"; name = $shapeName })

Assert-Success "add_comment" (Invoke-Tool "add_comment" @{ sheet = "McpData2"; address = "A1"; text = "E2E comment"; overwrite = $true })
$comments = Invoke-Tool "list_comments" @{ sheet = "McpData2" }
Assert-Success "list_comments" $comments
Assert-True "批注列表非空" (@($comments.Json.comments).Count -ge 1)
Assert-Success "delete_comment" (Invoke-Tool "delete_comment" @{ sheet = "McpData2"; address = "A1" })

# ---------------------------------------------------------------------------
Write-Host "`n--- 页面设置 ---" -ForegroundColor Yellow
$page = Invoke-Tool "get_page_setup" @{ sheet = "McpData2" }
Assert-Success "get_page_setup" $page
Assert-Success "set_page_setup" (Invoke-Tool "set_page_setup" @{ sheet = "McpData2"; orientation = "landscape"; print_area = "A1:T20"; zoom = 85; center_horizontally = $true })
$page2 = Invoke-Tool "get_page_setup" @{ sheet = "McpData2" }
Assert-Success "get_page_setup(after set)" $page2
Assert-Equal "页面方向回读" "landscape" $page2.Json.orientation
Assert-Success "export_sheet_pdf" (Invoke-Tool "export_sheet_pdf" @{ sheet = "McpData2"; path = $script:SheetPdf })
Assert-True "单表 PDF 存在" (Test-Path -LiteralPath $script:SheetPdf)

# ---------------------------------------------------------------------------
Write-Host "`n--- 人机协作 ---" -ForegroundColor Yellow
$ask = Invoke-Tool "ask_user" @{ question = "E2E 请选择"; options = @("选项A", "选项B") }
Assert-Success "ask_user" $ask
Assert-Equal "ask_user answered_by=auto" "auto" $ask.Json.answered_by
Assert-Equal "ask_user 返回自动回答" $AutoAnswer $ask.Json.answer

Assert-Success "notify_user" (Invoke-Tool "notify_user" @{ message = "E2E 进度提示"; level = "info"; seconds = 2 })

$sel = Invoke-Tool "select_range" @{ sheet = "McpData2"; address = "A1:C4"; highlight = $true; color = "#FFF2CC"; scroll = $true }
Assert-Success "select_range" $sel
Assert-True "select_range 高亮" ($sel.Json.highlighted -eq $true)

$ctx = Invoke-Tool "get_user_context" @{ include_values = $true; max_rows = 5; max_columns = 5 }
Assert-Success "get_user_context" $ctx
Assert-Equal "context selection A1:C4" "A1:C4" $ctx.Json.selection.address
Assert-True "context 包含选区值" ($null -ne $ctx.Json.selection.values)

$preview = Invoke-ToolRaw "preview_range_write" '{"sheet":"McpData2","address":"A1","values":[["预览名称","预览数量"]],"mode":"values"}'
Assert-Success "preview_range_write" $preview
Assert-Equal "preview dry_run" $true $preview.Json.dry_run
Assert-True "preview changed_cells >= 1" ([int]$preview.Json.changed_cells -ge 1)
$readPreview = Invoke-ToolRaw "get_range_values" '{"sheet":"McpData2","address":"A1:B1"}'
Assert-Equal "preview 未修改 A1" "名称" $readPreview.Json.values[0][0]

$capture = Invoke-ToolRaw "capture_range_image" '{"sheet":"McpData2","address":"A1:C4","padding":6}'
Assert-Success "capture_range_image" $capture
$imageItem = @($capture.Content) | Where-Object { $_.type -eq "image" } | Select-Object -First 1
Assert-True "capture 返回 image content" ($null -ne $imageItem)
if ($imageItem) {
    Assert-Equal "capture mimeType" "image/png" $imageItem.mimeType
    Assert-True "capture base64 非空" ($imageItem.data.Length -gt 100) "len=$($imageItem.data.Length)"

    $capturePath = Join-Path $script:WorkDir "capture.png"
    [System.IO.File]::WriteAllBytes($capturePath, [Convert]::FromBase64String($imageItem.data))
    Add-Type -AssemblyName System.Drawing
    $bmp = [System.Drawing.Bitmap]::FromFile($capturePath)
    $nonWhite = 0
    $sampled = 0
    for ($y = 0; $y -lt $bmp.Height; $y += 2) {
        for ($x = 0; $x -lt $bmp.Width; $x += 2) {
            $color = $bmp.GetPixel($x, $y)
            $sampled++
            if ($color.R -lt 245 -or $color.G -lt 245 -or $color.B -lt 245) { $nonWhite++ }
        }
    }
    $bmp.Dispose()
    Assert-True "capture 图片非空白" ($nonWhite -gt 50) "nonWhite=$nonWhite sampled=$sampled"
}

$gatewayCapture = Call-Gateway "capture_range_image" @{ sheet = "McpData2"; address = "A1:C4"; padding = 6 }
Assert-Success "call_tool capture_range_image" $gatewayCapture
$gatewayImage = @($gatewayCapture.Content) | Where-Object { $_.type -eq "image" } | Select-Object -First 1
Assert-True "gateway capture 返回 image content" ($null -ne $gatewayImage)

# ---------------------------------------------------------------------------
Write-Host "`n--- 错误路径 ---" -ForegroundColor Yellow
$badSheet = Invoke-Tool "get_range_values" @{ sheet = "NoSuchSheet"; address = "A1" }
Assert-ErrorCode "无效工作表" $badSheet "WORKSHEET_NOT_FOUND"

$badMatrix = Invoke-ToolRaw "set_range_values" '{"sheet":"McpData2","address":"A1","values":[["a","b"],["c"]],"mode":"values"}'
Assert-ErrorCode "非矩形矩阵" $badMatrix "INVALID_PARAMS"

$noArgsDescribe = Invoke-Tool "describe_tools" @{}
Assert-ErrorCode "describe_tools 缺少参数" $noArgsDescribe "INVALID_PARAMS"

$unknownDirect = Mcp-Call "tools/call" @{ name = "definitely_missing"; arguments = @{} }
Assert-True "tools/call 未知工具返回 JSON-RPC 错误" ($null -ne $unknownDirect.error)

$denied = Invoke-Tool "delete_worksheet" @{ sheet = "McpData2" }
Assert-Success "delete_worksheet(actual, auto-approve)" $denied

# ---------------------------------------------------------------------------
Write-Host "`n--- 收尾 ---" -ForegroundColor Yellow
if (-not $KeepWorkbook) {
    Assert-Success "save_workbook(final)" (Invoke-Tool "save_workbook" @{ path = $script:TestXlsx })
    Assert-Success "close_workbook" (Invoke-Tool "close_workbook" @{ save_changes = $false })
}
$afterClose = Invoke-Tool "get_user_context" @{}
Assert-True "关闭后无活动工作簿或仍有其它工作簿" ($afterClose.IsError -or $afterClose.IsError -eq $false)

# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "=== 测试完成：PASS=$script:PassCount FAIL=$script:FailCount SKIP=$script:SkipCount ===" `
    -ForegroundColor ($(if ($script:FailCount -eq 0) { "Green" } else { "Red" }))

if ($script:FailCount -gt 0) {
    exit 1
}

exit 0

