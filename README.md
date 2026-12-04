# ExcelMcpServer — Excel MCP 服务器（VSTO 插件）

一个 Excel VSTO 插件。插件随 Excel 启动时自动在 `127.0.0.1:5102` 运行本地 HTTP 服务器，
通过 MCP（Model Context Protocol）的 Streamable HTTP 传输暴露 **88 个操作 Excel 的工具**。

本项目参考 `F:\word-plugin-mcp`（Word，端口 5101）与 `F:\office-plugin-mcp`（PowerPoint，端口 5100）
的成熟架构，并额外实现两项核心能力：

1. **工具渐进式披露**：默认 `tools/list` 只暴露 **15 个**网关/协作/高频工具（约 2k tokens），
   AI 通过 `list_tool_groups` → `describe_tools` → `call_tool` / `call_tools` 按需发现并执行全部工具，
   大幅降低上下文占用；同时兼容静态工具列表客户端。
2. **人机协作**：读取用户选区上下文、模态提问（`ask_user`）、破坏性操作自动人工批准、
   写入前 diff 预览（`preview_range_write`）、选区高亮（`select_range`）、区域截图（`capture_range_image`）、
   状态栏提示（`notify_user`）。

完整设计见 [SPEC.md](SPEC.md)。

---

## 快速开始

### 环境要求

- Windows + Excel 2013 及以上（推荐 2016/2019/Microsoft 365）
- Visual Studio 2019/2022/2026（Office/SharePoint 开发工作负载，含 VSTO 工具与 Office PIA）
- .NET Framework 4.8
- MCP 客户端（opencode / Claude Desktop / MCP Inspector）

### 构建 / 注册 / 启动

```powershell
# 构建 + 注册 + 启动 Excel（Excel 中未保存的内容会丢失）
powershell -ExecutionPolicy Bypass -File build.ps1 -StopExcel -Register -StartExcel

# 开发闭环：构建 + 注册 + 启动 + E2E（先确保没有正在编辑的重要文档）
powershell -ExecutionPolicy Bypass -File build.ps1 -StopExcel -Register -StartExcel -Test
```

手动注册（开发用 `|vstolocal`，避免 ClickOnce 版本冲突）：

```powershell
$key = "HKCU:\Software\Microsoft\Office\Excel\Addins\ExcelMcpServer"
New-Item -Path $key -Force | Out-Null
Set-ItemProperty $key -Name "Description"  -Value "ExcelMcpServer"
Set-ItemProperty $key -Name "FriendlyName" -Value "ExcelMcpServer"
Set-ItemProperty $key -Name "LoadBehavior" -Value 3 -Type DWord
Set-ItemProperty $key -Name "Manifest" `
  -Value "file:///F:/excel-mcp/ExcelMcpServer/bin/Debug/ExcelMcpServer.vsto|vstolocal"
```

> - 更新插件后必须**重启 Excel**（VSTO 不能热加载）。
> - 若加载失败，Excel 会把插件写入禁用列表：
>   `HKCU\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems`；删除后把
>   `LoadBehavior` 改回 3 再重启。
> - 其他电脑使用自签名证书时，需要把 `ExcelMcpServer_TemporaryKey.pfx` 导出的 `.cer`
>   导入目标机的 Root + TrustedPublisher，或改用企业/公共 CA 证书重新签名。

### 客户端配置

`opencode.json`：

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "servers": {
      "excel": {
        "type": "remote",
        "url": "http://127.0.0.1:5102/mcp",
        "disabled": false,
        "protocol": "legacy",
        "timeout": {
          "startup": 30000,
          "catalog": 30000,
          "execution": 600000
        }
      }
    }
  }
}
```

> 当前 opencode（V2）使用 `mcp.servers`；旧版客户端如使用直接 `mcp.excel` 写法，可将 `servers` 内的对象平移到 `mcp` 下并加 `enabled: true`。

Claude Desktop（`claude_desktop_config.json`）：

```json
{
  "mcpServers": {
    "excel": {
      "type": "http",
      "url": "http://127.0.0.1:5102/mcp"
    }
  }
}
```

---

## 渐进式披露（核心设计）

### 默认暴露的 15 个工具

| 工具 | 分组 | 作用 |
| --- | --- | --- |
| `list_tool_groups` | gateway | 分组目录 + 每个工具一行摘要 |
| `describe_tools` | gateway | 按 group/names 返回完整 JSON Schema（并解锁分组） |
| `call_tool` | gateway | 调用任意已注册工具（含隐藏工具） |
| `call_tools` | gateway | 顺序批量调用（最多 20 个） |
| `get_user_context` | collab | 工作簿/工作表/选区/邻域/表/批注/保护状态 |
| `ask_user` | collab | 模态提问（选项/自由文本/超时） |
| `notify_user` | collab | 状态栏提示 |
| `select_range` | collab | 选中/高亮/滚动到区域 |
| `capture_range_image` | collab | 区域截图，返回 MCP image content |
| `preview_range_write` | collab | 写入前 diff 预览，不修改 |
| `get_active_workbook_info` | workbook | 当前工作簿快速上下文 |
| `new_workbook` | workbook | 新建并激活工作簿（开屏页无工作簿时使用） |
| `get_range_values` | range | 读取区域值/公式/文本 |
| `set_range_values` | range | 写入二维值 |
| `save_workbook` | workbook | 保存/另存 |

> 若 Excel 停留在开屏页或当前没有工作簿，直接调用默认可见的 `new_workbook` 创建并激活工作簿；插件会同时把 Excel 窗口恢复到前台。

### 推荐工作流

1. `list_tool_groups`：先看有哪些能力，不要猜工具名。
2. `describe_tools`：对目标分组/工具获取精确 schema（一次最多 40 个）。
3. `call_tool` / `call_tools`：按 schema 执行；隐藏工具通过网关调用。
4. 写操作前 `get_user_context` / `preview_range_write`；破坏性操作会自动弹人工批准。
5. 需要用户选择时 `ask_user`；修改后用 `select_range` / `capture_range_image` 让用户核对。

### 暴露模式

`mcp.config.json` 的 `ExposureMode`：

| 模式 | tools/list |
| --- | --- |
| `gateway`（默认） | 15 个网关/协作/高频工具 |
| `groups` | `EnabledToolGroups` 指定分组（`core`/具体组/`all`） |
| `all` | 全部工具（调试用） |

> `tools/call` 始终可以调用任意已注册工具；`call_tool` 网关也始终可用。

---

## 人机协作

- **`get_user_context`**：用户说“帮我改这里/选中区域”时先定位。
- **`ask_user`**：需求不明确时弹窗询问；支持选项、自由文本、超时；返回 `answered_by`。
- **审批门**：`ApprovalMode=destructive`（默认）时，删除/清空/替换/关闭等破坏性工具执行前
  自动弹“允许/拒绝”对话框；可勾选“本次会话都允许此工具”；拒绝返回 `USER_DENIED`。
- **`preview_range_write`**：逐格 before/after diff + 冲突/变化计数，不修改工作簿。
- **`select_range`**：在 Excel 中选中并可选高亮目标区域。
- **`capture_range_image`**：把区域导出为 PNG，返回 MCP image content，便于多模态核对。
- **`notify_user`**：状态栏进度/警告提示。

自动化测试/无人值守：`InteractionMode=auto`，`AutoAnswer` 指定回答，`AutoApproveDestructive=true`
自动批准（仅建议测试环境使用）。

---

## 配置

插件目录（`bin\<Configuration>`）下自动生成 `mcp.config.json`：

```json
{
  "Host": "127.0.0.1",
  "Port": 5102,
  "LogDirectory": null,
  "ExposureMode": "gateway",
  "EnabledToolGroups": ["core"],
  "InteractionMode": "dialog",
  "ApprovalMode": "destructive",
  "InteractionTimeoutSeconds": 300,
  "AutoAnswer": null,
  "AutoApproveDestructive": false,
  "MaxToolCallsPerBatch": 20
}
```

- `Host` 只能回环（代码强制 `127.0.0.1`）；`Port` 1–65535，默认 5102。
- 无访问令牌：仅依赖本机回环监听、Host 白名单与 Origin 拒绝。
- 请求体上限 1MB；`/mcp` 仅 POST + `application/json`；拒绝 `Origin` 头；校验 Host。
- 日志：`%APPDATA%\ExcelMcpServer\Logs\excelmcp.log`（5MB 轮转）。

---

## 工具目录（分组）

> 完整参数与返回见 `describe_tools` 或 [SPEC.md](SPEC.md)。

| 分组 | 工具 |
| --- | --- |
| gateway（4） | `list_tool_groups`、`describe_tools`、`call_tool`、`call_tools` |
| collab（6） | `get_user_context`、`ask_user`、`notify_user`、`select_range`、`capture_range_image`、`preview_range_write` |
| workbook（13） | 信息/列表/新建/打开/激活/关闭/保存/备份/PDF/属性/保护/计算 |
| worksheet（12） | 列表/信息/新建/删除/改名/激活/复制/移动/可见性/标签色/冻结/保护 |
| range（16） | 读写/公式/清除/复制/插删/合并/查找替换/名称/已用区域 |
| data（6） | 排序/筛选/清除筛选/去重/分列/数据验证 |
| format（6） | 格式/数字格式/列宽/行高/自动调整/条件格式 |
| table（8） | 创建/列表/数据/加行/删行/调整/选项/删除 |
| chart（4） | 创建/列表/更新/删除 |
| pivot（4） | 创建/列表/更新/删除 |
| image（3） | 插入图片/列表/删除 |
| comment（3） | 添加/列表/删除 |
| page（3） | 页面设置读取/设置/单表 PDF |

> `tools/list` 的 `annotations.readOnlyHint` / `destructiveHint` 可帮助客户端区分读写与危险操作。

---

## 架构与线程模型（必读）

```
Kestrel 线程池                           Excel 主 UI 线程（STA）
┌───────────────────────┐   Send()     ┌──────────────────────────────┐
│ McpHttpMiddleware     │ ───────────► │ WindowsFormsSynchronization  │
│  → McpProtocolProcessor            │ Context + 隐藏 Control 锚点   │
│  → ToolExecutor（审批门）           │  → ExcelService（COM）        │
│  → Tool.Execute       │              │  → InteractionService（UI）   │
└───────────────────────┘              └──────────────────────────────┘
```

- Excel 对象模型只能在主 UI 线程调用；服务层每个公开方法第一步 `_marshaller.Invoke(...)`。
- VSTO 启动时 `SynchronizationContext.Current` 通常为 null，插件在 `ThisAddIn_Startup`
  安装 `WindowsFormsSynchronizationContext` + 隐藏控件锚点，Excel 消息泵处理投递。
- `Send` 同步阻塞 Kestrel 线程（请求/响应语义）；若已在 UI 线程则直接执行。
- 写操作统一 `WithSuspended`：关闭 ScreenUpdating/EnableEvents/DisplayAlerts 并切换手动计算，
  finally 恢复；异常通过 `ExceptionDispatchInfo` 保留原始类型与堆栈。
- 弹窗期间 Excel UI 被阻塞，其他 MCP 调用排队；用户离开/超时按拒绝处理。

### 撤销与保存

- 写操作只改内存中的工作簿；`save_workbook` 才落盘。
- Excel 只有单级撤销，插件不提供 `undo`；重要操作前建议 `backup_workbook` 或先保存。
- 构建/测试会重启 Excel，未保存内容会丢失。

---

## 安全

- 仅监听 `127.0.0.1`；Host 白名单；拒绝任何 `Origin`；要求 `application/json`。
- 请求体 1MB 上限；参数经过 JSON Schema + 运行时强校验。
- 无访问令牌；安全边界依赖仅回环监听 + Host/Origin/Content-Type 校验。
- 所有操作只作用于当前打开的工作簿；文件路径类工具只使用客户端明确给出的路径并校验存在性。
- 破坏性操作默认需要用户批准；`auto` 模式仅用于测试。

---

## 测试

```powershell
# Excel 已启动且 /health 返回 ok
powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1
```

本机验证：auto 模式 **192/192 PASS**；真实弹窗 UI **17/17 PASS**；`all` 模式 88 个工具。

覆盖：协议握手、渐进式披露（目录/describe/call/批量）、auto 提问、上下文、选区/高亮、
preview、截图、工作簿/工作表/区域/格式/数据/表格/图表/透视表/图片/批注/页面、
保存/备份/PDF/关闭、错误路径。

可选弹窗 UI 自动化测试（真实对话框）：

```powershell
powershell -ExecutionPolicy Bypass -File tests\run_ui_interaction_test.ps1
```

---

## 常见问题

| 现象 | 原因 / 解决 |
| --- | --- |
| `/health` 不通 | 插件未加载或端口被占用；查看 `excelmcp.log`，确认 Excel 已启动并重启。 |
| 工具数量不对 | 默认 gateway 模式只有 15 个；用 `list_tool_groups`/`describe_tools` 或改 `ExposureMode=all`。 |
| 修改后 Excel 看不到 | 写操作只改内存，界面会刷新；若开了手动计算，`calculate_workbook`。 |
| 弹窗不出现 | Excel 处于编辑单元格/模态状态；按 Esc 退出编辑后重试；检查 `InteractionMode`。 |
| 中文乱码 | 控制台编码问题，实际 JSON/Excel 内容正常；用读工具回读验证。 |
| 构建后插件没更新 | VSTO 不支持热加载；保存文档后重启 Excel；清理禁用项并确认 `LoadBehavior=3`。 |

---

## 与参考项目的关系

- 复用 Word/PowerPoint 项目的 VSTO 工程模板、Kestrel + JSON-RPC + UI 线程封送、日志/配置模式。
- 新增：反射式工具注册、渐进式披露网关、`ask_user` 模态协作、破坏性操作审批门、
  `preview_range_write`、`capture_range_image`。
- 端口 5102，避免与 Word（5101）/PowerPoint（5100）冲突。
