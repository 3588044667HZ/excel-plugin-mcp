# ExcelMcpServer 规格说明（SPEC）

> VSTO Excel 插件 + MCP 服务器
> 参考实现：`F:\word-plugin-mcp`（Word，端口 5101）、`F:\office-plugin-mcp`（PowerPoint，端口 5100）
> 端口：**5102**（与 Word/PowerPoint 错开，可同时运行）
> 版本：1.0（2026-11-30）

---

## 1. 目标与非目标

### 1.1 目标

1. **VSTO 形态**：随 Excel 启动加载，进程内访问 `Application` 对象模型，实时操作当前打开的工作簿，所有修改立即在 Excel 界面可见。
2. **MCP over Streamable HTTP**：在 `127.0.0.1:5102/mcp` 提供 JSON-RPC 2.0（initialize / tools/list / tools/call / ping / notifications），支持 `Accept: text/event-stream` 单事件返回。
3. **工具渐进式披露**：
   - 默认 `tools/list` 只暴露 **15 个网关/协作/高频工具**（约 2k tokens），而不是全部 88 个工具；
   - AI 通过 `list_tool_groups` → `describe_tools` → `call_tool` / `call_tools` 逐层获取能力与精确 schema，再执行；
   - 兼容静态工具列表客户端（客户端无需重新拉取 `tools/list` 也能使用隐藏工具）；
   - 提供 `groups` / `all` 两种兼容模式。
4. **人机协作**：
   - 读取用户当前上下文（工作簿/工作表/选区/邻域数据/表/批注/保护状态）；
   - 向用户提问并阻塞等待选择（模态对话框）；
   - 破坏性操作执行前自动弹出**人工批准**对话框；
   - 写操作前可 `preview_range_write` 预演 diff；
   - `select_range` 在 Excel 中选中并高亮目标区域，`capture_range_image` 把区域截图返回给多模态模型；
   - `notify_user` 通过状态栏向用户反馈进度。
5. **可测试**：E2E 测试覆盖协议、渐进式披露、人机协作（auto 模式）、工作簿/工作表/区域/格式/表格/图表/透视表/批注/图片/页面、错误路径。

### 1.2 非目标

- 不实现 OAuth / DCR / PKCE / 多用户远程部署；
- 不做宏（VBA）执行、外部数据源连接、Power Query；
- 不追求 100% 覆盖 Excel 对象模型；优先高频、可回读验证的操作；
- 不自动保存用户文件（写操作只改内存，`save_workbook` 才落盘）。

---

## 2. 总体架构

```
┌──────────────────────────── EXCEL.EXE（.NET Framework 4.8 进程）────────────────────────────┐
│  VSTO Add-in（ThisAddIn）                                                                    │
│   Startup: 日志 → 配置 → OfficeThreadMarshaller.Install → 服务/注册表/协议 → Kestrel.Start    │
│   Shutdown: Kestrel.Stop → 释放                                                               │
│                                                                                              │
│  ┌──────── Kestrel 线程池 ────────┐        ┌──────── Excel 主 UI 线程（STA）────────┐         │
│  │ McpHttpMiddleware (/mcp)       │        │ WindowsFormsSynchronizationContext      │         │
│  │  → McpProtocolProcessor        │ Send() │  → ExcelService（所有 COM 调用）        │         │
│  │  → ToolExecutor（审批门）       │ ─────► │  → InteractionService（弹窗/状态栏）    │         │
│  │  → Tool.Execute                │        │  → PromptForm（人机协作）               │         │
│  └────────────────────────────────┘        └──────────────────────────────────────────┘         │
└──────────────────────────────────────────────────────────────────────────────────────────────┘
                                      ▲ HTTP 127.0.0.1:5102
                          opencode / Claude Desktop / MCP Inspector
```

### 2.1 分层

| 层 | 文件 | 职责 |
| --- | --- | --- |
| 入口 | `ThisAddIn.cs` / `ThisAddIn.Designer.*` | 生命周期、组装依赖、启动/停止 Kestrel |
| 配置 | `Mcp/McpSettings.cs` | `mcp.config.json` 读取/生成/校验 |
| 日志 | `Logging/*` | `%APPDATA%\ExcelMcpServer\Logs\excelmcp.log`，5MB 轮转 |
| 线程 | `Mcp/Threading/OfficeThreadMarshaller.cs` | 把任意线程调用封送到 Excel 主线程（同步 Send） |
| HTTP | `Mcp/Server/*` | Kestrel 自托管、路由、Host/Origin/Content-Type 校验、SSE |
| 协议 | `Mcp/Protocol/*` | JSON-RPC、initialize（含 instructions）、tools/list、tools/call |
| 注册表 | `Mcp/Tools/ToolRegistry.cs` | 反射发现全部 `ITool`、分组、可见性、目录、解锁状态 |
| 执行 | `Mcp/Tools/ToolExecutor.cs` | 统一执行入口：审批门 → 执行（写操作由服务层 `WithSuspended` 保护） |
| 工具 | `Mcp/Tools/*.cs` | JSON Schema + 参数校验 + 调用服务层 |
| 服务 | `Services/*.cs` | Excel COM 对象模型、DTO/JObject 结果、业务错误 |
| 协作 | `Mcp/Interaction/*` | `PromptForm` 模态框、`InteractionService` 审批/提问/通知 |

### 2.2 线程模型（必须遵守）

1. Excel 的对象模型只能在主 UI 线程调用，否则 `RPC_E_WRONG_THREAD`。
2. Kestrel 在线程池线程处理请求 → 服务层每个公开方法第一步 `_marshaller.Invoke(...)`。
3. `ThisAddIn_Startup` 运行在主线程：安装 `WindowsFormsSynchronizationContext` + 隐藏 `Control` 锚点；Excel 的消息泵处理投递。
4. `Send` 同步阻塞 Kestrel 线程，符合请求/响应；若已在 UI 线程则直接执行，避免死锁。
5. 弹窗（ask_user/approval）也在 UI 线程：请求线程等待用户；弹窗期间其他 Excel COM 调用会排队（文档注明）。
6. 写操作统一通过服务层 `WithSuspended` 包裹（`ToolExecutor` 负责审批门）：
   - `Application.ScreenUpdating = false`
   - `Application.EnableEvents = false`
   - `Application.DisplayAlerts = false`（仅在显式需要时；保存/关闭流程内使用）
   - `Application.Calculation = xlCalculationManual`
   - finally 恢复原值（嵌套用深度计数）
7. 异常通过 `ExceptionDispatchInfo` 原样重抛；服务层把 COM 异常映射为 `McpToolException` 业务码。

---

## 3. 工具渐进式披露

### 3.1 三种暴露模式（`ExposureMode`）

| 模式 | `tools/list` 内容 | 用途 |
| --- | --- | --- |
| `gateway`（默认） | 4 个网关 + 6 个协作 + 5 个高频 = **15 个** | 控制上下文；AI 按需发现 |
| `groups` | `EnabledToolGroups` 指定分组（`core`/具体组/`all`） | 兼容 Word 插件的分组模式 |
| `all` | 全部 88 个工具 | 调试、专用客户端 |

> `tools/call` 始终可调用**任意已注册工具**；`call_tool` 网关也始终可用。

### 3.2 默认可见的 15 个工具

| 工具 | 分组 | 作用 |
| --- | --- | --- |
| `list_tool_groups` | gateway | 列出分组、工具数、每个工具的一行摘要 |
| `describe_tools` | gateway | 按分组/工具名返回完整 JSON Schema；同时解锁该组 |
| `call_tool` | gateway | 按名称调用任意已注册工具（渐进式披露核心） |
| `call_tools` | gateway | 顺序批量调用（最多 20 个），单请求多步操作 |
| `get_user_context` | collab | 当前工作簿/工作表/选区/邻域/表/批注/保护状态 |
| `ask_user` | collab | 模态对话框向用户提问（选项/自由文本/超时） |
| `notify_user` | collab | 状态栏提示（进度/警告），不阻塞 |
| `select_range` | collab | 选中并滚动到区域，可高亮，便于用户核对 |
| `capture_range_image` | collab | 区域截图（PNG base64 + MCP image content） |
| `preview_range_write` | collab | 预演写入 diff，不修改工作簿 |
| `get_active_workbook_info` | workbook | 当前工作簿快速上下文 |
| `new_workbook` | workbook | 新建并激活工作簿；开屏页无工作簿时使用 |
| `get_range_values` | range | 读取区域值/公式/显示文本（高频） |
| `set_range_values` | range | 写入二维值（高频） |
| `save_workbook` | workbook | 保存（高频） |

### 3.3 发现工作流（写入 initialize.instructions，模型必读）

1. 若 Excel 停留在开屏页/没有工作簿：直接调用默认可见的 `new_workbook` 创建并激活工作簿。
2. `list_tool_groups`：先看有哪些能力（分组 + 一行摘要），不要猜工具名。
3. `describe_tools`：对目标分组/工具名获取精确参数 schema（一次最多 40 个）；返回后会“解锁”该组。
4. `call_tool` / `call_tools`：按 schema 执行；隐藏工具通过网关调用。
5. 写操作前：`get_user_context` 定位；必要时 `preview_range_write`；破坏性操作由审批门自动询问用户。
6. 用户需要选择/补充信息时：`ask_user`；执行后可用 `select_range` / `capture_range_image` 让用户看到结果。

### 3.4 目录与解锁

- `ToolRegistry` 在启动时反射扫描程序集内所有 `ITool` 实现，按 `Group` 分组排序。
- `describe_tools(group=...)` 会把该组加入 `_unlockedGroups`；后续 `tools/list`（客户端重连/刷新时）会包含已解锁组。
- `describe_tools(names=[...])` 只返回指定工具，不要求整组。
- `list_tool_groups(include_tools=false)` 只返回组名/数量/说明，进一步节省上下文。
- `tools/list` 为只读工具加 `annotations.readOnlyHint=true`，破坏性工具加 `destructiveHint=true`。
- 注册表构造时校验：工具名唯一、分组非空、网关工具齐全；缺失直接启动失败（日志 + MessageBox）。

### 3.5 网关语义

- `call_tool(tool_name, arguments)`：
  - 禁止调用 `call_tool` / `call_tools`（防递归）；
  - 通过 `ToolExecutor` 执行，因此内部工具同样受审批门约束；
  - 返回 `{tool, ok, data}`；失败返回 `{tool, ok:false, error:{code,message}}`（不把整个调用标记为 isError，便于 AI 修正后重试）；
  - 若内部工具返回 `$content`（图片），网关把该 content 数组原样透传并附加一段元数据 text。
- `call_tools(calls=[{tool, arguments}], stop_on_error=true)`：
  - 最多 20 个；顺序执行；每个结果同上；
  - `stop_on_error=true` 时遇到失败立即停止，返回已执行结果与 `stopped_at`。

---

## 4. 人机协作

### 4.1 配置

```json
{
  "InteractionMode": "dialog",          // dialog | auto
  "ApprovalMode": "destructive",        // none | destructive | writes | all
  "InteractionTimeoutSeconds": 300,
  "AutoAnswer": null,                   // auto 模式下 ask_user 的固定回答
  "AutoApproveDestructive": false       // auto 模式下是否自动批准
}
```

- **dialog（默认）**：真实弹窗，阻塞等待用户。
- **auto**：无人值守/自动化测试；`ask_user` 返回 `AutoAnswer`（或第一个选项），审批返回 `AutoApproveDestructive`。
- 超时：弹窗自动关闭，返回 `answered_by=timeout`；审批超时视为**拒绝**。

### 4.2 工具行为

| 工具 | 行为 |
| --- | --- |
| `get_user_context` | 返回工作簿/工作表/选区地址与值（≤20×10）、活动单元格、UsedRange、附近表/批注、冻结窗格、保护状态；支持 `include_values=false` 只看定位 |
| `ask_user` | 参数：`question`、`options[]`、`allow_free_text`、`timeout_seconds`、`details`；返回 `{answer, selected_index, free_text, answered_by, prompt_id}` |
| `notify_user` | 参数：`message`、`level`(info/warn/error)、`seconds`；写 Excel 状态栏并在 N 秒后清空 |
| `select_range` | 参数：`sheet`、`address`、`highlight`、`color`、`scroll`；在 Excel 中选中区域，可选高亮（`Interior.Color`），返回地址 |
| `capture_range_image` | 参数：`sheet`、`address`、`padding`；通过 `Range.CopyPicture` 复制位图到剪贴板并导出 PNG（xlPrinter 优先、xlScreen 回退），返回 MCP image content（base64）+ 尺寸 |
| `preview_range_write` | 参数：`sheet`、`address`、`values`、`mode`、`context_chars`；返回 before/after/差异单元格数/冲突，不修改 |

### 4.3 审批门（ToolExecutor）

- 每个 `ITool` 声明 `IsReadOnly` / `IsDestructive`。
- `ApprovalMode=destructive`（默认）：仅 `IsDestructive=true` 的工具需要批准；
- `writes`：所有非只读工具需要批准；
- `all`：全部工具（含只读）需要批准（演示/高安全场景）；
- `none`：不弹审批（不推荐）。
- 对话框内容：工具名、分组、摘要、参数 JSON（截断 2000 字符）、允许/拒绝；可选“本次会话都允许此工具”。
- 拒绝：抛 `McpToolException("USER_DENIED", "用户拒绝了该操作")`；
- 会话级批准：`HashSet<string>` 按工具名缓存（内存，重启失效）。
- `capture_range_image` / `preview_range_write` 标记为只读，不触发审批。

### 4.4 安全提示

- 所有写操作只改内存中的工作簿；保存需显式 `save_workbook`。
- 重要操作前建议 `backup_workbook`（已保存文件复制；未保存文件另存到备份路径）。
- 文档写明：弹窗期间 Excel UI 被阻塞；用户离开/超时会拒绝。

---

## 5. 工具目录（88 个）

图例：RO=只读，D=破坏性（默认审批）。

### 5.1 gateway（4）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `list_tool_groups` | ✓ | | 分组目录（名称/数量/说明/工具摘要） |
| `describe_tools` | ✓ | | 按组/名称返回完整 schema，并解锁该组 |
| `call_tool` | | | 调用任意已注册工具（渐进式披露核心） |
| `call_tools` | | | 顺序批量调用，最多 20 个 |

### 5.2 collab（6）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `get_user_context` | ✓ | | 当前工作簿/工作表/选区/邻域/表/批注/保护 |
| `ask_user` | | | 模态提问，选项/自由文本/超时 |
| `notify_user` | | | 状态栏消息 |
| `select_range` | | | 选中/滚动/高亮区域 |
| `capture_range_image` | ✓ | | 区域截图，返回 image content |
| `preview_range_write` | ✓ | | 写入 diff 预览，不修改 |

### 5.3 workbook（13）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `get_active_workbook_info` | ✓ | | 名称/路径/保存状态/表数/活动表/选区 |
| `list_workbooks` | ✓ | | 所有打开工作簿 |
| `new_workbook` | | | 新建工作簿 |
| `open_workbook` | | | 按路径打开（可只读） |
| `activate_workbook` | | | 按名称/索引切换 |
| `close_workbook` | | ✓ | 关闭（可选保存） |
| `save_workbook` | | | 保存；提供 path 时另存为 |
| `backup_workbook` | | | 备份到指定/自动路径 |
| `export_workbook_pdf` | | | 导出 PDF（可指定页范围） |
| `get_workbook_properties` | ✓ | | 内置/自定义文档属性 |
| `set_workbook_properties` | | | 设置内置/自定义属性 |
| `set_workbook_protection` | | ✓ | 保护/取消保护（结构/窗口） |
| `calculate_workbook` | | | 立即计算（可指定计算模式） |

### 5.4 worksheet（12）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `list_worksheets` | ✓ | | 名称/索引/可见性/UsedRange/表/保护 |
| `get_worksheet_info` | ✓ | | 单表详情 |
| `add_worksheet` | | | 新建/指定位置 |
| `delete_worksheet` | | ✓ | 删除（不允许删到 0 张） |
| `rename_worksheet` | | | 重命名 |
| `activate_worksheet` | | | 激活并返回上下文 |
| `copy_worksheet` | | | 复制到位置/另存工作簿 |
| `move_worksheet` | | | 移动位置 |
| `set_worksheet_visibility` | | | visible/hidden/veryHidden |
| `set_worksheet_tab_color` | | | 设置/清除工作表标签颜色 |
| `set_worksheet_protection` | | ✓ | 保护/取消保护 |
| `freeze_panes` | | | 冻结/取消冻结窗格 |

### 5.5 range（16）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `get_range_values` | ✓ | | 值/公式/显示文本/数字格式，矩阵，分页上限 |
| `get_range_info` | ✓ | | 地址/行列数/合并/样式/保护/公式标志 |
| `set_range_values` | | | 写二维值（mode=values/formulas），可 resize/自动格式 |
| `set_range_formulas` | | | 写二维公式（A1 或 R1C1） |
| `clear_range` | | ✓ | 清除内容/格式/批注/全部 |
| `copy_range` | | | 复制到目标（值/公式/格式/全部） |
| `insert_cells` | | | 插入行/列/单元格（shift） |
| `delete_cells` | | ✓ | 删除行/列/单元格（shift） |
| `merge_cells` | | | 合并（可跨行/列） |
| `unmerge_cells` | | | 取消合并 |
| `find_in_range` | ✓ | | 查找文本/公式，返回地址/行列/上下文 |
| `replace_in_range` | | ✓ | 查找替换（全部/首个） |
| `create_named_range` | | | 定义名称 |
| `list_named_ranges` | ✓ | | 列出名称/引用范围 |
| `delete_named_range` | | ✓ | 删除名称 |
| `get_used_range` | ✓ | | 工作表已用区域 |

### 5.6 data（6）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `sort_range` | | | 多键排序（列/方向/表头/排序方式） |
| `filter_range` | | | 自动筛选（字段/条件/操作符） |
| `clear_filter` | | | 清除筛选 |
| `remove_duplicates` | | ✓ | 按列去重 |
| `text_to_columns` | | | 分隔符分列 |
| `data_validation` | | | 设置/清除/读取数据验证 |

### 5.7 format（6）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `format_range` | | | 字体/颜色/底纹/边框/对齐/换行/缩进/锁定 |
| `set_number_format` | | | 数字格式（内置/自定义） |
| `set_column_width` | | | 列宽（自动/指定） |
| `set_row_height` | | | 行高（自动/指定） |
| `autofit_range` | | | 自动调整行/列 |
| `conditional_format` | | | 添加/清除/列出条件格式（cell value/color scale） |

### 5.8 table（8）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `create_table` | | | 区域转表格（名称/样式/表头） |
| `list_tables` | ✓ | | 表清单（名称/范围/行数/样式） |
| `get_table_data` | ✓ | | 表头/数据/总计行 |
| `add_table_rows` | | | 追加行（数据/数量） |
| `delete_table_rows` | | ✓ | 删除行（索引/数量） |
| `resize_table` | | | 调整表范围 |
| `set_table_options` | | | 样式/条纹/首列/末列/总计行 |
| `delete_table` | | ✓ | 表格转回普通区域 |

### 5.9 chart（4）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `create_chart` | | | 由区域创建图表（类型/位置/尺寸/标题/图例） |
| `list_charts` | ✓ | | 图表清单（名称/类型/范围/位置/标题） |
| `update_chart` | | | 修改源数据/类型/标题/图例/位置/尺寸 |
| `delete_chart` | | ✓ | 删除图表 |

### 5.10 pivot（4）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `create_pivot_table` | | | 源区域 + 目标位置 + 行/列/值/筛选字段 |
| `list_pivot_tables` | ✓ | | 透视表清单（名称/范围/源） |
| `update_pivot_table` | | | 调整字段/聚合/刷新/数字格式 |
| `delete_pivot_table` | | ✓ | 删除透视表 |

### 5.11 image（3）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `insert_image` | | | 插入图片（位置/尺寸/等比/alt） |
| `list_shapes` | ✓ | | 形状/图片清单（名称/类型/位置/尺寸） |
| `delete_shape` | | ✓ | 按名称/索引删除形状 |

### 5.12 comment（3）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `add_comment` | | | 添加/更新批注（作者/可见/覆盖） |
| `list_comments` | ✓ | | 批注清单（地址/作者/文本/可见） |
| `delete_comment` | | ✓ | 删除批注（按地址/全部） |

### 5.13 page（3）

| 工具 | RO | D | 说明 |
| --- | --- | --- | --- |
| `get_page_setup` | ✓ | | 纸张/方向/边距/缩放/打印区域/标题行 |
| `set_page_setup` | | | 设置页面设置与打印区域 |
| `export_sheet_pdf` | | | 单表导出 PDF |

---

## 6. 配置与安全

### 6.1 `mcp.config.json`（插件目录，首次运行自动生成）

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

### 6.2 约束

- `Host` 只能是 `127.0.0.1` / `localhost`，代码强制收敛到回环地址；
- `Port` 1–65535，默认 5102；
- `ExposureMode` ∈ {gateway, groups, all}；`gateway` 时 `EnabledToolGroups` 只影响解锁/刷新列表；
- `InteractionMode` ∈ {dialog, auto}；`ApprovalMode` ∈ {none, destructive, writes, all}；
- **无访问令牌**：不检查 `Authorization`，安全边界依赖仅回环监听、Host 白名单与 Origin 拒绝。
- 请求体上限 1MB；`/mcp` 只接受 POST + `application/json`；拒绝任何 `Origin` 头；Host 必须在白名单（`127.0.0.1:<port>`、`localhost:<port>`）。
- 所有 HTTP 监听仅回环地址；不做远程访问。

---

## 7. 工程结构

```
F:\excel-mcp\
├── ExcelMcpServer.sln
├── SPEC.md / README.md / build.ps1
├── packages\                      # 从 Word 项目复制的 ASP.NET Core 2.2 依赖
├── tools\nuget.exe
├── ExcelMcpServer\
│   ├── ExcelMcpServer.csproj      # VSTO 项目（net48, packages.config）
│   ├── packages.config / app.config / ExcelMcpServer_TemporaryKey.pfx
│   ├── ThisAddIn.cs / ThisAddIn.Designer.cs / ThisAddIn.Designer.xml
│   ├── Properties\AssemblyInfo.cs
│   ├── Logging\IMcpLogger.cs / FileMcpLogger.cs
│   ├── Mcp\
│   │   ├── McpSettings.cs / McpErrorCodes.cs
│   │   ├── Threading\OfficeThreadMarshaller.cs
│   │   ├── Protocol\IMcpRequestHandler.cs / McpProtocolProcessor.cs
│   │   ├── Server\Startup.cs / McpHttpHost.cs / McpHttpMiddleware.cs
│   │   ├── Interaction\PromptForm.cs / InteractionService.cs
│   │   └── Tools\
│   │       ├── ITool.cs / ToolBase.cs / ToolArgumentValidator.cs
│   │       ├── McpToolException.cs / ToolRegistry.cs / ToolExecutor.cs
│   │       ├── GatewayTools.cs / CollaborationTools.cs
│   │       ├── WorkbookTools.cs / WorksheetTools.cs / RangeTools.cs
│   │       ├── DataTools.cs / FormatTools.cs / TableTools.cs
│   │       ├── ChartTools.cs / PivotTools.cs / ImageTools.cs
│   │       └── CommentTools.cs / PageTools.cs
│   └── Services\
│       ├── IExcelService.cs        # 空 partial 接口（定义在 ExcelService.Core.cs）
│       ├── ExcelService.Core.cs    # 基类 + 共用 COM 辅助
│       ├── WorkbookService.cs / WorksheetService.cs / RangeService.cs
│       ├── DataService.cs / FormatService.cs / TableService.cs
│       ├── ChartService.cs / PivotService.cs / ImageService.cs
│       ├── CommentService.cs / PageService.cs / ViewService.cs
│       └── InteractionService.cs  # 在 Mcp/Interaction 下
├── tests\run_tests.ps1            # E2E（PowerShell + HTTP）
├── tests\run_ui_interaction_test.ps1  # 可选：弹窗 UI Automation
└── opencode.json                  # 指向 http://127.0.0.1:5102/mcp
```

### 7.1 工具注册（反射）

```csharp
public interface ITool {
    string Name { get; }
    string Group { get; }        // gateway/collab/workbook/worksheet/range/data/format/table/chart/pivot/image/comment/page
    string Summary { get; }      // 一行摘要（目录用）
    string Description { get; }  // 完整描述（describe_tools 用）
    JObject InputSchema { get; }
    bool IsReadOnly { get; }
    bool IsDestructive { get; }
    JObject Execute(JObject arguments);
}
```

- `ToolRegistry` 反射 `typeof(ITool).Assembly.GetTypes()`，实例化非抽象 `ITool`：
  - 构造函数 `(IExcelService service, IMcpLogger logger)`；
  - 若实现 `IRegistryAware`，注入 registry（`call_tool` / `call_tools`）；
  - 若实现 `IExecutorAware`，注入 `ToolExecutor`。
- 启动校验：名称唯一、`Group` 非空、网关工具存在、分组目录非空；失败抛出并记录。
- 不要求手工维护工具清单；新增工具类即自动注册（仍需加入 csproj 的 `<Compile>`）。

### 7.2 服务契约

- `IExcelService` 为 `partial interface`，各服务文件扩展同一接口；
- `ExcelService` 为 `sealed partial class`，各服务文件扩展同一类；
- 工具层只做参数校验 + 调用服务层，不直接访问 COM；
- 服务层返回 `JObject`（camelCase/snake_case 与工具参数一致；数组用 `rows`/`values`）；
- 共用辅助：`Invoke`、`GetActiveWorkbook`、`GetWorkbook`、`GetWorksheet`、`ResolveRange`、`ReadMatrix`、`WriteMatrix`、`WithSuspended`、`ParseColor`、`ToExcelColor`、`MatrixToJArray`、`JArrayToMatrix`、`RangeInfo`。

### 7.3 参数校验

复用 Word 的 `ToolArgumentValidator`：
- `RequireString/Int/Double/Bool`、`Optional*`、`OptionalColor`、`StringArray`、`IntArray`、`Matrix`；
- 所有工具在调用 COM 前完成必填、类型、范围、枚举、地址格式校验；
- 失败抛 `McpToolException(McpErrorCodes.InvalidParams, ...)`。

### 7.4 错误码

`WORKBOOK_NOT_OPEN`、`WORKBOOK_NOT_FOUND`、`WORKSHEET_NOT_FOUND`、`RANGE_INVALID`、`TABLE_NOT_FOUND`、`CHART_NOT_FOUND`、`PIVOT_NOT_FOUND`、`SHAPE_NOT_FOUND`、`COMMENT_NOT_FOUND`、`NAME_NOT_FOUND`、`FILE_NOT_FOUND`、`INVALID_PARAMS`、`UNSUPPORTED_TYPE`、`OPERATION_FAILED`、`INTERNAL_ERROR`、`USER_DENIED`、`TOOL_NOT_FOUND`、`TOOL_NOT_VISIBLE`（可选）。

---

## 8. 测试与验收

### 8.1 构建/注册

1. `tools\nuget.exe restore ExcelMcpServer.sln`
2. `MSBuild ExcelMcpServer.sln /p:Configuration=Debug`
3. 注册表（开发用 `|vstolocal`）：
   ```
   HKCU\SOFTWARE\Microsoft\Office\Excel\Addins\ExcelMcpServer
     LoadBehavior=3
     Manifest=file:///F:/excel-mcp/ExcelMcpServer/bin/Debug/ExcelMcpServer.vsto|vstolocal
   ```
4. 清理 Excel 禁用项；启动 Excel；等待 `http://127.0.0.1:5102/health` 返回 ok。

### 8.2 E2E 覆盖（`tests\run_tests.ps1`）

- 协议：initialize（含 instructions）、tools/list（网关模式 15 个）、ping、通知 202、错误 JSON。
- 渐进式披露：`list_tool_groups` 分组数；`describe_tools(group="range")` 解锁；`call_tool` 调用隐藏工具；`call_tools` 批量；未知工具错误。
- 协作：auto 模式 `ask_user`；`notify_user`；`get_user_context` 选区；`select_range`；`preview_range_write` 不改值；`capture_range_image` 返回 image/png base64。
- 工作簿/工作表：新建、信息、添加/重命名/复制/移动/删除、冻结、保护。
- 区域：读写二维值、公式、公式回读、清除、插入/删除行列、合并/取消、查找/替换、已用区域、名称。
- 格式：字体/颜色/底纹/边框/对齐/数字格式/列宽/行高/自动调整/条件格式。
- 数据：排序、筛选、清除筛选、去重、分列、数据验证。
- 表格：创建/读取/追加行/删除行/调整范围/样式/删除。
- 图表：创建/列出/更新/删除。
- 透视表：创建/列出/更新/删除。
- 图片/形状：插入图片/列出/删除。
- 批注：添加/列出/删除。
- 页面：页面设置读取/设置/单表 PDF。
- 保存/备份/PDF/关闭。
- 错误路径：无工作簿（关闭后）、无效工作表、无效区域、无效参数、用户拒绝（auto+deny）、未知工具。
- 安全（可选第二轮）：Origin 403、Host 403、Content-Type 415。

### 8.3 验收标准

1. Excel 启动后 `/health` 返回 ok，日志出现监听成功。
2. `tools/list` 默认只返回 15 个工具；`all` 模式返回全部；分组模式按配置过滤。
3. `list_tool_groups` → `describe_tools` → `call_tool` 闭环可用；隐藏工具能被调用。
4. `ask_user` 在 dialog 模式真实弹窗并返回用户选择；auto 模式返回配置答案。
5. 破坏性工具在 `ApprovalMode=destructive` 时弹窗；拒绝返回 `USER_DENIED`。
6. E2E 全部通过（允许个别因环境限制的用例显式 SKIP 并说明）。
7. 所有写操作可在 Excel UI 立刻看到；`capture_range_image` 返回有效 PNG。
8. 只监听 127.0.0.1；请求体限制与 Host/Origin/Content-Type 校验生效。

---

## 9. 任务拆分（dispatch）

| 任务 | 文件 | 负责 |
| --- | --- | --- |
| T1 核心框架 | 入口/配置/日志/线程/HTTP/协议/注册表/执行器/网关/协作/UI | 主会话 |
| T2 工作簿+工作表 | `Services/WorkbookService.cs`、`WorksheetService.cs`、`Tools/WorkbookTools.cs`、`WorksheetTools.cs` | Agent A |
| T3 区域+数据 | `Services/RangeService.cs`、`DataService.cs`、`Tools/RangeTools.cs`、`DataTools.cs` | Agent B |
| T4 格式+表格 | `Services/FormatService.cs`、`TableService.cs`、`Tools/FormatTools.cs`、`TableTools.cs` | Agent C |
| T5 图表+透视+图片+批注+页面 | `Services/ChartService.cs`、`PivotService.cs`、`ImageService.cs`、`CommentService.cs`、`PageService.cs`、对应 Tools | Agent D |
| T6 E2E 测试 | `tests/run_tests.ps1`、`tests/run_ui_interaction_test.ps1` | Agent E（第二波） |
| T7 集成构建/注册/实测/修复 | 全仓 | 主会话 |

### 9.1 Agent 约束

- 只编辑分配的文件；禁止修改 `ToolRegistry`、csproj、SPEC、其他组文件；
- 所有工具继承 `ToolBase`，构造函数 `(IExcelService, IMcpLogger)`；
- 服务方法全部通过 `_marshaller.Invoke`；
- 读取返回 `JObject`，键名与工具参数一致；
- 不主动创建新文件（csproj 已列全部文件）；
- 使用现有 `ToolArgumentValidator` 与 `McpErrorCodes`；
- 先读参考实现：`F:\word-plugin-mcp\WordMcpServer\Services\*`、`Mcp\Tools\*`；PPT 的可选参数/COM 踩坑见 `F:\word-plugin-mcp\DEVELOPMENT_GUIDE.md`；
- PIA 版本 15.0，Excel 16 运行时；可选参数多用 `Type.Missing` 或 `dynamic`；
- 完成后必须说明：实现了哪些工具、文件、未完成项、潜在 COM 风险。

---

## 10. Excel PIA 关键签名（已反射确认）

```csharp
// Application
app.Hwnd : int
app.ActiveWorkbook : Workbook
app.Workbooks / app.Selection / app.ActiveCell / app.ActiveWindow
app.ScreenUpdating / app.EnableEvents / app.DisplayAlerts / app.Calculation
app.Evaluate(object) : object
app.Calculate()
app.Undo()                         // 仅单级撤销，不用于工具

// Workbook
wb.Worksheets / wb.Charts / wb.Names
wb.Save()
wb.SaveAs(object FileName, object FileFormat, object Password, object WriteResPassword,
          object ReadOnlyRecommended, object CreateBackup, XlSaveAsAccessMode AccessMode,
          object ConflictResolution, object AddToMru, object TextCodepage,
          object TextVisualLayout, object Local)
wb.SaveCopyAs(object)
wb.Close(object SaveChanges, object Filename, object RouteWorkbook)
wb.ExportAsFixedFormat(XlFixedFormatType Type, object Filename, object Quality,
          object IncludeDocProperties, object IgnorePrintAreas, object From, object To,
          object OpenAfterPublish, object FixedFormatExtClassPtr)
wb.Protect(object Password, object Structure, object Windows)
wb.Unprotect(object Password)
wb.PivotCaches() : PivotCaches
wb.BuiltinDocumentProperties / wb.CustomDocumentProperties

// Worksheet
ws.Range[...] / ws.Cells / ws.UsedRange / ws.Visible / ws.Tab
ws.Activate() / ws.Copy(Before, After) / ws.Move(Before, After)
ws.Protect(...16 optional...) / ws.Unprotect(object Password)
ws.ListObjects / ws.ChartObjects / ws.PivotTables / ws.Comments / ws.Shapes
ws.Sort / ws.AutoFilter / ws.PageSetup

// Range
range.Value2 / range.Formula / range.FormulaR1C1 / range.NumberFormat / range.Text
range.MergeCells / Merge(object) / UnMerge()
range.Clear() / ClearContents() / ClearFormats() / ClearComments()
range.Copy(Destination) / Cut(Destination) / Insert(object Shift, object CopyOrigin) / Delete(object Shift)
range.Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, OrderCustom, MatchCase,
           Orientation, SortMethod, DataOption1, DataOption2, DataOption3)
range.AutoFilter(Field, Criteria1, XlAutoFilterOperator, Criteria2, VisibleDropDown)
range.Find(What, After, LookIn, LookAt, SearchOrder, XlSearchDirection, MatchCase,
           MatchByte, SearchFormat)
range.Replace(What, Replacement, LookAt, SearchOrder, MatchCase, MatchByte, SearchFormat, ReplaceFormat)
range.RemoveDuplicates(Columns, XlYesNoGuess Header)
range.TextToColumns(Destination, XlTextParsingType, XlTextQualifier, ConsecutiveDelimiter,
           Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo, DecimalSeparator,
           ThousandsSeparator, TrailingMinusNumbers)
range.Validation / range.FormatConditions / range.Comment / range.Hyperlinks
range.Font / range.Interior / range.Borders / range.HorizontalAlignment / VerticalAlignment
range.WrapText / range.ColumnWidth / range.RowHeight / range.Locked / range.FormulaHidden
range.AutoFit() / range.Columns.AutoFit() / range.Rows.AutoFit()
range.Offset / range.Resize / range.CurrentRegion / range.EntireRow / range.EntireColumn

// ListObject
ws.ListObjects.Add(XlListObjectSourceType, object Source, object LinkSource,
                   XlYesNoGuess XlListObjectHasHeaders, object Destination)
listObject.Range / HeaderRowRange / DataBodyRange / TotalsRowRange
listObject.ListRows.Add(object AlwaysInsert) / ListRows[i].Delete()
listObject.Resize(Range) / listObject.ShowTotals / listObject.TableStyle
listObject.ShowTableStyleRowStripes / ColumnStripes / FirstColumn / LastColumn

// Chart
ws.ChartObjects().Add(left, top, width, height) : ChartObject
chartObject.Chart.SetSourceData(Range, object PlotBy)
chart.ChartType = XlChartType.xlColumnClustered
chart.HasTitle / chart.ChartTitle.Text / chart.HasLegend / chart.Legend.Position
chart.Export(string Filename, object FilterName, object Interactive)

// Pivot
var cache = wb.PivotCaches().Create(XlPivotTableSourceType.xlDatabase, sourceRange)
var pt = cache.CreatePivotTable(destinationRange, tableName)
pt.PivotFields["字段"].Orientation = XlPivotFieldOrientation.xlRowField
pt.AddDataField(pt.PivotFields["金额"], "求和项:金额", XlConsolidationFunction.xlSum)
pt.RefreshTable() / pt.TableRange1 / pt.TableRange2 / pt.ManualUpdate

// Validation / FormatConditions
range.Validation.Add(XlDVType.xlValidateList, XlDVAlertStyle.xlValidAlertStop,
                     XlFormatConditionOperator.xlBetween, "=A1:A5", Type.Missing)
range.FormatConditions.Add(XlFormatConditionType.xlCellValue,
                     XlFormatConditionOperator.xlGreater, "=100", Type.Missing)
range.FormatConditions.AddColorScale(3)

// Shape / Image
ws.Shapes.AddPicture(path, MsoTriState.msoFalse, MsoTriState.msoTrue,
                     left, top, width, height)
ws.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle, left, top, width, height)
ws.Shapes[i].Name / Type / Left / Top / Width / Height / Delete()

// PageSetup
ws.PageSetup.Orientation / PaperSize / Zoom / PrintArea / PrintTitleRows /
   PrintTitleColumns / LeftMargin / RightMargin / TopMargin / BottomMargin /
   CenterHorizontally / PrintGridlines / PrintHeadings
```

### 10.1 踩坑提示

- `SaveAs` / `Protect` / `ExportAsFixedFormat` / `Sort` / `TextToColumns` / `Validation.Add` / `FormatConditions.Add` 的可选参数很多，优先用 `Type.Missing` 或 `dynamic` 调用，避免签名错误。
- `Range.Value2` 单单元格返回标量；多单元格返回 `object[,]`（1 基）。写入二维数组时行列必须匹配（或先 `Resize`）。
- 颜色：Excel `Color` 是 `0xBBGGRR`（低字节红），不是 .NET 的 `0xAARRGGBB`；统一 `ToExcelColor`。
- 公式写入用 `.Formula`（英文函数名 + 逗号）；本地化公式用 `.FormulaLocal`。
- `Range.AddComment` 在已有批注的单元格会抛异常；更新用 `range.Comment.Text = ...`。
- 删除工作表前必须保留至少一张可见表；删除/关闭时 `DisplayAlerts=false`。
- 关闭工作簿会触发 `WorkbookBeforeClose` 宏；`EnableEvents=false` 可抑制。
- `ChartObjects.Add` 的尺寸单位是磅；`Chart.Export` 需要临时文件路径并确保目录存在。
- `PivotCaches().Create` 的源数据必须是当前工作簿内的 Range 地址/对象；目标位置需在已有工作表上。
- 所有 COM 调用失败统一 `catch (Exception ex)` 映射为 `OPERATION_FAILED`（不要只 catch COMException）。
- 不要释放 `ActiveWorkbook` / `ActiveSheet` 等宿主持有的 RCW。

---

## 11. 实现状态（2026-11-30）

| 项 | 结果 |
| --- | --- |
| 工具总数 / 默认可见 | 88 / 15 |
| 自动模式 E2E | **192/192 PASS** |
| 真实弹窗 UI 自动化 | **17/17 PASS**（ask_user 选项、审批拒绝 USER_DENIED、审批允许执行、关闭工作簿审批） |
| 鉴权 | 无访问令牌（仅回环 + Host/Origin/Content-Type 校验） |
| 暴露模式 | `gateway` 15；`all` 88；`groups` 按配置过滤 |
| 已知限制 | PIA 无 `PivotTable.Delete`，删除透视表采用清空范围；Excel 仅单级撤销；开发证书 subject 为 `CN=PptMcpServer`，分发前应替换 |

测试日志：`%TEMP%\...\e2e*.log`、`ui*.log`（本机运行）；插件日志：`%APPDATA%\ExcelMcpServer\Logs\excelmcp.log`。