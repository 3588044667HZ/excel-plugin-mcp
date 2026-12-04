using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Read the user's current workbook / sheet / selection context.</summary>
    public sealed class GetUserContextTool : ToolBase
    {
        public GetUserContextTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_user_context";

        public override string Group => "collab";

        public override string Summary => "读取当前工作簿/工作表/选区/邻域/表/批注/保护状态";

        public override string Description =>
            "人机协作入口：返回当前工作簿信息、工作表信息、选区地址与值（默认最多 20x10）、活动单元格、" +
            "当前区域、附近表格、批注、冻结窗格和保护状态。用户说“帮我改这里/这块/选中的区域”时先调用它定位。" +
            "include_values=false 可只看定位、不看数据。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["include_values"] = Bool("是否返回选区的值/文本/公式（默认 true）"),
            ["max_rows"] = Int("选区值最多返回行数（默认 20，最大 200）", 1, 200),
            ["max_columns"] = Int("选区值最多返回列数（默认 10，最大 100）", 1, 100),
            ["include_comments"] = Bool("是否返回工作表批注（默认 true）"),
            ["include_tables"] = Bool("是否返回附近表格（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var includeValues = ToolArgumentValidator.OptionalBool(arguments, "include_values") ?? true;
            var maxRows = ToolArgumentValidator.OptionalInt(arguments, "max_rows", 1, 200) ?? 20;
            var maxColumns = ToolArgumentValidator.OptionalInt(arguments, "max_columns", 1, 100) ?? 10;
            var includeComments = ToolArgumentValidator.OptionalBool(arguments, "include_comments") ?? true;
            var includeTables = ToolArgumentValidator.OptionalBool(arguments, "include_tables") ?? true;
            Logger.Debug("执行 get_user_context");
            return Service.GetUserContext(includeValues, maxRows, maxColumns, includeComments, includeTables);
        }
    }

    /// <summary>Ask the human a blocking question in a modal dialog.</summary>
    public sealed class AskUserTool : ToolBase
    {
        public AskUserTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "ask_user";

        public override string Group => "collab";

        public override string Summary => "向用户提问并等待选择（模态对话框/选项/自由文本/超时）";

        public override string Description =>
            "人机协作：在 Excel 中弹出模态对话框向用户提问，阻塞等待回答。支持选项、自由文本、详细说明和超时。" +
            "返回 {answer, selected_index, free_text, answered_by, timed_out}。answered_by 为 user/auto/timeout/cancelled。" +
            "当需求不明确、需要用户做选择或确认业务规则时使用；不要把可自行判断的事情都丢给用户。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["question"] = Str("要问用户的问题（必填）"),
            ["options"] = StrArray("可选项（最多 20 个；用户点选）"),
            ["allow_free_text"] = Bool("是否允许自由文本补充（默认：有 options 时 false，无 options 时 true）"),
            ["timeout_seconds"] = Int("超时秒数（默认配置值 300，范围 5-3600）", 5, 3600),
            ["details"] = Str("给用户看的补充说明/背景（可多行）"),
            ["title"] = Str("对话框标题（默认 Excel MCP - 需要你的回答）"),
        }, "question");

        public override JObject Execute(JObject arguments)
        {
            Logger.Info("执行 ask_user");
            return Service.Interaction.AskUser(arguments);
        }
    }

    /// <summary>Non-blocking status-bar notification.</summary>
    public sealed class NotifyUserTool : ToolBase
    {
        public NotifyUserTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "notify_user";

        public override string Group => "collab";

        public override string Summary => "在 Excel 状态栏显示进度/提示（不阻塞）";

        public override string Description =>
            "通过 Excel 状态栏向用户显示一条非阻塞提示，N 秒后自动清空。适合告知“正在处理/已完成/有警告”。" +
            "level 为 info/warn/error；不会修改工作簿。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["message"] = Str("提示内容"),
            ["level"] = Str("级别", "info", "warn", "error"),
            ["seconds"] = Int("显示秒数（默认 8，范围 1-300）", 1, 300),
        }, "message");

        public override JObject Execute(JObject arguments)
        {
            var message = ToolArgumentValidator.RequireString(arguments, "message");
            var level = ToolArgumentValidator.OptionalEnum(arguments, "level", "info", "info", "warn", "error");
            var seconds = ToolArgumentValidator.OptionalInt(arguments, "seconds", 1, 300) ?? 8;
            return Service.Interaction.NotifyUser(message, level, seconds);
        }
    }

    /// <summary>Select/highlight a range so the user can verify it.</summary>
    public sealed class SelectRangeTool : ToolBase
    {
        public SelectRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "select_range";

        public override string Group => "collab";

        public override string Summary => "在 Excel 中选中/高亮/滚动到指定区域";

        public override string Description =>
            "把指定区域激活并在 Excel 中选中，可选高亮（默认浅黄色）与滚动到可见位置。" +
            "适合在修改前后让用户立即核对 AI 正在处理的区域。address 省略时使用当前选区。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（如 A1:C10；省略时使用当前选区）"),
            ["highlight"] = Bool("是否高亮区域（默认 false）"),
            ["color"] = Str("高亮颜色（#RRGGBB/颜色名，默认 #FFF2CC）"),
            ["scroll"] = Bool("是否滚动到区域（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var highlight = ToolArgumentValidator.OptionalBool(arguments, "highlight") ?? false;
            var color = ToolArgumentValidator.OptionalString(arguments, "color") ?? "#FFF2CC";
            var scroll = ToolArgumentValidator.OptionalBool(arguments, "scroll") ?? true;
            Logger.Debug($"执行 select_range，address={address}");
            return Service.SelectRange(sheet, address, highlight, color, scroll);
        }
    }

    /// <summary>Capture a range as PNG and return MCP image content.</summary>
    public sealed class CaptureRangeImageTool : ToolBase
    {
        public CaptureRangeImageTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "capture_range_image";

        public override string Group => "collab";

        public override string Summary => "把区域导出为 PNG 截图（返回 MCP image content）";

        public override string Description =>
            "把指定区域（含值/格式/图表外观）复制为位图并返回 PNG 的 MCP image content，让多模态模型或用户核对排版。" +
            "不修改工作簿内容；address 省略时使用当前选区。max_width/max_height 控制导出尺寸（像素），过大时等比缩小。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（省略时使用当前选区）"),
            ["padding"] = Int("截图四周留白（像素，默认 8，最大 80）", 0, 80),
            ["max_width"] = Int("最大宽度（像素，默认 1200，最大 2000）", 100, 2000),
            ["max_height"] = Int("最大高度（像素，默认 900，最大 2000）", 100, 2000),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var padding = ToolArgumentValidator.OptionalInt(arguments, "padding", 0, 80) ?? 8;
            var maxWidth = ToolArgumentValidator.OptionalInt(arguments, "max_width", 100, 2000) ?? 1200;
            var maxHeight = ToolArgumentValidator.OptionalInt(arguments, "max_height", 100, 2000) ?? 900;
            Logger.Debug($"执行 capture_range_image，address={address}");
            return Service.CaptureRangeImage(sheet, address, padding, maxWidth, maxHeight);
        }
    }

    /// <summary>Dry-run a range write and show a cell-level diff.</summary>
    public sealed class PreviewRangeWriteTool : ToolBase
    {
        public PreviewRangeWriteTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "preview_range_write";

        public override string Group => "collab";

        public override string Summary => "预演区域写入的 before/after diff（不修改工作簿）";

        public override string Description =>
            "人机协作/安全：把待写入的二维值与目标区域当前值逐格比较，返回 before/after、变化单元格数与预览，" +
            "不修改工作簿。确认后可用 set_range_values/set_range_formulas 写入相同区域。" +
            "如果目标地址是单个单元格、values 是多行多列，会自动按 values 尺寸计算目标区域并返回实际地址。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("目标区域地址（必填，如 A1 或 A1:C10）"),
            ["values"] = Matrix("待写入的二维数组"),
            ["mode"] = Str("比较/写入模式", "values", "formulas"),
            ["context_chars"] = Int("before 文本截断长度（默认 60，最大 500）", 0, 500),
        }, "address", "values");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var values = ToolArgumentValidator.RequireMatrix(arguments, "values");
            var mode = ToolArgumentValidator.OptionalEnum(arguments, "mode", "values", "values", "formulas");
            var contextChars = ToolArgumentValidator.OptionalInt(arguments, "context_chars", 0, 500) ?? 60;
            Logger.Debug($"执行 preview_range_write，address={address}");
            return Service.PreviewRangeWrite(sheet, address, values, mode, contextChars);
        }
    }
}
