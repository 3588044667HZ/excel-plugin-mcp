using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Add or update a cell comment.</summary>
    public sealed class AddCommentTool : ToolBase
    {
        public AddCommentTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "add_comment";

        public override string Group => "comment";

        public override string Summary => "添加/更新批注（覆盖/可见性）";

        public override string Description =>
            "为单元格添加批注；若已有批注，默认报错，设置 overwrite=true 可覆盖文本。" +
            "作者由 Excel 当前用户决定（只读），返回值包含实际作者与批注可见性。" +
            "visible=true 时批注立即显示。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（必填）"),
            ["address"] = Str("单元格地址（必填，如 B2）"),
            ["text"] = Str("批注文本（必填）"),
            ["overwrite"] = Bool("已有批注时是否覆盖（默认 false）"),
            ["visible"] = Bool("是否立即显示批注（默认 true）"),
        }, "sheet", "address", "text");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var text = ToolArgumentValidator.RequireString(arguments, "text");
            var overwrite = ToolArgumentValidator.OptionalBool(arguments, "overwrite") ?? false;
            var visible = ToolArgumentValidator.OptionalBool(arguments, "visible") ?? true;

            Logger.Debug($"执行 add_comment，sheet={sheet}，address={address}");
            return Service.AddComment(sheet, address, text, overwrite, visible);
        }
    }

    /// <summary>List comments on a worksheet.</summary>
    public sealed class ListCommentsTool : ToolBase
    {
        public ListCommentsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_comments";

        public override string Group => "comment";

        public override string Summary => "批注清单（地址/作者/文本/可见性）";

        public override string Description =>
            "列出指定工作表的批注：单元格地址、作者、文本与可见性，最多返回 200 条。" +
            "省略 sheet 时使用当前工作表。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 list_comments，sheet={sheet ?? "(当前)"}");
            return Service.ListComments(sheet);
        }
    }

    /// <summary>Delete one comment or all comments (destructive).</summary>
    public sealed class DeleteCommentTool : ToolBase
    {
        public DeleteCommentTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_comment";

        public override string Group => "comment";

        public override string Summary => "删除批注（按地址或全部，破坏性操作）";

        public override string Description =>
            "删除指定单元格的批注，或将 all 设为 true 清空整张工作表的批注。破坏性操作。" +
            "省略 sheet 时使用当前工作表。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
            ["address"] = Str("要删除批注的单元格地址（all=false 时必填）"),
            ["all"] = Bool("是否删除整张工作表的所有批注（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var all = ToolArgumentValidator.OptionalBool(arguments, "all") ?? false;
            if (!all && string.IsNullOrWhiteSpace(address))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "需要提供 address，或将 all 设为 true 删除整张工作表的批注");
            }

            Logger.Debug($"执行 delete_comment，sheet={sheet ?? "(当前)"}，address={address}，all={all}");
            return Service.DeleteComment(sheet, address, all);
        }
    }
}
