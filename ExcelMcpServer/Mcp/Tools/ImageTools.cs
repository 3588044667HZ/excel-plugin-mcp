using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Insert a picture into a worksheet.</summary>
    public sealed class InsertImageTool : ToolBase
    {
        public InsertImageTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_image";

        public override string Group => "image";

        public override string Summary => "插入图片（位置/尺寸/等比缩放/alt 文本）";

        public override string Description =>
            "把本地图片插入工作表。可用 anchor 指定锚定单元格（图片左上角对齐该区域左上角），" +
            "或直接给出 left/top。省略 width/height 时保持图片原始尺寸；keep_aspect=true 时锁定宽高比。" +
            "path 必须是已存在的本地文件。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["path"] = Str("本地图片文件路径（必填）"),
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
            ["anchor"] = Str("锚定单元格/区域地址（如 B2；可选）"),
            ["left"] = Num("左边距（磅，可选，默认 0）"),
            ["top"] = Num("上边距（磅，可选，默认 0）"),
            ["width"] = Num("宽度（磅，可选；省略保持原尺寸）", 1),
            ["height"] = Num("高度（磅，可选；省略保持原尺寸）", 1),
            ["keep_aspect"] = Bool("是否锁定宽高比（默认 true）"),
            ["alt_text"] = Str("替代文本（可选）"),
            ["name"] = Str("形状名称（可选）"),
        }, "path");

        public override JObject Execute(JObject arguments)
        {
            var path = ToolArgumentValidator.RequireString(arguments, "path");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var anchor = ToolArgumentValidator.OptionalString(arguments, "anchor");
            var left = ToolArgumentValidator.OptionalDouble(arguments, "left");
            var top = ToolArgumentValidator.OptionalDouble(arguments, "top");
            var width = ToolArgumentValidator.OptionalDouble(arguments, "width", 1);
            var height = ToolArgumentValidator.OptionalDouble(arguments, "height", 1);
            var keepAspect = ToolArgumentValidator.OptionalBool(arguments, "keep_aspect") ?? true;
            var altText = ToolArgumentValidator.OptionalString(arguments, "alt_text");
            var name = ToolArgumentValidator.OptionalString(arguments, "name");

            Logger.Debug($"执行 insert_image，path={path}，sheet={sheet ?? "(当前)"}");
            return Service.InsertImage(path, sheet, anchor, left, top, width, height, keepAspect, altText, name);
        }
    }

    /// <summary>List shapes and pictures on a worksheet.</summary>
    public sealed class ListShapesTool : ToolBase
    {
        public ListShapesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_shapes";

        public override string Group => "image";

        public override string Summary => "形状/图片清单（名称/类型/位置/尺寸/可见性/alt 文本）";

        public override string Description =>
            "列出指定工作表的形状与图片：名称、类型、位置、尺寸、可见性与替代文本。" +
            "省略 sheet 时使用当前工作表。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 list_shapes，sheet={sheet ?? "(当前)"}");
            return Service.ListShapes(sheet);
        }
    }

    /// <summary>Delete a shape or picture (destructive).</summary>
    public sealed class DeleteShapeTool : ToolBase
    {
        public DeleteShapeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_shape";

        public override string Group => "image";

        public override string Summary => "按名称/索引删除形状或图片（破坏性操作）";

        public override string Description =>
            "按名称或索引删除指定工作表的形状/图片。破坏性操作；省略 sheet 时使用当前工作表。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
            ["name"] = Str("形状名称（与 index 至少提供其一）"),
            ["index"] = Int("形状索引（从 1 开始，与 name 至少提供其一）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            if (string.IsNullOrWhiteSpace(name) && !index.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "需要提供 name（形状名称）或 index（形状索引）之一");
            }

            Logger.Debug($"执行 delete_shape，name={name ?? "(按索引)"}，index={index}");
            return Service.DeleteShape(sheet, name, index);
        }
    }
}
