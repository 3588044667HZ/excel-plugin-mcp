using System.Globalization;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Read worksheet page setup and print settings.</summary>
    public sealed class GetPageSetupTool : ToolBase
    {
        public GetPageSetupTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_page_setup";

        public override string Group => "page";

        public override string Summary => "读取页面设置（纸张/方向/边距/缩放/打印区域/标题行）";

        public override string Description =>
            "读取指定工作表的页面设置：方向、纸张大小、缩放、打印区域、打印标题行/列、" +
            "四周边距、水平居中、打印网格线与行号列标。省略 sheet 时使用当前工作表。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 get_page_setup，sheet={sheet ?? "(当前)"}");
            return Service.GetPageSetup(sheet);
        }
    }

    /// <summary>Update worksheet page setup and print settings.</summary>
    public sealed class SetPageSetupTool : ToolBase
    {
        public SetPageSetupTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_page_setup";

        public override string Group => "page";

        public override string Summary => "设置页面设置与打印区域（仅更新传入字段）";

        public override string Description =>
            "设置页面方向、纸张、缩放、打印区域、打印标题行/列、边距、居中与网格线；" +
            "仅更新传入的字段。print_area 传空字符串可清除打印区域；paper_size 支持 A4/A3/Letter 等名称、" +
            "xlPaperA4 或整数值。返回设置后的完整页面设置。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
            ["orientation"] = Str("页面方向", "portrait", "landscape"),
            ["paper_size"] = new JObject
            {
                ["type"] = new JArray { "string", "integer" },
                ["description"] = "纸张大小（如 A4/A3/Letter、xlPaperA4 或整数）",
            },
            ["zoom"] = Int("打印缩放百分比（10-400）", 10, 400),
            ["print_area"] = Str("打印区域（如 A1:D20；传空字符串清除）"),
            ["print_title_rows"] = Str("打印标题行（如 $1:$2；传空字符串清除）"),
            ["print_title_columns"] = Str("打印标题列（如 $A:$B；传空字符串清除）"),
            ["left_margin"] = Num("左边距（磅，可选）", 0),
            ["right_margin"] = Num("右边距（磅，可选）", 0),
            ["top_margin"] = Num("上边距（磅，可选）", 0),
            ["bottom_margin"] = Num("下边距（磅，可选）", 0),
            ["center_horizontally"] = Bool("是否水平居中（可选）"),
            ["print_gridlines"] = Bool("是否打印网格线（可选）"),
            ["print_headings"] = Bool("是否打印行号列标（可选）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var orientation = ToolArgumentValidator.OptionalString(arguments, "orientation");
            if (!string.IsNullOrWhiteSpace(orientation))
            {
                orientation = ToolArgumentValidator.OptionalEnum(arguments, "orientation", "portrait",
                    "portrait", "landscape");
            }

            var paperSize = PageArgumentHelper.ParsePaperSize(arguments);
            var zoom = ToolArgumentValidator.OptionalInt(arguments, "zoom", 10, 400);
            var printArea = ToolArgumentValidator.OptionalString(arguments, "print_area");
            var printTitleRows = ToolArgumentValidator.OptionalString(arguments, "print_title_rows");
            var printTitleColumns = ToolArgumentValidator.OptionalString(arguments, "print_title_columns");
            var leftMargin = ToolArgumentValidator.OptionalDouble(arguments, "left_margin", 0);
            var rightMargin = ToolArgumentValidator.OptionalDouble(arguments, "right_margin", 0);
            var topMargin = ToolArgumentValidator.OptionalDouble(arguments, "top_margin", 0);
            var bottomMargin = ToolArgumentValidator.OptionalDouble(arguments, "bottom_margin", 0);
            var centerHorizontally = ToolArgumentValidator.OptionalBool(arguments, "center_horizontally");
            var printGridlines = ToolArgumentValidator.OptionalBool(arguments, "print_gridlines");
            var printHeadings = ToolArgumentValidator.OptionalBool(arguments, "print_headings");

            Logger.Debug($"执行 set_page_setup，sheet={sheet ?? "(当前)"}");
            return Service.SetPageSetup(
                sheet,
                orientation,
                paperSize,
                zoom,
                printArea,
                printTitleRows,
                printTitleColumns,
                leftMargin,
                rightMargin,
                topMargin,
                bottomMargin,
                centerHorizontally,
                printGridlines,
                printHeadings);
        }
    }

    /// <summary>Export a single worksheet as PDF.</summary>
    public sealed class ExportSheetPdfTool : ToolBase
    {
        public ExportSheetPdfTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "export_sheet_pdf";

        public override string Group => "page";

        public override string Summary => "把单张工作表导出为 PDF 文件";

        public override string Description =>
            "将指定工作表导出为 PDF（使用当前打印设置）。path 会自动创建目录；" +
            "省略扩展名时自动补 .pdf。open_after=true 时导出后用默认程序打开。" +
            "省略 sheet 时使用当前工作表。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时为当前工作表）"),
            ["path"] = Str("PDF 输出路径（必填）"),
            ["open_after"] = Bool("导出后是否打开（默认 false）"),
        }, "path");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var path = ToolArgumentValidator.RequireString(arguments, "path");
            var openAfter = ToolArgumentValidator.OptionalBool(arguments, "open_after") ?? false;

            Logger.Debug($"执行 export_sheet_pdf，sheet={sheet ?? "(当前)"}，path={path}");
            return Service.ExportSheetPdf(sheet, path, openAfter);
        }
    }

    internal static class PageArgumentHelper
    {
        public static string ParsePaperSize(JObject arguments)
        {
            var token = arguments["paper_size"];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type == JTokenType.String)
            {
                var text = token.Value<string>().Trim();
                if (text.Length == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "参数 paper_size 不能为空字符串");
                }

                return text;
            }

            if (token.Type == JTokenType.Integer)
            {
                return token.Value<int>().ToString(CultureInfo.InvariantCulture);
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                "参数 paper_size 必须是字符串或整数");
        }
    }
}
