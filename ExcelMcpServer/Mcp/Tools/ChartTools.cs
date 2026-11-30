using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Create a chart from a worksheet range.</summary>
    public sealed class CreateChartTool : ToolBase
    {
        public CreateChartTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "create_chart";

        public override string Group => "chart";

        public override string Summary => "由区域创建图表（类型/位置/尺寸/标题/图例）";

        public override string Description =>
            "根据工作表区域创建嵌入式图表，可指定图表类型、标题、图例、位置与尺寸。" +
            "chart_type 默认 column_clustered，支持 column/bar/line/pie/doughnut/area/scatter/radar，" +
            "以及任意 XlChartType 枚举名（如 xlColumnClustered/xlPie）。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（必填）"),
            ["source_address"] = Str("源数据区域地址（必填，如 A1:C10）"),
            ["chart_type"] = Str("图表类型（默认 column_clustered；也接受 column/bar/line/pie/doughnut/area/scatter/radar 或 xl 枚举名）"),
            ["title"] = Str("图表标题（省略则不显示标题）"),
            ["has_legend"] = Bool("是否显示图例（默认 true）"),
            ["legend_position"] = Str("图例位置（默认 right）", "right", "bottom", "top", "left"),
            ["left"] = Num("图表左边距（磅，默认 300）"),
            ["top"] = Num("图表上边距（磅，默认 150）"),
            ["width"] = Num("图表宽度（磅，默认 480，必须大于 0）", 1),
            ["height"] = Num("图表高度（磅，默认 300，必须大于 0）", 1),
            ["name"] = Str("图表对象名称（可选）"),
        }, "sheet", "source_address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var sourceAddress = ToolArgumentValidator.RequireString(arguments, "source_address");
            var chartType = ToolArgumentValidator.OptionalString(arguments, "chart_type");
            var title = ToolArgumentValidator.OptionalString(arguments, "title");
            var hasLegend = ToolArgumentValidator.OptionalBool(arguments, "has_legend") ?? true;
            var legendPosition = ToolArgumentValidator.OptionalEnum(arguments, "legend_position", "right",
                "right", "bottom", "top", "left");
            var left = ToolArgumentValidator.OptionalDouble(arguments, "left") ?? 300;
            var top = ToolArgumentValidator.OptionalDouble(arguments, "top") ?? 150;
            var width = ToolArgumentValidator.OptionalDouble(arguments, "width", 1) ?? 480;
            var height = ToolArgumentValidator.OptionalDouble(arguments, "height", 1) ?? 300;
            var name = ToolArgumentValidator.OptionalString(arguments, "name");

            Logger.Debug($"执行 create_chart，sheet={sheet}，source={sourceAddress}");
            return Service.CreateChart(
                sheet,
                sourceAddress,
                string.IsNullOrWhiteSpace(chartType) ? "column_clustered" : chartType,
                title,
                hasLegend,
                legendPosition,
                left,
                top,
                width,
                height,
                name);
        }
    }

    /// <summary>List charts on one worksheet or across the whole workbook.</summary>
    public sealed class ListChartsTool : ToolBase
    {
        public ListChartsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_charts";

        public override string Group => "chart";

        public override string Summary => "图表清单（名称/工作表/类型/位置/标题/图例）";

        public override string Description =>
            "列出图表对象：名称、所在工作表、类型、位置、尺寸、标题与图例。" +
            "省略 sheet 时列出所有工作表的图表，便于发现和定位。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时列出所有工作表的图表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 list_charts，sheet={sheet ?? "(全部)"}");
            return Service.ListCharts(sheet);
        }
    }

    /// <summary>Update an existing chart.</summary>
    public sealed class UpdateChartTool : ToolBase
    {
        public UpdateChartTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "update_chart";

        public override string Group => "chart";

        public override string Summary => "修改图表源数据/类型/标题/图例/位置/尺寸";

        public override string Description =>
            "按名称或索引定位图表并修改其属性；仅更新传入的字段。" +
            "title 传空字符串可隐藏标题；has_legend=false 可隐藏图例。" +
            "省略 sheet 时按名称在所有工作表查找（按索引则在当前工作表查找）。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时按名称在所有工作表查找）"),
            ["chart"] = Str("图表名称（与 index 至少提供其一）"),
            ["index"] = Int("图表索引（从 1 开始，与 chart 至少提供其一）", 1),
            ["source_address"] = Str("新的源数据区域地址（可选）"),
            ["chart_type"] = Str("新的图表类型（可选，规则同 create_chart）"),
            ["title"] = Str("新标题（可选；空字符串表示隐藏标题）"),
            ["has_legend"] = Bool("是否显示图例（可选）"),
            ["legend_position"] = Str("图例位置（可选）", "right", "bottom", "top", "left"),
            ["left"] = Num("新的左边距（磅，可选）"),
            ["top"] = Num("新的上边距（磅，可选）"),
            ["width"] = Num("新的宽度（磅，可选，必须大于 0）", 1),
            ["height"] = Num("新的高度（磅，可选，必须大于 0）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var chart = ToolArgumentValidator.OptionalString(arguments, "chart");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            if (string.IsNullOrWhiteSpace(chart) && !index.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "需要提供 chart（图表名称）或 index（图表索引）之一");
            }

            var sourceAddress = ToolArgumentValidator.OptionalString(arguments, "source_address");
            var chartType = ToolArgumentValidator.OptionalString(arguments, "chart_type");
            var title = ToolArgumentValidator.OptionalString(arguments, "title");
            var hasLegend = ToolArgumentValidator.OptionalBool(arguments, "has_legend");
            var legendPosition = ToolArgumentValidator.OptionalString(arguments, "legend_position");
            if (!string.IsNullOrWhiteSpace(legendPosition))
            {
                legendPosition = ToolArgumentValidator.OptionalEnum(arguments, "legend_position", "right",
                    "right", "bottom", "top", "left");
            }

            var left = ToolArgumentValidator.OptionalDouble(arguments, "left");
            var top = ToolArgumentValidator.OptionalDouble(arguments, "top");
            var width = ToolArgumentValidator.OptionalDouble(arguments, "width", 1);
            var height = ToolArgumentValidator.OptionalDouble(arguments, "height", 1);

            Logger.Debug($"执行 update_chart，chart={chart ?? "(按索引)"}，index={index}");
            return Service.UpdateChart(
                sheet, chart, index, sourceAddress, chartType, title, hasLegend, legendPosition,
                left, top, width, height);
        }
    }

    /// <summary>Delete a chart (destructive).</summary>
    public sealed class DeleteChartTool : ToolBase
    {
        public DeleteChartTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_chart";

        public override string Group => "chart";

        public override string Summary => "删除图表（破坏性操作）";

        public override string Description =>
            "按名称或索引删除图表对象。破坏性操作，删除后无法通过撤销恢复数据绑定。" +
            "省略 sheet 时按名称在所有工作表查找（按索引则在当前工作表查找）。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（可选）"),
            ["chart"] = Str("图表名称（与 index 至少提供其一）"),
            ["index"] = Int("图表索引（从 1 开始，与 chart 至少提供其一）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var chart = ToolArgumentValidator.OptionalString(arguments, "chart");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            if (string.IsNullOrWhiteSpace(chart) && !index.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "需要提供 chart（图表名称）或 index（图表索引）之一");
            }

            Logger.Debug($"执行 delete_chart，chart={chart ?? "(按索引)"}，index={index}");
            return Service.DeleteChart(sheet, chart, index);
        }
    }
}
