using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Apply font, colors, borders, alignment and protection to a range.</summary>
    public sealed class FormatRangeTool : ToolBase
    {
        public FormatRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "format_range";

        public override string Group => "format";

        public override string Summary => "设置区域字体/颜色/底纹/边框/对齐/换行/缩进/保护";

        public override string Description =>
            "对指定区域应用格式，只修改传入的字段。支持字体名称/字号/粗体/斜体/下划线/删除线/字体颜色、" +
            "填充色、数字格式、水平/垂直对齐、自动换行、缩进、锁定、隐藏公式和边框。" +
            "sheet/address 省略时使用当前选区。边框可为 all|outline|none，或 {edges,style,color,weight} 对象。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（如 A1:C10；省略时使用当前选区）"),
            ["font_name"] = Str("字体名称，如 微软雅黑"),
            ["font_size"] = Num("字号（1-409）", 1, 409),
            ["bold"] = Bool("是否加粗"),
            ["italic"] = Bool("是否斜体"),
            ["underline"] = Str("下划线", "none", "single", "double"),
            ["strikethrough"] = Bool("是否删除线"),
            ["font_color"] = Str("字体颜色（#RRGGBB/颜色名）"),
            ["fill_color"] = Str("填充颜色（#RRGGBB/颜色名）"),
            ["number_format"] = Str("数字格式字符串，如 #,##0.00"),
            ["horizontal_alignment"] = Str("水平对齐",
                "general", "left", "center", "right", "justify", "distributed", "fill", "center_across"),
            ["vertical_alignment"] = Str("垂直对齐",
                "top", "center", "bottom", "justify", "distributed"),
            ["wrap_text"] = Bool("是否自动换行"),
            ["indent_level"] = Int("缩进级别（0-250）", 0, 250),
            ["locked"] = Bool("是否锁定单元格（工作表保护时生效）"),
            ["formula_hidden"] = Bool("是否隐藏公式（工作表保护时生效）"),
            ["borders"] = new JObject
            {
                ["description"] = "边框：字符串 all|outline|none，或对象 {edges,style,color,weight}",
                ["oneOf"] = new JArray
                {
                    new JObject
                    {
                        ["type"] = "string",
                        ["enum"] = new JArray("all", "outline", "none"),
                    },
                    new JObject
                    {
                        ["type"] = "object",
                        ["properties"] = new JObject
                        {
                            ["edges"] = new JObject
                            {
                                ["type"] = "array",
                                ["description"] = "涉及的边；省略时应用全部边框",
                                ["items"] = new JObject
                                {
                                    ["type"] = "string",
                                    ["enum"] = new JArray("left", "top", "bottom", "right",
                                        "inside_vertical", "inside_horizontal"),
                                },
                            },
                            ["style"] = Str("线型", "none", "continuous", "dash", "dot", "double"),
                            ["color"] = Str("边框颜色（#RRGGBB/颜色名）"),
                            ["weight"] = Str("粗细", "thin", "medium", "thick"),
                        },
                    },
                },
            },
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var options = new JObject();

            var fontName = FormatToolArguments.OptionalNonEmpty(arguments, "font_name");
            if (fontName != null) options["font_name"] = fontName;

            var fontSize = ToolArgumentValidator.OptionalDouble(arguments, "font_size", 1, 409);
            if (fontSize.HasValue) options["font_size"] = fontSize.Value;

            var bold = ToolArgumentValidator.OptionalBool(arguments, "bold");
            if (bold.HasValue) options["bold"] = bold.Value;

            var italic = ToolArgumentValidator.OptionalBool(arguments, "italic");
            if (italic.HasValue) options["italic"] = italic.Value;

            var underline = ToolArgumentValidator.OptionalEnum(arguments, "underline", null,
                "none", "single", "double");
            if (underline != null) options["underline"] = underline;

            var strikethrough = ToolArgumentValidator.OptionalBool(arguments, "strikethrough");
            if (strikethrough.HasValue) options["strikethrough"] = strikethrough.Value;

            var fontColor = FormatToolArguments.OptionalNonEmpty(arguments, "font_color");
            if (fontColor != null) options["font_color"] = fontColor;

            var fillColor = FormatToolArguments.OptionalNonEmpty(arguments, "fill_color");
            if (fillColor != null) options["fill_color"] = fillColor;

            var numberFormat = FormatToolArguments.OptionalNonEmpty(arguments, "number_format");
            if (numberFormat != null) options["number_format"] = numberFormat;

            var horizontal = ToolArgumentValidator.OptionalEnum(arguments, "horizontal_alignment", null,
                "general", "left", "center", "right", "justify", "distributed", "fill", "center_across");
            if (horizontal != null) options["horizontal_alignment"] = horizontal;

            var vertical = ToolArgumentValidator.OptionalEnum(arguments, "vertical_alignment", null,
                "top", "center", "bottom", "justify", "distributed");
            if (vertical != null) options["vertical_alignment"] = vertical;

            var wrapText = ToolArgumentValidator.OptionalBool(arguments, "wrap_text");
            if (wrapText.HasValue) options["wrap_text"] = wrapText.Value;

            var indentLevel = ToolArgumentValidator.OptionalInt(arguments, "indent_level", 0, 250);
            if (indentLevel.HasValue) options["indent_level"] = indentLevel.Value;

            var locked = ToolArgumentValidator.OptionalBool(arguments, "locked");
            if (locked.HasValue) options["locked"] = locked.Value;

            var formulaHidden = ToolArgumentValidator.OptionalBool(arguments, "formula_hidden");
            if (formulaHidden.HasValue) options["formula_hidden"] = formulaHidden.Value;

            var borders = FormatToolArguments.NormalizeBorders(arguments);
            if (borders != null) options["borders"] = borders;

            Logger.Debug("执行 format_range");
            return Service.FormatRange(sheet, address, options);
        }
    }

    /// <summary>Set a number format (built-in alias or custom format string).</summary>
    public sealed class SetNumberFormatTool : ToolBase
    {
        public SetNumberFormatTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_number_format";

        public override string Group => "format";

        public override string Summary => "设置区域数字格式（内置别名或自定义格式）";

        public override string Description =>
            "设置区域数字格式。format 可以是自定义格式字符串，或别名：" +
            "general/text/number/currency/percent/date/datetime/time/scientific/accounting。" +
            "返回实际应用的格式字符串。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址（如 A1:C10）"),
            ["format"] = Str("数字格式或别名（general/text/number/currency/percent/date/datetime/time/scientific/accounting）"),
        }, "sheet", "address", "format");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var format = ToolArgumentValidator.RequireString(arguments, "format");
            Logger.Debug($"执行 set_number_format，format={format}");
            return Service.SetNumberFormat(sheet, address, format);
        }
    }

    /// <summary>Set column widths (fixed or auto-fit).</summary>
    public sealed class SetColumnWidthTool : ToolBase
    {
        public SetColumnWidthTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_column_width";

        public override string Group => "format";

        public override string Summary => "设置列宽（指定宽度或自动调整）";

        public override string Description =>
            "设置一个或多个列的宽度。columns 支持 A:C 或 A,C,E 形式；width 为 0-255，" +
            "auto=true 时自动调整列宽。width 与 auto 至少提供一个。返回实际列宽。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["columns"] = Str("列地址（如 A:C 或 A,C,E）"),
            ["width"] = Num("列宽（0-255）", 0, 255),
            ["auto"] = Bool("是否自动调整列宽（默认 false）"),
        }, "sheet", "columns");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var columns = ToolArgumentValidator.RequireString(arguments, "columns");
            var width = ToolArgumentValidator.OptionalDouble(arguments, "width", 0, 255);
            var autoFit = ToolArgumentValidator.OptionalBool(arguments, "auto") ?? false;
            if (!autoFit && !width.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "width 或 auto 至少提供一个");
            }

            Logger.Debug($"执行 set_column_width，columns={columns}");
            return Service.SetColumnWidth(sheet, columns, width, autoFit);
        }
    }

    /// <summary>Set row heights (fixed or auto-fit).</summary>
    public sealed class SetRowHeightTool : ToolBase
    {
        public SetRowHeightTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_row_height";

        public override string Group => "format";

        public override string Summary => "设置行高（指定高度或自动调整）";

        public override string Description =>
            "设置一个或多个行的高度。rows 支持 1:3 或 1,3,5 形式；height 为 0-409 磅，" +
            "auto=true 时自动调整行高。height 与 auto 至少提供一个。返回实际行高。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["rows"] = Str("行地址（如 1:3 或 1,3,5）"),
            ["height"] = Num("行高（0-409 磅）", 0, 409),
            ["auto"] = Bool("是否自动调整行高（默认 false）"),
        }, "sheet", "rows");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var rows = ToolArgumentValidator.RequireString(arguments, "rows");
            var height = ToolArgumentValidator.OptionalDouble(arguments, "height", 0, 409);
            var autoFit = ToolArgumentValidator.OptionalBool(arguments, "auto") ?? false;
            if (!autoFit && !height.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "height 或 auto 至少提供一个");
            }

            Logger.Debug($"执行 set_row_height，rows={rows}");
            return Service.SetRowHeight(sheet, rows, height, autoFit);
        }
    }

    /// <summary>Auto-fit rows and/or columns of a range.</summary>
    public sealed class AutofitRangeTool : ToolBase
    {
        public AutofitRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "autofit_range";

        public override string Group => "format";

        public override string Summary => "自动调整区域所在的行/列尺寸";

        public override string Description =>
            "自动调整指定区域所在的行高、列宽或两者（target=rows/columns/both，默认 both）。" +
            "sheet/address 省略时使用当前选区。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（省略时使用当前选区）"),
            ["target"] = Str("调整目标", "rows", "columns", "both"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var target = ToolArgumentValidator.OptionalEnum(arguments, "target", "both",
                "rows", "columns", "both");
            Logger.Debug($"执行 autofit_range，target={target}");
            return Service.AutofitRange(sheet, address, target);
        }
    }

    /// <summary>Add, clear or list conditional formatting rules.</summary>
    public sealed class ConditionalFormatTool : ToolBase
    {
        public ConditionalFormatTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "conditional_format";

        public override string Group => "format";

        public override string Summary => "添加/清除/列出条件格式（单元格值/色阶/数据条/图标集/公式）";

        public override string Description =>
            "管理区域的条件格式。action=add 时按 type 添加 cell_value/formula、color_scale、" +
            "data_bar 或 icon_set；cell_value/formula 需要 formula1（between 还需 formula2）。" +
            "可选填充色/字体色/粗体/数字格式/stop_if_true；色阶可指定 min/mid/max 颜色，" +
            "数据条可指定 bar_color。action=clear 清除全部规则，action=list 列出规则。" +
            "sheet/address 省略时使用当前选区。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["action"] = Str("操作", "add", "clear", "list"),
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（省略时使用当前选区）"),
            ["type"] = Str("条件类型", "cell_value", "color_scale", "data_bar", "icon_set", "formula"),
            ["operator"] = Str("比较运算符",
                "between", "equal", "notEqual", "greater", "less", "greaterEqual", "lessEqual"),
            ["formula1"] = Str("公式/阈值 1（cell_value/formula 必填）"),
            ["formula2"] = Str("公式/阈值 2（between 必填）"),
            ["fill_color"] = Str("条件满足时的填充色"),
            ["font_color"] = Str("条件满足时的字体颜色"),
            ["bold"] = Bool("条件满足时是否加粗"),
            ["number_format"] = Str("条件满足时的数字格式"),
            ["stop_if_true"] = Bool("条件满足时是否停止后续规则"),
            ["min_color"] = Str("色阶最小值颜色（默认红）"),
            ["mid_color"] = Str("色阶中间值颜色（默认黄）"),
            ["max_color"] = Str("色阶最大值颜色（默认绿）"),
            ["bar_color"] = Str("数据条颜色"),
        });

        public override JObject Execute(JObject arguments)
        {
            var action = ToolArgumentValidator.OptionalEnum(arguments, "action", "add",
                "add", "clear", "list");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var type = ToolArgumentValidator.OptionalEnum(arguments, "type", "cell_value",
                "cell_value", "color_scale", "data_bar", "icon_set", "formula");
            var comparisonOperator = ToolArgumentValidator.OptionalEnum(arguments, "operator", "greater",
                "between", "equal", "notEqual", "greater", "less", "greaterEqual", "lessEqual");
            var formula1 = FormatToolArguments.OptionalNonEmpty(arguments, "formula1");
            var formula2 = FormatToolArguments.OptionalNonEmpty(arguments, "formula2");
            var fillColor = FormatToolArguments.OptionalNonEmpty(arguments, "fill_color");
            var fontColor = FormatToolArguments.OptionalNonEmpty(arguments, "font_color");
            var bold = ToolArgumentValidator.OptionalBool(arguments, "bold");
            var numberFormat = FormatToolArguments.OptionalNonEmpty(arguments, "number_format");
            var stopIfTrue = ToolArgumentValidator.OptionalBool(arguments, "stop_if_true");
            var minColor = FormatToolArguments.OptionalNonEmpty(arguments, "min_color");
            var midColor = FormatToolArguments.OptionalNonEmpty(arguments, "mid_color");
            var maxColor = FormatToolArguments.OptionalNonEmpty(arguments, "max_color");
            var barColor = FormatToolArguments.OptionalNonEmpty(arguments, "bar_color");

            if (action == "add" && (type == "cell_value" || type == "formula") &&
                string.IsNullOrWhiteSpace(formula1))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "cell_value/formula 条件必须提供 formula1");
            }

            if (action == "add" && type == "cell_value" && comparisonOperator == "between" &&
                string.IsNullOrWhiteSpace(formula2))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "between 运算符需要提供 formula2");
            }

            Logger.Debug($"执行 conditional_format，action={action}，type={type}");
            return Service.ConditionalFormat(sheet, address, action, type, comparisonOperator,
                formula1, formula2, fillColor, fontColor, bold, numberFormat, stopIfTrue,
                minColor, midColor, maxColor, barColor);
        }
    }

    internal static class FormatToolArguments
    {
        public static string OptionalNonEmpty(JObject arguments, string name)
        {
            var value = ToolArgumentValidator.OptionalString(arguments, name);
            if (value != null && value.Length == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"参数 {name} 不能为空字符串");
            }

            return value;
        }

        public static JToken NormalizeBorders(JObject arguments)
        {
            var token = arguments["borders"];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type == JTokenType.String)
            {
                var text = token.Value<string>().Trim().ToLowerInvariant();
                if (text != "all" && text != "outline" && text != "none")
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "参数 borders 必须是 all/outline/none 或对象");
                }

                return new JValue(text);
            }

            var obj = token as JObject;
            if (obj == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "参数 borders 必须是字符串或对象");
            }

            var result = new JObject();
            var edgesToken = obj["edges"];
            if (edgesToken != null && edgesToken.Type != JTokenType.Null)
            {
                var edges = edgesToken as JArray;
                if (edges == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "borders.edges 必须是数组");
                }

                var normalized = new JArray();
                foreach (var edgeToken in edges)
                {
                    if (edgeToken.Type != JTokenType.String)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "borders.edges 的元素必须是字符串");
                    }

                    var edge = edgeToken.Value<string>().Trim().ToLowerInvariant();
                    if (edge != "left" && edge != "top" && edge != "bottom" && edge != "right" &&
                        edge != "inside_vertical" && edge != "inside_horizontal")
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"无效的边框边：{edge}");
                    }

                    normalized.Add(edge);
                }

                result["edges"] = normalized;
            }

            if (obj["style"] != null && obj["style"].Type != JTokenType.Null)
            {
                result["style"] = ToolArgumentValidator.OptionalEnum(obj, "style", "continuous",
                    "none", "continuous", "dash", "dot", "double");
            }

            if (obj["weight"] != null && obj["weight"].Type != JTokenType.Null)
            {
                result["weight"] = ToolArgumentValidator.OptionalEnum(obj, "weight", "thin",
                    "thin", "medium", "thick");
            }

            if (obj["color"] != null && obj["color"].Type != JTokenType.Null)
            {
                var color = OptionalNonEmpty(obj, "color");
                if (color != null)
                {
                    result["color"] = color;
                }
            }

            return result;
        }
    }
}
