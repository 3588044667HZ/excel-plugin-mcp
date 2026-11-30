using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject FormatRange(string sheet, string address, JObject options);

        JObject SetNumberFormat(string sheet, string address, string format);

        JObject SetColumnWidth(string sheet, string columns, double? width, bool autoFit);

        JObject SetRowHeight(string sheet, string rows, double? height, bool autoFit);

        JObject AutofitRange(string sheet, string address, string target);

        JObject ConditionalFormat(
            string sheet,
            string address,
            string action,
            string type,
            string comparisonOperator,
            string formula1,
            string formula2,
            string fillColor,
            string fontColor,
            bool? bold,
            string numberFormat,
            bool? stopIfTrue,
            string minColor,
            string midColor,
            string maxColor,
            string barColor);
    }

    public sealed partial class ExcelService : IExcelService
    {
        // ------------------------------------------------------------------
        // format_range
        // ------------------------------------------------------------------

        public JObject FormatRange(string sheet, string address, JObject options)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                options = options ?? new JObject();
                var applied = new JArray();

                // Resolve everything that can fail validation before touching the range.
                int? fontColor = null;
                int? fillColor = null;
                if (FormatHas(options, "font_color"))
                {
                    fontColor = ToExcelColor(FormatString(options, "font_color"));
                }

                if (FormatHas(options, "fill_color"))
                {
                    fillColor = ToExcelColor(FormatString(options, "fill_color"));
                }

                var borders = FormatHas(options, "borders")
                    ? FormatParseBorders(options["borders"])
                    : null;

                try
                {
                    var font = range.Font;
                    if (FormatHas(options, "font_name"))
                    {
                        font.Name = FormatString(options, "font_name");
                        applied.Add("font_name");
                    }

                    if (FormatHas(options, "font_size"))
                    {
                        font.Size = options.Value<double>("font_size");
                        applied.Add("font_size");
                    }

                    if (FormatHas(options, "bold"))
                    {
                        font.Bold = options.Value<bool>("bold");
                        applied.Add("bold");
                    }

                    if (FormatHas(options, "italic"))
                    {
                        font.Italic = options.Value<bool>("italic");
                        applied.Add("italic");
                    }

                    if (FormatHas(options, "underline"))
                    {
                        font.Underline = FormatMapUnderline(FormatString(options, "underline"));
                        applied.Add("underline");
                    }

                    if (FormatHas(options, "strikethrough"))
                    {
                        font.Strikethrough = options.Value<bool>("strikethrough");
                        applied.Add("strikethrough");
                    }

                    if (fontColor.HasValue)
                    {
                        font.Color = fontColor.Value;
                        applied.Add("font_color");
                    }

                    if (fillColor.HasValue)
                    {
                        range.Interior.Color = fillColor.Value;
                        applied.Add("fill_color");
                    }

                    if (FormatHas(options, "number_format"))
                    {
                        range.NumberFormat = FormatString(options, "number_format");
                        applied.Add("number_format");
                    }

                    if (FormatHas(options, "horizontal_alignment"))
                    {
                        range.HorizontalAlignment =
                            FormatMapHorizontal(FormatString(options, "horizontal_alignment"));
                        applied.Add("horizontal_alignment");
                    }

                    if (FormatHas(options, "vertical_alignment"))
                    {
                        range.VerticalAlignment =
                            FormatMapVertical(FormatString(options, "vertical_alignment"));
                        applied.Add("vertical_alignment");
                    }

                    if (FormatHas(options, "wrap_text"))
                    {
                        range.WrapText = options.Value<bool>("wrap_text");
                        applied.Add("wrap_text");
                    }

                    if (FormatHas(options, "indent_level"))
                    {
                        range.IndentLevel = options.Value<int>("indent_level");
                        applied.Add("indent_level");
                    }

                    if (FormatHas(options, "locked"))
                    {
                        range.Locked = options.Value<bool>("locked");
                        applied.Add("locked");
                    }

                    if (FormatHas(options, "formula_hidden"))
                    {
                        range.FormulaHidden = options.Value<bool>("formula_hidden");
                        applied.Add("formula_hidden");
                    }

                    if (borders != null)
                    {
                        FormatApplyBorders(range, borders);
                        applied.Add("borders");
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置区域格式失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["applied"] = applied,
                };
            });
        }

        // ------------------------------------------------------------------
        // set_number_format
        // ------------------------------------------------------------------

        public JObject SetNumberFormat(string sheet, string address, string format)
        {
            if (string.IsNullOrWhiteSpace(format))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "format 不能为空");
            }

            var resolved = FormatResolveNumberFormat(format);
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                try
                {
                    range.NumberFormat = resolved;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置数字格式失败（工作表可能受保护）：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["requested"] = format.Trim(),
                    ["format"] = resolved,
                };
            });
        }

        // ------------------------------------------------------------------
        // set_column_width
        // ------------------------------------------------------------------

        public JObject SetColumnWidth(string sheet, string columns, double? width, bool autoFit)
        {
            if (!autoFit && !width.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "width 或 auto 至少提供一个");
            }

            if (width.HasValue && (width.Value < 0 || width.Value > 255))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "width 必须在 0-255 之间");
            }

            var normalized = FormatNormalizeColumnsAddress(columns);
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null);
                Excel.Range target;
                try
                {
                    dynamic ws = worksheet;
                    target = ws.Range[normalized];
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的列地址 '{columns}'：{ex.Message}");
                }

                try
                {
                    if (autoFit)
                    {
                        target.EntireColumn.AutoFit();
                    }
                    else
                    {
                        target.EntireColumn.ColumnWidth = width.Value;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置列宽失败（工作表可能受保护）：" + ex.Message);
                }

                var widths = new JArray();
                var areas = target.Areas;
                for (var i = 1; i <= areas.Count; i++)
                {
                    var area = (Excel.Range)areas[i];
                    var current = Convert.ToDouble(area.EntireColumn.ColumnWidth,
                        CultureInfo.InvariantCulture);
                    widths.Add(new JObject
                    {
                        ["columns"] = RangeAddress(area),
                        ["width"] = Math.Round(current, 2),
                    });
                }

                var result = new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["columns"] = normalized,
                    ["auto"] = autoFit,
                    ["widths"] = widths,
                };
                if (widths.Count == 1)
                {
                    result["width"] = widths[0]["width"];
                }

                return result;
            });
        }

        // ------------------------------------------------------------------
        // set_row_height
        // ------------------------------------------------------------------

        public JObject SetRowHeight(string sheet, string rows, double? height, bool autoFit)
        {
            if (!autoFit && !height.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "height 或 auto 至少提供一个");
            }

            if (height.HasValue && (height.Value < 0 || height.Value > 409))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "height 必须在 0-409 之间");
            }

            var normalized = FormatNormalizeRowsAddress(rows);
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null);
                Excel.Range target;
                try
                {
                    dynamic ws = worksheet;
                    target = ws.Range[normalized];
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的行地址 '{rows}'：{ex.Message}");
                }

                try
                {
                    if (autoFit)
                    {
                        target.EntireRow.AutoFit();
                    }
                    else
                    {
                        target.EntireRow.RowHeight = height.Value;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置行高失败（工作表可能受保护）：" + ex.Message);
                }

                var heights = new JArray();
                var areas = target.Areas;
                for (var i = 1; i <= areas.Count; i++)
                {
                    var area = (Excel.Range)areas[i];
                    var current = Convert.ToDouble(area.EntireRow.RowHeight,
                        CultureInfo.InvariantCulture);
                    heights.Add(new JObject
                    {
                        ["rows"] = RangeAddress(area),
                        ["height"] = Math.Round(current, 2),
                    });
                }

                var result = new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["rows"] = normalized,
                    ["auto"] = autoFit,
                    ["heights"] = heights,
                };
                if (heights.Count == 1)
                {
                    result["height"] = heights[0]["height"];
                }

                return result;
            });
        }

        // ------------------------------------------------------------------
        // autofit_range
        // ------------------------------------------------------------------

        public JObject AutofitRange(string sheet, string address, string target)
        {
            var mode = string.IsNullOrWhiteSpace(target) ? "both" : target.Trim().ToLowerInvariant();
            if (mode != "rows" && mode != "columns" && mode != "both")
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "target 必须是 rows/columns/both");
            }

            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                var autofitRows = mode == "rows" || mode == "both";
                var autofitColumns = mode == "columns" || mode == "both";

                try
                {
                    if (autofitRows)
                    {
                        range.EntireRow.AutoFit();
                    }

                    if (autofitColumns)
                    {
                        range.EntireColumn.AutoFit();
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "自动调整行/列失败（工作表可能受保护）：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["target"] = mode,
                    ["rows"] = range.Rows.Count,
                    ["columns"] = range.Columns.Count,
                    ["autofit_rows"] = autofitRows,
                    ["autofit_columns"] = autofitColumns,
                };
            });
        }

        // ------------------------------------------------------------------
        // conditional_format
        // ------------------------------------------------------------------

        public JObject ConditionalFormat(
            string sheet,
            string address,
            string action,
            string type,
            string comparisonOperator,
            string formula1,
            string formula2,
            string fillColor,
            string fontColor,
            bool? bold,
            string numberFormat,
            bool? stopIfTrue,
            string minColor,
            string midColor,
            string maxColor,
            string barColor)
        {
            var normalizedAction = string.IsNullOrWhiteSpace(action)
                ? "add"
                : action.Trim().ToLowerInvariant();

            if (normalizedAction == "list")
            {
                return Invoke(() =>
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var range = ResolveRange(workbook, sheet, null, address, true);
                    return FormatListConditions(range);
                });
            }

            if (normalizedAction != "add" && normalizedAction != "clear")
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "action 必须是 add/clear/list");
            }

            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);

                try
                {
                    var conditions = range.FormatConditions;
                    if (normalizedAction == "clear")
                    {
                        var cleared = conditions.Count;
                        for (var i = cleared; i >= 1; i--)
                        {
                            dynamic condition = conditions.Item(i);
                            condition.Delete();
                        }

                        return new JObject
                        {
                            ["action"] = "clear",
                            ["sheet"] = SheetNameOf(range),
                            ["address"] = RangeAddress(range),
                            ["cleared"] = cleared,
                            ["count"] = conditions.Count,
                        };
                    }

                    var typeText = string.IsNullOrWhiteSpace(type)
                        ? "cell_value"
                        : type.Trim().ToLowerInvariant();
                    var operatorText = string.IsNullOrWhiteSpace(comparisonOperator)
                        ? "greater"
                        : comparisonOperator.Trim().ToLowerInvariant();

                    int? fill = null;
                    int? font = null;
                    if (string.IsNullOrWhiteSpace(fillColor) == false)
                    {
                        fill = ToExcelColor(fillColor);
                    }

                    if (string.IsNullOrWhiteSpace(fontColor) == false)
                    {
                        font = ToExcelColor(fontColor);
                    }

                    switch (typeText)
                    {
                        case "cell_value":
                        case "formula":
                        {
                            if (string.IsNullOrWhiteSpace(formula1))
                            {
                                throw new McpToolException(McpErrorCodes.InvalidParams,
                                    "cell_value/formula 条件必须提供 formula1");
                            }

                            var conditionType = typeText == "formula"
                                ? Excel.XlFormatConditionType.xlExpression
                                : Excel.XlFormatConditionType.xlCellValue;
                            var conditionOperator = FormatMapConditionOperator(operatorText);
                            object formula2Value = string.IsNullOrWhiteSpace(formula2)
                                ? (object)Type.Missing
                                : formula2;

                            var condition = (Excel.FormatCondition)conditions.Add(
                                conditionType, conditionOperator, formula1, formula2Value);
                            FormatApplyConditionStyle(condition, fill, font, bold,
                                numberFormat, stopIfTrue);
                            break;
                        }

                        case "color_scale":
                        {
                            var scale = (Excel.ColorScale)conditions.AddColorScale(3);
                            var criteria = scale.ColorScaleCriteria;

                            var low = criteria[1];
                            low.Type = Excel.XlConditionValueTypes.xlConditionValueLowestValue;
                            low.FormatColor.Color = ToExcelColor(
                                string.IsNullOrWhiteSpace(minColor) ? "#F8696B" : minColor);

                            var mid = criteria[2];
                            mid.Type = Excel.XlConditionValueTypes.xlConditionValuePercentile;
                            mid.Value = 50;
                            mid.FormatColor.Color = ToExcelColor(
                                string.IsNullOrWhiteSpace(midColor) ? "#FFEB84" : midColor);

                            var high = criteria[3];
                            high.Type = Excel.XlConditionValueTypes.xlConditionValueHighestValue;
                            high.FormatColor.Color = ToExcelColor(
                                string.IsNullOrWhiteSpace(maxColor) ? "#63BE7B" : maxColor);
                            break;
                        }

                        case "data_bar":
                        {
                            var dataBar = (Excel.Databar)conditions.AddDatabar();
                            var barFormatColor = (Excel.FormatColor)dataBar.BarColor;
                            barFormatColor.Color = ToExcelColor(
                                string.IsNullOrWhiteSpace(barColor) ? "#638EC6" : barColor);
                            break;
                        }

                        case "icon_set":
                        {
                            conditions.AddIconSetCondition();
                            break;
                        }

                        default:
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "type 必须是 cell_value/color_scale/data_bar/icon_set/formula");
                    }

                    return new JObject
                    {
                        ["action"] = "add",
                        ["sheet"] = SheetNameOf(range),
                        ["address"] = RangeAddress(range),
                        ["type"] = typeText,
                        ["operator"] = typeText == "cell_value" ? operatorText : null,
                        ["count"] = conditions.Count,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置条件格式失败：" + ex.Message);
                }
            });
        }

        // ------------------------------------------------------------------
        // format helpers
        // ------------------------------------------------------------------

        private sealed class FormatBorderSpecification
        {
            public bool ApplyAll;
            public bool ApplyNone;
            public readonly List<Excel.XlBordersIndex> Edges = new List<Excel.XlBordersIndex>();
            public Excel.XlLineStyle LineStyle = Excel.XlLineStyle.xlContinuous;
            public Excel.XlBorderWeight Weight = Excel.XlBorderWeight.xlThin;
            public int? Color;
        }

        private static bool FormatHas(JObject options, string name)
        {
            var token = options[name];
            return token != null && token.Type != JTokenType.Null && token.Type != JTokenType.Undefined;
        }

        private static string FormatString(JObject options, string name)
        {
            var token = options[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            return token.Value<string>();
        }

        private FormatBorderSpecification FormatParseBorders(JToken token)
        {
            var spec = new FormatBorderSpecification();
            if (token.Type == JTokenType.String)
            {
                var text = token.Value<string>()?.Trim().ToLowerInvariant();
                switch (text)
                {
                    case "all":
                        spec.ApplyAll = true;
                        return spec;
                    case "outline":
                        spec.Edges.AddRange(FormatOutlineEdges());
                        return spec;
                    case "none":
                        spec.ApplyNone = true;
                        return spec;
                    default:
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "borders 字符串必须是 all/outline/none");
                }
            }

            var obj = token as JObject;
            if (obj == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "borders 必须是字符串或对象");
            }

            var edgesToken = obj["edges"];
            if (edgesToken != null && edgesToken.Type != JTokenType.Null)
            {
                var edges = edgesToken as JArray;
                if (edges == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "borders.edges 必须是数组");
                }

                foreach (var edgeToken in edges)
                {
                    if (edgeToken.Type != JTokenType.String)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "borders.edges 的元素必须是字符串");
                    }

                    spec.Edges.Add(FormatMapBorderEdge(edgeToken.Value<string>()));
                }
            }

            if (spec.Edges.Count == 0)
            {
                spec.ApplyAll = true;
            }

            if (obj["style"] != null && obj["style"].Type != JTokenType.Null)
            {
                spec.LineStyle = FormatMapLineStyle(obj.Value<string>("style"));
            }

            if (obj["weight"] != null && obj["weight"].Type != JTokenType.Null)
            {
                spec.Weight = FormatMapBorderWeight(obj.Value<string>("weight"));
            }

            if (obj["color"] != null && obj["color"].Type != JTokenType.Null)
            {
                spec.Color = ToExcelColor(obj.Value<string>("color"));
            }

            return spec;
        }

        private static List<Excel.XlBordersIndex> FormatOutlineEdges()
        {
            return new List<Excel.XlBordersIndex>
            {
                Excel.XlBordersIndex.xlEdgeLeft,
                Excel.XlBordersIndex.xlEdgeTop,
                Excel.XlBordersIndex.xlEdgeBottom,
                Excel.XlBordersIndex.xlEdgeRight,
            };
        }

        private static void FormatApplyBorders(Excel.Range range, FormatBorderSpecification spec)
        {
            var borders = range.Borders;
            if (spec.ApplyNone)
            {
                borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
                return;
            }

            if (spec.ApplyAll)
            {
                borders.LineStyle = spec.LineStyle;
                if (spec.LineStyle != Excel.XlLineStyle.xlLineStyleNone)
                {
                    borders.Weight = spec.Weight;
                    if (spec.Color.HasValue)
                    {
                        borders.Color = spec.Color.Value;
                    }
                }

                return;
            }

            foreach (var edge in spec.Edges)
            {
                var border = borders[edge];
                border.LineStyle = spec.LineStyle;
                if (spec.LineStyle != Excel.XlLineStyle.xlLineStyleNone)
                {
                    border.Weight = spec.Weight;
                    if (spec.Color.HasValue)
                    {
                        border.Color = spec.Color.Value;
                    }
                }
            }
        }

        private static Excel.XlBordersIndex FormatMapBorderEdge(string value)
        {
            switch ((value ?? string.Empty).Trim().ToLowerInvariant())
            {
                case "left":
                    return Excel.XlBordersIndex.xlEdgeLeft;
                case "top":
                    return Excel.XlBordersIndex.xlEdgeTop;
                case "bottom":
                    return Excel.XlBordersIndex.xlEdgeBottom;
                case "right":
                    return Excel.XlBordersIndex.xlEdgeRight;
                case "inside_vertical":
                    return Excel.XlBordersIndex.xlInsideVertical;
                case "inside_horizontal":
                    return Excel.XlBordersIndex.xlInsideHorizontal;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的边框边：{value}。支持 left/top/bottom/right/inside_vertical/inside_horizontal");
            }
        }

        private static Excel.XlLineStyle FormatMapLineStyle(string value)
        {
            switch ((value ?? "continuous").Trim().ToLowerInvariant())
            {
                case "none":
                    return Excel.XlLineStyle.xlLineStyleNone;
                case "continuous":
                    return Excel.XlLineStyle.xlContinuous;
                case "dash":
                    return Excel.XlLineStyle.xlDash;
                case "dot":
                    return Excel.XlLineStyle.xlDot;
                case "double":
                    return Excel.XlLineStyle.xlDouble;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的边框线型：{value}。支持 none/continuous/dash/dot/double");
            }
        }

        private static Excel.XlBorderWeight FormatMapBorderWeight(string value)
        {
            switch ((value ?? "thin").Trim().ToLowerInvariant())
            {
                case "thin":
                    return Excel.XlBorderWeight.xlThin;
                case "medium":
                    return Excel.XlBorderWeight.xlMedium;
                case "thick":
                    return Excel.XlBorderWeight.xlThick;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的边框粗细：{value}。支持 thin/medium/thick");
            }
        }

        private static Excel.XlUnderlineStyle FormatMapUnderline(string value)
        {
            switch ((value ?? "none").Trim().ToLowerInvariant())
            {
                case "none":
                    return Excel.XlUnderlineStyle.xlUnderlineStyleNone;
                case "single":
                    return Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
                case "double":
                    return Excel.XlUnderlineStyle.xlUnderlineStyleDouble;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的下划线：{value}。支持 none/single/double");
            }
        }

        private static object FormatMapHorizontal(string value)
        {
            switch ((value ?? "general").Trim().ToLowerInvariant())
            {
                case "general":
                    return Excel.XlHAlign.xlHAlignGeneral;
                case "left":
                    return Excel.XlHAlign.xlHAlignLeft;
                case "center":
                    return Excel.XlHAlign.xlHAlignCenter;
                case "right":
                    return Excel.XlHAlign.xlHAlignRight;
                case "justify":
                    return Excel.XlHAlign.xlHAlignJustify;
                case "distributed":
                    return Excel.XlHAlign.xlHAlignDistributed;
                case "fill":
                    return Excel.XlHAlign.xlHAlignFill;
                case "center_across":
                    return Excel.XlHAlign.xlHAlignCenterAcrossSelection;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的水平对齐：{value}");
            }
        }

        private static object FormatMapVertical(string value)
        {
            switch ((value ?? "center").Trim().ToLowerInvariant())
            {
                case "top":
                    return Excel.XlVAlign.xlVAlignTop;
                case "center":
                    return Excel.XlVAlign.xlVAlignCenter;
                case "bottom":
                    return Excel.XlVAlign.xlVAlignBottom;
                case "justify":
                    return Excel.XlVAlign.xlVAlignJustify;
                case "distributed":
                    return Excel.XlVAlign.xlVAlignDistributed;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的垂直对齐：{value}");
            }
        }

        private static string FormatResolveNumberFormat(string format)
        {
            switch (format.Trim().ToLowerInvariant())
            {
                case "general":
                    return "General";
                case "text":
                    return "@";
                case "number":
                    return "#,##0.00";
                case "currency":
                    return "¥#,##0.00";
                case "percent":
                    return "0.00%";
                case "date":
                    return "yyyy-mm-dd";
                case "datetime":
                    return "yyyy-mm-dd hh:mm:ss";
                case "time":
                    return "hh:mm:ss";
                case "scientific":
                    return "0.00E+00";
                case "accounting":
                    return "_-¥* #,##0.00_-;-¥* #,##0.00_-;_-¥* \"-\"??_-;_-@_-";
                default:
                    return format.Trim();
            }
        }

        private static string FormatNormalizeColumnsAddress(string columns)
        {
            if (string.IsNullOrWhiteSpace(columns))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "columns 不能为空");
            }

            var text = columns.Replace("$", string.Empty).Replace(" ", string.Empty).Trim();
            var parts = text.Split(',');
            var normalized = new List<string>();
            foreach (var raw in parts)
            {
                var part = raw.Trim();
                if (part.Length == 0)
                {
                    continue;
                }

                var halves = part.Split(':');
                if (halves.Length == 1)
                {
                    if (!FormatIsColumnToken(halves[0]))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"无效的列地址：{columns}");
                    }

                    normalized.Add(halves[0].ToUpperInvariant() + ":" + halves[0].ToUpperInvariant());
                }
                else if (halves.Length == 2 &&
                         FormatIsColumnToken(halves[0]) &&
                         FormatIsColumnToken(halves[1]))
                {
                    normalized.Add(halves[0].ToUpperInvariant() + ":" + halves[1].ToUpperInvariant());
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的列地址：{columns}（示例 A:C 或 A,C,E）");
                }
            }

            if (normalized.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "columns 不能为空");
            }

            return string.Join(",", normalized);
        }

        private static bool FormatIsColumnToken(string token)
        {
            return !string.IsNullOrWhiteSpace(token) && token.All(char.IsLetter);
        }

        private static string FormatNormalizeRowsAddress(string rows)
        {
            if (string.IsNullOrWhiteSpace(rows))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "rows 不能为空");
            }

            var text = rows.Replace("$", string.Empty).Replace(" ", string.Empty).Trim();
            var parts = text.Split(',');
            var normalized = new List<string>();
            foreach (var raw in parts)
            {
                var part = raw.Trim();
                if (part.Length == 0)
                {
                    continue;
                }

                var halves = part.Split(':');
                if (halves.Length == 1)
                {
                    int row;
                    if (!int.TryParse(halves[0], NumberStyles.Integer, CultureInfo.InvariantCulture,
                            out row) || row < 1 || row > 1048576)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"无效的行地址：{rows}");
                    }

                    normalized.Add(row + ":" + row);
                }
                else if (halves.Length == 2)
                {
                    int from;
                    int to;
                    if (!int.TryParse(halves[0], NumberStyles.Integer, CultureInfo.InvariantCulture,
                            out from) ||
                        !int.TryParse(halves[1], NumberStyles.Integer, CultureInfo.InvariantCulture,
                            out to) ||
                        from < 1 || to < from || to > 1048576)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"无效的行地址：{rows}");
                    }

                    normalized.Add(from + ":" + to);
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的行地址：{rows}（示例 1:3 或 1,3,5）");
                }
            }

            if (normalized.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "rows 不能为空");
            }

            return string.Join(",", normalized);
        }

        private static Excel.XlFormatConditionOperator FormatMapConditionOperator(string value)
        {
            switch ((value ?? "greater").Trim().ToLowerInvariant())
            {
                case "between":
                    return Excel.XlFormatConditionOperator.xlBetween;
                case "equal":
                    return Excel.XlFormatConditionOperator.xlEqual;
                case "notequal":
                    return Excel.XlFormatConditionOperator.xlNotEqual;
                case "greater":
                    return Excel.XlFormatConditionOperator.xlGreater;
                case "less":
                    return Excel.XlFormatConditionOperator.xlLess;
                case "greaterequal":
                    return Excel.XlFormatConditionOperator.xlGreaterEqual;
                case "lessequal":
                    return Excel.XlFormatConditionOperator.xlLessEqual;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的条件格式运算符：{value}");
            }
        }

        private static void FormatApplyConditionStyle(
            Excel.FormatCondition condition,
            int? fillColor,
            int? fontColor,
            bool? bold,
            string numberFormat,
            bool? stopIfTrue)
        {
            if (fillColor.HasValue)
            {
                condition.Interior.Color = fillColor.Value;
            }

            if (fontColor.HasValue)
            {
                condition.Font.Color = fontColor.Value;
            }

            if (bold.HasValue)
            {
                condition.Font.Bold = bold.Value;
            }

            if (!string.IsNullOrWhiteSpace(numberFormat))
            {
                condition.NumberFormat = numberFormat;
            }

            if (stopIfTrue.HasValue)
            {
                condition.StopIfTrue = stopIfTrue.Value;
            }
        }

        private JObject FormatListConditions(Excel.Range range)
        {
            var conditions = range.FormatConditions;
            var list = new JArray();
            for (var i = 1; i <= conditions.Count; i++)
            {
                dynamic condition = conditions.Item(i);
                object typeValue = null;
                object operatorValue = null;
                object formula1Value = null;
                object formula2Value = null;
                object priorityValue = null;
                object stopValue = null;
                try
                {
                    typeValue = condition.Type;
                }
                catch
                {
                    // Ignore unsupported property.
                }

                try
                {
                    operatorValue = condition.Operator;
                }
                catch
                {
                    // Color scales / data bars / icon sets do not have an operator.
                }

                try
                {
                    formula1Value = condition.Formula1;
                }
                catch
                {
                    // Ignore.
                }

                try
                {
                    formula2Value = condition.Formula2;
                }
                catch
                {
                    // Ignore.
                }

                try
                {
                    priorityValue = condition.Priority;
                }
                catch
                {
                    // Ignore.
                }

                try
                {
                    stopValue = condition.StopIfTrue;
                }
                catch
                {
                    // Ignore.
                }

                list.Add(new JObject
                {
                    ["index"] = i,
                    ["type"] = FormatConditionTypeName(typeValue),
                    ["operator"] = ToJToken(FormatConditionOperatorName(operatorValue)),
                    ["formula1"] = ToJToken(formula1Value),
                    ["formula2"] = ToJToken(formula2Value),
                    ["priority"] = ToJToken(priorityValue),
                    ["stop_if_true"] = ToJToken(stopValue),
                });
            }

            return new JObject
            {
                ["action"] = "list",
                ["sheet"] = SheetNameOf(range),
                ["address"] = RangeAddress(range),
                ["count"] = conditions.Count,
                ["conditions"] = list,
            };
        }

        private static string FormatConditionTypeName(object value)
        {
            if (value == null)
            {
                return null;
            }

            int code;
            try
            {
                code = Convert.ToInt32(value, CultureInfo.InvariantCulture);
            }
            catch
            {
                return Convert.ToString(value, CultureInfo.InvariantCulture);
            }

            switch (code)
            {
                case 1:
                    return "cell_value";
                case 2:
                    return "formula";
                case 3:
                    return "color_scale";
                case 4:
                    return "data_bar";
                case 5:
                    return "icon_set";
                case 6:
                    return "top10";
                case 7:
                    return "unique_values";
                default:
                    return Convert.ToString(code, CultureInfo.InvariantCulture);
            }
        }

        private static string FormatConditionOperatorName(object value)
        {
            if (value == null)
            {
                return null;
            }

            int code;
            try
            {
                code = Convert.ToInt32(value, CultureInfo.InvariantCulture);
            }
            catch
            {
                return Convert.ToString(value, CultureInfo.InvariantCulture);
            }

            switch (code)
            {
                case 1:
                    return "between";
                case 2:
                    return "not_between";
                case 3:
                    return "equal";
                case 4:
                    return "not_equal";
                case 5:
                    return "greater";
                case 6:
                    return "less";
                case 7:
                    return "greater_equal";
                case 8:
                    return "less_equal";
                default:
                    return Convert.ToString(code, CultureInfo.InvariantCulture);
            }
        }
    }
}
