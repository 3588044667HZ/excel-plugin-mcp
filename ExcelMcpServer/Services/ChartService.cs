using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject CreateChart(
            string sheet,
            string sourceAddress,
            string chartType,
            string title,
            bool hasLegend,
            string legendPosition,
            double left,
            double top,
            double width,
            double height,
            string name);

        JObject ListCharts(string sheet);

        JObject UpdateChart(
            string sheet,
            string chartName,
            int? chartIndex,
            string sourceAddress,
            string chartType,
            string title,
            bool? hasLegend,
            string legendPosition,
            double? left,
            double? top,
            double? width,
            double? height);

        JObject DeleteChart(string sheet, string chartName, int? chartIndex);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject CreateChart(
            string sheet,
            string sourceAddress,
            string chartType,
            string title,
            bool hasLegend,
            string legendPosition,
            double left,
            double top,
            double width,
            double height,
            string name)
        {
            if (width <= 0 || height <= 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "图表宽度和高度必须大于 0");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var sourceRange = ResolveRange(workbook,
                        sourceAddress != null && sourceAddress.IndexOf('!') >= 0 ? null : sheet,
                        null, sourceAddress, false);
                    var worksheet = sourceRange.Worksheet;

                    var chartObjects = (Excel.ChartObjects)worksheet.ChartObjects(Type.Missing);
                    var chartObject = chartObjects.Add(left, top, width, height);
                    var chart = chartObject.Chart;

                    chart.SetSourceData(sourceRange, Type.Missing);
                    chart.ChartType = ChartParseType(chartType);

                    if (!string.IsNullOrWhiteSpace(title))
                    {
                        chart.HasTitle = true;
                        chart.ChartTitle.Text = title.Trim();
                    }
                    else
                    {
                        chart.HasTitle = false;
                    }

                    chart.HasLegend = hasLegend;
                    if (hasLegend && !string.IsNullOrWhiteSpace(legendPosition))
                    {
                        chart.Legend.Position = ChartParseLegendPosition(legendPosition);
                    }

                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        chartObject.Name = name.Trim();
                    }

                    return BuildChartInfo(chartObject, worksheet);
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "创建图表失败：" + ex.Message);
                }
            });
        }

        public JObject ListCharts(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var charts = new JArray();
                var sheets = new List<Excel.Worksheet>();
                if (!string.IsNullOrWhiteSpace(sheet))
                {
                    sheets.Add(GetWorksheet(workbook, sheet, null));
                }
                else
                {
                    sheets.AddRange(ChartAllWorksheets(workbook));
                }

                foreach (var worksheet in sheets)
                {
                    var chartObjects = (Excel.ChartObjects)worksheet.ChartObjects(Type.Missing);
                    var count = chartObjects.Count;
                    for (var i = 1; i <= count; i++)
                    {
                        Excel.ChartObject chartObject;
                        try
                        {
                            chartObject = (Excel.ChartObject)chartObjects.Item(i);
                        }
                        catch (Exception ex)
                        {
                            Logger?.Warn($"读取工作表 {worksheet.Name} 的图表失败：{ex.Message}");
                            continue;
                        }

                        charts.Add(BuildChartInfo(chartObject, worksheet));
                        if (charts.Count >= 1000)
                        {
                            break;
                        }
                    }

                    if (charts.Count >= 1000)
                    {
                        break;
                    }
                }

                return new JObject
                {
                    ["count"] = charts.Count,
                    ["charts"] = charts,
                };
            });
        }

        public JObject UpdateChart(
            string sheet,
            string chartName,
            int? chartIndex,
            string sourceAddress,
            string chartType,
            string title,
            bool? hasLegend,
            string legendPosition,
            double? left,
            double? top,
            double? width,
            double? height)
        {
            if (width.HasValue && width.Value <= 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "图表宽度必须大于 0");
            }

            if (height.HasValue && height.Value <= 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "图表高度必须大于 0");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? null
                        : GetWorksheet(workbook, sheet, null);
                    var chartObject = FindChartObject(workbook, worksheet, chartName, chartIndex);
                    var chart = chartObject.Chart;
                    var chartSheet = ChartWorksheetOf(chartObject) ?? worksheet;

                    if (!string.IsNullOrWhiteSpace(sourceAddress))
                    {
                        var sourceRange = ResolveRange(workbook,
                            sourceAddress.IndexOf('!') >= 0 ? null : chartSheet?.Name,
                            null, sourceAddress, false);
                        chart.SetSourceData(sourceRange, Type.Missing);
                    }

                    if (!string.IsNullOrWhiteSpace(chartType))
                    {
                        chart.ChartType = ChartParseType(chartType);
                    }

                    if (title != null)
                    {
                        if (title.Trim().Length == 0)
                        {
                            chart.HasTitle = false;
                        }
                        else
                        {
                            chart.HasTitle = true;
                            chart.ChartTitle.Text = title.Trim();
                        }
                    }

                    if (hasLegend.HasValue)
                    {
                        chart.HasLegend = hasLegend.Value;
                    }

                    if (!string.IsNullOrWhiteSpace(legendPosition))
                    {
                        var legendEnabled = hasLegend ?? ChartChartHasLegend(chart);
                        if (legendEnabled)
                        {
                            chart.HasLegend = true;
                            chart.Legend.Position = ChartParseLegendPosition(legendPosition);
                        }
                    }

                    if (left.HasValue) chartObject.Left = left.Value;
                    if (top.HasValue) chartObject.Top = top.Value;
                    if (width.HasValue) chartObject.Width = width.Value;
                    if (height.HasValue) chartObject.Height = height.Value;

                    return BuildChartInfo(chartObject, chartSheet ?? ChartWorksheetOf(chartObject));
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "更新图表失败：" + ex.Message);
                }
            });
        }

        public JObject DeleteChart(string sheet, string chartName, int? chartIndex)
        {
            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? null
                        : GetWorksheet(workbook, sheet, null);
                    var chartObject = FindChartObject(workbook, worksheet, chartName, chartIndex);
                    var actualName = chartObject.Name;
                    var actualSheet = ChartWorksheetOf(chartObject) ?? worksheet;

                    chartObject.Delete();

                    return new JObject
                    {
                        ["deleted"] = true,
                        ["name"] = actualName,
                        ["sheet"] = actualSheet?.Name,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除图表失败：" + ex.Message);
                }
            });
        }

        private Excel.ChartObject FindChartObject(
            Excel.Workbook workbook,
            Excel.Worksheet worksheet,
            string chartName,
            int? chartIndex)
        {
            if (!string.IsNullOrWhiteSpace(chartName))
            {
                var needle = chartName.Trim();
                var sheets = worksheet != null
                    ? new List<Excel.Worksheet> { worksheet }
                    : ChartAllWorksheets(workbook);
                foreach (var sheet in sheets)
                {
                    var chartObjects = (Excel.ChartObjects)sheet.ChartObjects(Type.Missing);
                    var count = chartObjects.Count;
                    for (var i = 1; i <= count; i++)
                    {
                        var candidate = (Excel.ChartObject)chartObjects.Item(i);
                        if (string.Equals(candidate.Name, needle, StringComparison.OrdinalIgnoreCase))
                        {
                            return candidate;
                        }
                    }
                }

                throw new McpToolException(McpErrorCodes.ChartNotFound,
                    $"未找到图表：{needle}。可调用 list_charts 查看现有图表。");
            }

            if (chartIndex.HasValue)
            {
                var target = worksheet ?? GetWorksheet(workbook, null, null);
                var chartObjects = (Excel.ChartObjects)target.ChartObjects(Type.Missing);
                if (chartIndex.Value < 1 || chartIndex.Value > chartObjects.Count)
                {
                    throw new McpToolException(McpErrorCodes.ChartNotFound,
                        $"图表索引 {chartIndex.Value} 超出范围（1-{chartObjects.Count}）");
                }

                return (Excel.ChartObject)chartObjects.Item(chartIndex.Value);
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                "需要提供 chart（图表名称）或 index 之一来定位图表");
        }

        private static List<Excel.Worksheet> ChartAllWorksheets(Excel.Workbook workbook)
        {
            var sheets = new List<Excel.Worksheet>();
            var count = workbook.Worksheets.Count;
            for (var i = 1; i <= count; i++)
            {
                sheets.Add((Excel.Worksheet)workbook.Worksheets[i]);
            }

            return sheets;
        }

        private static Excel.Worksheet ChartWorksheetOf(Excel.ChartObject chartObject)
        {
            try
            {
                return chartObject.Parent as Excel.Worksheet;
            }
            catch
            {
                return null;
            }
        }

        private static bool ChartChartHasLegend(Excel.Chart chart)
        {
            try
            {
                return chart.HasLegend;
            }
            catch
            {
                return false;
            }
        }

        private JObject BuildChartInfo(Excel.ChartObject chartObject, Excel.Worksheet worksheet)
        {
            var chart = chartObject.Chart;
            var hasTitle = false;
            string title = null;
            try
            {
                hasTitle = chart.HasTitle;
                if (hasTitle)
                {
                    title = chart.ChartTitle.Text;
                }
            }
            catch
            {
                // Title may not be available for every chart type.
            }

            var hasLegend = false;
            string legendPosition = null;
            try
            {
                hasLegend = chart.HasLegend;
                if (hasLegend)
                {
                    legendPosition = ChartLegendPositionName(chart.Legend.Position);
                }
            }
            catch
            {
                // Legend may be unavailable.
            }

            string type = null;
            try
            {
                type = chart.ChartType.ToString();
            }
            catch
            {
                // Ignore unsupported chart type read.
            }

            double left = 0;
            double top = 0;
            double width = 0;
            double height = 0;
            try
            {
                left = chartObject.Left;
                top = chartObject.Top;
                width = chartObject.Width;
                height = chartObject.Height;
            }
            catch
            {
                // Ignore size read failure.
            }

            return new JObject
            {
                ["name"] = chartObject.Name,
                ["sheet"] = worksheet?.Name,
                ["type"] = type,
                ["left"] = Math.Round(left, 1),
                ["top"] = Math.Round(top, 1),
                ["width"] = Math.Round(width, 1),
                ["height"] = Math.Round(height, 1),
                ["has_title"] = hasTitle,
                ["title"] = title,
                ["has_legend"] = hasLegend,
                ["legend_position"] = legendPosition,
            };
        }

        private static Excel.XlChartType ChartParseType(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return Excel.XlChartType.xlColumnClustered;
            }

            var raw = text.Trim();
            Excel.XlChartType parsed;
            if (Enum.TryParse(raw, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlChartType), parsed))
            {
                return parsed;
            }

            int numeric;
            if (int.TryParse(raw, out numeric) &&
                Enum.IsDefined(typeof(Excel.XlChartType), numeric))
            {
                return (Excel.XlChartType)numeric;
            }

            var key = ChartNormalizeKey(raw);
            if (Enum.TryParse("xl" + key, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlChartType), parsed))
            {
                return parsed;
            }

            switch (key)
            {
                case "column":
                case "clustered":
                case "columnclustered":
                    return Excel.XlChartType.xlColumnClustered;
                case "bar":
                case "barclustered":
                    return Excel.XlChartType.xlBarClustered;
                case "line":
                    return Excel.XlChartType.xlLine;
                case "pie":
                    return Excel.XlChartType.xlPie;
                case "doughnut":
                case "donut":
                    return Excel.XlChartType.xlDoughnut;
                case "area":
                    return Excel.XlChartType.xlArea;
                case "scatter":
                case "xy":
                case "xyscatter":
                    return Excel.XlChartType.xlXYScatter;
                case "radar":
                    return Excel.XlChartType.xlRadar;
            }

            throw new McpToolException(McpErrorCodes.UnsupportedType,
                $"不支持的图表类型：'{text}'。支持 column/bar/line/pie/doughnut/area/scatter/radar，" +
                "或任意 XlChartType 枚举名（如 xlColumnClustered、xlPie）。");
        }

        private static Excel.XlLegendPosition ChartParseLegendPosition(string text)
        {
            var raw = string.IsNullOrWhiteSpace(text) ? "right" : text.Trim();
            Excel.XlLegendPosition parsed;
            if (Enum.TryParse(raw, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlLegendPosition), parsed))
            {
                return parsed;
            }

            if (Enum.TryParse("xlLegendPosition" + raw, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlLegendPosition), parsed))
            {
                return parsed;
            }

            switch (ChartNormalizeKey(raw))
            {
                case "right":
                    return Excel.XlLegendPosition.xlLegendPositionRight;
                case "bottom":
                    return Excel.XlLegendPosition.xlLegendPositionBottom;
                case "top":
                    return Excel.XlLegendPosition.xlLegendPositionTop;
                case "left":
                    return Excel.XlLegendPosition.xlLegendPositionLeft;
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                $"无效的图例位置：'{text}'。支持 right/bottom/top/left。");
        }

        private static string ChartLegendPositionName(Excel.XlLegendPosition position)
        {
            switch (position)
            {
                case Excel.XlLegendPosition.xlLegendPositionRight:
                    return "right";
                case Excel.XlLegendPosition.xlLegendPositionBottom:
                    return "bottom";
                case Excel.XlLegendPosition.xlLegendPositionTop:
                    return "top";
                case Excel.XlLegendPosition.xlLegendPositionLeft:
                    return "left";
                default:
                    return position.ToString();
            }
        }

        private static string ChartNormalizeKey(string text)
        {
            var builder = new System.Text.StringBuilder();
            foreach (var ch in text)
            {
                if (char.IsLetterOrDigit(ch))
                {
                    builder.Append(char.ToLowerInvariant(ch));
                }
            }

            var key = builder.ToString();
            if (key.StartsWith("xl", StringComparison.Ordinal) && key.Length > 2)
            {
                key = key.Substring(2);
            }

            return key;
        }
    }
}
