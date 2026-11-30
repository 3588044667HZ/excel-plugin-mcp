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
        JObject CreatePivotTable(
            string sheet,
            string sourceAddress,
            string destinationAddress,
            string name,
            List<string> rows,
            List<string> columns,
            JArray values,
            List<string> filters);

        JObject ListPivotTables(string sheet);

        JObject UpdatePivotTable(
            string name,
            string sheet,
            List<string> rows,
            List<string> columns,
            JArray values,
            List<string> filters,
            bool refresh);

        JObject DeletePivotTable(string name, string sheet);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject CreatePivotTable(
            string sheet,
            string sourceAddress,
            string destinationAddress,
            string name,
            List<string> rows,
            List<string> columns,
            JArray values,
            List<string> filters)
        {
            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var sourceRange = ResolveRange(workbook,
                        sourceAddress != null && sourceAddress.IndexOf('!') >= 0 ? null : sheet,
                        null, sourceAddress, false);
                    var destinationRange = ResolveRange(workbook,
                        destinationAddress != null && destinationAddress.IndexOf('!') >= 0 ? null : sheet,
                        null, destinationAddress, false);

                    var tableName = string.IsNullOrWhiteSpace(name)
                        ? "Pivot_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")
                        : name.Trim();
                    var specs = PivotParseValueSpecs(values);

                    var pivotCaches = workbook.PivotCaches();
                    var cache = pivotCaches.Create(
                        Excel.XlPivotTableSourceType.xlDatabase, sourceRange, Type.Missing);
                    var pivotTable = cache.CreatePivotTable(
                        destinationRange, tableName, Type.Missing, Type.Missing);

                    PivotApplyLayout(pivotTable, rows, columns, specs, filters);

                    try
                    {
                        pivotTable.RefreshTable();
                    }
                    catch (Exception ex)
                    {
                        Logger?.Warn($"刷新透视表失败：{ex.Message}");
                    }

                    return BuildPivotInfo(pivotTable, destinationRange.Worksheet, rows, columns, specs, filters);
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "创建透视表失败：" + ex.Message);
                }
            });
        }

        public JObject ListPivotTables(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tables = new JArray();
                var sheets = new List<Excel.Worksheet>();
                if (!string.IsNullOrWhiteSpace(sheet))
                {
                    sheets.Add(GetWorksheet(workbook, sheet, null));
                }
                else
                {
                    var count = workbook.Worksheets.Count;
                    for (var i = 1; i <= count; i++)
                    {
                        sheets.Add((Excel.Worksheet)workbook.Worksheets[i]);
                    }
                }

                foreach (var worksheet in sheets)
                {
                    var pivotTables = (Excel.PivotTables)worksheet.PivotTables(Type.Missing);
                    var count = pivotTables.Count;
                    for (var i = 1; i <= count; i++)
                    {
                        try
                        {
                            var pivotTable = pivotTables.Item(i);
                            tables.Add(BuildPivotInfo(pivotTable, worksheet, null, null, null, null));
                        }
                        catch (Exception ex)
                        {
                            Logger?.Warn($"读取工作表 {worksheet.Name} 的透视表失败：{ex.Message}");
                        }

                        if (tables.Count >= 1000)
                        {
                            break;
                        }
                    }

                    if (tables.Count >= 1000)
                    {
                        break;
                    }
                }

                return new JObject
                {
                    ["count"] = tables.Count,
                    ["pivot_tables"] = tables,
                };
            });
        }

        public JObject UpdatePivotTable(
            string name,
            string sheet,
            List<string> rows,
            List<string> columns,
            JArray values,
            List<string> filters,
            bool refresh)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：name");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? null
                        : GetWorksheet(workbook, sheet, null);
                    var pivotTable = FindPivotTable(workbook, worksheet, name);
                    var specs = PivotParseValueSpecs(values);

                    var layoutProvided = rows != null || columns != null || values != null || filters != null;
                    if (layoutProvided)
                    {
                        var existingFields = (Excel.PivotFields)pivotTable.PivotFields(Type.Missing);
                        var fieldCount = existingFields.Count;
                        for (var i = fieldCount; i >= 1; i--)
                        {
                            try
                            {
                                var field = (Excel.PivotField)existingFields.Item(i);
                                field.Orientation = Excel.XlPivotFieldOrientation.xlHidden;
                            }
                            catch (Exception ex)
                            {
                                Logger?.Warn($"清除透视字段布局失败：{ex.Message}");
                            }
                        }

                        PivotApplyLayout(pivotTable, rows, columns, specs, filters);
                    }

                    if (refresh)
                    {
                        pivotTable.RefreshTable();
                    }

                    var parent = PivotWorksheetOf(pivotTable) ?? worksheet;
                    return BuildPivotInfo(pivotTable, parent, rows, columns, specs, filters);
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "更新透视表失败：" + ex.Message);
                }
            });
        }

        public JObject DeletePivotTable(string name, string sheet)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：name");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? null
                        : GetWorksheet(workbook, sheet, null);
                    var pivotTable = FindPivotTable(workbook, worksheet, name);
                    var actualName = pivotTable.Name;
                    var parent = PivotWorksheetOf(pivotTable) ?? worksheet;

                    pivotTable.TableRange2.Clear();

                    try
                    {
                        dynamic parentDyn = pivotTable.Parent;
                        parentDyn.PivotTables(actualName).TableRange2.Clear();
                    }
                    catch
                    {
                        // The first clear usually removes the table; ignore this fallback.
                    }

                    return new JObject
                    {
                        ["deleted"] = true,
                        ["name"] = actualName,
                        ["sheet"] = parent?.Name,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除透视表失败：" + ex.Message);
                }
            });
        }

        private Excel.PivotTable FindPivotTable(
            Excel.Workbook workbook,
            Excel.Worksheet worksheet,
            string name)
        {
            var needle = name.Trim();
            if (worksheet != null)
            {
                var found = PivotLookupOnSheet(worksheet, needle);
                if (found != null)
                {
                    return found;
                }
            }
            else
            {
                var count = workbook.Worksheets.Count;
                for (var i = 1; i <= count; i++)
                {
                    var sheet = (Excel.Worksheet)workbook.Worksheets[i];
                    var found = PivotLookupOnSheet(sheet, needle);
                    if (found != null)
                    {
                        return found;
                    }
                }
            }

            throw new McpToolException(McpErrorCodes.PivotNotFound,
                $"未找到透视表：{needle}。可调用 list_pivot_tables 查看现有透视表。");
        }

        private static Excel.PivotTable PivotLookupOnSheet(Excel.Worksheet worksheet, string name)
        {
            var pivotTables = (Excel.PivotTables)worksheet.PivotTables(Type.Missing);
            var count = pivotTables.Count;
            for (var i = 1; i <= count; i++)
            {
                var pivotTable = pivotTables.Item(i);
                if (string.Equals(pivotTable.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    return pivotTable;
                }
            }

            return null;
        }

        private static Excel.Worksheet PivotWorksheetOf(Excel.PivotTable pivotTable)
        {
            try
            {
                return pivotTable.Parent as Excel.Worksheet;
            }
            catch
            {
                return null;
            }
        }

        private static void PivotApplyLayout(
            Excel.PivotTable pivotTable,
            List<string> rows,
            List<string> columns,
            List<PivotValueSpec> values,
            List<string> filters)
        {
            var position = 0;
            if (rows != null)
            {
                foreach (var fieldName in rows)
                {
                    var field = PivotFieldOrThrow(pivotTable, fieldName);
                    field.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
                    position++;
                    try
                    {
                        field.Position = position;
                    }
                    catch
                    {
                        // Position is best-effort; Excel may reorder fields itself.
                    }
                }
            }

            position = 0;
            if (columns != null)
            {
                foreach (var fieldName in columns)
                {
                    var field = PivotFieldOrThrow(pivotTable, fieldName);
                    field.Orientation = Excel.XlPivotFieldOrientation.xlColumnField;
                    position++;
                    try
                    {
                        field.Position = position;
                    }
                    catch
                    {
                        // Best-effort.
                    }
                }
            }

            position = 0;
            if (filters != null)
            {
                foreach (var fieldName in filters)
                {
                    var field = PivotFieldOrThrow(pivotTable, fieldName);
                    field.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
                    position++;
                    try
                    {
                        field.Position = position;
                    }
                    catch
                    {
                        // Best-effort.
                    }
                }
            }

            if (values != null)
            {
                foreach (var spec in values)
                {
                    var field = PivotFieldOrThrow(pivotTable, spec.Field);
                    Excel.PivotField dataField;
                    try
                    {
                        dataField = pivotTable.AddDataField(field, spec.Caption, spec.Function);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"添加值字段 '{spec.Field}' 失败：{ex.Message}");
                    }

                    if (!string.IsNullOrWhiteSpace(spec.NumberFormat))
                    {
                        dataField.NumberFormat = spec.NumberFormat;
                    }
                }
            }
        }

        private static Excel.PivotField PivotFieldOrThrow(Excel.PivotTable pivotTable, string fieldName)
        {
            try
            {
                var field = pivotTable.PivotFields(fieldName) as Excel.PivotField;
                if (field == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"透视表中不存在字段：{fieldName}");
                }

                return field;
            }
            catch (McpToolException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"无法定位透视字段 '{fieldName}'：{ex.Message}");
            }
        }

        private static List<PivotValueSpec> PivotParseValueSpecs(JArray values)
        {
            if (values == null)
            {
                return null;
            }

            var result = new List<PivotValueSpec>();
            foreach (var token in values)
            {
                string field = null;
                var function = "sum";
                string numberFormat = null;

                if (token.Type == JTokenType.String)
                {
                    field = token.Value<string>().Trim();
                }
                else if (token is JObject obj)
                {
                    var fieldToken = obj["field"];
                    if (fieldToken == null || fieldToken.Type != JTokenType.String)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "values 的对象元素必须包含字符串字段 field");
                    }

                    field = fieldToken.Value<string>().Trim();

                    var functionToken = obj["function"];
                    if (functionToken != null && functionToken.Type != JTokenType.Null)
                    {
                        if (functionToken.Type != JTokenType.String)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "values 的 function 必须是字符串");
                        }

                        function = functionToken.Value<string>().Trim().ToLowerInvariant();
                    }

                    var formatToken = obj["number_format"];
                    if (formatToken != null && formatToken.Type != JTokenType.Null)
                    {
                        if (formatToken.Type != JTokenType.String)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "values 的 number_format 必须是字符串");
                        }

                        numberFormat = formatToken.Value<string>();
                    }
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "values 的元素必须是字段名字符串，或 {field,function,number_format} 对象");
                }

                if (string.IsNullOrWhiteSpace(field))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "values 中的字段名不能为空");
                }

                if (function == "avg")
                {
                    function = "average";
                }

                result.Add(new PivotValueSpec
                {
                    Field = field,
                    FunctionName = function,
                    Function = PivotParseFunction(function),
                    Caption = PivotDefaultCaption(function, field),
                    NumberFormat = numberFormat,
                });
            }

            return result;
        }

        private static Excel.XlConsolidationFunction PivotParseFunction(string text)
        {
            var key = string.IsNullOrWhiteSpace(text) ? "sum" : text.Trim().ToLowerInvariant();
            switch (key)
            {
                case "sum":
                    return Excel.XlConsolidationFunction.xlSum;
                case "count":
                    return Excel.XlConsolidationFunction.xlCount;
                case "average":
                case "avg":
                    return Excel.XlConsolidationFunction.xlAverage;
                case "max":
                    return Excel.XlConsolidationFunction.xlMax;
                case "min":
                    return Excel.XlConsolidationFunction.xlMin;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"不支持的聚合函数：'{text}'（支持 sum/count/average/max/min）");
            }
        }

        private static string PivotDefaultCaption(string function, string field)
        {
            switch (function)
            {
                case "count":
                    return "计数项:" + field;
                case "average":
                    return "平均值项:" + field;
                case "max":
                    return "最大值项:" + field;
                case "min":
                    return "最小值项:" + field;
                default:
                    return "求和项:" + field;
            }
        }

        private JObject BuildPivotInfo(
            Excel.PivotTable pivotTable,
            Excel.Worksheet worksheet,
            List<string> rows,
            List<string> columns,
            List<PivotValueSpec> values,
            List<string> filters)
        {
            var tableRange = PivotSafeAddress(() => pivotTable.TableRange2);
            var info = new JObject
            {
                ["name"] = pivotTable.Name,
                ["sheet"] = worksheet?.Name,
                ["range"] = tableRange,
                ["table_range"] = tableRange,
                ["row_range"] = PivotSafeAddress(() => pivotTable.RowRange),
                ["column_range"] = PivotSafeAddress(() => pivotTable.ColumnRange),
                ["data_range"] = PivotSafeAddress(() => pivotTable.DataBodyRange),
            };

            if (rows != null)
            {
                info["rows"] = new JArray(rows);
            }

            if (columns != null)
            {
                info["columns"] = new JArray(columns);
            }

            if (filters != null)
            {
                info["filters"] = new JArray(filters);
            }

            if (values != null)
            {
                info["values"] = PivotSpecsToJArray(values);
            }

            return info;
        }

        private JToken PivotSafeAddress(Func<Excel.Range> getter)
        {
            try
            {
                var range = getter();
                return range == null ? JValue.CreateNull() : new JValue(RangeAddress(range));
            }
            catch
            {
                return JValue.CreateNull();
            }
        }

        private static JArray PivotSpecsToJArray(List<PivotValueSpec> specs)
        {
            var array = new JArray();
            foreach (var spec in specs)
            {
                array.Add(new JObject
                {
                    ["field"] = spec.Field,
                    ["function"] = spec.FunctionName,
                    ["number_format"] = spec.NumberFormat,
                });
            }

            return array;
        }

        private sealed class PivotValueSpec
        {
            public string Field { get; set; }

            public string FunctionName { get; set; }

            public Excel.XlConsolidationFunction Function { get; set; }

            public string Caption { get; set; }

            public string NumberFormat { get; set; }
        }
    }
}
