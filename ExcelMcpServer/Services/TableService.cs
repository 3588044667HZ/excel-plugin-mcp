using System;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject CreateTable(
            string sheet,
            string address,
            string name,
            string style,
            bool hasHeaders,
            bool showTotals,
            bool rowStripes,
            bool columnStripes,
            bool firstColumn,
            bool lastColumn);

        JObject ListTables(string sheet);

        JObject GetTableData(string table, string sheet);

        JObject AddTableRows(string table, int count, JArray data, string sheet);

        JObject DeleteTableRows(string table, int start, int count, string sheet);

        JObject ResizeTable(string table, string newAddress, string sheet);

        JObject SetTableOptions(
            string table,
            string newName,
            string style,
            bool? showTotals,
            bool? rowStripes,
            bool? columnStripes,
            bool? firstColumn,
            bool? lastColumn,
            string sheet);

        JObject DeleteTable(string table, bool keepData, string sheet);
    }

    public sealed partial class ExcelService : IExcelService
    {
        // ------------------------------------------------------------------
        // create_table
        // ------------------------------------------------------------------

        public JObject CreateTable(
            string sheet,
            string address,
            string name,
            string style,
            bool hasHeaders,
            bool showTotals,
            bool rowStripes,
            bool columnStripes,
            bool firstColumn,
            bool lastColumn)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var worksheet = (Excel.Worksheet)range.Worksheet;
                var tableName = string.IsNullOrWhiteSpace(name) ? null : name.Trim();
                if (tableName != null)
                {
                    TableEnsureNameAvailable(workbook, tableName, null);
                }

                Excel.ListObject tableObject = null;
                try
                {
                    tableObject = worksheet.ListObjects.Add(
                        Excel.XlListObjectSourceType.xlSrcRange,
                        range,
                        Type.Missing,
                        hasHeaders ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo,
                        Type.Missing);

                    if (tableName != null)
                    {
                        tableObject.Name = tableName;
                    }

                    if (!string.IsNullOrWhiteSpace(style))
                    {
                        tableObject.TableStyle = style.Trim();
                    }

                    tableObject.ShowTotals = showTotals;
                    tableObject.ShowTableStyleRowStripes = rowStripes;
                    tableObject.ShowTableStyleColumnStripes = columnStripes;
                    tableObject.ShowTableStyleFirstColumn = firstColumn;
                    tableObject.ShowTableStyleLastColumn = lastColumn;
                }
                catch (McpToolException)
                {
                    TableTryUnlist(tableObject);
                    throw;
                }
                catch (Exception ex)
                {
                    TableTryUnlist(tableObject);
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "创建表格失败：" + ex.Message);
                }

                var result = TableBuildSummary(tableObject);
                result["created"] = true;
                return result;
            });
        }

        // ------------------------------------------------------------------
        // list_tables
        // ------------------------------------------------------------------

        public JObject ListTables(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = string.IsNullOrWhiteSpace(sheet)
                    ? GetWorksheet(workbook, null, null)
                    : GetWorksheet(workbook, sheet, null, false);

                var tables = new JArray();
                var listObjects = worksheet.ListObjects;
                for (var i = 1; i <= listObjects.Count; i++)
                {
                    tables.Add(TableBuildSummary(listObjects[i]));
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["count"] = tables.Count,
                    ["tables"] = tables,
                };
            });
        }

        // ------------------------------------------------------------------
        // get_table_data
        // ------------------------------------------------------------------

        public JObject GetTableData(string table, string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);
                var result = TableBuildSummary(tableObject);

                Excel.Range headerRange = null;
                Excel.Range bodyRange = null;
                Excel.Range totalsRange = null;
                try
                {
                    headerRange = tableObject.HeaderRowRange;
                }
                catch
                {
                    // Table may not have a header row.
                }

                try
                {
                    bodyRange = tableObject.DataBodyRange;
                }
                catch
                {
                    // Empty table.
                }

                try
                {
                    totalsRange = tableObject.TotalsRowRange;
                }
                catch
                {
                    // No totals row.
                }

                result["header"] = TableReadRangeValues(headerRange);
                result["data"] = TableReadRangeValues(bodyRange);
                if (totalsRange != null)
                {
                    result["totals"] = TableReadRangeValues(totalsRange);
                }

                return result;
            });
        }

        // ------------------------------------------------------------------
        // add_table_rows
        // ------------------------------------------------------------------

        public JObject AddTableRows(string table, int count, JArray data, string sheet)
        {
            if (count < 1 || count > 1000)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "count 必须在 1-1000 之间");
            }

            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);

                object[,] matrix = null;
                if (data != null && data.Count > 0)
                {
                    matrix = JArrayToMatrix(data);
                    if (matrix.GetLength(0) != count)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"data 行数 {matrix.GetLength(0)} 与 count={count} 不一致");
                    }

                    if (matrix.GetLength(1) != tableObject.ListColumns.Count)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"data 列数 {matrix.GetLength(1)} 与表格列数 {tableObject.ListColumns.Count} 不一致");
                    }
                }

                var existing = tableObject.ListRows.Count;
                try
                {
                    for (var i = 0; i < count; i++)
                    {
                        tableObject.ListRows.Add(Type.Missing);
                    }

                    if (matrix != null)
                    {
                        var body = tableObject.DataBodyRange;
                        if (body == null)
                        {
                            throw new McpToolException(McpErrorCodes.OperationFailed,
                                "追加行后未找到表格数据区域");
                        }

                        dynamic firstNewCell = body.Cells[existing + 1, 1];
                        dynamic target = firstNewCell.Resize[count, matrix.GetLength(1)];
                        target.Value2 = matrix;
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "追加表格行失败：" + ex.Message);
                }

                return new JObject
                {
                    ["name"] = tableObject.Name,
                    ["sheet"] = SheetNameOf(tableObject.Range),
                    ["added"] = count,
                    ["rows"] = tableObject.ListRows.Count,
                };
            });
        }

        // ------------------------------------------------------------------
        // delete_table_rows
        // ------------------------------------------------------------------

        public JObject DeleteTableRows(string table, int start, int count, string sheet)
        {
            if (start < 1)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "start 必须从 1 开始");
            }

            if (count < 1)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "count 必须大于 0");
            }

            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);
                var rowCount = tableObject.ListRows.Count;
                var end = start + count - 1;
                if (rowCount == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "表格没有数据行可删除");
                }

                if (start > rowCount || end > rowCount)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"删除范围 {start}-{end} 超出表格行数（共 {rowCount} 行）");
                }

                try
                {
                    for (var i = end; i >= start; i--)
                    {
                        tableObject.ListRows[i].Delete();
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "删除表格行失败：" + ex.Message);
                }

                return new JObject
                {
                    ["name"] = tableObject.Name,
                    ["sheet"] = SheetNameOf(tableObject.Range),
                    ["deleted"] = count,
                    ["rows"] = tableObject.ListRows.Count,
                };
            });
        }

        // ------------------------------------------------------------------
        // resize_table
        // ------------------------------------------------------------------

        public JObject ResizeTable(string table, string newAddress, string sheet)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);
                var tableSheet = SheetNameOf(tableObject.Range);
                var rangeSheet = sheet;
                if (string.IsNullOrWhiteSpace(rangeSheet) && newAddress.IndexOf('!') < 0)
                {
                    rangeSheet = tableSheet;
                }

                var newRange = ResolveRange(workbook, rangeSheet, null, newAddress, false);
                if (!string.Equals(SheetNameOf(newRange), tableSheet, StringComparison.OrdinalIgnoreCase))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "新区域必须与表格位于同一工作表");
                }

                var expectedColumns = tableObject.ListColumns.Count;
                if (newRange.Columns.Count != expectedColumns)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"新区域列数 {newRange.Columns.Count} 与表格列数 {expectedColumns} 不一致");
                }

                try
                {
                    tableObject.Resize(newRange);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "调整表格区域失败：" + ex.Message);
                }

                return TableBuildSummary(tableObject);
            });
        }

        // ------------------------------------------------------------------
        // set_table_options
        // ------------------------------------------------------------------

        public JObject SetTableOptions(
            string table,
            string newName,
            string style,
            bool? showTotals,
            bool? rowStripes,
            bool? columnStripes,
            bool? firstColumn,
            bool? lastColumn,
            string sheet)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);

                try
                {
                    if (!string.IsNullOrWhiteSpace(newName) &&
                        !string.Equals(tableObject.Name, newName.Trim(), StringComparison.OrdinalIgnoreCase))
                    {
                        TableEnsureNameAvailable(workbook, newName.Trim(), tableObject);
                        tableObject.Name = newName.Trim();
                    }

                    if (!string.IsNullOrWhiteSpace(style))
                    {
                        tableObject.TableStyle = style.Trim();
                    }

                    if (showTotals.HasValue)
                    {
                        tableObject.ShowTotals = showTotals.Value;
                    }

                    if (rowStripes.HasValue)
                    {
                        tableObject.ShowTableStyleRowStripes = rowStripes.Value;
                    }

                    if (columnStripes.HasValue)
                    {
                        tableObject.ShowTableStyleColumnStripes = columnStripes.Value;
                    }

                    if (firstColumn.HasValue)
                    {
                        tableObject.ShowTableStyleFirstColumn = firstColumn.Value;
                    }

                    if (lastColumn.HasValue)
                    {
                        tableObject.ShowTableStyleLastColumn = lastColumn.Value;
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置表格选项失败：" + ex.Message);
                }

                return TableBuildSummary(tableObject);
            });
        }

        // ------------------------------------------------------------------
        // delete_table
        // ------------------------------------------------------------------

        public JObject DeleteTable(string table, bool keepData, string sheet)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var tableObject = TableFindOrThrow(workbook, sheet, table);
                var tableName = tableObject.Name;
                var tableSheet = SheetNameOf(tableObject.Range);

                try
                {
                    if (keepData)
                    {
                        tableObject.Unlist();
                    }
                    else
                    {
                        tableObject.Delete();
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "删除表格失败：" + ex.Message);
                }

                return new JObject
                {
                    ["deleted"] = true,
                    ["keep_data"] = keepData,
                    ["name"] = tableName,
                    ["sheet"] = tableSheet,
                };
            });
        }

        // ------------------------------------------------------------------
        // table helpers
        // ------------------------------------------------------------------

        private Excel.ListObject TableFindOrThrow(Excel.Workbook workbook, string sheetName, string tableName)
        {
            if (string.IsNullOrWhiteSpace(tableName))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "table 不能为空");
            }

            var needle = tableName.Trim();
            if (!string.IsNullOrWhiteSpace(sheetName))
            {
                var worksheet = GetWorksheet(workbook, sheetName, null, false);
                var found = TableFindOnWorksheet(worksheet, needle);
                if (found != null)
                {
                    return found;
                }
            }
            else
            {
                var sheets = workbook.Worksheets;
                for (var i = 1; i <= sheets.Count; i++)
                {
                    var worksheet = (Excel.Worksheet)sheets[i];
                    var found = TableFindOnWorksheet(worksheet, needle);
                    if (found != null)
                    {
                        return found;
                    }
                }
            }

            throw new McpToolException(McpErrorCodes.TableNotFound,
                $"未找到表格：{needle}。可调用 list_tables 查看工作簿中的表格。");
        }

        private static Excel.ListObject TableFindOnWorksheet(Excel.Worksheet worksheet, string name)
        {
            var listObjects = worksheet.ListObjects;
            for (var i = 1; i <= listObjects.Count; i++)
            {
                var table = listObjects[i];
                if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    return table;
                }
            }

            return null;
        }

        private static void TableEnsureNameAvailable(
            Excel.Workbook workbook,
            string name,
            Excel.ListObject exceptTable)
        {
            var planned = name == null ? string.Empty : name.Trim();
            if (planned.Length == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "表格名称不能为空");
            }

            var exceptName = exceptTable == null ? null : exceptTable.Name;
            var sheets = workbook.Worksheets;
            for (var i = 1; i <= sheets.Count; i++)
            {
                var worksheet = (Excel.Worksheet)sheets[i];
                var listObjects = worksheet.ListObjects;
                for (var j = 1; j <= listObjects.Count; j++)
                {
                    var existing = listObjects[j];
                    if (!string.Equals(existing.Name, planned, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (exceptName != null &&
                        string.Equals(existing.Name, exceptName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"表格名称已存在：{planned}");
                }
            }
        }

        private JObject TableBuildSummary(Excel.ListObject table)
        {
            return new JObject
            {
                ["name"] = table.Name,
                ["sheet"] = SheetNameOf(table.Range),
                ["range"] = RangeAddress(table.Range),
                ["rows"] = table.ListRows.Count,
                ["columns"] = table.ListColumns.Count,
                ["style"] = SafeValue(() => table.TableStyle),
                ["show_totals"] = table.ShowTotals,
                ["row_stripes"] = SafeValue(() => table.ShowTableStyleRowStripes),
                ["column_stripes"] = SafeValue(() => table.ShowTableStyleColumnStripes),
                ["first_column"] = SafeValue(() => table.ShowTableStyleFirstColumn),
                ["last_column"] = SafeValue(() => table.ShowTableStyleLastColumn),
                ["has_headers"] = SafeValue(() => table.ShowHeaders),
            };
        }

        private JToken TableReadRangeValues(Excel.Range range)
        {
            if (range == null)
            {
                return new JArray();
            }

            try
            {
                return MatrixToJArray(ReadMatrix(range));
            }
            catch
            {
                return new JArray();
            }
        }

        private static void TableTryUnlist(Excel.ListObject table)
        {
            if (table == null)
            {
                return;
            }

            try
            {
                table.Unlist();
            }
            catch
            {
                // Best effort cleanup.
            }
        }
    }
}
