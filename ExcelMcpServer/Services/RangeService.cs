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
        JObject GetRangeValues(string sheet, string address, bool includeFormulas, bool includeText, bool includeNumberFormats, int maxCells);

        JObject GetRangeInfo(string sheet, string address, bool includePreview);

        JObject SetRangeValues(string sheet, string address, JArray values, string mode, string numberFormat);

        JObject SetRangeFormulas(string sheet, string address, JArray values, string numberFormat);

        JObject ClearRange(string sheet, string address, string mode);

        JObject CopyRange(string sourceSheet, string sourceAddress, string destinationSheet, string destinationAddress, string mode);

        JObject InsertCells(string sheet, string address, string mode, string shift, int count);

        JObject DeleteCells(string sheet, string address, string mode, string shift, int count);

        JObject MergeCells(string sheet, string address, bool across, bool center);

        JObject UnmergeCells(string sheet, string address);

        JObject FindInRange(string sheet, string address, string find, string lookIn, bool matchCase, bool matchWhole, int maxResults);

        JObject ReplaceInRange(string sheet, string address, string find, string replace, bool matchCase, bool matchWhole, bool replaceAll);

        JObject CreateNamedRange(string name, string refersTo, string sheet);

        JObject ListNamedRanges(string workbook, int? workbookIndex);

        JObject DeleteNamedRange(string name);

        JObject GetUsedRange(string sheet, bool includeValues);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject GetRangeValues(
            string sheet,
            string address,
            bool includeFormulas,
            bool includeText,
            bool includeNumberFormats,
            int maxCells)
        {
            return Invoke(() =>
            {
                if (maxCells < 1 || maxCells > 50000)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "max_cells 必须在 1-50000 之间");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                var cellCount = Convert.ToInt32(range.Cells.Count);
                if (cellCount > maxCells)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"区域包含 {cellCount} 个单元格，超过 max_cells={maxCells}。请拆分区域或提高 max_cells（上限 50000）。");
                }

                var rows = Convert.ToInt32(range.Rows.Count);
                var columns = Convert.ToInt32(range.Columns.Count);
                var result = new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["rows"] = rows,
                    ["columns"] = columns,
                    ["cells"] = cellCount,
                    ["values"] = MatrixToJArray(ReadMatrix(range)),
                };

                if (includeFormulas)
                {
                    result["formulas"] = MatrixToJArray(ReadFormulaMatrix(range));
                }

                if (includeText)
                {
                    result["text"] = MatrixToJArray(ReadTextMatrix(range));
                }

                if (includeNumberFormats)
                {
                    var formats = new JArray();
                    dynamic cells = range.Cells;
                    for (var r = 1; r <= rows; r++)
                    {
                        var formatRow = new JArray();
                        for (var c = 1; c <= columns; c++)
                        {
                            string format = null;
                            try
                            {
                                dynamic cell = cells[r, c];
                                format = Convert.ToString((object)cell.NumberFormat);
                            }
                            catch
                            {
                                format = null;
                            }

                            formatRow.Add(format == null ? JValue.CreateNull() : new JValue(format));
                        }

                        formats.Add(formatRow);
                    }

                    result["number_formats"] = formats;
                }

                return result;
            });
        }

        public JObject GetRangeInfo(string sheet, string address, bool includePreview)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                var info = BuildRangeInfo(range, includePreview);

                if (Convert.ToBoolean(range.MergeCells ?? false))
                {
                    info["merge_area"] = RangeAddress(range.MergeArea);
                }

                info["areas"] = range.Areas.Count;
                return info;
            });
        }

        public JObject SetRangeValues(string sheet, string address, JArray values, string mode, string numberFormat)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var matrix = JArrayToMatrix(values);
                var target = ResolveWriteTarget(range, matrix.GetLength(0), matrix.GetLength(1));
                var normalizedMode = string.Equals(mode, "formulas", StringComparison.OrdinalIgnoreCase)
                    ? "formulas"
                    : "values";

                try
                {
                    if (normalizedMode == "formulas")
                    {
                        target.Formula = matrix;
                    }
                    else
                    {
                        target.Value2 = matrix;
                    }

                    if (!string.IsNullOrWhiteSpace(numberFormat))
                    {
                        target.NumberFormat = numberFormat;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "写入区域失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(target),
                    ["address"] = RangeAddress(target),
                    ["rows"] = matrix.GetLength(0),
                    ["columns"] = matrix.GetLength(1),
                    ["written"] = true,
                    ["mode"] = normalizedMode,
                };
            });
        }

        public JObject SetRangeFormulas(string sheet, string address, JArray values, string numberFormat)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var matrix = JArrayToMatrix(values);
                var target = ResolveWriteTarget(range, matrix.GetLength(0), matrix.GetLength(1));

                try
                {
                    target.Formula = matrix;
                    if (!string.IsNullOrWhiteSpace(numberFormat))
                    {
                        target.NumberFormat = numberFormat;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "写入公式失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(target),
                    ["address"] = RangeAddress(target),
                    ["rows"] = matrix.GetLength(0),
                    ["columns"] = matrix.GetLength(1),
                    ["written"] = true,
                    ["mode"] = "formulas",
                };
            });
        }

        public JObject ClearRange(string sheet, string address, string mode)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var normalizedMode = string.IsNullOrWhiteSpace(mode) ? "all" : mode.Trim().ToLowerInvariant();

                try
                {
                    switch (normalizedMode)
                    {
                        case "contents":
                            range.ClearContents();
                            break;
                        case "formats":
                            range.ClearFormats();
                            break;
                        case "comments":
                            range.ClearComments();
                            break;
                        default:
                            range.Clear();
                            normalizedMode = "all";
                            break;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "清除区域失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["rows"] = range.Rows.Count,
                    ["columns"] = range.Columns.Count,
                    ["cleared"] = true,
                    ["mode"] = normalizedMode,
                };
            });
        }

        public JObject CopyRange(
            string sourceSheet,
            string sourceAddress,
            string destinationSheet,
            string destinationAddress,
            string mode)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var source = ResolveRange(workbook, sourceSheet, null, sourceAddress, false);
                var destination = ResolveRange(workbook, destinationSheet, null, destinationAddress, false);
                var normalizedMode = string.IsNullOrWhiteSpace(mode) ? "all" : mode.Trim().ToLowerInvariant();
                dynamic app = _app;

                try
                {
                    switch (normalizedMode)
                    {
                        case "values":
                        {
                            var matrix = ReadMatrix(source);
                            var target = ResolveWriteTarget(destination, matrix.GetLength(0), matrix.GetLength(1));
                            target.Value2 = matrix;
                            destination = target;
                            break;
                        }

                        case "formulas":
                        {
                            var matrix = ReadFormulaMatrix(source);
                            var target = ResolveWriteTarget(destination, matrix.GetLength(0), matrix.GetLength(1));
                            target.Formula = matrix;
                            destination = target;
                            break;
                        }

                        case "formats":
                        {
                            var target = ResolveWriteTarget(destination, source.Rows.Count, source.Columns.Count);
                            dynamic sourceRange = source;
                            dynamic targetRange = target;
                            sourceRange.Copy(Type.Missing);
                            targetRange.PasteSpecial(
                                Excel.XlPasteType.xlPasteFormats,
                                Excel.XlPasteSpecialOperation.xlPasteSpecialOperationNone,
                                false,
                                false);
                            destination = target;
                            break;
                        }

                        default:
                        {
                            dynamic sourceRange = source;
                            sourceRange.Copy(destination);
                            normalizedMode = "all";
                            break;
                        }
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "复制区域失败：" + ex.Message);
                }
                finally
                {
                    try
                    {
                        app.CutCopyMode = false;
                    }
                    catch
                    {
                        // Ignore clipboard reset failures.
                    }
                }

                return new JObject
                {
                    ["source_sheet"] = SheetNameOf(source),
                    ["source_address"] = RangeAddress(source),
                    ["destination_sheet"] = SheetNameOf(destination),
                    ["destination_address"] = RangeAddress(destination),
                    ["mode"] = normalizedMode,
                    ["copied"] = true,
                };
            });
        }

        public JObject InsertCells(string sheet, string address, string mode, string shift, int count)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var normalizedMode = string.IsNullOrWhiteSpace(mode) ? "cells" : mode.Trim().ToLowerInvariant();
                var shiftRight = string.Equals(shift, "right", StringComparison.OrdinalIgnoreCase);
                var safeCount = Math.Max(1, Math.Min(count, 10000));
                var shiftDirection = shiftRight
                    ? Excel.XlInsertShiftDirection.xlShiftToRight
                    : Excel.XlInsertShiftDirection.xlShiftDown;

                try
                {
                    if (normalizedMode == "rows")
                    {
                        for (var i = 0; i < safeCount; i++)
                        {
                            range.EntireRow.Insert(shiftDirection, Type.Missing);
                        }
                    }
                    else if (normalizedMode == "columns")
                    {
                        for (var i = 0; i < safeCount; i++)
                        {
                            range.EntireColumn.Insert(shiftDirection, Type.Missing);
                        }
                    }
                    else
                    {
                        range.Insert(shiftDirection, Type.Missing);
                        normalizedMode = "cells";
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "插入单元格失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["mode"] = normalizedMode,
                    ["shift"] = shiftRight ? "right" : "down",
                    ["count"] = safeCount,
                    ["inserted"] = true,
                };
            });
        }

        public JObject DeleteCells(string sheet, string address, string mode, string shift, int count)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var normalizedMode = string.IsNullOrWhiteSpace(mode) ? "cells" : mode.Trim().ToLowerInvariant();
                var shiftRight = string.Equals(shift, "right", StringComparison.OrdinalIgnoreCase);
                var safeCount = Math.Max(1, Math.Min(count, 10000));
                var shiftDirection = shiftRight
                    ? Excel.XlDeleteShiftDirection.xlShiftToLeft
                    : Excel.XlDeleteShiftDirection.xlShiftUp;

                try
                {
                    if (normalizedMode == "rows")
                    {
                        for (var i = 0; i < safeCount; i++)
                        {
                            range.EntireRow.Delete(shiftDirection);
                        }
                    }
                    else if (normalizedMode == "columns")
                    {
                        for (var i = 0; i < safeCount; i++)
                        {
                            range.EntireColumn.Delete(shiftDirection);
                        }
                    }
                    else
                    {
                        range.Delete(shiftDirection);
                        normalizedMode = "cells";
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除单元格失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["mode"] = normalizedMode,
                    ["shift"] = shiftRight ? "right" : "down",
                    ["count"] = safeCount,
                    ["deleted"] = true,
                };
            });
        }

        public JObject MergeCells(string sheet, string address, bool across, bool center)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);

                try
                {
                    dynamic dynRange = range;
                    dynRange.Merge(across);
                    if (center)
                    {
                        range.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                        range.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "合并单元格失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["merged"] = true,
                    ["across"] = across,
                    ["center"] = center,
                };
            });
        }

        public JObject UnmergeCells(string sheet, string address)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);

                try
                {
                    range.UnMerge();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "取消合并失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["unmerged"] = true,
                };
            });
        }

        public JObject FindInRange(
            string sheet,
            string address,
            string find,
            string lookIn,
            bool matchCase,
            bool matchWhole,
            int maxResults)
        {
            return Invoke(() =>
            {
                if (string.IsNullOrEmpty(find))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "find 不能为空");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var lookInValue = string.Equals(lookIn, "formulas", StringComparison.OrdinalIgnoreCase)
                    ? Excel.XlFindLookIn.xlFormulas
                    : Excel.XlFindLookIn.xlValues;
                var lookAtValue = matchWhole ? Excel.XlLookAt.xlWhole : Excel.XlLookAt.xlPart;
                var limit = Math.Max(1, Math.Min(maxResults, 500));
                var matches = new JArray();
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                try
                {
                    var current = range.Find(
                        find,
                        Type.Missing,
                        lookInValue,
                        lookAtValue,
                        Excel.XlSearchOrder.xlByRows,
                        Excel.XlSearchDirection.xlNext,
                        matchCase,
                        Type.Missing,
                        Type.Missing);

                    while (current != null)
                    {
                        var currentAddress = RangeAddress(current);
                        if (string.IsNullOrEmpty(currentAddress) || !seen.Add(currentAddress))
                        {
                            break;
                        }

                        matches.Add(new JObject
                        {
                            ["address"] = currentAddress,
                            ["sheet"] = SheetNameOf(current),
                            ["row"] = current.Row,
                            ["column"] = current.Column,
                            ["value"] = SafeValue(() => current.Value2),
                            ["text"] = SafeValue(() => current.Text),
                            ["formula"] = SafeValue(() => current.Formula),
                        });

                        if (matches.Count >= limit)
                        {
                            break;
                        }

                        current = range.FindNext(current);
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "查找失败：" + ex.Message);
                }

                return new JObject
                {
                    ["count"] = matches.Count,
                    ["matches"] = matches,
                };
            });
        }

        public JObject ReplaceInRange(
            string sheet,
            string address,
            string find,
            string replace,
            bool matchCase,
            bool matchWhole,
            bool replaceAll)
        {
            return WithSuspended(() =>
            {
                if (string.IsNullOrEmpty(find))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "find 不能为空");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var lookAtValue = matchWhole ? Excel.XlLookAt.xlWhole : Excel.XlLookAt.xlPart;
                var replaced = false;

                try
                {
                    if (replaceAll)
                    {
                        replaced = Convert.ToBoolean(range.Replace(
                            find,
                            replace ?? string.Empty,
                            lookAtValue,
                            Excel.XlSearchOrder.xlByRows,
                            matchCase,
                            Type.Missing,
                            Type.Missing,
                            Type.Missing));
                    }
                    else
                    {
                        var current = range.Find(
                            find,
                            Type.Missing,
                            Excel.XlFindLookIn.xlValues,
                            lookAtValue,
                            Excel.XlSearchOrder.xlByRows,
                            Excel.XlSearchDirection.xlNext,
                            matchCase,
                            Type.Missing,
                            Type.Missing);

                        if (current != null)
                        {
                            replaced = true;
                            if (matchWhole)
                            {
                                current.Value2 = replace ?? string.Empty;
                            }
                            else
                            {
                                var text = Convert.ToString(current.Value2) ?? string.Empty;
                                var comparison = matchCase
                                    ? StringComparison.Ordinal
                                    : StringComparison.OrdinalIgnoreCase;
                                var index = text.IndexOf(find, comparison);
                                if (index >= 0)
                                {
                                    current.Value2 = text.Substring(0, index) +
                                                     (replace ?? string.Empty) +
                                                     text.Substring(index + find.Length);
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "查找替换失败：" + ex.Message);
                }

                return new JObject
                {
                    ["replaced"] = replaced,
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                };
            });
        }

        public JObject CreateNamedRange(string name, string refersTo, string sheet)
        {
            return WithSuspended(() =>
            {
                var trimmedName = (name ?? string.Empty).Trim();
                if (!IsValidDefinedName(trimmedName))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"无效的名称 '{name}'：必须以字母或下划线开头，只能包含字母、数字、下划线或点，且不能包含空格。");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var reference = BuildNamedRangeReference(refersTo, sheet);
                string address = null;

                try
                {
                    dynamic names = workbook.Names;
                    dynamic added = names.Add(trimmedName, reference);
                    try
                    {
                        address = RangeAddress((Excel.Range)added.RefersToRange);
                    }
                    catch
                    {
                        address = null;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "创建名称失败：" + ex.Message);
                }

                return new JObject
                {
                    ["name"] = trimmedName,
                    ["refers_to"] = reference,
                    ["address"] = address,
                };
            });
        }

        public JObject ListNamedRanges(string workbook, int? workbookIndex)
        {
            return Invoke(() =>
            {
                var targetWorkbook = GetWorkbook(workbook, workbookIndex);
                var namesArray = new JArray();

                try
                {
                    dynamic names = targetWorkbook.Names;
                    var count = Convert.ToInt32(names.Count);
                    for (var i = 1; i <= count; i++)
                    {
                        dynamic name = names.Item(i);
                        var item = new JObject
                        {
                            ["name"] = SafeValue(() => name.Name),
                            ["refers_to"] = SafeValue(() => name.RefersTo),
                            ["address"] = null,
                            ["visible"] = null,
                        };

                        try
                        {
                            item["address"] = RangeAddress((Excel.Range)name.RefersToRange);
                        }
                        catch
                        {
                            item["address"] = null;
                        }

                        try
                        {
                            item["visible"] = Convert.ToBoolean((object)name.Visible);
                        }
                        catch
                        {
                            item["visible"] = null;
                        }

                        namesArray.Add(item);
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "读取名称列表失败：" + ex.Message);
                }

                return new JObject
                {
                    ["count"] = namesArray.Count,
                    ["names"] = namesArray,
                };
            });
        }

        public JObject DeleteNamedRange(string name)
        {
            return WithSuspended(() =>
            {
                var trimmedName = (name ?? string.Empty).Trim();
                if (trimmedName.Length == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "name 不能为空");
                }

                var workbook = GetActiveWorkbookOrThrow();
                try
                {
                    dynamic names = workbook.Names;
                    dynamic target = names.Item(trimmedName);
                    target.Delete();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.NameNotFound,
                        $"未找到名称或删除失败：{trimmedName}。{ex.Message}");
                }

                return new JObject
                {
                    ["name"] = trimmedName,
                    ["deleted"] = true,
                };
            });
        }

        public JObject GetUsedRange(string sheet, bool includeValues)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null);
                var usedRange = worksheet.UsedRange;
                var info = BuildRangeInfo(usedRange, false);

                if (includeValues)
                {
                    info["values"] = MatrixToJArray(ReadMatrix(usedRange));
                }

                return info;
            });
        }

        private static bool IsValidDefinedName(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 255)
            {
                return false;
            }

            var first = name[0];
            if (!char.IsLetter(first) && first != '_')
            {
                return false;
            }

            for (var i = 1; i < name.Length; i++)
            {
                var ch = name[i];
                if (!char.IsLetterOrDigit(ch) && ch != '_' && ch != '.')
                {
                    return false;
                }
            }

            return true;
        }

        private static string BuildNamedRangeReference(string refersTo, string sheet)
        {
            var reference = (refersTo ?? string.Empty).Trim();
            if (reference.Length == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "refers_to 不能为空");
            }

            if (!reference.StartsWith("=", StringComparison.Ordinal))
            {
                reference = "=" + reference;
            }

            if (!string.IsNullOrWhiteSpace(sheet) && reference.IndexOf('!') < 0)
            {
                var sheetName = sheet.Trim().Trim('\'').Replace("'", "''");
                reference = "=" + "'" + sheetName + "'!" + reference.Substring(1);
            }

            return reference;
        }
    }
}
