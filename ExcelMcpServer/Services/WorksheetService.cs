using System;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject ListWorksheets(string name, int? index);

        JObject GetWorksheetInfo(string sheet);

        JObject AddWorksheet(string name, string before, string after, int count);

        JObject DeleteWorksheet(string sheet);

        JObject RenameWorksheet(string sheet, string newName);

        JObject ActivateWorksheet(string sheet);

        JObject CopyWorksheet(string sheet, string before, string after, string newName);

        JObject MoveWorksheet(string sheet, string before, string after);

        JObject SetWorksheetVisibility(string sheet, string visibility);

        JObject SetWorksheetTabColor(string sheet, string color);

        JObject FreezePanes(string sheet, int rows, int columns);

        JObject SetWorksheetProtection(string sheet, string action, string password);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject ListWorksheets(string name, int? index)
        {
            return Invoke(() =>
            {
                var workbook = GetWorkbook(name, index);
                var worksheets = workbook.Worksheets;
                var items = new JArray();
                for (var i = 1; i <= worksheets.Count; i++)
                {
                    var worksheet = (Excel.Worksheet)worksheets[i];
                    var info = BuildWorksheetInfo(worksheet);
                    info["active"] = IsActiveWorksheet(workbook, worksheet);
                    items.Add(info);
                }

                return new JObject
                {
                    ["workbook"] = workbook.Name,
                    ["count"] = worksheets.Count,
                    ["worksheets"] = items,
                };
            });
        }

        public JObject GetWorksheetInfo(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, true);
                var info = BuildWorksheetInfo(worksheet);
                info["used_range_address"] = RangeAddress(worksheet.UsedRange);
                info["active"] = IsActiveWorksheet(workbook, worksheet);

                try
                {
                    if (_app.Selection is Excel.Range selection &&
                        string.Equals(SheetNameOf(selection), worksheet.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        info["selection"] = RangeAddress(selection);
                    }
                }
                catch
                {
                }

                return info;
            });
        }

        public JObject AddWorksheet(string name, string before, string after, int count)
        {
            return WithSuspended(() =>
            {
                if (!string.IsNullOrWhiteSpace(before) && !string.IsNullOrWhiteSpace(after))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "before 和 after 不能同时指定");
                }

                if (count < 1 || count > 100)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "count 必须在 1-100 之间");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var beforeSheet = ResolveSheetAnchor(workbook, before);
                var afterSheet = ResolveSheetAnchor(workbook, after);
                object beforeArg = beforeSheet == null ? Type.Missing : (object)beforeSheet;
                object afterArg = afterSheet == null ? Type.Missing : (object)afterSheet;
                Excel.Worksheet first = null;

                try
                {
                    for (var i = 0; i < count; i++)
                    {
                        var added = workbook.Worksheets.Add(beforeArg, afterArg, Type.Missing, Type.Missing);
                        var worksheet = (Excel.Worksheet)added;
                        if (first == null)
                        {
                            first = worksheet;
                            if (!string.IsNullOrWhiteSpace(name))
                            {
                                worksheet.Name = name.Trim();
                            }
                        }
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "新建工作表失败：" + ex.Message);
                }

                if (first == null)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "新建工作表失败");
                }

                first.Activate();
                var info = BuildWorksheetInfo(first);
                info["added_count"] = count;
                return info;
            });
        }

        public JObject DeleteWorksheet(string sheet)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                var worksheetName = worksheet.Name;
                var isVisible = worksheet.Visible == Excel.XlSheetVisibility.xlSheetVisible;
                if (isVisible && CountVisibleWorksheets(workbook) <= 1)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "不能删除最后一个可见工作表");
                }

                try
                {
                    dynamic dynSheet = worksheet;
                    dynSheet.Delete();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "删除工作表失败：" + ex.Message);
                }

                return new JObject
                {
                    ["deleted"] = true,
                    ["name"] = worksheetName,
                };
            });
        }

        public JObject RenameWorksheet(string sheet, string newName)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                var targetName = (newName ?? string.Empty).Trim();

                if (targetName.Length < 1 || targetName.Length > 31)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "工作表名长度必须在 1-31 个字符之间");
                }

                if (targetName.IndexOfAny(new[] { '[', ']', ':', '*', '?', '/', '\\' }) >= 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "工作表名不能包含 [ ] : * ? / \\ 字符");
                }

                if (targetName.StartsWith("'", StringComparison.Ordinal) ||
                    targetName.EndsWith("'", StringComparison.Ordinal))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "工作表名不能以单引号开头或结尾");
                }

                var oldName = worksheet.Name;
                try
                {
                    worksheet.Name = targetName;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "重命名工作表失败（名称可能重复或冲突）：" + ex.Message);
                }

                var info = BuildWorksheetInfo(worksheet);
                info["renamed_from"] = oldName;
                return info;
            });
        }

        public JObject ActivateWorksheet(string sheet)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                try
                {
                    worksheet.Activate();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "激活工作表失败（工作表可能被隐藏）：" + ex.Message);
                }

                var info = BuildWorksheetInfo(worksheet);
                info["active"] = true;
                try
                {
                    if (_app.Selection is Excel.Range selection &&
                        string.Equals(SheetNameOf(selection), worksheet.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        info["selection"] = RangeAddress(selection);
                    }
                }
                catch
                {
                }

                return info;
            });
        }

        public JObject CopyWorksheet(string sheet, string before, string after, string newName)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                if (!string.IsNullOrWhiteSpace(before) && !string.IsNullOrWhiteSpace(after))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "before 和 after 不能同时指定");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                var beforeSheet = ResolveSheetAnchor(workbook, before);
                var afterSheet = ResolveSheetAnchor(workbook, after);
                if (beforeSheet == null && afterSheet == null)
                {
                    // Excel would create a new workbook when both anchors are omitted.
                    // Default to copying right after the source sheet in the same workbook.
                    afterSheet = worksheet;
                }

                object beforeArg = beforeSheet == null ? Type.Missing : (object)beforeSheet;
                object afterArg = afterSheet == null ? Type.Missing : (object)afterSheet;
                var createsNewWorkbook = false;

                try
                {
                    dynamic dynSheet = worksheet;
                    dynSheet.Copy(beforeArg, afterArg);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "复制工作表失败：" + ex.Message);
                }

                Excel.Worksheet copied;
                try
                {
                    copied = _app.ActiveSheet as Excel.Worksheet;
                }
                catch
                {
                    copied = null;
                }

                if (copied == null)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "复制工作表后无法定位新工作表");
                }

                if (!string.IsNullOrWhiteSpace(newName))
                {
                    try
                    {
                        copied.Name = newName.Trim();
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "重命名复制出的工作表失败：" + ex.Message);
                    }
                }

                var targetWorkbook = GetWorksheetWorkbook(copied, workbook);
                var info = BuildWorksheetInfo(copied);
                return new JObject
                {
                    ["workbook"] = targetWorkbook.Name,
                    ["count"] = targetWorkbook.Worksheets.Count,
                    ["new_workbook"] = createsNewWorkbook,
                    ["worksheet"] = info,
                };
            });
        }

        public JObject MoveWorksheet(string sheet, string before, string after)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                if (!string.IsNullOrWhiteSpace(before) && !string.IsNullOrWhiteSpace(after))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "before 和 after 不能同时指定");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                var beforeSheet = ResolveSheetAnchor(workbook, before);
                var afterSheet = ResolveSheetAnchor(workbook, after);
                if (beforeSheet == null && afterSheet == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "move_worksheet 需要提供 before 或 after；省略两者会移动到一个新工作簿。");
                }

                object beforeArg = beforeSheet == null ? Type.Missing : (object)beforeSheet;
                object afterArg = afterSheet == null ? Type.Missing : (object)afterSheet;
                var createsNewWorkbook = false;

                try
                {
                    dynamic dynSheet = worksheet;
                    dynSheet.Move(beforeArg, afterArg);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "移动工作表失败：" + ex.Message);
                }

                var targetWorkbook = GetWorksheetWorkbook(worksheet, workbook);
                var info = BuildWorksheetInfo(worksheet);
                info["workbook"] = targetWorkbook.Name;
                info["new_workbook"] = createsNewWorkbook;
                return info;
            });
        }

        public JObject SetWorksheetVisibility(string sheet, string visibility)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                var normalized = (visibility ?? string.Empty).Trim().ToLowerInvariant();

                Excel.XlSheetVisibility target;
                switch (normalized)
                {
                    case "visible":
                        target = Excel.XlSheetVisibility.xlSheetVisible;
                        break;
                    case "hidden":
                        target = Excel.XlSheetVisibility.xlSheetHidden;
                        break;
                    case "veryhidden":
                        target = Excel.XlSheetVisibility.xlSheetVeryHidden;
                        break;
                    default:
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "visibility 必须是 visible/hidden/veryHidden");
                }

                if (target != Excel.XlSheetVisibility.xlSheetVisible &&
                    worksheet.Visible == Excel.XlSheetVisibility.xlSheetVisible &&
                    CountVisibleWorksheets(workbook) <= 1)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "不能隐藏最后一个可见工作表");
                }

                try
                {
                    worksheet.Visible = target;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置工作表可见性失败：" + ex.Message);
                }

                var info = BuildWorksheetInfo(worksheet);
                info["visibility"] = normalized == "veryhidden" ? "veryHidden" : normalized;
                return info;
            });
        }

        public JObject SetWorksheetTabColor(string sheet, string color)
        {
            return WithSuspended(() =>
            {
                EnsureSheetName(sheet);
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, false);
                string appliedColor = null;

                try
                {
                    if (string.IsNullOrWhiteSpace(color))
                    {
                        worksheet.Tab.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
                    }
                    else
                    {
                        worksheet.Tab.Color = ToExcelColor(color);
                        appliedColor = color.Trim();
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置工作表标签颜色失败：" + ex.Message);
                }

                var info = BuildWorksheetInfo(worksheet);
                info["color"] = appliedColor;
                return info;
            });
        }

        public JObject FreezePanes(string sheet, int rows, int columns)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, true);
                worksheet.Activate();

                var rowCount = Math.Max(0, rows);
                var columnCount = Math.Max(0, columns);

                try
                {
                    dynamic window = _app.ActiveWindow;
                    window.FreezePanes = false;
                    window.SplitRow = rowCount;
                    window.SplitColumn = columnCount;
                    window.FreezePanes = rowCount > 0 || columnCount > 0;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "设置冻结窗格失败（工作表可能受保护）：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["rows"] = rowCount,
                    ["columns"] = columnCount,
                    ["frozen"] = rowCount > 0 || columnCount > 0,
                };
            });
        }

        public JObject SetWorksheetProtection(string sheet, string action, string password)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null, true);
                var normalized = (action ?? string.Empty).Trim().ToLowerInvariant();
                object passwordArg = string.IsNullOrEmpty(password) ? Type.Missing : password;
                dynamic dynSheet = worksheet;

                if (normalized == "protect")
                {
                    try
                    {
                        dynSheet.Protect(
                            passwordArg,
                            Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                            Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                            Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                            Type.Missing, Type.Missing, Type.Missing);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "保护工作表失败：" + ex.Message);
                    }
                }
                else if (normalized == "unprotect")
                {
                    try
                    {
                        dynSheet.Unprotect(passwordArg);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "取消工作表保护失败（密码可能不正确）：" + ex.Message);
                    }
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "action 必须是 protect 或 unprotect");
                }

                var info = BuildWorksheetInfo(worksheet);
                info["action"] = normalized;
                info["protected"] = worksheet.ProtectContents;
                info["password_protected"] = !string.IsNullOrEmpty(password);
                return info;
            });
        }

        private static void EnsureSheetName(string sheet)
        {
            if (string.IsNullOrWhiteSpace(sheet))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "sheet 不能为空");
            }
        }

        private Excel.Worksheet ResolveSheetAnchor(Excel.Workbook workbook, string anchor)
        {
            if (string.IsNullOrWhiteSpace(anchor))
            {
                return null;
            }

            return GetWorksheet(workbook, anchor.Trim(), null, false);
        }

        private static int CountVisibleWorksheets(Excel.Workbook workbook)
        {
            var count = 0;
            var worksheets = workbook.Worksheets;
            for (var i = 1; i <= worksheets.Count; i++)
            {
                var worksheet = (Excel.Worksheet)worksheets[i];
                if (worksheet.Visible == Excel.XlSheetVisibility.xlSheetVisible)
                {
                    count++;
                }
            }

            return count;
        }

        private static bool IsActiveWorksheet(Excel.Workbook workbook, Excel.Worksheet worksheet)
        {
            try
            {
                return string.Equals(workbook.ActiveSheet.Name, worksheet.Name,
                    StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private Excel.Workbook GetWorksheetWorkbook(Excel.Worksheet worksheet, Excel.Workbook fallback)
        {
            try
            {
                dynamic parent = worksheet.Parent;
                var workbook = parent as Excel.Workbook;
                if (workbook != null)
                {
                    return workbook;
                }
            }
            catch
            {
            }

            try
            {
                return _app.ActiveWorkbook ?? fallback;
            }
            catch
            {
                return fallback;
            }
        }
    }
}
