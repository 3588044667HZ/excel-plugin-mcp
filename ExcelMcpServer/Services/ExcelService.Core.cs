using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;
using ExcelMcpServer.Mcp.Threading;

namespace ExcelMcpServer.Services
{
    /// <summary>
    /// Base Excel service. Feature files extend this partial class.
    /// All COM access is marshalled to the Excel UI thread by Invoke/WithSuspended.
    /// </summary>
    public sealed partial class ExcelService : IExcelService
    {
        private readonly Excel.Application _app;
        private readonly OfficeThreadMarshaller _marshaller;
        private readonly IMcpLogger _logger;
        private readonly IInteractionService _interaction;
        private int _suspendDepth;
        private bool _savedScreenUpdating;
        private bool _savedEnableEvents;
        private bool _savedDisplayAlerts;
        private Excel.XlCalculation _savedCalculation;
        private bool _savedCalculationValid;

        public ExcelService(
            Excel.Application app,
            OfficeThreadMarshaller marshaller,
            IMcpLogger logger,
            IInteractionService interaction)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            _marshaller = marshaller ?? throw new ArgumentNullException(nameof(marshaller));
            _logger = logger;
            _interaction = interaction;
        }

        public IInteractionService Interaction => _interaction;

        protected Excel.Application App => _app;

        protected IMcpLogger Logger => _logger;

        protected T Invoke<T>(Func<T> func) => _marshaller.Invoke(func);

        protected void Invoke(Action action) => _marshaller.Invoke(action);

        // ------------------------------------------------------------------
        // Suspend UI updates / events / alerts while a write operation runs.
        // ------------------------------------------------------------------

        protected T WithSuspended<T>(Func<T> func)
        {
            return Invoke(() =>
            {
                if (_suspendDepth == 0)
                {
                    _savedScreenUpdating = _app.ScreenUpdating;
                    _savedEnableEvents = _app.EnableEvents;
                    _savedDisplayAlerts = _app.DisplayAlerts;
                    _savedCalculationValid = false;
                    try
                    {
                        _savedCalculation = _app.Calculation;
                        _savedCalculationValid = true;
                    }
                    catch
                    {
                        // No workbook is open (Excel start screen): Calculation is not available.
                    }

                    _app.ScreenUpdating = false;
                    _app.EnableEvents = false;
                    _app.DisplayAlerts = false;
                    if (_savedCalculationValid)
                    {
                        _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    }
                }

                _suspendDepth++;
                try
                {
                    return func();
                }
                finally
                {
                    _suspendDepth--;
                    if (_suspendDepth == 0)
                    {
                        try
                        {
                            _app.ScreenUpdating = _savedScreenUpdating;
                            _app.EnableEvents = _savedEnableEvents;
                            _app.DisplayAlerts = _savedDisplayAlerts;
                            if (_savedCalculationValid)
                            {
                                _app.Calculation = _savedCalculation;
                            }
                        }
                        catch (Exception ex)
                        {
                            _logger?.Warn($"恢复 Excel 全局状态失败：{ex.Message}");
                        }
                    }
                }
            });
        }

        protected void WithSuspended(Action action)
        {
            WithSuspended<object>(() =>
            {
                action();
                return null;
            });
        }

        // ------------------------------------------------------------------
        // Workbook / worksheet / range resolution
        // ------------------------------------------------------------------

        protected Excel.Workbook GetActiveWorkbookOrThrow()
        {
            Excel.Workbook workbook = null;
            try
            {
                workbook = _app.ActiveWorkbook;
            }
            catch
            {
                // Excel may be on the start screen.
            }

            if (workbook == null)
            {
                throw new McpToolException(McpErrorCodes.WorkbookNotOpen,
                    "当前没有打开的 Excel 工作簿，请先调用 new_workbook 或 open_workbook 打开工作簿。");
            }

            return workbook;
        }

        protected Excel.Workbook GetWorkbook(string nameOrPath, int? index = null)
        {
            var workbooks = _app.Workbooks;
            var count = workbooks.Count;
            if (count == 0)
            {
                throw new McpToolException(McpErrorCodes.WorkbookNotOpen, "当前没有打开的 Excel 工作簿。");
            }

            if (index.HasValue)
            {
                if (index.Value < 1 || index.Value > count)
                {
                    throw new McpToolException(McpErrorCodes.WorkbookNotFound,
                        $"工作簿索引 {index.Value} 超出范围（1-{count}）");
                }

                return workbooks[index.Value];
            }

            if (string.IsNullOrWhiteSpace(nameOrPath))
            {
                return GetActiveWorkbookOrThrow();
            }

            var needle = nameOrPath.Trim();
            for (var i = 1; i <= count; i++)
            {
                var wb = workbooks[i];
                if (string.Equals(wb.Name, needle, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(wb.FullName, needle, StringComparison.OrdinalIgnoreCase))
                {
                    return wb;
                }
            }

            throw new McpToolException(McpErrorCodes.WorkbookNotFound,
                $"未找到工作簿：{needle}。可调用 list_workbooks 查看已打开的工作簿。");
        }

        /// <summary>
        /// Makes sure the Excel window is visible and in front after creating/opening
        /// a workbook. This also dismisses the start screen state when Excel is
        /// minimized or in the background.
        /// </summary>
        protected void BringExcelToFront(Excel.Workbook workbook)
        {
            const int swRestore = 9;
            try
            {
                _app.Visible = true;
            }
            catch
            {
                // Ignore.
            }

            try
            {
                if (_app.WindowState == Excel.XlWindowState.xlMinimized)
                {
                    _app.WindowState = Excel.XlWindowState.xlNormal;
                }
            }
            catch
            {
                // Ignore.
            }

            try
            {
                workbook?.Activate();
            }
            catch
            {
                // Ignore.
            }

            try
            {
                if (workbook != null)
                {
                    dynamic windows = workbook.Windows;
                    if (windows.Count > 0)
                    {
                        dynamic window = windows[1];
                        window.Activate();
                    }
                }
            }
            catch
            {
                // Ignore.
            }

            try
            {
                dynamic activeWindow = _app.ActiveWindow;
                if (activeWindow != null)
                {
                    activeWindow.Activate();
                }
            }
            catch
            {
                // Ignore.
            }

            try
            {
                var handle = new IntPtr(_app.Hwnd);
                ShowWindow(handle, swRestore);
                SetForegroundWindow(handle);
            }
            catch
            {
                // Ignore.
            }
        }

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        protected Excel.Worksheet GetWorksheet(
            Excel.Workbook workbook,
            string sheetName,
            int? sheetIndex = null,
            bool fallbackToActive = true)
        {
            workbook = workbook ?? GetActiveWorkbookOrThrow();
            var sheets = workbook.Worksheets;
            var count = sheets.Count;

            if (sheetIndex.HasValue)
            {
                if (sheetIndex.Value < 1 || sheetIndex.Value > count)
                {
                    throw new McpToolException(McpErrorCodes.WorksheetNotFound,
                        $"工作表索引 {sheetIndex.Value} 超出范围（1-{count}）");
                }

                return (Excel.Worksheet)sheets[sheetIndex.Value];
            }

            if (!string.IsNullOrWhiteSpace(sheetName))
            {
                var needle = sheetName.Trim().Trim('\'');
                for (var i = 1; i <= count; i++)
                {
                    var sheet = (Excel.Worksheet)sheets[i];
                    if (string.Equals(sheet.Name, needle, StringComparison.OrdinalIgnoreCase))
                    {
                        return sheet;
                    }
                }

                throw new McpToolException(McpErrorCodes.WorksheetNotFound,
                    $"未找到工作表：{needle}。可调用 list_worksheets 查看。");
            }

            if (fallbackToActive)
            {
                try
                {
                    var active = workbook.ActiveSheet as Excel.Worksheet;
                    if (active != null)
                    {
                        return active;
                    }
                }
                catch
                {
                    // Fall through to the first visible worksheet.
                }

                for (var i = 1; i <= count; i++)
                {
                    var sheet = (Excel.Worksheet)sheets[i];
                    if (sheet.Visible == Excel.XlSheetVisibility.xlSheetVisible)
                    {
                        return sheet;
                    }
                }
            }

            return (Excel.Worksheet)sheets[1];
        }

        /// <summary>
        /// Resolves a range from (optional) sheet and address. Supports "Sheet1!A1:B2"
        /// and workbook-level names. When address is empty and allowSelectionFallback
        /// is true, the current selection is used.
        /// </summary>
        protected Excel.Range ResolveRange(
            Excel.Workbook workbook,
            string sheetName,
            int? sheetIndex,
            string address,
            bool allowSelectionFallback = false)
        {
            workbook = workbook ?? GetActiveWorkbookOrThrow();

            if (!string.IsNullOrWhiteSpace(address))
            {
                var text = address.Trim();
                var bang = text.LastIndexOf('!');
                if (bang > 0 && string.IsNullOrWhiteSpace(sheetName) && !sheetIndex.HasValue)
                {
                    sheetName = text.Substring(0, bang).Trim().Trim('\'');
                    address = text.Substring(bang + 1).Trim();
                }
            }

            if (string.IsNullOrWhiteSpace(address))
            {
                if (allowSelectionFallback)
                {
                    try
                    {
                        if (_app.Selection is Excel.Range selected)
                        {
                            if (string.IsNullOrWhiteSpace(sheetName) && !sheetIndex.HasValue)
                            {
                                return selected;
                            }

                            var target = GetWorksheet(workbook, sheetName, sheetIndex);
                            if (selected.Worksheet.Name == target.Name)
                            {
                                return selected;
                            }
                        }
                    }
                    catch
                    {
                        // Fall back to A1 below.
                    }
                }

                var fallbackSheet = GetWorksheet(workbook, sheetName, sheetIndex);
                return fallbackSheet.Cells[1, 1];
            }

            var sheet = GetWorksheet(workbook, sheetName, sheetIndex);
            try
            {
                dynamic ws = sheet;
                Excel.Range range = ws.Range[address];
                if (range != null)
                {
                    return range;
                }
            }
            catch (Exception ex)
            {
                // Try a workbook-level named range before failing.
                try
                {
                    dynamic names = workbook.Names;
                    dynamic name = names.Item(address);
                    if (name != null && name.RefersToRange != null)
                    {
                        return name.RefersToRange;
                    }
                }
                catch
                {
                    // Ignore and throw a friendly error below.
                }

                throw new McpToolException(McpErrorCodes.RangeInvalid,
                    $"无效的区域地址 '{address}'（工作表：{sheet.Name}）：{ex.Message}");
            }

            throw new McpToolException(McpErrorCodes.RangeInvalid,
                $"无效的区域地址 '{address}'（工作表：{sheet.Name}）");
        }

        protected Excel.Range GetActiveRange(bool allowSelectionFallback = true)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, null, null);
                return ResolveRange(workbook, worksheet.Name, null, null, allowSelectionFallback);
            });
        }

        protected string RangeAddress(Excel.Range range)
        {
            if (range == null) return null;
            try
            {
                var address = range.Address;
                return address == null ? null : address.Replace("$", string.Empty);
            }
            catch
            {
                return null;
            }
        }

        protected string SheetNameOf(Excel.Range range)
        {
            try
            {
                dynamic dyn = range;
                return dyn.Worksheet.Name;
            }
            catch
            {
                return null;
            }
        }

        // ------------------------------------------------------------------
        // Matrix conversion
        // ------------------------------------------------------------------

        protected object[,] ReadMatrix(Excel.Range range)
        {
            if (range == null)
            {
                return new object[1, 1] { { null } };
            }

            object value;
            try
            {
                value = range.Value2;
            }
            catch (Exception ex)
            {
                throw new McpToolException(McpErrorCodes.OperationFailed,
                    "读取区域值失败：" + ex.Message);
            }

            if (value is object[,] matrix)
            {
                var rows = matrix.GetLength(0);
                var cols = matrix.GetLength(1);
                var result = new object[rows, cols];
                for (var r = 0; r < rows; r++)
                {
                    for (var c = 0; c < cols; c++)
                    {
                        var item = matrix[r + 1, c + 1];
                        result[r, c] = item is DBNull ? null : item;
                    }
                }

                return result;
            }

            return new object[1, 1] { { value is DBNull ? null : value } };
        }

        protected object[,] ReadFormulaMatrix(Excel.Range range)
        {
            object value;
            try
            {
                value = range.Formula;
            }
            catch (Exception ex)
            {
                throw new McpToolException(McpErrorCodes.OperationFailed,
                    "读取区域公式失败：" + ex.Message);
            }

            if (value is object[,] matrix)
            {
                var rows = matrix.GetLength(0);
                var cols = matrix.GetLength(1);
                var result = new object[rows, cols];
                for (var r = 0; r < rows; r++)
                {
                    for (var c = 0; c < cols; c++)
                    {
                        var item = matrix[r + 1, c + 1];
                        result[r, c] = item is DBNull ? null : item;
                    }
                }

                return result;
            }

            return new object[1, 1] { { value is DBNull ? null : value } };
        }

        protected object[,] ReadTextMatrix(Excel.Range range)
        {
            // Range.Text is only reliable for a single cell; for multi-cell ranges
            // Excel returns the top-left text or Null. Read cell by cell instead.
            var rows = range.Rows.Count;
            var cols = range.Columns.Count;
            if ((long)rows * cols > 20000)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"区域包含 {rows}x{cols} 个单元格，读取显示文本过大；请拆分区域或减少 max_cells。");
            }

            var result = new object[rows, cols];
            for (var r = 1; r <= rows; r++)
            {
                for (var c = 1; c <= cols; c++)
                {
                    try
                    {
                        dynamic cell = range.Cells[r, c];
                        result[r - 1, c - 1] = cell.Text;
                    }
                    catch
                    {
                        result[r - 1, c - 1] = null;
                    }
                }
            }

            return result;
        }

        protected JArray MatrixToJArray(object[,] matrix)
        {
            var rows = matrix.GetLength(0);
            var cols = matrix.GetLength(1);
            var array = new JArray();
            for (var r = 0; r < rows; r++)
            {
                var row = new JArray();
                for (var c = 0; c < cols; c++)
                {
                    row.Add(ToJToken(matrix[r, c]));
                }

                array.Add(row);
            }

            return array;
        }

        protected static bool ToBoolValue(object value)
        {
            if (value == null || value is DBNull)
            {
                return false;
            }

            try
            {
                return Convert.ToBoolean(value);
            }
            catch
            {
                return false;
            }
        }

        protected static string ToTextValue(object value)
        {
            if (value == null || value is DBNull)
            {
                return null;
            }

            try
            {
                return Convert.ToString(value);
            }
            catch
            {
                return null;
            }
        }

        protected static JToken ToJToken(object value)
        {
            if (value == null || value is DBNull)
            {
                return JValue.CreateNull();
            }

            if (value is DateTime dateTime)
            {
                return new JValue(dateTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
            }

            if (value is char ch)
            {
                return new JValue(ch.ToString());
            }

            return new JValue(value);
        }

        protected object[,] JArrayToMatrix(JArray array)
        {
            if (array == null || array.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "二维数组不能为空");
            }

            // Accept a single flat row as a convenience.
            if (!(array[0] is JArray))
            {
                var singleRow = new object[1, array.Count];
                for (var c = 0; c < array.Count; c++)
                {
                    singleRow[0, c] = ToCellValue(array[c]);
                }

                return singleRow;
            }

            var rows = array.Count;
            var firstRow = (JArray)array[0];
            var cols = firstRow.Count;
            if (cols == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "二维数组的行不能为空");
            }

            var result = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                if (!(array[r] is JArray row))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "二维数组的行必须是数组");
                }

                if (row.Count != cols)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "二维数组每行长度必须一致");
                }

                for (var c = 0; c < cols; c++)
                {
                    result[r, c] = ToCellValue(row[c]);
                }
            }

            return result;
        }

        protected static object ToCellValue(JToken token)
        {
            if (token == null || token.Type == JTokenType.Null || token.Type == JTokenType.Undefined)
            {
                return null;
            }

            switch (token.Type)
            {
                case JTokenType.String:
                    return token.Value<string>();
                case JTokenType.Integer:
                    var longValue = token.Value<long>();
                    if (longValue >= int.MinValue && longValue <= int.MaxValue)
                    {
                        return (int)longValue;
                    }

                    return longValue;
                case JTokenType.Float:
                    return token.Value<double>();
                case JTokenType.Boolean:
                    return token.Value<bool>();
                case JTokenType.Date:
                    return token.Value<DateTime>();
                default:
                    return token.ToString();
            }
        }

        // ------------------------------------------------------------------
        // Colors
        // ------------------------------------------------------------------

        /// <summary>Converts "#RRGGBB", "#AARRGGBB", a .NET color name or a common Chinese name to Excel's BGR int.</summary>
        protected int ToExcelColor(string text)
        {
            var color = ParseDrawingColor(text);
            return color.R | (color.G << 8) | (color.B << 16);
        }

        protected Color ParseDrawingColor(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "颜色不能为空");
            }

            var value = text.Trim();
            var chinese = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "红", "Red" }, { "红色", "Red" },
                { "绿", "Green" }, { "绿色", "Green" },
                { "蓝", "Blue" }, { "蓝色", "Blue" },
                { "黄", "Yellow" }, { "黄色", "Yellow" },
                { "橙", "Orange" }, { "橙色", "Orange" },
                { "紫", "Purple" }, { "紫色", "Purple" },
                { "黑", "Black" }, { "黑色", "Black" },
                { "白", "White" }, { "白色", "White" },
                { "灰", "Gray" }, { "灰色", "Gray" },
                { "粉", "Pink" }, { "粉色", "Pink" },
                { "青", "Cyan" }, { "青色", "Cyan" },
            };
            if (chinese.TryGetValue(value, out var english))
            {
                value = english;
            }

            try
            {
                if (value.StartsWith("#", StringComparison.Ordinal))
                {
                    var color = ColorTranslator.FromHtml(value);
                    if (color.A == 0 && value.Length != 9)
                    {
                        color = Color.FromArgb(255, color.R, color.G, color.B);
                    }

                    return color;
                }

                var named = Color.FromName(value);
                if (named.IsKnownColor || named.A != 0)
                {
                    return named;
                }
            }
            catch
            {
                // Handled below.
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                $"无效的颜色值：'{text}'。支持 #RRGGBB、#AARRGGBB、英文颜色名或常用中文颜色名。");
        }

        // ------------------------------------------------------------------
        // Common descriptors
        // ------------------------------------------------------------------

        protected JObject BuildRangeInfo(Excel.Range range, bool includePreview = true)
        {
            var info = new JObject
            {
                ["sheet"] = SheetNameOf(range),
                ["address"] = RangeAddress(range),
                ["row"] = range.Row,
                ["column"] = range.Column,
                ["rows"] = range.Rows.Count,
                ["columns"] = range.Columns.Count,
                ["cells"] = range.Cells.Count,
                ["has_formula"] = ToBoolValue(range.HasFormula),
                ["merge_cells"] = ToBoolValue(range.MergeCells),
                ["number_format"] = ToTextValue(range.NumberFormat),
            };

            if (includePreview && range.Cells.Count <= 100)
            {
                info["values"] = MatrixToJArray(ReadMatrix(range));
            }

            return info;
        }

        protected JObject BuildWorksheetInfo(Excel.Worksheet worksheet)
        {
            var info = new JObject
            {
                ["name"] = worksheet.Name,
                ["index"] = worksheet.Index,
                ["visible"] = worksheet.Visible.ToString(),
                ["used_range"] = RangeAddress(worksheet.UsedRange),
                ["used_rows"] = worksheet.UsedRange.Rows.Count,
                ["used_columns"] = worksheet.UsedRange.Columns.Count,
                ["protect_contents"] = worksheet.ProtectContents,
                ["tables"] = worksheet.ListObjects.Count,
            };

            try
            {
                dynamic dynSheet = worksheet;
                info["charts"] = dynSheet.ChartObjects().Count;
                info["pivot_tables"] = dynSheet.PivotTables().Count;
                info["tab_color"] = worksheet.Tab.Color;
            }
            catch
            {
                info["tab_color"] = null;
            }

            return info;
        }

        protected JObject BuildWorkbookInfo(Excel.Workbook workbook)
        {
            var info = new JObject
            {
                ["name"] = workbook.Name,
                ["full_name"] = workbook.FullName,
                ["path"] = workbook.Path,
                ["saved"] = workbook.Saved,
                ["read_only"] = workbook.ReadOnly,
                ["file_format"] = workbook.FileFormat.ToString(),
                ["sheet_count"] = workbook.Worksheets.Count,
            };

            try
            {
                info["active_sheet"] = workbook.ActiveSheet.Name;
            }
            catch
            {
                info["active_sheet"] = null;
            }

            try
            {
                dynamic dynWorkbook = workbook;
                info["is_protected"] = (bool)dynWorkbook.ProtectStructure || (bool)dynWorkbook.ProtectWindows;
            }
            catch
            {
                info["is_protected"] = null;
            }

            return info;
        }

        // ------------------------------------------------------------------
        // Misc helpers
        // ------------------------------------------------------------------

        protected static int RequireMaxCells(int? maxCells, int defaultValue = 5000, int hardLimit = 50000)
        {
            var value = maxCells ?? defaultValue;
            if (value < 1) value = 1;
            if (value > hardLimit) value = hardLimit;
            return value;
        }

        protected static void EnsureFileExists(string path, string parameterName)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"{parameterName} 不能为空");
            }

            if (!File.Exists(path))
            {
                throw new McpToolException(McpErrorCodes.FileNotFound, $"文件不存在：{path}");
            }
        }

        protected static void EnsureDirectoryFor(string path)
        {
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                Directory.CreateDirectory(directory);
            }
        }

        protected static Excel.XlFileFormat FileFormatFromPath(string path)
        {
            var ext = Path.GetExtension(path)?.ToLowerInvariant();
            switch (ext)
            {
                case ".xlsx":
                    return Excel.XlFileFormat.xlOpenXMLWorkbook;
                case ".xlsm":
                    return Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled;
                case ".xlsb":
                    return Excel.XlFileFormat.xlExcel12;
                case ".xls":
                    return Excel.XlFileFormat.xlExcel8;
                case ".csv":
                    return Excel.XlFileFormat.xlCSV;
                case ".txt":
                    return Excel.XlFileFormat.xlTextWindows;
                default:
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        $"不支持的文件扩展名：{ext}。支持 .xlsx/.xlsm/.xlsb/.xls/.csv/.txt");
            }
        }

        protected static string Truncate(string text, int max)
        {
            if (text == null) return null;
            return text.Length <= max ? text : text.Substring(0, max) + "...";
        }

        protected static JToken SafeValue(Func<object> func)
        {
            try
            {
                var value = func();
                return ToJToken(value);
            }
            catch
            {
                return JValue.CreateNull();
            }
        }
    }
}
