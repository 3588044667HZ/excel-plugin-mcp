using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject GetUserContext(bool includeValues, int maxRows, int maxColumns, bool includeComments, bool includeTables);

        JObject SelectRange(string sheet, string address, bool highlight, string color, bool scroll);

        JObject CaptureRangeImage(string sheet, string address, int padding, int maxWidth, int maxHeight);

        JObject PreviewRangeWrite(string sheet, string address, JArray values, string mode, int contextChars);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject GetUserContext(
            bool includeValues,
            int maxRows,
            int maxColumns,
            bool includeComments,
            bool includeTables)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, null, null);
                var result = new JObject
                {
                    ["workbook"] = BuildWorkbookInfo(workbook),
                    ["worksheet"] = BuildWorksheetInfo(worksheet),
                    ["active_cell"] = SafeValue(() => _app.ActiveCell.Address),
                };

                var window = new JObject();
                try
                {
                    dynamic activeWindow = _app.ActiveWindow;
                    window["freeze_panes"] = activeWindow.FreezePanes;
                    window["split_row"] = activeWindow.SplitRow;
                    window["split_column"] = activeWindow.SplitColumn;
                    window["zoom"] = activeWindow.Zoom;
                }
                catch
                {
                    window["freeze_panes"] = null;
                }

                result["window"] = window;

                Excel.Range selectionRange = null;
                try
                {
                    if (_app.Selection is Excel.Range selected)
                    {
                        selectionRange = selected;
                    }
                }
                catch
                {
                    // Selection may not be a Range.
                }

                if (selectionRange != null)
                {
                    result["selection_type"] = "range";
                    var rows = selectionRange.Rows.Count;
                    var columns = selectionRange.Columns.Count;
                    var maxRowsSafe = Math.Max(1, Math.Min(maxRows <= 0 ? 20 : maxRows, 200));
                    var maxColumnsSafe = Math.Max(1, Math.Min(maxColumns <= 0 ? 10 : maxColumns, 100));
                    var previewRows = Math.Min(rows, maxRowsSafe);
                    var previewColumns = Math.Min(columns, maxColumnsSafe);

                    var selection = new JObject
                    {
                        ["address"] = RangeAddress(selectionRange),
                        ["row"] = selectionRange.Row,
                        ["column"] = selectionRange.Column,
                        ["rows"] = rows,
                        ["columns"] = columns,
                        ["cells"] = selectionRange.Cells.Count,
                        ["has_formula"] = ToBoolValue(selectionRange.HasFormula),
                        ["merge_cells"] = ToBoolValue(selectionRange.MergeCells),
                        ["number_format"] = ToTextValue(selectionRange.NumberFormat),
                        ["areas"] = selectionRange.Areas.Count,
                    };

                    if (includeValues && previewRows > 0 && previewColumns > 0)
                    {
                        try
                        {
                            dynamic topLeft = selectionRange.Cells[1, 1];
                            dynamic clipped = topLeft.Resize[previewRows, previewColumns];
                            selection["values"] = MatrixToJArray(ReadMatrix(clipped));
                            selection["text"] = MatrixToJArray(ReadTextMatrix(clipped));
                            selection["formulas"] = MatrixToJArray(ReadFormulaMatrix(clipped));
                            selection["truncated"] = rows > previewRows || columns > previewColumns;
                        }
                        catch (Exception ex)
                        {
                            selection["values_error"] = ex.Message;
                        }
                    }

                    result["selection"] = selection;

                    try
                    {
                        var region = selectionRange.CurrentRegion;
                        result["current_region"] = new JObject
                        {
                            ["address"] = RangeAddress(region),
                            ["rows"] = region.Rows.Count,
                            ["columns"] = region.Columns.Count,
                        };
                    }
                    catch
                    {
                        result["current_region"] = null;
                    }
                }
                else
                {
                    result["selection_type"] = "other";
                    try
                    {
                        dynamic selection = _app.Selection;
                        if (selection != null)
                        {
                            result["selection_name"] = selection.Name;
                            result["selection_type_name"] = selection.Type.ToString();
                        }
                    }
                    catch
                    {
                        // Ignore.
                    }
                }

                if (includeTables)
                {
                    var tables = new JArray();
                    try
                    {
                        var listObjects = worksheet.ListObjects;
                        for (var i = 1; i <= listObjects.Count; i++)
                        {
                            dynamic table = listObjects[i];
                            var item = new JObject
                            {
                                ["name"] = table.Name,
                                ["range"] = RangeAddress(table.Range),
                                ["rows"] = table.ListRows.Count,
                                ["columns"] = table.ListColumns.Count,
                            };

                            if (selectionRange != null)
                            {
                                try
                                {
                                    dynamic overlap = _app.Intersect(selectionRange, table.Range);
                                    item["contains_selection"] = overlap != null;
                                }
                                catch
                                {
                                    item["contains_selection"] = null;
                                }
                            }

                            tables.Add(item);
                        }
                    }
                    catch (Exception ex)
                    {
                        result["tables_error"] = ex.Message;
                    }

                    result["tables"] = tables;
                }

                if (includeComments)
                {
                    var comments = new JArray();
                    try
                    {
                        dynamic source = worksheet.Comments;
                        for (var i = 1; i <= (int)source.Count && i <= 50; i++)
                        {
                            dynamic comment = source.Item(i);
                            dynamic parent = comment.Parent;
                            comments.Add(new JObject
                            {
                                ["address"] = RangeAddress(parent),
                                ["author"] = comment.Author,
                                ["text"] = Truncate(Convert.ToString(comment.Text), 500),
                                ["visible"] = comment.Visible,
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        result["comments_error"] = ex.Message;
                    }

                    result["comments"] = comments;
                }

                return result;
            });
        }

        public JObject SelectRange(string sheet, string address, bool highlight, string color, bool scroll)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                dynamic worksheet = range.Worksheet;
                worksheet.Activate();

                try
                {
                    range.Select();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "选中区域失败（工作表可能受保护）：" + ex.Message);
                }

                var highlighted = false;
                if (highlight)
                {
                    try
                    {
                        range.Interior.Color = ToExcelColor(string.IsNullOrWhiteSpace(color) ? "#FFF2CC" : color);
                        highlighted = true;
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "高亮区域失败：" + ex.Message);
                    }
                }

                if (scroll)
                {
                    try
                    {
                        _app.Goto(range, true);
                    }
                    catch (Exception ex)
                    {
                        Logger?.Warn($"滚动到区域失败：{ex.Message}");
                    }
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["address"] = RangeAddress(range),
                    ["rows"] = range.Rows.Count,
                    ["columns"] = range.Columns.Count,
                    ["highlighted"] = highlighted,
                    ["color"] = highlighted ? (string.IsNullOrWhiteSpace(color) ? "#FFF2CC" : color) : null,
                    ["scrolled"] = scroll,
                };
            });
        }

        public JObject CaptureRangeImage(string sheet, string address, int padding, int maxWidth, int maxHeight)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, true);
                dynamic worksheet = range.Worksheet;

                var pad = Math.Max(0, Math.Min(80, padding));
                var maxW = Math.Max(100, maxWidth <= 0 ? 1200 : maxWidth);
                var maxH = Math.Max(100, maxHeight <= 0 ? 900 : maxHeight);

                try
                {
                    if (_app.WindowState == Excel.XlWindowState.xlMinimized)
                    {
                        BringExcelToFront(workbook);
                    }
                }
                catch
                {
                    // Ignore; capture attempts below will report failure if needed.
                }

                // Try both appearances and keep the one with more non-white content.
                // xlScreen matches what the user sees (and includes floating objects);
                // xlPrinter works for off-screen ranges but can be blank when the printer
                // driver is unavailable; xlScreen can be blank when minimized.
                var attempts = new List<Excel.XlPictureAppearance>
                {
                    Excel.XlPictureAppearance.xlScreen,
                    Excel.XlPictureAppearance.xlPrinter,
                };

                Bitmap captured = null;
                var capturedAppearance = "printer";
                var bestScore = -1;
                Exception lastError = null;
                foreach (var appearance in attempts)
                {
                    var candidate = CaptureClipboardCandidate(range, appearance, out var error);
                    if (error != null)
                    {
                        lastError = error;
                    }

                    if (candidate == null)
                    {
                        continue;
                    }

                    var score = CountNonWhiteSamples(candidate);
                    if (score > bestScore)
                    {
                        captured?.Dispose();
                        captured = candidate;
                        bestScore = score;
                        capturedAppearance = appearance == Excel.XlPictureAppearance.xlScreen ? "screen" : "printer";
                    }
                    else
                    {
                        candidate.Dispose();
                    }
                }

                if (captured == null)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "区域截图失败：无法从剪贴板读取图像。" +
                        (lastError == null ? string.Empty : " " + lastError.Message));
                }

                using (captured)
                using (var output = AddPaddingAndScale(captured, pad, maxW, maxH))
                {
                    var tempPath = Path.Combine(Path.GetTempPath(),
                        "excelmcp_capture_" + Guid.NewGuid().ToString("N") + ".png");
                    try
                    {
                        output.Save(tempPath, ImageFormat.Png);
                        var bytes = File.ReadAllBytes(tempPath);
                        var base64 = Convert.ToBase64String(bytes);
                        var meta = new JObject
                        {
                            ["sheet"] = worksheet.Name,
                            ["address"] = RangeAddress(range),
                            ["width"] = output.Width,
                            ["height"] = output.Height,
                            ["bytes"] = bytes.Length,
                            ["mime_type"] = "image/png",
                            ["appearance"] = capturedAppearance,
                            ["note"] = "这是当前区域的截图；可用于核对排版/颜色/图表效果。",
                        };
                        if (bestScore <= 0)
                        {
                            meta["warning"] = "未检测到非白色像素：区域可能为空，或截图未捕获到内容。";
                        }

                        // Image first so clients that only inspect the first content item
                        // still display the screenshot; metadata follows as text.
                        var content = new JArray
                        {
                            new JObject
                            {
                                ["type"] = "image",
                                ["data"] = base64,
                                ["mimeType"] = "image/png",
                            },
                            new JObject
                            {
                                ["type"] = "text",
                                ["text"] = meta.ToString(Newtonsoft.Json.Formatting.None),
                            },
                        };

                        var result = new JObject
                        {
                            ["sheet"] = worksheet.Name,
                            ["address"] = RangeAddress(range),
                            ["width"] = output.Width,
                            ["height"] = output.Height,
                            ["bytes"] = bytes.Length,
                            ["appearance"] = capturedAppearance,
                            ["$content"] = content,
                        };
                        if (bestScore <= 0)
                        {
                            result["warning"] = "未检测到非白色像素：区域可能为空，或截图未捕获到内容。";
                        }

                        return result;
                    }
                    finally
                    {
                        try
                        {
                            if (File.Exists(tempPath))
                            {
                                File.Delete(tempPath);
                            }
                        }
                        catch
                        {
                            // Ignore cleanup failure.
                        }
                    }
                }
            });
        }

        private Bitmap CaptureClipboardCandidate(
            Excel.Range range,
            Excel.XlPictureAppearance appearance,
            out Exception error)
        {
            error = null;
            try
            {
                var cleared = false;
                for (var attempt = 0; attempt < 6; attempt++)
                {
                    try
                    {
                        System.Windows.Forms.Clipboard.Clear();
                    }
                    catch
                    {
                        // Clipboard temporarily locked.
                    }

                    try
                    {
                        if (!System.Windows.Forms.Clipboard.ContainsImage())
                        {
                            cleared = true;
                            break;
                        }
                    }
                    catch
                    {
                        // Clipboard temporarily locked.
                    }

                    System.Threading.Thread.Sleep(40);
                }

                if (!cleared)
                {
                    error = new InvalidOperationException("无法清空剪贴板中的旧图像");
                    return null;
                }

                dynamic dynRange = range;
                try
                {
                    dynRange.CopyPicture(appearance, Excel.XlCopyPictureFormat.xlBitmap);
                }
                catch (Exception ex)
                {
                    error = ex;
                }

                var image = TryReadClipboardImage();
                if (image == null && error == null)
                {
                    error = new InvalidOperationException("剪贴板没有图像数据");
                }

                return image;
            }
            catch (Exception ex)
            {
                error = ex;
                return null;
            }
            finally
            {
                ResetCutCopyMode();
            }
        }

        private static int CountNonWhiteSamples(Bitmap bitmap)
        {
            if (bitmap == null)
            {
                return -1;
            }

            var stepX = Math.Max(1, bitmap.Width / 80);
            var stepY = Math.Max(1, bitmap.Height / 80);
            var count = 0;
            for (var y = 0; y < bitmap.Height; y += stepY)
            {
                for (var x = 0; x < bitmap.Width; x += stepX)
                {
                    var color = bitmap.GetPixel(x, y);
                    if (color.A > 16 && (color.R < 245 || color.G < 245 || color.B < 245))
                    {
                        count++;
                    }
                }
            }

            return count;
        }

        private static Bitmap TryReadClipboardImage()
        {
            for (var attempt = 0; attempt < 15; attempt++)
            {
                try
                {
                    if (System.Windows.Forms.Clipboard.ContainsImage())
                    {
                        using (var image = System.Windows.Forms.Clipboard.GetImage())
                        {
                            if (image != null)
                            {
                                return new Bitmap(image);
                            }
                        }
                    }
                }
                catch
                {
                    // Clipboard temporarily locked; retry.
                }

                System.Threading.Thread.Sleep(60);
            }

            return null;
        }

        private static Bitmap AddPaddingAndScale(Image source, int padding, int maxWidth, int maxHeight)
        {
            var pad = Math.Max(0, padding);
            var availableWidth = Math.Max(1, maxWidth - pad * 2);
            var availableHeight = Math.Max(1, maxHeight - pad * 2);
            var scale = Math.Min(1.0, Math.Min(
                (double)availableWidth / Math.Max(1, source.Width),
                (double)availableHeight / Math.Max(1, source.Height)));
            var contentWidth = Math.Max(1, (int)Math.Round(source.Width * scale));
            var contentHeight = Math.Max(1, (int)Math.Round(source.Height * scale));

            var output = new Bitmap(contentWidth + pad * 2, contentHeight + pad * 2, PixelFormat.Format32bppArgb);
            using (var graphics = Graphics.FromImage(output))
            {
                graphics.Clear(Color.White);
                graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                graphics.SmoothingMode = SmoothingMode.HighQuality;
                graphics.DrawImage(source, new Rectangle(pad, pad, contentWidth, contentHeight));
            }

            return output;
        }

        private void ResetCutCopyMode()
        {
            try
            {
                dynamic app = _app;
                app.CutCopyMode = false;
            }
            catch
            {
                // Ignore.
            }
        }
        public JObject PreviewRangeWrite(
            string sheet,
            string address,
            JArray values,
            string mode,
            int contextChars)
        {
            return Invoke(() =>
            {
                if (values == null || values.Count == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "values 不能为空");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var matrix = JArrayToMatrix(values);
                var target = ResolveWriteTarget(range, matrix.GetLength(0), matrix.GetLength(1));

                var normalizedMode = string.Equals(mode, "formulas", StringComparison.OrdinalIgnoreCase)
                    ? "formulas"
                    : "values";
                var beforeMatrix = normalizedMode == "formulas"
                    ? ReadFormulaMatrix(target)
                    : ReadMatrix(target);
                var beforeText = ReadTextMatrix(target);
                var beforeFormulas = ReadFormulaMatrix(target);

                var maxRows = Math.Min(
                    target.Rows.Count,
                    matrix.GetLength(0));
                var maxColumns = Math.Min(
                    target.Columns.Count,
                    matrix.GetLength(1));
                var context = Math.Max(0, Math.Min(500, contextChars));

                var diffs = new JArray();
                var changed = 0;
                for (var r = 0; r < maxRows; r++)
                {
                    for (var c = 0; c < maxColumns; c++)
                    {
                        var before = beforeMatrix[r, c];
                        var after = matrix[r, c];
                        if (!CellValuesEqual(before, after))
                        {
                            changed++;
                            if (diffs.Count < 200)
                            {
                                string addressText = null;
                                try
                                {
                                    dynamic cell = target.Cells[r + 1, c + 1];
                                    addressText = RangeAddress(cell);
                                }
                                catch
                                {
                                    addressText = $"R{r + 1}C{c + 1}";
                                }

                                diffs.Add(new JObject
                                {
                                    ["address"] = addressText,
                                    ["row"] = r + 1,
                                    ["column"] = c + 1,
                                    ["before"] = ToJToken(before),
                                    ["after"] = ToJToken(after),
                                    ["before_text"] = Truncate(Convert.ToString(beforeText[r, c]), context <= 0 ? 80 : context),
                                    ["before_formula"] = ToJToken(beforeFormulas[r, c]),
                                });
                            }
                        }
                    }
                }

                return new JObject
                {
                    ["dry_run"] = true,
                    ["sheet"] = SheetNameOf(target),
                    ["address"] = RangeAddress(target),
                    ["rows"] = maxRows,
                    ["columns"] = maxColumns,
                    ["mode"] = normalizedMode,
                    ["changed_cells"] = changed,
                    ["unchanged_cells"] = maxRows * maxColumns - changed,
                    ["diffs"] = diffs,
                    ["truncated"] = changed > diffs.Count,
                    ["note"] = "未修改工作簿。确认后可用 set_range_values/set_range_formulas 写入相同区域。",
                };
            });
        }

        private Excel.Range ResolveWriteTarget(Excel.Range range, int rows, int columns)
        {
            var currentRows = range.Rows.Count;
            var currentColumns = range.Columns.Count;

            if (currentRows == rows && currentColumns == columns)
            {
                return range;
            }

            if (currentRows == 1 && currentColumns == 1)
            {
                dynamic single = range;
                return single.Resize[rows, columns];
            }

            if (rows <= currentRows && columns <= currentColumns)
            {
                dynamic topLeft = range.Cells[1, 1];
                return topLeft.Resize[rows, columns];
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                $"写入矩阵 {rows}x{columns} 与目标区域 {currentRows}x{currentColumns} 不匹配；请给出更大的区域地址或单个起始单元格。");
        }

        private static bool CellValuesEqual(object a, object b)
        {
            if (a == null || a is DBNull)
            {
                return b == null;
            }

            if (b == null)
            {
                return false;
            }

            if (a is IConvertible && b is IConvertible &&
                !(a is string) && !(b is string))
            {
                try
                {
                    var da = Convert.ToDouble(a);
                    var db = Convert.ToDouble(b);
                    return Math.Abs(da - db) < 0.0000001;
                }
                catch
                {
                    // Fall through to string comparison.
                }
            }

            return string.Equals(Convert.ToString(a), Convert.ToString(b), StringComparison.Ordinal);
        }
    }
}
