using System;
using System.IO;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject GetPageSetup(string sheet);

        JObject SetPageSetup(
            string sheet,
            string orientation,
            string paperSize,
            int? zoom,
            string printArea,
            string printTitleRows,
            string printTitleColumns,
            double? leftMargin,
            double? rightMargin,
            double? topMargin,
            double? bottomMargin,
            bool? centerHorizontally,
            bool? printGridlines,
            bool? printHeadings);

        JObject ExportSheetPdf(string sheet, string path, bool openAfter);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject GetPageSetup(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = string.IsNullOrWhiteSpace(sheet)
                    ? GetWorksheet(workbook, null, null)
                    : GetWorksheet(workbook, sheet, null);
                return BuildPageSetupInfo(worksheet);
            });
        }

        public JObject SetPageSetup(
            string sheet,
            string orientation,
            string paperSize,
            int? zoom,
            string printArea,
            string printTitleRows,
            string printTitleColumns,
            double? leftMargin,
            double? rightMargin,
            double? topMargin,
            double? bottomMargin,
            bool? centerHorizontally,
            bool? printGridlines,
            bool? printHeadings)
        {
            if (zoom.HasValue && (zoom.Value < 10 || zoom.Value > 400))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缩放比例必须在 10-400 之间");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? GetWorksheet(workbook, null, null)
                        : GetWorksheet(workbook, sheet, null);
                    var pageSetup = worksheet.PageSetup;

                    if (!string.IsNullOrWhiteSpace(orientation))
                    {
                        pageSetup.Orientation = PageParseOrientation(orientation);
                    }

                    if (!string.IsNullOrWhiteSpace(paperSize))
                    {
                        pageSetup.PaperSize = PageParsePaperSize(paperSize);
                    }

                    if (zoom.HasValue)
                    {
                        pageSetup.Zoom = zoom.Value;
                    }

                    if (printArea != null)
                    {
                        pageSetup.PrintArea = printArea.Trim();
                    }

                    if (printTitleRows != null)
                    {
                        pageSetup.PrintTitleRows = printTitleRows.Trim();
                    }

                    if (printTitleColumns != null)
                    {
                        pageSetup.PrintTitleColumns = printTitleColumns.Trim();
                    }

                    if (leftMargin.HasValue) pageSetup.LeftMargin = leftMargin.Value;
                    if (rightMargin.HasValue) pageSetup.RightMargin = rightMargin.Value;
                    if (topMargin.HasValue) pageSetup.TopMargin = topMargin.Value;
                    if (bottomMargin.HasValue) pageSetup.BottomMargin = bottomMargin.Value;
                    if (centerHorizontally.HasValue)
                    {
                        pageSetup.CenterHorizontally = centerHorizontally.Value;
                    }

                    if (printGridlines.HasValue) pageSetup.PrintGridlines = printGridlines.Value;
                    if (printHeadings.HasValue) pageSetup.PrintHeadings = printHeadings.Value;

                    return BuildPageSetupInfo(worksheet);
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "设置页面设置失败：" + ex.Message);
                }
            });
        }

        public JObject ExportSheetPdf(string sheet, string path, bool openAfter)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：path");
            }

            var fullPath = Path.GetFullPath(path);
            if (string.IsNullOrEmpty(Path.GetExtension(fullPath)))
            {
                fullPath += ".pdf";
            }

            EnsureDirectoryFor(fullPath);

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? GetWorksheet(workbook, null, null)
                        : GetWorksheet(workbook, sheet, null);

                    worksheet.ExportAsFixedFormat(
                        Excel.XlFixedFormatType.xlTypePDF,
                        fullPath,
                        Type.Missing,
                        true,
                        false,
                        Type.Missing,
                        Type.Missing,
                        openAfter,
                        Type.Missing);

                    var info = new FileInfo(fullPath);
                    if (!info.Exists)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "PDF 导出未生成文件：" + fullPath);
                    }

                    return new JObject
                    {
                        ["path"] = fullPath,
                        ["size"] = info.Length,
                        ["sheet"] = worksheet.Name,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "导出 PDF 失败：" + ex.Message);
                }
            });
        }

        private JObject BuildPageSetupInfo(Excel.Worksheet worksheet)
        {
            var pageSetup = worksheet.PageSetup;
            var info = new JObject
            {
                ["sheet"] = worksheet.Name,
            };

            try
            {
                info["orientation"] = pageSetup.Orientation == Excel.XlPageOrientation.xlLandscape
                    ? "landscape"
                    : "portrait";
            }
            catch
            {
                info["orientation"] = null;
            }

            try
            {
                info["paper_size"] = pageSetup.PaperSize.ToString();
                info["paper_size_value"] = (int)pageSetup.PaperSize;
            }
            catch
            {
                info["paper_size"] = null;
                info["paper_size_value"] = null;
            }

            try
            {
                info["zoom"] = ToJToken(pageSetup.Zoom);
            }
            catch
            {
                info["zoom"] = null;
            }

            try
            {
                info["print_area"] = pageSetup.PrintArea ?? string.Empty;
            }
            catch
            {
                info["print_area"] = null;
            }

            try
            {
                info["print_title_rows"] = pageSetup.PrintTitleRows ?? string.Empty;
            }
            catch
            {
                info["print_title_rows"] = null;
            }

            try
            {
                info["print_title_columns"] = pageSetup.PrintTitleColumns ?? string.Empty;
            }
            catch
            {
                info["print_title_columns"] = null;
            }

            try
            {
                info["margins"] = new JObject
                {
                    ["left"] = Math.Round(pageSetup.LeftMargin, 2),
                    ["right"] = Math.Round(pageSetup.RightMargin, 2),
                    ["top"] = Math.Round(pageSetup.TopMargin, 2),
                    ["bottom"] = Math.Round(pageSetup.BottomMargin, 2),
                };
            }
            catch
            {
                info["margins"] = null;
            }

            try
            {
                info["center_horizontally"] = pageSetup.CenterHorizontally;
            }
            catch
            {
                info["center_horizontally"] = null;
            }

            try
            {
                info["print_gridlines"] = pageSetup.PrintGridlines;
            }
            catch
            {
                info["print_gridlines"] = null;
            }

            try
            {
                info["print_headings"] = pageSetup.PrintHeadings;
            }
            catch
            {
                info["print_headings"] = null;
            }

            return info;
        }

        private static Excel.XlPageOrientation PageParseOrientation(string text)
        {
            var raw = (text ?? string.Empty).Trim();
            Excel.XlPageOrientation parsed;
            if (Enum.TryParse(raw, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlPageOrientation), parsed))
            {
                return parsed;
            }

            var key = PageNormalizeKey(raw);
            if (Enum.TryParse("xl" + key, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlPageOrientation), parsed))
            {
                return parsed;
            }

            switch (key)
            {
                case "portrait":
                    return Excel.XlPageOrientation.xlPortrait;
                case "landscape":
                    return Excel.XlPageOrientation.xlLandscape;
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                $"无效的页面方向：'{text}'。支持 portrait/landscape。");
        }

        private static Excel.XlPaperSize PageParsePaperSize(string text)
        {
            var raw = (text ?? string.Empty).Trim();
            Excel.XlPaperSize parsed;
            if (Enum.TryParse(raw, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlPaperSize), parsed))
            {
                return parsed;
            }

            int numeric;
            if (int.TryParse(raw, out numeric) &&
                Enum.IsDefined(typeof(Excel.XlPaperSize), numeric))
            {
                return (Excel.XlPaperSize)numeric;
            }

            var key = PageNormalizeKey(raw);
            if (Enum.TryParse("xlPaper" + key, true, out parsed) &&
                Enum.IsDefined(typeof(Excel.XlPaperSize), parsed))
            {
                return parsed;
            }

            throw new McpToolException(McpErrorCodes.UnsupportedType,
                $"不支持的纸张大小：'{text}'。可使用 A4/A3/A5/Letter/Legal 等名称、xlPaperA4，或对应的整数值。");
        }

        private static string PageNormalizeKey(string text)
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

            if (key.StartsWith("paper", StringComparison.Ordinal) && key.Length > 5)
            {
                key = key.Substring(5);
            }

            return key;
        }
    }
}
