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
        JObject InsertImage(
            string path,
            string sheet,
            string anchor,
            double? left,
            double? top,
            double? width,
            double? height,
            bool keepAspect,
            string altText,
            string name);

        JObject ListShapes(string sheet);

        JObject DeleteShape(string sheet, string name, int? index);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject InsertImage(
            string path,
            string sheet,
            string anchor,
            double? left,
            double? top,
            double? width,
            double? height,
            bool keepAspect,
            string altText,
            string name)
        {
            EnsureFileExists(path, "path");
            if (width.HasValue && width.Value <= 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "图片宽度必须大于 0（省略则保持原尺寸）");
            }

            if (height.HasValue && height.Value <= 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "图片高度必须大于 0（省略则保持原尺寸）");
            }

            var fullPath = Path.GetFullPath(path);
            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? GetWorksheet(workbook, null, null)
                        : GetWorksheet(workbook, sheet, null);

                    var imageLeft = left ?? 0;
                    var imageTop = top ?? 0;
                    if (!string.IsNullOrWhiteSpace(anchor))
                    {
                        var anchorRange = ResolveRange(workbook,
                            anchor.IndexOf('!') >= 0 ? null : worksheet.Name,
                            null, anchor, false);
                        imageLeft = Convert.ToDouble(anchorRange.Left);
                        imageTop = Convert.ToDouble(anchorRange.Top);
                    }

                    var imageWidth = width.HasValue ? (float)width.Value : -1f;
                    var imageHeight = height.HasValue ? (float)height.Value : -1f;

                    var shape = worksheet.Shapes.AddPicture(
                        fullPath,
                        Microsoft.Office.Core.MsoTriState.msoFalse,
                        Microsoft.Office.Core.MsoTriState.msoTrue,
                        (float)imageLeft,
                        (float)imageTop,
                        imageWidth,
                        imageHeight);

                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        shape.Name = name.Trim();
                    }

                    if (altText != null)
                    {
                        shape.AlternativeText = altText;
                    }

                    if (keepAspect)
                    {
                        shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;
                    }

                    var info = BuildShapeInfo(shape, worksheet);
                    info["sheet"] = worksheet.Name;
                    info["anchor"] = string.IsNullOrWhiteSpace(anchor) ? null : anchor;
                    info["keep_aspect"] = keepAspect;
                    return info;
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "插入图片失败：" + ex.Message);
                }
            });
        }

        public JObject ListShapes(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = string.IsNullOrWhiteSpace(sheet)
                    ? GetWorksheet(workbook, null, null)
                    : GetWorksheet(workbook, sheet, null);
                var shapes = new JArray();
                var collection = worksheet.Shapes;
                var count = collection.Count;
                for (var i = 1; i <= count; i++)
                {
                    try
                    {
                        var shape = collection.Item(i);
                        shapes.Add(BuildShapeInfo(shape, worksheet));
                    }
                    catch (Exception ex)
                    {
                        Logger?.Warn($"读取形状失败：{ex.Message}");
                    }

                    if (shapes.Count >= 1000)
                    {
                        break;
                    }
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["count"] = shapes.Count,
                    ["shapes"] = shapes,
                };
            });
        }

        public JObject DeleteShape(string sheet, string name, int? index)
        {
            if (string.IsNullOrWhiteSpace(name) && !index.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "需要提供 name 或 index 之一来定位形状");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? GetWorksheet(workbook, null, null)
                        : GetWorksheet(workbook, sheet, null);
                    var shape = ImageFindShape(worksheet, name, index);
                    var actualName = shape.Name;
                    var actualType = shape.Type.ToString();

                    shape.Delete();

                    return new JObject
                    {
                        ["deleted"] = true,
                        ["name"] = actualName,
                        ["type"] = actualType,
                        ["sheet"] = worksheet.Name,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除形状失败：" + ex.Message);
                }
            });
        }

        private static Excel.Shape ImageFindShape(Excel.Worksheet worksheet, string name, int? index)
        {
            var shapes = worksheet.Shapes;
            if (!string.IsNullOrWhiteSpace(name))
            {
                var needle = name.Trim();
                var count = shapes.Count;
                for (var i = 1; i <= count; i++)
                {
                    var candidate = shapes.Item(i);
                    if (string.Equals(candidate.Name, needle, StringComparison.OrdinalIgnoreCase))
                    {
                        return candidate;
                    }
                }

                throw new McpToolException(McpErrorCodes.ShapeNotFound,
                    $"未找到形状/图片：{needle}。可调用 list_shapes 查看现有形状。");
            }

            if (index.HasValue)
            {
                if (index.Value < 1 || index.Value > shapes.Count)
                {
                    throw new McpToolException(McpErrorCodes.ShapeNotFound,
                        $"形状索引 {index.Value} 超出范围（1-{shapes.Count}）");
                }

                return shapes.Item(index.Value);
            }

            throw new McpToolException(McpErrorCodes.InvalidParams,
                "需要提供 name 或 index 之一来定位形状");
        }

        private JObject BuildShapeInfo(Excel.Shape shape, Excel.Worksheet worksheet)
        {
            var visible = false;
            try
            {
                visible = shape.Visible == Microsoft.Office.Core.MsoTriState.msoTrue ||
                          shape.Visible == Microsoft.Office.Core.MsoTriState.msoCTrue;
            }
            catch
            {
                // Visible may be unavailable for some shape types.
            }

            string altText = null;
            try
            {
                altText = shape.AlternativeText;
            }
            catch
            {
                // AlternativeText may be unavailable.
            }

            string type = null;
            try
            {
                type = shape.Type.ToString();
            }
            catch
            {
                // Ignore type read failure.
            }

            double left = 0;
            double top = 0;
            double width = 0;
            double height = 0;
            try
            {
                left = shape.Left;
                top = shape.Top;
                width = shape.Width;
                height = shape.Height;
            }
            catch
            {
                // Ignore size read failure.
            }

            return new JObject
            {
                ["name"] = shape.Name,
                ["sheet"] = worksheet?.Name,
                ["type"] = type,
                ["left"] = Math.Round(left, 1),
                ["top"] = Math.Round(top, 1),
                ["width"] = Math.Round(width, 1),
                ["height"] = Math.Round(height, 1),
                ["visible"] = visible,
                ["alt_text"] = altText,
            };
        }
    }
}
