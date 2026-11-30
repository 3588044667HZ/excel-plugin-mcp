using System;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject AddComment(string sheet, string address, string text, bool overwrite, bool visible);

        JObject ListComments(string sheet);

        JObject DeleteComment(string sheet, string address, bool all);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject AddComment(string sheet, string address, string text, bool overwrite, bool visible)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "批注文本不能为空");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var range = ResolveRange(workbook, sheet, null, address, false);
                    var comment = range.Comment;

                    if (comment != null)
                    {
                        if (!overwrite)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                $"单元格 {RangeAddress(range)} 已存在批注；如需覆盖请设置 overwrite=true。");
                        }

                        comment.Text(text, Type.Missing, true);
                    }
                    else
                    {
                        comment = range.AddComment(text);
                    }

                    if (comment != null)
                    {
                        comment.Visible = visible;
                    }

                    return BuildCommentInfo(comment, range);
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "添加批注失败：" + ex.Message);
                }
            });
        }

        public JObject ListComments(string sheet)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = string.IsNullOrWhiteSpace(sheet)
                    ? GetWorksheet(workbook, null, null)
                    : GetWorksheet(workbook, sheet, null);
                var comments = new JArray();
                var collection = worksheet.Comments;
                var count = collection.Count;
                for (var i = 1; i <= count; i++)
                {
                    if (comments.Count >= 200)
                    {
                        break;
                    }

                    try
                    {
                        var comment = collection.Item(i);
                        Excel.Range parentRange = null;
                        try
                        {
                            parentRange = comment.Parent as Excel.Range;
                        }
                        catch
                        {
                            // Parent may not be a range.
                        }

                        comments.Add(BuildCommentInfo(comment, parentRange));
                    }
                    catch (Exception ex)
                    {
                        Logger?.Warn($"读取批注失败：{ex.Message}");
                    }
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["count"] = comments.Count,
                    ["total"] = count,
                    ["truncated"] = count > comments.Count,
                    ["comments"] = comments,
                };
            });
        }

        public JObject DeleteComment(string sheet, string address, bool all)
        {
            if (!all && string.IsNullOrWhiteSpace(address))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "需要提供 address，或将 all 设为 true 删除整张工作表的批注");
            }

            return WithSuspended(() =>
            {
                try
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var worksheet = string.IsNullOrWhiteSpace(sheet)
                        ? GetWorksheet(workbook, null, null)
                        : GetWorksheet(workbook, sheet, null);

                    if (all)
                    {
                        var deleted = 0;
                        var collection = worksheet.Comments;
                        while (collection.Count > 0)
                        {
                            collection.Item(1).Delete();
                            deleted++;
                            if (deleted >= 5000)
                            {
                                break;
                            }
                        }

                        return new JObject
                        {
                            ["deleted"] = true,
                            ["count"] = deleted,
                            ["sheet"] = worksheet.Name,
                            ["all"] = true,
                        };
                    }

                    var range = ResolveRange(workbook, worksheet.Name, null, address, false);
                    var comment = range.Comment;
                    if (comment == null)
                    {
                        throw new McpToolException(McpErrorCodes.CommentNotFound,
                            $"区域 {RangeAddress(range)} 没有批注。");
                    }

                    var commentAddress = RangeAddress(range);
                    comment.Delete();

                    return new JObject
                    {
                        ["deleted"] = true,
                        ["count"] = 1,
                        ["sheet"] = worksheet.Name,
                        ["address"] = commentAddress,
                    };
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除批注失败：" + ex.Message);
                }
            });
        }

        private JObject BuildCommentInfo(Excel.Comment comment, Excel.Range range)
        {
            if (comment == null)
            {
                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["author"] = null,
                    ["text"] = null,
                    ["visible"] = false,
                };
            }

            string text = null;
            try
            {
                text = comment.Text(Type.Missing, Type.Missing, Type.Missing);
            }
            catch (Exception ex)
            {
                Logger?.Warn($"读取批注文本失败：{ex.Message}");
            }

            string author = null;
            try
            {
                author = comment.Author;
            }
            catch
            {
                // Author is read-only and may be unavailable.
            }

            var visible = false;
            try
            {
                visible = comment.Visible;
            }
            catch
            {
                // Ignore.
            }

            return new JObject
            {
                ["sheet"] = SheetNameOf(range),
                ["address"] = RangeAddress(range),
                ["author"] = author,
                ["text"] = Truncate(text, 2000),
                ["visible"] = visible,
            };
        }
    }
}
