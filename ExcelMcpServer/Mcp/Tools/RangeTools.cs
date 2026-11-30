using System.Text.RegularExpressions;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Read values, formulas, display text and number formats from a range.</summary>
    public sealed class GetRangeValuesTool : ToolBase
    {
        public GetRangeValuesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_range_values";

        public override string Group => "range";

        public override string Summary => "读取区域值（可选公式/显示文本/数字格式）";

        public override string Description =>
            "读取指定区域的二维值矩阵；可选返回公式、显示文本和每个单元格的数字格式。" +
            "sheet/address 省略时使用当前工作表或当前选区。区域超过 max_cells 会报错，请拆分区域。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（如 A1:C10；省略时使用当前选区）"),
            ["include_formulas"] = Bool("是否返回公式（默认 false）"),
            ["include_text"] = Bool("是否返回显示文本（默认 false）"),
            ["include_number_formats"] = Bool("是否返回每个单元格的数字格式（默认 false）"),
            ["max_cells"] = Int("最多读取的单元格数（默认 2000，范围 1-50000）", 1, 50000),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var includeFormulas = ToolArgumentValidator.OptionalBool(arguments, "include_formulas") ?? false;
            var includeText = ToolArgumentValidator.OptionalBool(arguments, "include_text") ?? false;
            var includeNumberFormats = ToolArgumentValidator.OptionalBool(arguments, "include_number_formats") ?? false;
            var maxCells = ToolArgumentValidator.OptionalInt(arguments, "max_cells", 1, 50000) ?? 2000;
            Logger.Debug($"执行 get_range_values，sheet={sheet}，address={address}");
            return Service.GetRangeValues(sheet, address, includeFormulas, includeText, includeNumberFormats, maxCells);
        }
    }

    /// <summary>Describe a range: address, size, merge state, styles and protection flags.</summary>
    public sealed class GetRangeInfoTool : ToolBase
    {
        public GetRangeInfoTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_range_info";

        public override string Group => "range";

        public override string Summary => "读取区域信息（地址/行列数/合并/公式标志）";

        public override string Description =>
            "返回区域地址、行列数、单元格数、是否含公式、是否合并、合并区域地址、数字格式和区域块数。" +
            "include_preview=true 时附带不超过 100 个单元格的值预览。address 省略时使用当前选区。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["address"] = Str("区域地址（省略时使用当前选区）"),
            ["include_preview"] = Bool("是否附带值预览（默认 false，最多 100 个单元格）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var address = ToolArgumentValidator.OptionalString(arguments, "address");
            var includePreview = ToolArgumentValidator.OptionalBool(arguments, "include_preview") ?? false;
            Logger.Debug($"执行 get_range_info，sheet={sheet}，address={address}");
            return Service.GetRangeInfo(sheet, address, includePreview);
        }
    }

    /// <summary>Write a 2D matrix of values or formulas into a range.</summary>
    public sealed class SetRangeValuesTool : ToolBase
    {
        public SetRangeValuesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_range_values";

        public override string Group => "range";

        public override string Summary => "写入二维值或公式（自动按矩阵尺寸调整目标区域）";

        public override string Description =>
            "把二维数组写入指定区域；mode=values 写入值，mode=formulas 写入 A1 公式。" +
            "目标为单个单元格时按 values 尺寸自动扩展；矩阵与目标区域不匹配会报错。可同时设置数字格式。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("目标区域地址（如 A1 或 A1:C10）"),
            ["values"] = Matrix("待写入的二维数组"),
            ["mode"] = Str("写入模式", "values", "formulas"),
            ["number_format"] = Str("可选数字格式（如 0.00、#,##0、yyyy-mm-dd）"),
        }, "sheet", "address", "values");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var values = ToolArgumentValidator.RequireMatrix(arguments, "values");
            var mode = ToolArgumentValidator.OptionalEnum(arguments, "mode", "values", "values", "formulas");
            var numberFormat = ToolArgumentValidator.OptionalString(arguments, "number_format");
            Logger.Debug($"执行 set_range_values，address={address}，mode={mode}");
            return Service.SetRangeValues(sheet, address, values, mode, numberFormat);
        }
    }

    /// <summary>Write a 2D matrix of A1-style formulas into a range.</summary>
    public sealed class SetRangeFormulasTool : ToolBase
    {
        public SetRangeFormulasTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_range_formulas";

        public override string Group => "range";

        public override string Summary => "写入二维公式（A1 样式）";

        public override string Description =>
            "把二维公式数组写入指定区域（A1 样式，如 =SUM(A1:A3)）。目标为单个单元格时按 values 尺寸自动扩展；" +
            "可同时设置数字格式。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("目标区域地址（如 A1 或 A1:C10）"),
            ["values"] = Matrix("待写入的二维公式数组（字符串，A1 样式）"),
            ["number_format"] = Str("可选数字格式（如 0.00、#,##0、yyyy-mm-dd）"),
        }, "sheet", "address", "values");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var values = ToolArgumentValidator.RequireMatrix(arguments, "values");
            var numberFormat = ToolArgumentValidator.OptionalString(arguments, "number_format");
            Logger.Debug($"执行 set_range_formulas，address={address}");
            return Service.SetRangeFormulas(sheet, address, values, numberFormat);
        }
    }

    /// <summary>Clear contents, formats, comments or everything in a range.</summary>
    public sealed class ClearRangeTool : ToolBase
    {
        public ClearRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "clear_range";

        public override string Group => "range";

        public override string Summary => "清除区域的内容/格式/批注/全部";

        public override string Description =>
            "清除指定区域：mode=contents 清内容，formats 清格式，comments 清批注，all 全部清除。破坏性操作。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["mode"] = Str("清除模式", "contents", "formats", "comments", "all"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var mode = ToolArgumentValidator.OptionalEnum(arguments, "mode", "all",
                "contents", "formats", "comments", "all");
            Logger.Debug($"执行 clear_range，address={address}，mode={mode}");
            return Service.ClearRange(sheet, address, mode);
        }
    }

    /// <summary>Copy a range to another location (all, values, formulas or formats).</summary>
    public sealed class CopyRangeTool : ToolBase
    {
        public CopyRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "copy_range";

        public override string Group => "range";

        public override string Summary => "复制区域到目标位置（全部/值/公式/格式）";

        public override string Description =>
            "把源区域复制到目标区域：mode=all 复制全部，values 只写值，formulas 只写公式，formats 只复制格式。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["source_sheet"] = Str("源工作表名"),
            ["source_address"] = Str("源区域地址"),
            ["destination_sheet"] = Str("目标工作表名"),
            ["destination_address"] = Str("目标区域地址（单个单元格会按源尺寸扩展）"),
            ["mode"] = Str("复制模式", "all", "values", "formulas", "formats"),
        }, "source_sheet", "source_address", "destination_sheet", "destination_address");

        public override JObject Execute(JObject arguments)
        {
            var sourceSheet = ToolArgumentValidator.RequireString(arguments, "source_sheet");
            var sourceAddress = ToolArgumentValidator.RequireString(arguments, "source_address");
            var destinationSheet = ToolArgumentValidator.RequireString(arguments, "destination_sheet");
            var destinationAddress = ToolArgumentValidator.RequireString(arguments, "destination_address");
            var mode = ToolArgumentValidator.OptionalEnum(arguments, "mode", "all",
                "all", "values", "formulas", "formats");
            Logger.Debug($"执行 copy_range，{sourceSheet}!{sourceAddress} -> {destinationSheet}!{destinationAddress}");
            return Service.CopyRange(sourceSheet, sourceAddress, destinationSheet, destinationAddress, mode);
        }
    }

    /// <summary>Insert cells, rows or columns with a shift direction.</summary>
    public sealed class InsertCellsTool : ToolBase
    {
        public InsertCellsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_cells";

        public override string Group => "range";

        public override string Summary => "插入单元格/行/列";

        public override string Description =>
            "在指定区域插入单元格（mode=cells）、整行（rows）或整列（columns）。" +
            "shift 为 down/right，count 为行/列插入数量（默认 1）。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["mode"] = Str("插入对象", "cells", "rows", "columns"),
            ["shift"] = Str("移动方向", "down", "right"),
            ["count"] = Int("插入行/列数量（默认 1）", 1, 10000),
        }, "sheet", "address", "mode");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var mode = ToolArgumentValidator.RequireEnum(arguments, "mode", "cells", "rows", "columns");
            var shift = ToolArgumentValidator.OptionalEnum(arguments, "shift", "down", "down", "right");
            var count = ToolArgumentValidator.OptionalInt(arguments, "count", 1, 10000) ?? 1;
            Logger.Debug($"执行 insert_cells，address={address}，mode={mode}");
            return Service.InsertCells(sheet, address, mode, shift, count);
        }
    }

    /// <summary>Delete cells, rows or columns with a shift direction.</summary>
    public sealed class DeleteCellsTool : ToolBase
    {
        public DeleteCellsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_cells";

        public override string Group => "range";

        public override string Summary => "删除单元格/行/列";

        public override string Description =>
            "删除指定区域的单元格（mode=cells）、整行（rows）或整列（columns）。" +
            "shift 为 up/left，count 为行/列删除数量（默认 1）。破坏性操作。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["mode"] = Str("删除对象", "cells", "rows", "columns"),
            ["shift"] = Str("移动方向", "up", "left"),
            ["count"] = Int("删除行/列数量（默认 1）", 1, 10000),
        }, "sheet", "address", "mode");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var mode = ToolArgumentValidator.RequireEnum(arguments, "mode", "cells", "rows", "columns");
            var shift = ToolArgumentValidator.OptionalEnum(arguments, "shift", "up", "up", "left");
            var count = ToolArgumentValidator.OptionalInt(arguments, "count", 1, 10000) ?? 1;
            Logger.Debug($"执行 delete_cells，address={address}，mode={mode}");
            return Service.DeleteCells(sheet, address, mode, shift, count);
        }
    }

    /// <summary>Merge a range, optionally across rows/columns and centered.</summary>
    public sealed class MergeCellsTool : ToolBase
    {
        public MergeCellsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "merge_cells";

        public override string Group => "range";

        public override string Summary => "合并单元格（可跨行跨列/居中）";

        public override string Description =>
            "合并指定区域；across=true 时按行分别合并；center=true（默认）时水平/垂直居中。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["across"] = Bool("是否按行分别合并（默认 false）"),
            ["center"] = Bool("是否居中（默认 true）"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var across = ToolArgumentValidator.OptionalBool(arguments, "across") ?? false;
            var center = ToolArgumentValidator.OptionalBool(arguments, "center") ?? true;
            Logger.Debug($"执行 merge_cells，address={address}");
            return Service.MergeCells(sheet, address, across, center);
        }
    }

    /// <summary>Unmerge a merged range.</summary>
    public sealed class UnmergeCellsTool : ToolBase
    {
        public UnmergeCellsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "unmerge_cells";

        public override string Group => "range";

        public override string Summary => "取消合并单元格";

        public override string Description => "取消指定区域的合并。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            Logger.Debug($"执行 unmerge_cells，address={address}");
            return Service.UnmergeCells(sheet, address);
        }
    }

    /// <summary>Find text in values or formulas and return matching cells.</summary>
    public sealed class FindInRangeTool : ToolBase
    {
        public FindInRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "find_in_range";

        public override string Group => "range";

        public override string Summary => "在区域中查找文本/公式";

        public override string Description =>
            "在指定区域中查找文本，返回匹配单元格的地址、行列、值、显示文本和公式。" +
            "look_in=values/formulas；支持区分大小写、整格匹配和最大结果数。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("查找区域地址"),
            ["find"] = Str("要查找的文本"),
            ["look_in"] = Str("查找范围", "values", "formulas"),
            ["match_case"] = Bool("是否区分大小写（默认 false）"),
            ["match_whole"] = Bool("是否整格匹配（默认 false）"),
            ["max_results"] = Int("最多返回结果数（默认 100，最大 500）", 1, 500),
        }, "sheet", "address", "find");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var find = ToolArgumentValidator.RequireString(arguments, "find");
            var lookIn = ToolArgumentValidator.OptionalEnum(arguments, "look_in", "values", "values", "formulas");
            var matchCase = ToolArgumentValidator.OptionalBool(arguments, "match_case") ?? false;
            var matchWhole = ToolArgumentValidator.OptionalBool(arguments, "match_whole") ?? false;
            var maxResults = ToolArgumentValidator.OptionalInt(arguments, "max_results", 1, 500) ?? 100;
            Logger.Debug($"执行 find_in_range，address={address}，find={find}");
            return Service.FindInRange(sheet, address, find, lookIn, matchCase, matchWhole, maxResults);
        }
    }

    /// <summary>Find and replace text in a range (all or first match).</summary>
    public sealed class ReplaceInRangeTool : ToolBase
    {
        public ReplaceInRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "replace_in_range";

        public override string Group => "range";

        public override string Summary => "在区域中查找替换（全部/首个）";

        public override string Description =>
            "在指定区域中查找并替换文本；replace_all=true（默认）替换全部，false 只替换首个匹配。" +
            "支持区分大小写和整格匹配。破坏性操作。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["find"] = Str("要查找的文本"),
            ["replace"] = Str("替换文本"),
            ["match_case"] = Bool("是否区分大小写（默认 false）"),
            ["match_whole"] = Bool("是否整格匹配（默认 false）"),
            ["replace_all"] = Bool("是否替换全部（默认 true）"),
        }, "sheet", "address", "find", "replace");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var find = ToolArgumentValidator.RequireString(arguments, "find");
            var replace = ToolArgumentValidator.OptionalString(arguments, "replace") ?? string.Empty;
            var matchCase = ToolArgumentValidator.OptionalBool(arguments, "match_case") ?? false;
            var matchWhole = ToolArgumentValidator.OptionalBool(arguments, "match_whole") ?? false;
            var replaceAll = ToolArgumentValidator.OptionalBool(arguments, "replace_all") ?? true;
            Logger.Debug($"执行 replace_in_range，address={address}，find={find}");
            return Service.ReplaceInRange(sheet, address, find, replace, matchCase, matchWhole, replaceAll);
        }
    }

    /// <summary>Create a workbook-level defined name.</summary>
    public sealed class CreateNamedRangeTool : ToolBase
    {
        private static readonly Regex NamePattern = new Regex(@"^[\p{L}_][\p{L}\p{Nd}_.]*$", RegexOptions.Compiled);

        public CreateNamedRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "create_named_range";

        public override string Group => "range";

        public override string Summary => "创建命名区域（定义名称）";

        public override string Description =>
            "创建或更新工作簿级定义名称。name 必须以字母或下划线开头，只能包含字母、数字、下划线或点；" +
            "提供 sheet 且 refers_to 不含 ! 时会自动加上工作表前缀。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("名称（字母/下划线开头，不含空格）"),
            ["refers_to"] = Str("引用（如 A1:C10 或 =Sheet1!$A$1:$C$10）"),
            ["sheet"] = Str("可选工作表名（refers_to 不含 ! 时自动添加）"),
        }, "name", "refers_to");

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.RequireString(arguments, "name");
            var refersTo = ToolArgumentValidator.RequireString(arguments, "refers_to");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            if (name.Length > 255 || !NamePattern.IsMatch(name))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"无效的名称 '{name}'：必须以字母或下划线开头，只能包含字母、数字、下划线或点，且不能包含空格。");
            }

            Logger.Debug($"执行 create_named_range，name={name}");
            return Service.CreateNamedRange(name, refersTo, sheet);
        }
    }

    /// <summary>List defined names in a workbook.</summary>
    public sealed class ListNamedRangesTool : ToolBase
    {
        public ListNamedRangesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_named_ranges";

        public override string Group => "range";

        public override string Summary => "列出工作簿中的命名区域";

        public override string Description =>
            "列出指定工作簿（默认当前工作簿）的定义名称，返回名称、引用公式、引用区域地址和可见性。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["workbook"] = Str("工作簿名或完整路径（省略时使用当前工作簿）"),
            ["index"] = Int("工作簿索引（1 开始，优先于 workbook）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var workbook = ToolArgumentValidator.OptionalString(arguments, "workbook");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            Logger.Debug("执行 list_named_ranges");
            return Service.ListNamedRanges(workbook, index);
        }
    }

    /// <summary>Delete a workbook-level defined name.</summary>
    public sealed class DeleteNamedRangeTool : ToolBase
    {
        public DeleteNamedRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_named_range";

        public override string Group => "range";

        public override string Summary => "删除命名区域（定义名称）";

        public override string Description => "删除当前工作簿中的指定定义名称。破坏性操作。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("要删除的名称"),
        }, "name");

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.RequireString(arguments, "name");
            Logger.Debug($"执行 delete_named_range，name={name}");
            return Service.DeleteNamedRange(name);
        }
    }

    /// <summary>Read the used range of a worksheet.</summary>
    public sealed class GetUsedRangeTool : ToolBase
    {
        public GetUsedRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_used_range";

        public override string Group => "range";

        public override string Summary => "读取工作表的已用区域";

        public override string Description =>
            "返回指定工作表 UsedRange 的地址、行列数、单元格数等信息；include_values=true 时附带值矩阵。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["include_values"] = Bool("是否返回值矩阵（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var includeValues = ToolArgumentValidator.OptionalBool(arguments, "include_values") ?? false;
            Logger.Debug($"执行 get_used_range，sheet={sheet}");
            return Service.GetUsedRange(sheet, includeValues);
        }
    }
}
