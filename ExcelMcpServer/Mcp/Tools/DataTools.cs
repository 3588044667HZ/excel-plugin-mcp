using System;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Sort a range by one or more columns.</summary>
    public sealed class SortRangeTool : ToolBase
    {
        public SortRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "sort_range";

        public override string Group => "data";

        public override string Summary => "多键排序区域（列/方向/表头/排序方式）";

        public override string Description =>
            "按一个或多个键对区域排序。keys 按顺序应用，column 为区域内的 1-based 列号；" +
            "order=asc/desc；data_option=text/number/date。header 表示首行是否为表头。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("排序区域地址"),
            ["keys"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "排序键数组（按顺序应用）",
                ["minItems"] = 1,
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["column"] = Int("排序列（1 表示区域第一列）", 1),
                        ["order"] = Str("排序方向", "asc", "desc"),
                        ["data_option"] = Str("数据类型", "text", "number", "date"),
                    },
                    ["required"] = new JArray("column"),
                },
            },
            ["header"] = Bool("首行是否为表头（默认 true）"),
            ["match_case"] = Bool("是否区分大小写（默认 false）"),
        }, "sheet", "address", "keys");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var keys = ToolArgumentValidator.RequireArray(arguments, "keys");
            if (keys.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "keys 不能为空");
            }

            foreach (var token in keys)
            {
                var key = token as JObject;
                if (key == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "keys 的元素必须是对象");
                }

                ToolArgumentValidator.RequireInt(key, "column", 1);
                ToolArgumentValidator.OptionalEnum(key, "order", "asc", "asc", "desc");
                ToolArgumentValidator.OptionalEnum(key, "data_option", "text", "text", "number", "date");
            }

            var header = ToolArgumentValidator.OptionalBool(arguments, "header") ?? true;
            var matchCase = ToolArgumentValidator.OptionalBool(arguments, "match_case") ?? false;
            Logger.Debug($"执行 sort_range，address={address}，keys={keys.Count}");
            return Service.SortRange(sheet, address, keys, header, matchCase);
        }
    }

    /// <summary>Apply an AutoFilter to a range.</summary>
    public sealed class FilterRangeTool : ToolBase
    {
        public FilterRangeTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "filter_range";

        public override string Group => "data";

        public override string Summary => "自动筛选（字段/条件/操作符）";

        public override string Description =>
            "对区域应用自动筛选。field 为 1-based 列号；operator 支持 equals/notEquals/contains/" +
            "notContains/beginsWith/endsWith/greater/greaterEqual/less/lessEqual/between；between 需要 criteria2。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("筛选区域地址（含表头）"),
            ["field"] = Int("筛选字段（1 表示区域第一列）", 1),
            ["criteria1"] = Str("筛选条件 1"),
            ["operator"] = Str("筛选操作符", "equals", "notEquals", "contains", "notContains",
                "beginsWith", "endsWith", "greater", "greaterEqual", "less", "lessEqual", "between"),
            ["criteria2"] = Str("筛选条件 2（operator=between 时必填）"),
            ["visible_dropdown"] = Bool("是否显示筛选下拉箭头（默认 true）"),
        }, "sheet", "address", "field", "criteria1");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var field = ToolArgumentValidator.RequireInt(arguments, "field", 1);
            var criteria1 = ToolArgumentValidator.RequireString(arguments, "criteria1");
            var validationOperator = ToolArgumentValidator.OptionalEnum(arguments, "operator", "equals",
                "equals", "notEquals", "contains", "notContains", "beginsWith", "endsWith",
                "greater", "greaterEqual", "less", "lessEqual", "between");
            var criteria2 = ToolArgumentValidator.OptionalString(arguments, "criteria2");
            if (string.Equals(validationOperator, "between", StringComparison.OrdinalIgnoreCase) &&
                string.IsNullOrEmpty(criteria2))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "operator=between 时必须提供 criteria2");
            }

            var visibleDropdown = ToolArgumentValidator.OptionalBool(arguments, "visible_dropdown") ?? true;
            Logger.Debug($"执行 filter_range，address={address}，field={field}，operator={validationOperator}");
            return Service.FilterRange(sheet, address, field, criteria1, validationOperator, criteria2, visibleDropdown);
        }
    }

    /// <summary>Clear an AutoFilter (show all rows and/or remove the filter).</summary>
    public sealed class ClearFilterTool : ToolBase
    {
        public ClearFilterTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "clear_filter";

        public override string Group => "data";

        public override string Summary => "清除筛选（显示全部/移除筛选）";

        public override string Description =>
            "清除当前工作表的筛选：先显示全部数据；remove=true（默认）时同时移除筛选按钮。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
            ["remove"] = Bool("是否移除筛选（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var remove = ToolArgumentValidator.OptionalBool(arguments, "remove") ?? true;
            Logger.Debug($"执行 clear_filter，sheet={sheet}");
            return Service.ClearFilter(sheet, remove);
        }
    }

    /// <summary>Remove duplicate rows from a range.</summary>
    public sealed class RemoveDuplicatesTool : ToolBase
    {
        public RemoveDuplicatesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "remove_duplicates";

        public override string Group => "data";

        public override string Summary => "按列删除重复行";

        public override string Description =>
            "按指定列（1-based 列号数组，省略时使用全部列）删除区域中的重复行；header 为 yes/no/guess。破坏性操作。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["columns"] = IntArray("参与去重的列号数组（1-based，省略时使用全部列）"),
            ["header"] = Str("是否包含表头", "yes", "no", "guess"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var columns = ToolArgumentValidator.OptionalIntArray(arguments, "columns");
            if (columns != null)
            {
                foreach (var column in columns)
                {
                    if (column < 1)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams, "columns 的列号必须从 1 开始");
                    }
                }
            }

            var header = ToolArgumentValidator.OptionalEnum(arguments, "header", "guess", "yes", "no", "guess");
            Logger.Debug($"执行 remove_duplicates，address={address}");
            return Service.RemoveDuplicates(sheet, address,
                columns == null ? null : new JArray(columns),
                header);
        }
    }

    /// <summary>Split text in a column into multiple columns.</summary>
    public sealed class TextToColumnsTool : ToolBase
    {
        public TextToColumnsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "text_to_columns";

        public override string Group => "data";

        public override string Summary => "按分隔符分列";

        public override string Description =>
            "把区域文本按分隔符拆分到多列。delimiters 可包含 tab/semicolon/comma/space，也可用 other_char 指定其他字符；" +
            "destination 为可选的目标起始单元格。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("要分列的区域地址"),
            ["delimiters"] = StrArray("分隔符数组（tab/semicolon/comma/space）"),
            ["other_char"] = Str("其他分隔符（单个字符）"),
            ["consecutive"] = Bool("是否将连续分隔符视为一个（默认 false）"),
            ["destination"] = Str("可选目标起始单元格（如 D1 或 Sheet2!A1）"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var delimiters = ToolArgumentValidator.OptionalStringArray(arguments, "delimiters");
            var otherChar = ToolArgumentValidator.OptionalString(arguments, "other_char");
            var consecutive = ToolArgumentValidator.OptionalBool(arguments, "consecutive") ?? false;
            var destination = ToolArgumentValidator.OptionalString(arguments, "destination");

            if ((delimiters == null || delimiters.Count == 0) && string.IsNullOrEmpty(otherChar))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "请至少提供 delimiters 或 other_char 中的一个分隔符");
            }

            if (delimiters != null)
            {
                foreach (var delimiter in delimiters)
                {
                    var name = delimiter.ToLowerInvariant();
                    if (name != "tab" && name != "semicolon" && name != "comma" && name != "space")
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"不支持的分隔符：{delimiter}（可选 tab/semicolon/comma/space）");
                    }
                }
            }

            Logger.Debug($"执行 text_to_columns，address={address}");
            return Service.TextToColumns(sheet, address,
                delimiters == null ? null : new JArray(delimiters),
                otherChar, consecutive, destination);
        }
    }

    /// <summary>Set, clear or read data validation on a range.</summary>
    public sealed class DataValidationTool : ToolBase
    {
        public DataValidationTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "data_validation";

        public override string Group => "data";

        public override string Summary => "设置/清除/读取数据验证";

        public override string Description =>
            "action=set 设置数据验证（list/whole/decimal/date/time/textLength/custom），clear 清除，" +
            "get 读取当前设置。list 可用 list_source 指定逗号列表或区域。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["action"] = Str("操作", "set", "clear", "get"),
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("区域地址"),
            ["type"] = Str("验证类型", "list", "whole", "decimal", "date", "time", "textLength", "custom"),
            ["operator"] = Str("比较操作符", "between", "equal", "notEqual", "greater", "less", "greaterEqual", "lessEqual"),
            ["formula1"] = Str("公式 1（如 1、=A1:A10、\"a,b,c\"）"),
            ["formula2"] = Str("公式 2（between 时的上限）"),
            ["list_source"] = Str("列表来源（逗号分隔文本或区域引用）"),
            ["ignore_blank"] = Bool("是否忽略空值（默认 true）"),
            ["in_cell_dropdown"] = Bool("list 类型是否显示下拉箭头（默认 true）"),
            ["error_title"] = Str("错误提示标题"),
            ["error_message"] = Str("错误提示内容"),
            ["input_title"] = Str("输入提示标题"),
            ["input_message"] = Str("输入提示内容"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var action = ToolArgumentValidator.OptionalEnum(arguments, "action", "set", "set", "clear", "get");
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var type = ToolArgumentValidator.OptionalEnum(arguments, "type", "list",
                "list", "whole", "decimal", "date", "time", "textLength", "custom");
            var validationOperator = ToolArgumentValidator.OptionalEnum(arguments, "operator", "between",
                "between", "equal", "notEqual", "greater", "less", "greaterEqual", "lessEqual");
            var formula1 = ToolArgumentValidator.OptionalString(arguments, "formula1");
            var formula2 = ToolArgumentValidator.OptionalString(arguments, "formula2");
            var listSource = ToolArgumentValidator.OptionalString(arguments, "list_source");
            var ignoreBlank = ToolArgumentValidator.OptionalBool(arguments, "ignore_blank") ?? true;
            var inCellDropdown = ToolArgumentValidator.OptionalBool(arguments, "in_cell_dropdown") ?? true;
            var errorTitle = ToolArgumentValidator.OptionalString(arguments, "error_title");
            var errorMessage = ToolArgumentValidator.OptionalString(arguments, "error_message");
            var inputTitle = ToolArgumentValidator.OptionalString(arguments, "input_title");
            var inputMessage = ToolArgumentValidator.OptionalString(arguments, "input_message");

            if (action == "set" && type == "list" &&
                string.IsNullOrEmpty(formula1) && string.IsNullOrEmpty(listSource))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "list 类型的数据验证需要 formula1 或 list_source");
            }

            Logger.Debug($"执行 data_validation，action={action}，address={address}");
            return Service.DataValidation(
                action, sheet, address, type, validationOperator,
                formula1, formula2, listSource,
                ignoreBlank, inCellDropdown,
                errorTitle, errorMessage, inputTitle, inputMessage);
        }
    }
}
