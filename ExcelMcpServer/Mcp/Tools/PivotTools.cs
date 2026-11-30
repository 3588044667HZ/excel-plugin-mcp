using System;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    internal static class PivotValueArguments
    {
        public static JArray Parse(JObject arguments)
        {
            var token = arguments["values"];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type != JTokenType.Array)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "参数 values 必须是数组");
            }

            var result = new JArray();
            foreach (var item in (JArray)token)
            {
                if (item.Type == JTokenType.String)
                {
                    var field = item.Value<string>().Trim();
                    if (field.Length == 0)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "values 的字段名不能为空");
                    }

                    result.Add(new JObject
                    {
                        ["field"] = field,
                        ["function"] = "sum",
                        ["number_format"] = null,
                    });
                    continue;
                }

                var obj = item as JObject;
                if (obj == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "values 的元素必须是字段名字符串，或 {field,function,number_format} 对象");
                }

                var fieldToken = obj["field"];
                if (fieldToken == null || fieldToken.Type != JTokenType.String ||
                    string.IsNullOrWhiteSpace(fieldToken.Value<string>()))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "values 的对象元素必须包含非空字符串 field");
                }

                var function = "sum";
                var functionToken = obj["function"];
                if (functionToken != null && functionToken.Type != JTokenType.Null)
                {
                    if (functionToken.Type != JTokenType.String)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "values 的 function 必须是字符串");
                    }

                    function = functionToken.Value<string>().Trim().ToLowerInvariant();
                    if (function == "avg")
                    {
                        function = "average";
                    }

                    if (function != "sum" && function != "count" && function != "average" &&
                        function != "max" && function != "min")
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"不支持的聚合函数：'{function}'（支持 sum/count/average/max/min）");
                    }
                }

                string numberFormat = null;
                var formatToken = obj["number_format"];
                if (formatToken != null && formatToken.Type != JTokenType.Null)
                {
                    if (formatToken.Type != JTokenType.String)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "values 的 number_format 必须是字符串");
                    }

                    numberFormat = formatToken.Value<string>();
                }

                result.Add(new JObject
                {
                    ["field"] = fieldToken.Value<string>().Trim(),
                    ["function"] = function,
                    ["number_format"] = numberFormat,
                });
            }

            return result;
        }
    }

    /// <summary>Create a PivotTable from a source range at a destination range.</summary>
    public sealed class CreatePivotTableTool : ToolBase
    {
        public CreatePivotTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "create_pivot_table";

        public override string Group => "pivot";

        public override string Summary => "由源区域创建透视表（行/列/值/筛选字段）";

        public override string Description =>
            "在指定位置创建透视表并要求源数据区域包含表头。rows/columns/filters 为字段名数组；" +
            "values 的元素可以是字段名字符串（默认 sum），或 {field,function,number_format} 对象，" +
            "function 支持 sum/count/average/max/min。destination_address 可用 Sheet2!A1 指定其他工作表。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("源数据所在工作表名（必填）"),
            ["source_address"] = Str("源数据区域地址（必填，包含表头，如 A1:D100）"),
            ["destination_address"] = Str("目标位置（必填，如 F3 或 Sheet2!A1）"),
            ["name"] = Str("透视表名称（默认 Pivot_<时间戳>）"),
            ["rows"] = StrArray("行字段名数组"),
            ["columns"] = StrArray("列字段名数组"),
            ["values"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "值字段数组：字段名字符串，或 {field,function,number_format} 对象",
                ["items"] = new JObject
                {
                    ["type"] = new JArray { "string", "object" },
                },
            },
            ["filters"] = StrArray("筛选（页）字段名数组"),
        }, "sheet", "source_address", "destination_address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var sourceAddress = ToolArgumentValidator.RequireString(arguments, "source_address");
            var destinationAddress = ToolArgumentValidator.RequireString(arguments, "destination_address");
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var rows = ToolArgumentValidator.OptionalStringArray(arguments, "rows");
            var columns = ToolArgumentValidator.OptionalStringArray(arguments, "columns");
            var filters = ToolArgumentValidator.OptionalStringArray(arguments, "filters");
            var values = PivotValueArguments.Parse(arguments);

            Logger.Debug($"执行 create_pivot_table，sheet={sheet}，source={sourceAddress}，dest={destinationAddress}");
            return Service.CreatePivotTable(sheet, sourceAddress, destinationAddress, name, rows, columns, values, filters);
        }
    }

    /// <summary>List PivotTables on one worksheet or across all worksheets.</summary>
    public sealed class ListPivotTablesTool : ToolBase
    {
        public ListPivotTablesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_pivot_tables";

        public override string Group => "pivot";

        public override string Summary => "透视表清单（名称/工作表/表格/行/列/数据区域）";

        public override string Description =>
            "列出透视表：名称、所在工作表、整表范围、行区域、列区域与数据区域。" +
            "省略 sheet 时列出所有工作表的透视表。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时列出所有工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 list_pivot_tables，sheet={sheet ?? "(全部)"}");
            return Service.ListPivotTables(sheet);
        }
    }

    /// <summary>Update an existing PivotTable layout.</summary>
    public sealed class UpdatePivotTableTool : ToolBase
    {
        public UpdatePivotTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "update_pivot_table";

        public override string Group => "pivot";

        public override string Summary => "调整透视表字段/聚合/数字格式并刷新";

        public override string Description =>
            "按名称定位透视表并重建字段布局：传入的 rows/columns/values/filters 会替换现有布局，" +
            "未传入的类别将被清空。values 规则同 create_pivot_table。默认刷新透视表。" +
            "省略 sheet 时在所有工作表查找。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("透视表名称（必填）"),
            ["sheet"] = Str("工作表名（省略时在所有工作表查找）"),
            ["rows"] = StrArray("行字段名数组"),
            ["columns"] = StrArray("列字段名数组"),
            ["values"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "值字段数组：字段名字符串，或 {field,function,number_format} 对象",
                ["items"] = new JObject
                {
                    ["type"] = new JArray { "string", "object" },
                },
            },
            ["filters"] = StrArray("筛选（页）字段名数组"),
            ["refresh"] = Bool("重建后是否刷新（默认 true）"),
        }, "name");

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.RequireString(arguments, "name");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var rows = ToolArgumentValidator.OptionalStringArray(arguments, "rows");
            var columns = ToolArgumentValidator.OptionalStringArray(arguments, "columns");
            var filters = ToolArgumentValidator.OptionalStringArray(arguments, "filters");
            var values = PivotValueArguments.Parse(arguments);
            var refresh = ToolArgumentValidator.OptionalBool(arguments, "refresh") ?? true;

            Logger.Debug($"执行 update_pivot_table，name={name}，sheet={sheet ?? "(全部)"}");
            return Service.UpdatePivotTable(name, sheet, rows, columns, values, filters, refresh);
        }
    }

    /// <summary>Delete a PivotTable (destructive).</summary>
    public sealed class DeletePivotTableTool : ToolBase
    {
        public DeletePivotTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_pivot_table";

        public override string Group => "pivot";

        public override string Summary => "删除透视表（破坏性操作）";

        public override string Description =>
            "按名称删除透视表并清空其占用区域。破坏性操作；省略 sheet 时在所有工作表查找。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("透视表名称（必填）"),
            ["sheet"] = Str("工作表名（省略时在所有工作表查找）"),
        }, "name");

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.RequireString(arguments, "name");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 delete_pivot_table，name={name}，sheet={sheet ?? "(全部)"}");
            return Service.DeletePivotTable(name, sheet);
        }
    }
}
