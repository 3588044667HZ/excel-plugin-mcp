using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>Convert a range into an Excel ListObject table.</summary>
    public sealed class CreateTableTool : ToolBase
    {
        public CreateTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "create_table";

        public override string Group => "table";

        public override string Summary => "区域转表格（名称/样式/表头/条纹/总计行）";

        public override string Description =>
            "把指定区域转换为 Excel 表格（ListObject）。可指定名称（工作簿内唯一）、表格样式、" +
            "是否含表头、是否显示总计行以及行/列条纹、首列/末列强调。返回表格名称、范围、行数、列数和样式。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名"),
            ["address"] = Str("要转换为表格的区域地址（如 A1:C10）"),
            ["name"] = Str("表格名称（可选；工作簿内唯一）"),
            ["style"] = Str("表格样式，如 TableStyleMedium2"),
            ["has_headers"] = Bool("首行是否为表头（默认 true）"),
            ["show_totals"] = Bool("是否显示总计行（默认 false）"),
            ["row_stripes"] = Bool("是否启用行条纹（默认 true）"),
            ["column_stripes"] = Bool("是否启用列条纹（默认 false）"),
            ["first_column"] = Bool("是否强调首列（默认 false）"),
            ["last_column"] = Bool("是否强调末列（默认 false）"),
        }, "sheet", "address");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var address = ToolArgumentValidator.RequireString(arguments, "address");
            var name = TableToolArguments.OptionalNonEmpty(arguments, "name");
            var style = TableToolArguments.OptionalNonEmpty(arguments, "style");
            var hasHeaders = ToolArgumentValidator.OptionalBool(arguments, "has_headers") ?? true;
            var showTotals = ToolArgumentValidator.OptionalBool(arguments, "show_totals") ?? false;
            var rowStripes = ToolArgumentValidator.OptionalBool(arguments, "row_stripes") ?? true;
            var columnStripes = ToolArgumentValidator.OptionalBool(arguments, "column_stripes") ?? false;
            var firstColumn = ToolArgumentValidator.OptionalBool(arguments, "first_column") ?? false;
            var lastColumn = ToolArgumentValidator.OptionalBool(arguments, "last_column") ?? false;
            Logger.Debug($"执行 create_table，address={address}");
            return Service.CreateTable(sheet, address, name, style, hasHeaders, showTotals,
                rowStripes, columnStripes, firstColumn, lastColumn);
        }
    }

    /// <summary>List tables on a worksheet.</summary>
    public sealed class ListTablesTool : ToolBase
    {
        public ListTablesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_tables";

        public override string Group => "table";

        public override string Summary => "列出工作表中的表格（名称/范围/行数/样式）";

        public override string Description =>
            "列出指定工作表中的所有表格（ListObject）：名称、范围、行数、列数、样式和总计行状态。" +
            "sheet 省略时使用当前工作表。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时使用当前工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug("执行 list_tables");
            return Service.ListTables(sheet);
        }
    }

    /// <summary>Read table header, data and totals rows.</summary>
    public sealed class GetTableDataTool : ToolBase
    {
        public GetTableDataTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_table_data";

        public override string Group => "table";

        public override string Summary => "读取表格表头/数据/总计行";

        public override string Description =>
            "按名称读取表格的表头行、数据主体和总计行（无表头/总计行时返回空数组）。" +
            "sheet 省略时会在工作簿内按名称查找表格。返回 {name,sheet,range,rows,columns,header,data,totals}。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["sheet"] = Str("工作表名（可选；省略时按名称在工作簿内查找）"),
        }, "table");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 get_table_data，table={table}");
            return Service.GetTableData(table, sheet);
        }
    }

    /// <summary>Append rows to a table, optionally filling data.</summary>
    public sealed class AddTableRowsTool : ToolBase
    {
        public AddTableRowsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "add_table_rows";

        public override string Group => "table";

        public override string Summary => "向表格追加行（可写入数据）";

        public override string Description =>
            "向表格追加 count 行（默认 1，最多 1000）。可选 data 二维数组写入新行，" +
            "data 行数必须与 count 一致、列数必须与表格列数一致。返回追加后的总行数。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["count"] = Int("追加行数（默认 1）", 1, 1000),
            ["data"] = Matrix("新行的二维数据（可选；行数需与 count 一致）"),
            ["sheet"] = Str("工作表名（可选）"),
        }, "table");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var count = ToolArgumentValidator.OptionalInt(arguments, "count", 1, 1000) ?? 1;
            var data = arguments["data"] == null || arguments["data"].Type == JTokenType.Null
                ? null
                : ToolArgumentValidator.RequireMatrix(arguments, "data");
            if (data != null && data.Count != count)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"data 行数 {data.Count} 与 count={count} 不一致");
            }

            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 add_table_rows，table={table}，count={count}");
            return Service.AddTableRows(table, count, data, sheet);
        }
    }

    /// <summary>Delete rows from a table (destructive).</summary>
    public sealed class DeleteTableRowsTool : ToolBase
    {
        public DeleteTableRowsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_table_rows";

        public override string Group => "table";

        public override string Summary => "删除表格数据行（从 start 起 count 行）";

        public override string Description =>
            "删除表格中从 start（从 1 开始，默认 1）起的 count 行（默认 1）。" +
            "删除前会校验范围不超过表格行数；操作会移除这些行的数据，无法通过本工具撤销。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["start"] = Int("起始行号（从 1 开始，默认 1）", 1),
            ["count"] = Int("删除行数（默认 1）", 1, 1000),
            ["sheet"] = Str("工作表名（可选）"),
        }, "table");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var start = ToolArgumentValidator.OptionalInt(arguments, "start", 1) ?? 1;
            var count = ToolArgumentValidator.OptionalInt(arguments, "count", 1, 1000) ?? 1;
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 delete_table_rows，table={table}，start={start}，count={count}");
            return Service.DeleteTableRows(table, start, count, sheet);
        }
    }

    /// <summary>Resize a table to a new range.</summary>
    public sealed class ResizeTableTool : ToolBase
    {
        public ResizeTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "resize_table";

        public override string Group => "table";

        public override string Summary => "调整表格区域（列数必须保持不变）";

        public override string Description =>
            "把表格调整到新的区域地址。新区域必须与表格在同一工作表，且列数与当前表格列数一致。" +
            "返回调整后的表格信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["new_address"] = Str("新的区域地址（如 A1:D20）"),
            ["sheet"] = Str("工作表名（可选）"),
        }, "table", "new_address");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var newAddress = ToolArgumentValidator.RequireString(arguments, "new_address");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 resize_table，table={table}，new_address={newAddress}");
            return Service.ResizeTable(table, newAddress, sheet);
        }
    }

    /// <summary>Update table name/style/options.</summary>
    public sealed class SetTableOptionsTool : ToolBase
    {
        public SetTableOptionsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_table_options";

        public override string Group => "table";

        public override string Summary => "修改表格名称/样式/条纹/首末列/总计行";

        public override string Description =>
            "修改表格的可选设置：名称（工作簿内唯一）、样式、总计行、行/列条纹、首列/末列强调。" +
            "只修改传入的字段。返回更新后的表格信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["name"] = Str("新表格名称（可选）"),
            ["style"] = Str("表格样式（可选），如 TableStyleMedium2"),
            ["show_totals"] = Bool("是否显示总计行"),
            ["row_stripes"] = Bool("是否启用行条纹"),
            ["column_stripes"] = Bool("是否启用列条纹"),
            ["first_column"] = Bool("是否强调首列"),
            ["last_column"] = Bool("是否强调末列"),
            ["sheet"] = Str("工作表名（可选）"),
        }, "table");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var name = TableToolArguments.OptionalNonEmpty(arguments, "name");
            var style = TableToolArguments.OptionalNonEmpty(arguments, "style");
            var showTotals = ToolArgumentValidator.OptionalBool(arguments, "show_totals");
            var rowStripes = ToolArgumentValidator.OptionalBool(arguments, "row_stripes");
            var columnStripes = ToolArgumentValidator.OptionalBool(arguments, "column_stripes");
            var firstColumn = ToolArgumentValidator.OptionalBool(arguments, "first_column");
            var lastColumn = ToolArgumentValidator.OptionalBool(arguments, "last_column");
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 set_table_options，table={table}");
            return Service.SetTableOptions(table, name, style, showTotals, rowStripes,
                columnStripes, firstColumn, lastColumn, sheet);
        }
    }

    /// <summary>Delete a table, optionally keeping its data (destructive).</summary>
    public sealed class DeleteTableTool : ToolBase
    {
        public DeleteTableTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_table";

        public override string Group => "table";

        public override string Summary => "删除表格（默认保留数据并转回普通区域）";

        public override string Description =>
            "删除表格。keep_data=true（默认）时表格转回普通区域并保留数据；" +
            "keep_data=false 时连同单元格数据一起删除。此操作不可通过本工具撤销。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["table"] = Str("表格名称"),
            ["keep_data"] = Bool("是否保留数据（默认 true）"),
            ["sheet"] = Str("工作表名（可选）"),
        }, "table");

        public override JObject Execute(JObject arguments)
        {
            var table = ToolArgumentValidator.RequireString(arguments, "table");
            var keepData = ToolArgumentValidator.OptionalBool(arguments, "keep_data") ?? true;
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 delete_table，table={table}，keep_data={keepData}");
            return Service.DeleteTable(table, keepData, sheet);
        }
    }

    internal static class TableToolArguments
    {
        public static string OptionalNonEmpty(JObject arguments, string name)
        {
            var value = ToolArgumentValidator.OptionalString(arguments, name);
            if (value != null && value.Length == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"参数 {name} 不能为空字符串");
            }

            return value;
        }
    }
}
