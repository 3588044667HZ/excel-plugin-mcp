using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    public sealed class ListWorksheetsTool : ToolBase
    {
        public ListWorksheetsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_worksheets";

        public override string Group => "worksheet";

        public override string Summary => "列出工作簿的工作表（名称/索引/可见性/已用区域/表/保护）";

        public override string Description =>
            "列出指定工作簿（省略时用活动工作簿）中的全部工作表，返回名称、索引、可见性、已用区域、表格数量、图表数量、" +
            "透视表数量、标签颜色和保护状态。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工作簿名称或完整路径（省略时用活动工作簿）"),
            ["index"] = Int("工作簿索引（从 1 开始）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            Logger.Debug($"执行 list_worksheets，workbook={name}，index={index}");
            return Service.ListWorksheets(name, index);
        }
    }

    public sealed class GetWorksheetInfoTool : ToolBase
    {
        public GetWorksheetInfoTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_worksheet_info";

        public override string Group => "worksheet";

        public override string Summary => "单个工作表的详细信息（含已用区域与当前选区）";

        public override string Description =>
            "返回活动工作簿中指定工作表（省略时用当前工作表）的详细信息：名称、索引、可见性、已用区域地址与行列数、" +
            "表格/图表/透视表数量、标签颜色、保护状态，以及该表上的当前选区地址。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时用当前工作表）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            Logger.Debug($"执行 get_worksheet_info，sheet={sheet}");
            return Service.GetWorksheetInfo(sheet);
        }
    }

    public sealed class AddWorksheetTool : ToolBase
    {
        public AddWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "add_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "新建工作表（可指定位置与数量）";

        public override string Description =>
            "在活动工作簿中新建一张或多张工作表，可指定名称、插入到某个工作表之前或之后（二者只能选一个）以及数量（1-100）。" +
            "创建后激活并返回第一张新工作表的信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("新工作表名称（可选；仅用于第一张）"),
            ["before"] = Str("插入到该工作表之前（可选）"),
            ["after"] = Str("插入到该工作表之后（可选）"),
            ["count"] = Int("新建数量（默认 1，最大 100）", 1, 100),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var before = ToolArgumentValidator.OptionalString(arguments, "before");
            var after = ToolArgumentValidator.OptionalString(arguments, "after");
            var count = ToolArgumentValidator.OptionalInt(arguments, "count", 1, 100) ?? 1;
            Logger.Info($"执行 add_worksheet，name={name}，count={count}");
            return Service.AddWorksheet(name, before, after, count);
        }
    }

    public sealed class DeleteWorksheetTool : ToolBase
    {
        public DeleteWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "delete_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "删除工作表（不允许删到没有可见表；破坏性）";

        public override string Description =>
            "删除活动工作簿中的指定工作表。若该表是最后一个可见工作表则拒绝删除，避免工作簿没有可见内容。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("要删除的工作表名（必填）"),
        }, "sheet");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            Logger.Info($"执行 delete_worksheet，sheet={sheet}");
            return Service.DeleteWorksheet(sheet);
        }
    }

    public sealed class RenameWorksheetTool : ToolBase
    {
        public RenameWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "rename_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "重命名工作表（1-31 字符，禁止特殊字符）";

        public override string Description =>
            "重命名活动工作簿中的指定工作表。新名称长度 1-31，且不能包含 [ ] : * ? / \\ 等字符，也不能与已有工作表重名。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("要重命名的工作表名（必填）"),
            ["new_name"] = Str("新工作表名（必填，1-31 字符）"),
        }, "sheet", "new_name");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var newName = ToolArgumentValidator.RequireString(arguments, "new_name");
            Logger.Info($"执行 rename_worksheet，sheet={sheet}，new_name={newName}");
            return Service.RenameWorksheet(sheet, newName);
        }
    }

    public sealed class ActivateWorksheetTool : ToolBase
    {
        public ActivateWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "activate_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "激活工作表并返回上下文";

        public override string Description =>
            "激活活动工作簿中的指定工作表，返回工作表信息以及激活后的选区地址。隐藏的工作表无法直接激活。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("要激活的工作表名（必填）"),
        }, "sheet");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            Logger.Info($"执行 activate_worksheet，sheet={sheet}");
            return Service.ActivateWorksheet(sheet);
        }
    }

    public sealed class CopyWorksheetTool : ToolBase
    {
        public CopyWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "copy_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "复制工作表到指定位置或新工作簿";

        public override string Description =>
            "复制活动工作簿中的指定工作表。提供 before 或 after 时复制到同一工作簿的对应位置；" +
            "二者都不提供时，Excel 会把副本放入一个新工作簿。可选 new_name 重命名副本。返回目标工作簿的工作表数量和新表信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("要复制的工作表名（必填）"),
            ["before"] = Str("复制到该工作表之前（可选）"),
            ["after"] = Str("复制到该工作表之后（可选）"),
            ["new_name"] = Str("副本的新名称（可选）"),
        }, "sheet");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var before = ToolArgumentValidator.OptionalString(arguments, "before");
            var after = ToolArgumentValidator.OptionalString(arguments, "after");
            var newName = ToolArgumentValidator.OptionalString(arguments, "new_name");
            Logger.Info($"执行 copy_worksheet，sheet={sheet}，new_name={newName}");
            return Service.CopyWorksheet(sheet, before, after, newName);
        }
    }

    public sealed class MoveWorksheetTool : ToolBase
    {
        public MoveWorksheetTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "move_worksheet";

        public override string Group => "worksheet";

        public override string Summary => "移动工作表到指定位置";

        public override string Description =>
            "移动活动工作簿中的指定工作表到某个工作表之前或之后（二者只能选一个）。" +
            "二者都不提供时，Excel 会把工作表移动到新工作簿。返回移动后的工作表信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("要移动的工作表名（必填）"),
            ["before"] = Str("移动到该工作表之前（可选）"),
            ["after"] = Str("移动到该工作表之后（可选）"),
        }, "sheet");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var before = ToolArgumentValidator.OptionalString(arguments, "before");
            var after = ToolArgumentValidator.OptionalString(arguments, "after");
            Logger.Info($"执行 move_worksheet，sheet={sheet}，before={before}，after={after}");
            return Service.MoveWorksheet(sheet, before, after);
        }
    }

    public sealed class SetWorksheetVisibilityTool : ToolBase
    {
        public SetWorksheetVisibilityTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_worksheet_visibility";

        public override string Group => "worksheet";

        public override string Summary => "设置工作表可见性（visible/hidden/veryHidden）";

        public override string Description =>
            "设置工作表可见性。隐藏最后一个可见工作表会被拒绝，以免工作簿没有任何可见内容。veryHidden 只能通过 VBA/此工具恢复。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（必填）"),
            ["visibility"] = Str("可见性", "visible", "hidden", "veryHidden"),
        }, "sheet", "visibility");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var visibility = ToolArgumentValidator.RequireEnum(arguments, "visibility",
                "visible", "hidden", "veryHidden");
            Logger.Info($"执行 set_worksheet_visibility，sheet={sheet}，visibility={visibility}");
            return Service.SetWorksheetVisibility(sheet, visibility);
        }
    }

    public sealed class SetWorksheetTabColorTool : ToolBase
    {
        public SetWorksheetTabColorTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_worksheet_tab_color";

        public override string Group => "worksheet";

        public override string Summary => "设置/清除工作表标签颜色";

        public override string Description =>
            "设置指定工作表的标签颜色（支持 #RRGGBB、颜色名或常用中文颜色名）；color 省略或为空时清除标签颜色。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（必填）"),
            ["color"] = Str("标签颜色（#RRGGBB/颜色名；省略或为空时清除）"),
        }, "sheet");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.RequireString(arguments, "sheet");
            var color = ToolArgumentValidator.OptionalString(arguments, "color");
            Logger.Info($"执行 set_worksheet_tab_color，sheet={sheet}，color={color}");
            return Service.SetWorksheetTabColor(sheet, color);
        }
    }

    public sealed class FreezePanesTool : ToolBase
    {
        public FreezePanesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "freeze_panes";

        public override string Group => "worksheet";

        public override string Summary => "冻结/取消冻结窗格（按行数与列数）";

        public override string Description =>
            "激活指定工作表并设置冻结窗格：rows 为要冻结的顶部行数，columns 为要冻结的左侧列数；" +
            "两者均为 0 时取消冻结。冻结位置以当前窗口为准。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时用当前工作表）"),
            ["rows"] = Int("冻结的顶部行数（默认 0）", 0),
            ["columns"] = Int("冻结的左侧列数（默认 0）", 0),
        });

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var rows = ToolArgumentValidator.OptionalInt(arguments, "rows", 0) ?? 0;
            var columns = ToolArgumentValidator.OptionalInt(arguments, "columns", 0) ?? 0;
            Logger.Info($"执行 freeze_panes，sheet={sheet}，rows={rows}，columns={columns}");
            return Service.FreezePanes(sheet, rows, columns);
        }
    }

    public sealed class SetWorksheetProtectionTool : ToolBase
    {
        public SetWorksheetProtectionTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_worksheet_protection";

        public override string Group => "worksheet";

        public override string Summary => "保护/取消保护工作表（破坏性）";

        public override string Description =>
            "保护或取消保护指定工作表（省略工作表时用当前工作表）。action=protect 时可提供密码；" +
            "action=unprotect 时提供原密码。返回工作表保护状态。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["sheet"] = Str("工作表名（省略时用当前工作表）"),
            ["action"] = Str("操作", "protect", "unprotect"),
            ["password"] = Str("密码（可选；取消保护时提供原密码）"),
        }, "action");

        public override JObject Execute(JObject arguments)
        {
            var sheet = ToolArgumentValidator.OptionalString(arguments, "sheet");
            var action = ToolArgumentValidator.RequireEnum(arguments, "action", "protect", "unprotect");
            var password = ToolArgumentValidator.OptionalString(arguments, "password");
            Logger.Info($"执行 set_worksheet_protection，sheet={sheet}，action={action}");
            return Service.SetWorksheetProtection(sheet, action, password);
        }
    }
}
