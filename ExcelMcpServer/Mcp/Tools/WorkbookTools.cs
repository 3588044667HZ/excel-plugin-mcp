using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    public sealed class GetActiveWorkbookInfoTool : ToolBase
    {
        public GetActiveWorkbookInfoTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_active_workbook_info";

        public override string Group => "workbook";

        public override string Summary => "当前工作簿名称/路径/保存状态/活动表/选区";

        public override string Description =>
            "返回当前活动工作簿的名称、完整路径、保存状态、只读状态、文件格式、工作表数量、活动工作表、保护状态和当前选区地址。" +
            "修改工作簿前先用它确认目标工作簿。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => EmptySchema();

        public override JObject Execute(JObject arguments)
        {
            Logger.Debug("执行 get_active_workbook_info");
            return Service.GetActiveWorkbookInfo();
        }
    }

    public sealed class ListWorkbooksTool : ToolBase
    {
        public ListWorkbooksTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_workbooks";

        public override string Group => "workbook";

        public override string Summary => "列出所有已打开的工作簿";

        public override string Description =>
            "列出当前 Excel 中所有已打开的工作簿，返回索引、名称、完整路径、保存状态、只读状态以及是否为活动工作簿。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => EmptySchema();

        public override JObject Execute(JObject arguments)
        {
            Logger.Debug("执行 list_workbooks");
            return Service.ListWorkbooks();
        }
    }

    public sealed class NewWorkbookTool : ToolBase
    {
        public NewWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "new_workbook";

        public override string Group => "workbook";

        public override string Summary => "新建工作簿（可基于模板）并激活";

        public override string Description =>
            "新建一个空白工作簿，或基于指定模板文件新建工作簿，创建后自动激活并返回工作簿信息。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["template_path"] = Str("可选模板文件路径（.xltx/.xltm/.xlsx 等）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var templatePath = ToolArgumentValidator.OptionalString(arguments, "template_path");
            Logger.Info("执行 new_workbook");
            return Service.NewWorkbook(templatePath);
        }
    }

    public sealed class OpenWorkbookTool : ToolBase
    {
        public OpenWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "open_workbook";

        public override string Group => "workbook";

        public override string Summary => "按路径打开工作簿（可只读/密码/更新链接）";

        public override string Description =>
            "打开指定路径的工作簿，可只读打开、提供打开密码、选择是否更新外部链接。文件必须存在，打开后自动激活。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["path"] = Str("工作簿文件路径（必填，必须存在）"),
            ["read_only"] = Bool("是否只读打开（默认 false）"),
            ["password"] = Str("打开密码（可选）"),
            ["update_links"] = Bool("是否更新外部链接（默认 false）"),
        }, "path");

        public override JObject Execute(JObject arguments)
        {
            var path = ToolArgumentValidator.RequireString(arguments, "path");
            var readOnly = ToolArgumentValidator.OptionalBool(arguments, "read_only") ?? false;
            var password = ToolArgumentValidator.OptionalString(arguments, "password");
            var updateLinks = ToolArgumentValidator.OptionalBool(arguments, "update_links");
            Logger.Info($"执行 open_workbook，path={path}");
            return Service.OpenWorkbook(path, readOnly, password, updateLinks);
        }
    }

    public sealed class ActivateWorkbookTool : ToolBase
    {
        public ActivateWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "activate_workbook";

        public override string Group => "workbook";

        public override string Summary => "按名称或索引切换活动工作簿";

        public override string Description =>
            "按工作簿名称、完整路径或索引（从 1 开始）切换活动工作簿。name 和 index 至少提供一个。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工作簿名称或完整路径"),
            ["index"] = Int("工作簿索引（从 1 开始）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            Logger.Info($"执行 activate_workbook，name={name}，index={index}");
            return Service.ActivateWorkbook(name, index);
        }
    }

    public sealed class CloseWorkbookTool : ToolBase
    {
        public CloseWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "close_workbook";

        public override string Group => "workbook";

        public override string Summary => "关闭工作簿（可选保存；破坏性）";

        public override string Description =>
            "关闭指定工作簿（省略名称/索引时关闭活动工作簿）。save_changes=true 时保存；若同时提供 path，先另存为该路径再关闭。" +
            "未保存的新工作簿若要保存必须先提供 path。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工作簿名称或完整路径（省略时用活动工作簿）"),
            ["index"] = Int("工作簿索引（从 1 开始）", 1),
            ["save_changes"] = Bool("是否保存修改（默认 false）"),
            ["path"] = Str("保存/另存为路径（可选；与 save_changes 一起使用）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            var saveChanges = ToolArgumentValidator.OptionalBool(arguments, "save_changes") ?? false;
            var path = ToolArgumentValidator.OptionalString(arguments, "path");
            Logger.Info($"执行 close_workbook，name={name}，index={index}，save_changes={saveChanges}");
            return Service.CloseWorkbook(name, index, saveChanges, path);
        }
    }

    public sealed class SaveWorkbookTool : ToolBase
    {
        public SaveWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "save_workbook";

        public override string Group => "workbook";

        public override string Summary => "保存工作簿；提供 path 时另存为";

        public override string Description =>
            "保存指定工作簿（省略名称/索引时保存活动工作簿）。提供 path 时另存为该路径（按扩展名选择格式）；" +
            "未保存过的工作簿必须提供 path。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工作簿名称或完整路径（省略时用活动工作簿）"),
            ["index"] = Int("工作簿索引（从 1 开始）", 1),
            ["path"] = Str("另存为路径（可选；支持 .xlsx/.xlsm/.xlsb/.xls/.csv/.txt）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            var path = ToolArgumentValidator.OptionalString(arguments, "path");
            Logger.Info($"执行 save_workbook，name={name}，index={index}，path={path}");
            return Service.SaveWorkbook(name, index, path);
        }
    }

    public sealed class BackupWorkbookTool : ToolBase
    {
        public BackupWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "backup_workbook";

        public override string Group => "workbook";

        public override string Summary => "备份工作簿到指定或自动生成的临时路径";

        public override string Description =>
            "把工作簿备份到指定路径；省略 path 时自动生成 %TEMP%\\<工作簿名>.<时间戳><扩展名>。" +
            "未保存的工作簿通过 SaveCopyAs 复制当前内容；已保存的工作簿复制磁盘文件。返回备份路径与字节数。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工作簿名称或完整路径（省略时用活动工作簿）"),
            ["index"] = Int("工作簿索引（从 1 开始）", 1),
            ["path"] = Str("备份目标路径（可选）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.OptionalString(arguments, "name");
            var index = ToolArgumentValidator.OptionalInt(arguments, "index", 1);
            var path = ToolArgumentValidator.OptionalString(arguments, "path");
            Logger.Info($"执行 backup_workbook，name={name}，index={index}");
            return Service.BackupWorkbook(name, index, path);
        }
    }

    public sealed class ExportWorkbookPdfTool : ToolBase
    {
        public ExportWorkbookPdfTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "export_workbook_pdf";

        public override string Group => "workbook";

        public override string Summary => "导出活动工作簿为 PDF（可指定页范围）";

        public override string Description =>
            "把活动工作簿导出为 PDF 文件，可指定起始页/结束页，可选导出后打开 PDF。目录不存在时会自动创建。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["path"] = Str("PDF 输出路径（必填）"),
            ["from_page"] = Int("起始页（可选，从 1 开始）", 1),
            ["to_page"] = Int("结束页（可选，从 1 开始）", 1),
            ["open_after"] = Bool("导出后是否打开 PDF（默认 false）"),
        }, "path");

        public override JObject Execute(JObject arguments)
        {
            var path = ToolArgumentValidator.RequireString(arguments, "path");
            var fromPage = ToolArgumentValidator.OptionalInt(arguments, "from_page", 1);
            var toPage = ToolArgumentValidator.OptionalInt(arguments, "to_page", 1);
            var openAfter = ToolArgumentValidator.OptionalBool(arguments, "open_after") ?? false;
            Logger.Info($"执行 export_workbook_pdf，path={path}");
            return Service.ExportWorkbookPdf(path, fromPage, toPage, openAfter);
        }
    }

    public sealed class GetWorkbookPropertiesTool : ToolBase
    {
        public GetWorkbookPropertiesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_workbook_properties";

        public override string Group => "workbook";

        public override string Summary => "读取工作簿内置/自定义文档属性";

        public override string Description =>
            "读取活动工作簿的内置文档属性（Title/Author/Subject/Keywords/Comments/Category/Company/Manager/LastAuthor/Created/Modified）" +
            "以及全部自定义文档属性。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => EmptySchema();

        public override JObject Execute(JObject arguments)
        {
            Logger.Debug("执行 get_workbook_properties");
            return Service.GetWorkbookProperties();
        }
    }

    public sealed class SetWorkbookPropertiesTool : ToolBase
    {
        public SetWorkbookPropertiesTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_workbook_properties";

        public override string Group => "workbook";

        public override string Summary => "设置工作簿内置/自定义文档属性";

        public override string Description =>
            "设置活动工作簿的文档属性。builtin 中只设置已存在的内置属性，未知属性会被忽略并在 warnings 中提示；" +
            "custom 中已存在的自定义属性会更新，不存在的会自动新增。返回设置后的属性。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["builtin"] = Obj("内置文档属性对象（如 {\"Title\":\"报告\",\"Author\":\"张三\"}）"),
            ["custom"] = Obj("自定义文档属性对象（不存在时自动新增）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var builtin = ToolArgumentValidator.OptionalObject(arguments, "builtin");
            var custom = ToolArgumentValidator.OptionalObject(arguments, "custom");
            Logger.Info("执行 set_workbook_properties");
            return Service.SetWorkbookProperties(builtin, custom);
        }
    }

    public sealed class SetWorkbookProtectionTool : ToolBase
    {
        public SetWorkbookProtectionTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "set_workbook_protection";

        public override string Group => "workbook";

        public override string Summary => "保护/取消保护工作簿结构或窗口（破坏性）";

        public override string Description =>
            "保护或取消保护活动工作簿。action=protect 时可设置密码、是否保护结构（默认 true）和窗口（默认 false）；" +
            "action=unprotect 时提供原密码。";

        public override bool IsDestructive => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["action"] = Str("操作", "protect", "unprotect"),
            ["password"] = Str("密码（可选；取消保护时提供原密码）"),
            ["structure"] = Bool("是否保护结构（默认 true）"),
            ["windows"] = Bool("是否保护窗口（默认 false）"),
        }, "action");

        public override JObject Execute(JObject arguments)
        {
            var action = ToolArgumentValidator.RequireEnum(arguments, "action", "protect", "unprotect");
            var password = ToolArgumentValidator.OptionalString(arguments, "password");
            var structure = ToolArgumentValidator.OptionalBool(arguments, "structure") ?? true;
            var windows = ToolArgumentValidator.OptionalBool(arguments, "windows") ?? false;
            Logger.Info($"执行 set_workbook_protection，action={action}");
            return Service.SetWorkbookProtection(action, password, structure, windows);
        }
    }

    public sealed class CalculateWorkbookTool : ToolBase
    {
        public CalculateWorkbookTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "calculate_workbook";

        public override string Group => "workbook";

        public override string Summary => "立即计算工作簿（可切换计算模式）";

        public override string Description =>
            "立即重新计算活动工作簿。可先切换计算模式（automatic/manual/semiautomatic，省略时保持当前模式）；" +
            "full=true 时执行完整重算，否则只计算需要计算的单元格。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["mode"] = Str("计算模式（省略时保持当前模式）", "automatic", "manual", "semiautomatic"),
            ["full"] = Bool("是否完整重算（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var mode = ToolArgumentValidator.OptionalEnum(arguments, "mode", null,
                "automatic", "manual", "semiautomatic");
            var full = ToolArgumentValidator.OptionalBool(arguments, "full") ?? false;
            Logger.Info($"执行 calculate_workbook，mode={mode}，full={full}");
            return Service.CalculateWorkbook(mode, full);
        }
    }
}
