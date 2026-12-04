using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>
    /// Discovers all ITool implementations via reflection, groups them for
    /// progressive disclosure, and produces tools/list definitions and catalogs.
    /// Tools are immutable after construction; the unlocked-group set is mutable.
    /// </summary>
    public sealed class ToolRegistry
    {
        private static readonly string[] GroupOrder =
        {
            "gateway", "collab", "workbook", "worksheet", "range", "data",
            "format", "table", "chart", "pivot", "image", "comment", "page",
        };

        private static readonly Dictionary<string, string> GroupDescriptions =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "gateway", "渐进式披露网关：列目录、按需取 schema、调用任意工具" },
                { "collab", "人机协作：上下文、提问、审批、选中/高亮、截图、写入预览" },
                { "workbook", "工作簿：打开/新建/保存/备份/属性/保护/PDF/计算" },
                { "worksheet", "工作表：增删改名/复制移动/可见性/保护/冻结窗格" },
                { "range", "单元格区域：读写/公式/清除/复制/插删/合并/查找替换/名称" },
                { "data", "数据整理：排序/筛选/去重/分列/数据验证" },
                { "format", "格式：字体/颜色/边框/对齐/数字格式/行列尺寸/条件格式" },
                { "table", "表格（ListObject）：创建/读取/增删行/调整/样式/转普通区域" },
                { "chart", "图表：创建/列出/修改/删除" },
                { "pivot", "透视表：创建/列出/修改/刷新/删除" },
                { "image", "图片与形状：插入/列出/删除" },
                { "comment", "批注：添加/列出/删除" },
                { "page", "页面：页面设置/打印区域/单表导出 PDF" },
            };

        /// <summary>Tools always exposed in gateway mode (15).</summary>
        private static readonly string[] CoreToolNames =
        {
            "list_tool_groups",
            "describe_tools",
            "call_tool",
            "call_tools",
            "get_user_context",
            "ask_user",
            "notify_user",
            "select_range",
            "capture_range_image",
            "preview_range_write",
            "get_active_workbook_info",
            "new_workbook",
            "get_range_values",
            "set_range_values",
            "save_workbook",
        };

        private static readonly string[] GatewayToolNames =
        {
            "list_tool_groups", "describe_tools", "call_tool", "call_tools",
        };

        private readonly Dictionary<string, ITool> _tools;
        private readonly IMcpLogger _logger;
        private readonly McpSettings _settings;
        private readonly HashSet<string> _unlockedGroups;
        private readonly object _unlockSync = new object();
        private ToolExecutor _executor;

        public ToolRegistry(IExcelService service, IMcpLogger logger, McpSettings settings)
        {
            _logger = logger;
            _settings = settings ?? new McpSettings();
            _tools = new Dictionary<string, ITool>(StringComparer.OrdinalIgnoreCase);
            _unlockedGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var group in _settings.EnabledToolGroups ?? new List<string>())
            {
                _unlockedGroups.Add(group);
            }

            var toolTypes = DiscoverToolTypes();
            foreach (var type in toolTypes)
            {
                var tool = Instantiate(type, service, logger);
                if (_tools.ContainsKey(tool.Name))
                {
                    throw new InvalidOperationException($"工具名重复：{tool.Name}（{type.FullName}）");
                }

                if (string.IsNullOrWhiteSpace(tool.Group))
                {
                    throw new InvalidOperationException($"工具 {tool.Name} 未声明 Group");
                }

                _tools.Add(tool.Name, tool);
                if (tool is IRegistryAware registryAware)
                {
                    registryAware.Registry = this;
                }

                if (tool is ISettingsAware settingsAware)
                {
                    settingsAware.Settings = _settings;
                }
            }

            ValidateRegistry();
            _logger?.Info($"工具注册完成：{_tools.Count} 个，分组 {GetGroupNames().Count} 个");
        }

        public int Count => _tools.Count;

        public int VisibleCount => BuildVisibleSet().Count;

        public IEnumerable<string> EnabledGroups => _settings.EnabledToolGroups ?? new List<string>();

        public IEnumerable<string> UnlockedGroups
        {
            get
            {
                lock (_unlockSync)
                {
                    return _unlockedGroups.ToList();
                }
            }
        }

        public void AttachExecutor(ToolExecutor executor)
        {
            _executor = executor;
            foreach (var tool in _tools.Values.OfType<IExecutorAware>())
            {
                tool.Executor = executor;
            }
        }

        public ITool Find(string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return null;
            }

            return _tools.TryGetValue(name, out var tool) ? tool : null;
        }

        public IEnumerable<ITool> AllTools => _tools.Values;

        public IEnumerable<ITool> ToolsInGroup(string group)
        {
            if (string.Equals(group, "core", StringComparison.OrdinalIgnoreCase))
            {
                return CoreToolNames.Select(Find).Where(t => t != null);
            }

            if (string.Equals(group, "all", StringComparison.OrdinalIgnoreCase))
            {
                return _tools.Values;
            }

            return _tools.Values.Where(t => string.Equals(t.Group, group, StringComparison.OrdinalIgnoreCase));
        }

        public List<string> GetGroupNames()
        {
            var actual = _tools.Values.Select(t => t.Group).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var ordered = new List<string>();
            foreach (var name in GroupOrder)
            {
                if (actual.Contains(name, StringComparer.OrdinalIgnoreCase))
                {
                    ordered.Add(name);
                }
            }

            foreach (var name in actual.OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
            {
                if (!ordered.Contains(name, StringComparer.OrdinalIgnoreCase))
                {
                    ordered.Add(name);
                }
            }

            return ordered;
        }

        public JObject GetCatalog(bool includeTools)
        {
            var groups = new JArray();
            var allGroup = new JObject
            {
                ["name"] = "all",
                ["description"] = "全部已注册工具",
                ["count"] = _tools.Count,
                ["visible"] = true,
            };
            if (includeTools)
            {
                allGroup["tools"] = new JArray(_tools.Values
                    .OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase)
                    .Select(t => CompactTool(t)));
            }

            groups.Add(allGroup);

            var coreTools = ToolsInGroup("core").ToList();
            var core = new JObject
            {
                ["name"] = "core",
                ["description"] = "默认高频核心集（网关 + 协作 + 快速上下文/读写/保存）",
                ["count"] = coreTools.Count,
                ["visible"] = true,
            };
            if (includeTools)
            {
                core["tools"] = new JArray(coreTools
                    .OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase)
                    .Select(t => CompactTool(t)));
            }

            groups.Add(core);

            var visibleNames = BuildVisibleSet();
            foreach (var group in GetGroupNames())
            {
                var tools = ToolsInGroup(group).OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase).ToList();
                var item = new JObject
                {
                    ["name"] = group,
                    ["description"] = GroupDescriptions.TryGetValue(group, out var desc) ? desc : group,
                    ["count"] = tools.Count,
                    ["visible"] = tools.Any(t => visibleNames.Contains(t.Name)),
                };
                if (includeTools)
                {
                    item["tools"] = new JArray(tools.Select(t => CompactTool(t)));
                }

                groups.Add(item);
            }

            return new JObject
            {
                ["exposure_mode"] = _settings.ExposureMode,
                ["total_tools"] = _tools.Count,
                ["visible_tools"] = visibleNames.Count,
                ["unlocked_groups"] = new JArray(UnlockedGroups),
                ["groups"] = groups,
                ["workflow"] = new JArray
                {
                    "1. list_tool_groups 查看分组与一行摘要（可 include_tools=false 更省 token）",
                    "2. describe_tools 获取目标工具的完整 JSON Schema（一次最多 40 个，按需分多次）",
                    "3. 用 call_tool 调用单个工具，或用 call_tools 顺序批量调用",
                    "4. 写操作前先 get_user_context / preview_range_write；破坏性操作会请求用户批准",
                },
            };
        }

        public JObject Describe(string group, IList<string> names, bool includeSchema, int maxTools)
        {
            if (string.IsNullOrWhiteSpace(group) && (names == null || names.Count == 0))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "describe_tools 需要提供 group 或 names 之一");
            }

            var selected = new List<ITool>();
            if (names != null)
            {
                var missing = new List<string>();
                foreach (var name in names)
                {
                    var tool = Find(name);
                    if (tool == null)
                    {
                        missing.Add(name);
                    }
                    else if (!selected.Contains(tool))
                    {
                        selected.Add(tool);
                    }
                }

                if (missing.Count > 0)
                {
                    throw new McpToolException(McpErrorCodes.ToolNotFound,
                        "未找到工具：" + string.Join(", ", missing));
                }
            }

            if (!string.IsNullOrWhiteSpace(group))
            {
                var groupTools = ToolsInGroup(group).ToList();
                if (groupTools.Count == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"未知分组或分组为空：{group}。可调用 list_tool_groups 查看可用分组。");
                }

                foreach (var tool in groupTools)
                {
                    if (!selected.Contains(tool))
                    {
                        selected.Add(tool);
                    }
                }
            }

            if (selected.Count > maxTools)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"本次请求 {selected.Count} 个工具，超过上限 {maxTools}。请缩小 group 或分批 names。");
            }

            var unlocked = new List<string>();
            lock (_unlockSync)
            {
                foreach (var tool in selected)
                {
                    if (!string.Equals(tool.Group, "gateway", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(tool.Group, "collab", StringComparison.OrdinalIgnoreCase))
                    {
                        _unlockedGroups.Add(tool.Group);
                    }
                }

                unlocked.AddRange(_unlockedGroups);
            }

            var definitions = new JArray(selected
                .OrderBy(t => t.Group, StringComparer.OrdinalIgnoreCase)
                .ThenBy(t => t.Name, StringComparer.OrdinalIgnoreCase)
                .Select(t => CreateDefinition(t, includeSchema)));

            return new JObject
            {
                ["count"] = definitions.Count,
                ["tools"] = definitions,
                ["unlocked_groups"] = new JArray(unlocked),
            };
        }

        public JArray ToVisibleDefinitions()
        {
            var visible = BuildVisibleSet();
            return new JArray(_tools.Values
                .Where(t => visible.Contains(t.Name))
                .OrderBy(t => t.Group, StringComparer.OrdinalIgnoreCase)
                .ThenBy(t => t.Name, StringComparer.OrdinalIgnoreCase)
                .Select(t => CreateDefinition(t, true)));
        }

        public JObject CreateDefinition(ITool tool, bool includeSchema)
        {
            var definition = new JObject
            {
                ["name"] = tool.Name,
                ["description"] = tool.Description,
                ["group"] = tool.Group,
                ["summary"] = tool.Summary,
                ["annotations"] = BuildAnnotations(tool),
            };
            if (includeSchema)
            {
                definition["inputSchema"] = tool.InputSchema;
            }

            return definition;
        }

        public static JObject BuildAnnotations(ITool tool)
        {
            var annotations = new JObject();
            if (tool.IsReadOnly)
            {
                annotations["readOnlyHint"] = true;
            }

            if (tool.IsDestructive)
            {
                annotations["destructiveHint"] = true;
            }

            annotations["idempotentHint"] = tool.IsReadOnly;
            annotations["openWorldHint"] = false;
            return annotations;
        }

        private JObject CompactTool(ITool tool) => new JObject
        {
            ["name"] = tool.Name,
            ["summary"] = tool.Summary,
            ["read_only"] = tool.IsReadOnly,
            ["destructive"] = tool.IsDestructive,
        };

        private HashSet<string> BuildVisibleSet()
        {
            var visible = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var mode = _settings.ExposureMode ?? McpSettings.ExposureGateway;

            if (string.Equals(mode, McpSettings.ExposureAll, StringComparison.OrdinalIgnoreCase))
            {
                foreach (var name in _tools.Keys)
                {
                    visible.Add(name);
                }

                return visible;
            }

            if (string.Equals(mode, McpSettings.ExposureGroups, StringComparison.OrdinalIgnoreCase))
            {
                foreach (var group in _settings.EnabledToolGroups ?? new List<string>())
                {
                    foreach (var tool in ToolsInGroup(group))
                    {
                        visible.Add(tool.Name);
                    }
                }

                return visible;
            }

            foreach (var name in CoreToolNames)
            {
                if (_tools.ContainsKey(name))
                {
                    visible.Add(name);
                }
            }

            lock (_unlockSync)
            {
                foreach (var group in _unlockedGroups)
                {
                    if (string.Equals(group, "core", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    foreach (var tool in ToolsInGroup(group))
                    {
                        visible.Add(tool.Name);
                    }
                }
            }

            return visible;
        }

        private void ValidateRegistry()
        {
            foreach (var required in GatewayToolNames)
            {
                if (!_tools.ContainsKey(required))
                {
                    throw new InvalidOperationException($"缺少网关工具：{required}");
                }
            }

            var missingCore = CoreToolNames.Where(n => !_tools.ContainsKey(n)).ToList();
            if (missingCore.Count > 0)
            {
                _logger?.Warn("以下默认可见工具尚未注册，tools/list 将暂时缺少它们：" + string.Join(", ", missingCore));
            }
        }

        private static List<Type> DiscoverToolTypes()
        {
            Assembly assembly = typeof(ITool).Assembly;
            try
            {
                return assembly.GetTypes()
                    .Where(t => typeof(ITool).IsAssignableFrom(t) &&
                                !t.IsAbstract &&
                                !t.IsInterface &&
                                !t.IsGenericTypeDefinition)
                    .OrderBy(t => t.FullName, StringComparer.OrdinalIgnoreCase)
                    .ToList();
            }
            catch (ReflectionTypeLoadException ex)
            {
                var loaderMessages = ex.LoaderExceptions
                    .Where(e => e != null)
                    .Select(e => e.Message)
                    .Distinct();
                throw new InvalidOperationException(
                    "反射加载工具类型失败：" + string.Join(" | ", loaderMessages), ex);
            }
        }

        private static ITool Instantiate(Type type, IExcelService service, IMcpLogger logger)
        {
            var ctor = type.GetConstructor(new[] { typeof(IExcelService), typeof(IMcpLogger) });
            if (ctor == null)
            {
                throw new InvalidOperationException(
                    $"工具 {type.FullName} 缺少公开构造函数 (IExcelService, IMcpLogger)");
            }

            try
            {
                return (ITool)ctor.Invoke(new object[] { service, logger });
            }
            catch (TargetInvocationException ex) when (ex.InnerException != null)
            {
                throw new InvalidOperationException(
                    $"创建工具 {type.FullName} 失败：{ex.InnerException.Message}", ex.InnerException);
            }
        }
    }
}
