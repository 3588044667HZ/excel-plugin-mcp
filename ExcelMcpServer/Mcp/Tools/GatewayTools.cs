using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>List groups, counts and one-line tool summaries.</summary>
    public sealed class ListToolGroupsTool : ToolBase, IRegistryAware
    {
        public ListToolGroupsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { set; private get; }

        public override string Name => "list_tool_groups";

        public override string Group => "gateway";

        public override string Summary => "列出工具分组、数量与一行摘要（渐进式披露入口）";

        public override string Description =>
            "渐进式披露第一步：返回全部分组、每个分组的工具数量、每个工具的一行摘要与只读/破坏性标记。" +
            "先用它了解能力，再调用 describe_tools 获取精确 JSON Schema。include_tools=false 只返回分组统计，更省 token。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["include_tools"] = Bool("是否返回分组内的工具摘要（默认 true；false 只返回分组统计）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var includeTools = ToolArgumentValidator.OptionalBool(arguments, "include_tools") ?? true;
            return Registry.GetCatalog(includeTools);
        }
    }

    /// <summary>Return full JSON schemas on demand and unlock the group.</summary>
    public sealed class DescribeToolsTool : ToolBase, IRegistryAware
    {
        public DescribeToolsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { set; private get; }

        public override string Name => "describe_tools";

        public override string Group => "gateway";

        public override string Summary => "按分组或工具名获取完整参数 Schema（并解锁该分组）";

        public override string Description =>
            "渐进式披露第二步：根据 list_tool_groups 的结果，传入 group 或 names（至少一个），" +
            "返回这些工具的完整 JSON Schema、说明与 annotations。一次最多 40 个；返回后该分组会被解锁，" +
            "后续重新拉取 tools/list 时会包含它（静态客户端可直接用 call_tool 调用）。";

        public override bool IsReadOnly => true;

        public override JObject InputSchema => Schema(new JObject
        {
            ["group"] = Str("分组名：gateway/collab/workbook/worksheet/range/data/format/table/chart/pivot/image/comment/page/core/all"),
            ["names"] = StrArray("工具名数组（与 group 至少提供一个；可精确取少量工具）"),
            ["include_schema"] = Bool("是否返回 inputSchema（默认 true；false 只看描述）"),
            ["max_tools"] = Int("本次最多返回的工具数（默认 40，最大 100）", 1, 100),
        });

        public override JObject Execute(JObject arguments)
        {
            var group = ToolArgumentValidator.OptionalString(arguments, "group");
            var names = ToolArgumentValidator.OptionalStringArray(arguments, "names");
            var includeSchema = ToolArgumentValidator.OptionalBool(arguments, "include_schema") ?? true;
            var maxTools = ToolArgumentValidator.OptionalInt(arguments, "max_tools", 1, 100) ?? 40;
            return Registry.Describe(group, names, includeSchema, maxTools);
        }
    }

    /// <summary>Invoke one registered tool by name.</summary>
    public sealed class CallToolTool : ToolBase, IRegistryAware, IExecutorAware
    {
        public CallToolTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { set; private get; }

        public ToolExecutor Executor { set; private get; }

        public override string Name => "call_tool";

        public override string Group => "gateway";

        public override string Summary => "调用任意已注册工具（渐进式披露核心）";

        public override string Description =>
            "渐进式披露第三步：用 tool_name 调用任意已注册工具（包括未出现在 tools/list 的隐藏工具）。" +
            "先通过 list_tool_groups + describe_tools 确认工具名和参数。" +
            "内部工具同样受人工审批门约束；失败时返回 {ok:false, error:{code,message}} 便于修正后重试。" +
            "不能通过 call_tool 调用 call_tool/call_tools。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["tool_name"] = Str("要调用的工具名（snake_case）"),
            ["arguments"] = Obj("工具参数对象，必须符合 describe_tools 返回的 inputSchema"),
        }, "tool_name");

        public override JObject Execute(JObject arguments)
        {
            var name = ToolArgumentValidator.RequireString(arguments, "tool_name");
            var args = ToolArgumentValidator.OptionalObject(arguments, "arguments");
            var outcome = GatewayExecution.Invoke(Registry, Executor, name, args);
            if (outcome.Content != null)
            {
                var content = new JArray();
                foreach (var item in outcome.Content)
                {
                    content.Add(item.DeepClone());
                }

                content.Add(new JObject
                {
                    ["type"] = "text",
                    ["text"] = outcome.Result.ToString(Newtonsoft.Json.Formatting.None),
                });

                return new JObject
                {
                    ["tool"] = name,
                    ["ok"] = outcome.Result["ok"]?.Value<bool>() ?? false,
                    ["$content"] = content,
                };
            }

            return outcome.Result;
        }
    }

    /// <summary>Sequentially invoke multiple tools in one request.</summary>
    public sealed class CallToolsTool : ToolBase, IRegistryAware, IExecutorAware, ISettingsAware
    {
        public CallToolsTool(IExcelService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { set; private get; }

        public ToolExecutor Executor { set; private get; }

        public McpSettings Settings { set; private get; }

        public override string Name => "call_tools";

        public override string Group => "gateway";

        public override string Summary => "顺序批量调用多个工具（单请求多步操作）";

        public override string Description =>
            "在一个请求内按顺序调用多个工具，减少往返。calls 为 [{tool, arguments}] 数组，" +
            "最多 20 个；stop_on_error=true 时遇到失败立即停止。每个结果独立返回 ok/error，" +
            "图片类工具的内容会合并到响应的 MCP content 数组中。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["calls"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "按顺序执行的工具调用列表，每项 {tool, arguments}",
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["tool"] = Str("工具名"),
                        ["arguments"] = Obj("工具参数对象"),
                    },
                    ["required"] = new JArray { "tool" },
                },
            },
            ["stop_on_error"] = Bool("遇到失败是否停止（默认 true）"),
        }, "calls");

        public override JObject Execute(JObject arguments)
        {
            var calls = ToolArgumentValidator.RequireArray(arguments, "calls");
            var stopOnError = ToolArgumentValidator.OptionalBool(arguments, "stop_on_error") ?? true;
            var maxCalls = Settings?.MaxToolCallsPerBatch ?? 20;
            if (calls.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "calls 不能为空");
            }

            if (calls.Count > maxCalls)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"calls 数量 {calls.Count} 超过上限 {maxCalls}");
            }

            var results = new JArray();
            var imageItems = new JArray();
            var markers = new JArray();
            var stoppedAt = -1;
            for (var i = 0; i < calls.Count; i++)
            {
                if (!(calls[i] is JObject call))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"calls[{i}] 必须是对象");
                }

                var name = ToolArgumentValidator.RequireString(call, "tool");
                var args = ToolArgumentValidator.OptionalObject(call, "arguments");
                var outcome = GatewayExecution.Invoke(Registry, Executor, name, args);
                results.Add(outcome.Result);

                if (outcome.Content != null)
                {
                    markers.Add(new JObject
                    {
                        ["type"] = "text",
                        ["text"] = $"工具 {name} 的附加内容：",
                    });
                    foreach (var item in outcome.Content)
                    {
                        imageItems.Add(item.DeepClone());
                    }
                }

                var ok = outcome.Result["ok"]?.Value<bool>() ?? false;
                if (!ok && stopOnError)
                {
                    stoppedAt = i;
                    break;
                }
            }

            var response = new JObject
            {
                ["count"] = results.Count,
                ["results"] = results,
            };
            if (stoppedAt >= 0)
            {
                response["stopped_at"] = stoppedAt;
            }

            if (imageItems.Count > 0)
            {
                var content = new JArray();
                foreach (var item in imageItems)
                {
                    content.Add(item);
                }

                foreach (var marker in markers)
                {
                    content.Add(marker);
                }

                content.Add(new JObject
                {
                    ["type"] = "text",
                    ["text"] = response.ToString(Newtonsoft.Json.Formatting.None),
                });

                response["$content"] = content;
            }

            return response;
        }
    }

    /// <summary>Shared execution helper for call_tool and call_tools.</summary>
    internal sealed class GatewayOutcome
    {
        public JObject Result { get; set; }
        public JArray Content { get; set; }
    }

    internal static class GatewayExecution
    {
        public static GatewayOutcome Invoke(
            ToolRegistry registry,
            ToolExecutor executor,
            string name,
            JObject arguments)
        {
            var outcome = new GatewayOutcome();
            if (string.Equals(name, "call_tool", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "call_tools", StringComparison.OrdinalIgnoreCase))
            {
                outcome.Result = Error(name, McpErrorCodes.InvalidParams,
                    "不能通过 call_tool/call_tools 调用网关工具本身（防止递归）");
                return outcome;
            }

            var tool = registry.Find(name);
            if (tool == null)
            {
                outcome.Result = Error(name, McpErrorCodes.ToolNotFound,
                    $"未知工具：{name}。请先调用 list_tool_groups，再用 describe_tools 获取工具名与参数。");
                return outcome;
            }

            try
            {
                var data = executor.Execute(tool, arguments ?? new JObject());
                if (data != null && data["$content"] is JArray content)
                {
                    outcome.Content = content;
                    outcome.Result = new JObject
                    {
                        ["tool"] = name,
                        ["group"] = tool.Group,
                        ["ok"] = true,
                        ["content_items"] = content.Count,
                        ["note"] = "结果包含图片/富内容，已附加到 MCP content。",
                    };
                }
                else
                {
                    outcome.Result = new JObject
                    {
                        ["tool"] = name,
                        ["group"] = tool.Group,
                        ["ok"] = true,
                        ["data"] = data ?? new JObject(),
                    };
                }
            }
            catch (McpToolException ex)
            {
                outcome.Result = Error(name, ex.Code, ex.Message);
            }
            catch (Exception ex)
            {
                outcome.Result = Error(name, McpErrorCodes.InternalError,
                    $"工具 {name} 执行失败：{ex.Message}");
            }

            return outcome;
        }

        private static JObject Error(string name, string code, string message) => new JObject
        {
            ["tool"] = name,
            ["ok"] = false,
            ["error"] = new JObject
            {
                ["code"] = code,
                ["message"] = message,
            },
        };
    }
}
