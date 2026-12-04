using System;
using System.Diagnostics;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Mcp.Protocol
{
    /// <summary>
    /// JSON-RPC 2.0 / MCP core. Runs on Kestrel thread-pool threads;
    /// tool services marshal COM calls to the Excel UI thread themselves.
    /// </summary>
    public sealed class McpProtocolProcessor : IMcpRequestHandler
    {
        private const string ProtocolVersion = "2025-06-18";
        private const string ServerName = "excel-mcp-server";
        private const string ServerVersion = "1.0.0";

        private static readonly string[] KnownProtocolVersions =
        {
            "2024-11-05", "2025-03-26", "2025-06-18",
        };

        private const string Instructions =
            "Excel MCP（VSTO 插件，操作当前打开的 Excel 工作簿）。\n" +
            "渐进式披露：默认 tools/list 只暴露网关/协作/高频工具。工作流：\n" +
            "0) 若 Excel 停留在开屏页或没有工作簿，直接调用默认可见的 new_workbook 创建并激活（会自动把 Excel 窗口带到前台）；\n" +
            "1) list_tool_groups 查看分组与一行摘要；\n" +
            "2) describe_tools 按 group 或 names 获取精确 JSON Schema（可分批，一次最多 40 个）；\n" +
            "3) call_tool / call_tools 调用任意已注册工具（包括未出现在 tools/list 的隐藏工具）。\n" +
            "人机协作：用户说“这里/这个区域”时先 get_user_context；需要用户选择时用 ask_user；" +
            "写操作前可用 preview_range_write 预演；修改后可用 select_range / capture_range_image 让用户核对；" +
            "破坏性操作会自动弹出用户批准对话框，被拒绝会返回 USER_DENIED。\n" +
            "安全：写操作只改内存中的工作簿，保存需显式 save_workbook；重要操作前建议 backup_workbook。\n" +
            "Progressive disclosure: new_workbook (if on the start screen) -> list_tool_groups -> describe_tools -> call_tool/call_tools. " +
            "Use get_user_context, ask_user, preview_range_write, select_range and capture_range_image for human-in-the-loop.";

        private readonly ToolRegistry _tools;
        private readonly ToolExecutor _executor;
        private readonly IMcpLogger _logger;
        private readonly McpSettings _settings;

        public McpProtocolProcessor(
            ToolRegistry tools,
            ToolExecutor executor,
            IMcpLogger logger,
            McpSettings settings)
        {
            _tools = tools;
            _executor = executor;
            _logger = logger;
            _settings = settings;
        }

        public JToken Process(string rawBody)
        {
            JToken request;
            try
            {
                request = JToken.Parse(rawBody);
            }
            catch (JsonException ex)
            {
                _logger.Warn($"JSON 解析失败：{ex.Message}");
                return ErrorResponse(null, -32700, "无效的 JSON 请求：解析错误");
            }

            if (request is JArray batch)
            {
                var responses = new JArray();
                foreach (var item in batch)
                {
                    var response = ProcessSingle(item);
                    if (response != null)
                    {
                        responses.Add(response);
                    }
                }

                return responses.Count > 0 ? (JToken)responses : null;
            }

            return ProcessSingle(request);
        }

        private JToken ProcessSingle(JToken item)
        {
            var req = item as JObject;
            if (req == null)
            {
                return ErrorResponse(null, -32600, "请求必须是 JSON 对象");
            }

            var id = req["id"];
            var method = req["method"] as JValue;
            if (method == null || string.IsNullOrEmpty(method.Value<string>()))
            {
                return ErrorResponse(id, -32600, "缺少 method 字段");
            }

            var methodName = method.Value<string>();
            JObject parameters = req["params"] as JObject;
            if (req["params"] != null && parameters == null)
            {
                return ErrorResponse(id, -32600, "params 必须是对象");
            }

            _logger.Debug($"收到 MCP 请求：method={methodName}, id={id?.ToString() ?? "(notification)"}");

            switch (methodName)
            {
                case "initialize":
                    return Ok(id, new JObject
                    {
                        ["protocolVersion"] = NegotiateProtocolVersion(parameters),
                        ["capabilities"] = new JObject
                        {
                            ["tools"] = new JObject { ["listChanged"] = false },
                        },
                        ["serverInfo"] = new JObject
                        {
                            ["name"] = ServerName,
                            ["version"] = ServerVersion,
                        },
                        ["instructions"] = Instructions,
                    });

                case "notifications/initialized":
                case "notifications/cancelled":
                case "notifications/roots/list_changed":
                    return null;

                case "ping":
                    return Ok(id, new JObject());

                case "tools/list":
                    return Ok(id, new JObject
                    {
                        ["tools"] = _tools.ToVisibleDefinitions(),
                        ["_meta"] = new JObject
                        {
                            ["exposure_mode"] = _settings.ExposureMode,
                            ["total_tools"] = _tools.Count,
                            ["visible_tools"] = _tools.VisibleCount,
                        },
                    });

                case "tools/call":
                    return HandleToolCall(id, parameters);

                default:
                    if (methodName.StartsWith("notifications/", StringComparison.Ordinal))
                    {
                        return null;
                    }

                    return ErrorResponse(id, -32601, $"未知方法：{methodName}");
            }
        }

        private JToken HandleToolCall(JToken id, JObject parameters)
        {
            if (parameters == null)
            {
                return ErrorResponse(id, -32602, "tools/call 缺少 params");
            }

            var name = parameters["name"] as JValue;
            if (name == null || string.IsNullOrEmpty(name.Value<string>()))
            {
                return ErrorResponse(id, -32602, "tools/call 缺少工具名称 name");
            }

            var toolName = name.Value<string>();
            var tool = _tools.Find(toolName);
            if (tool == null)
            {
                return ErrorResponse(id, -32602, $"未知工具：{toolName}",
                    new JObject { ["code"] = McpErrorCodes.ToolNotFound });
            }

            JObject arguments = parameters["arguments"] as JObject;
            if (parameters["arguments"] != null && arguments == null)
            {
                return ErrorResponse(id, -32602, "tools/call 的 arguments 必须是对象");
            }

            var stopwatch = Stopwatch.StartNew();
            try
            {
                var result = _executor.Execute(tool, arguments ?? new JObject());
                stopwatch.Stop();
                _logger.Info($"工具 {tool.Name} 执行成功，耗时 {stopwatch.ElapsedMilliseconds} ms");

                JArray content;
                if (result["$content"] is JArray customContent)
                {
                    content = customContent;
                }
                else
                {
                    content = new JArray
                    {
                        new JObject
                        {
                            ["type"] = "text",
                            ["text"] = result.ToString(Formatting.None),
                        },
                    };
                }

                return Ok(id, new JObject
                {
                    ["content"] = content,
                    ["isError"] = false,
                });
            }
            catch (McpToolException ex)
            {
                stopwatch.Stop();
                _logger.Warn($"工具 {tool.Name} 执行失败：{ex.Code} - {ex.Message}");
                return Ok(id, ErrorToolResult(ex.Code, ex.Message));
            }
            catch (Exception ex)
            {
                stopwatch.Stop();
                _logger.Error($"工具 {tool.Name} 抛出未预期异常", ex);
                return Ok(id, ErrorToolResult(McpErrorCodes.InternalError,
                    "执行工具时发生内部错误：" + ex.Message));
            }
        }

        private static JObject ErrorToolResult(string code, string message) => new JObject
        {
            ["content"] = new JArray
            {
                new JObject
                {
                    ["type"] = "text",
                    ["text"] = new JObject
                    {
                        ["error"] = new JObject { ["code"] = code, ["message"] = message },
                    }.ToString(Formatting.None),
                },
            },
            ["isError"] = true,
        };

        private static JToken Ok(JToken id, JObject result) => new JObject
        {
            ["jsonrpc"] = "2.0",
            ["id"] = id,
            ["result"] = result,
        };

        private static JToken ErrorResponse(JToken id, int code, string message, JObject data = null)
        {
            var error = new JObject
            {
                ["code"] = code,
                ["message"] = message,
            };
            if (data != null)
            {
                error["data"] = data;
            }

            return new JObject
            {
                ["jsonrpc"] = "2.0",
                ["id"] = id,
                ["error"] = error,
            };
        }

        private static string NegotiateProtocolVersion(JObject parameters)
        {
            if (parameters != null)
            {
                var requested = parameters["protocolVersion"] as JValue;
                if (requested != null)
                {
                    var text = requested.Value<string>();
                    foreach (var known in KnownProtocolVersions)
                    {
                        if (string.Equals(known, text, StringComparison.Ordinal))
                        {
                            return known;
                        }
                    }
                }
            }

            return ProtocolVersion;
        }
    }
}
