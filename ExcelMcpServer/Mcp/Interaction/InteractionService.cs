using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;
using ExcelMcpServer.Mcp.Threading;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Interaction
{
    /// <summary>
    /// Human-in-the-loop implementation:
    ///  - ask_user: modal question (or auto answer in test/headless mode);
    ///  - destructive-operation approval;
    ///  - status-bar notifications.
    /// All UI work is marshalled onto the Excel UI thread.
    /// </summary>
    public sealed class InteractionService : IInteractionService, IDisposable
    {
        private readonly Excel.Application _app;
        private readonly OfficeThreadMarshaller _marshaller;
        private readonly IMcpLogger _logger;
        private readonly McpSettings _settings;
        private readonly HashSet<string> _approvedTools =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly object _approvalSync = new object();
        private readonly object _timerSync = new object();
        private readonly object _dialogGate = new object();
        private System.Threading.Timer _statusTimer;
        private string _currentStatus;

        public InteractionService(
            Excel.Application app,
            OfficeThreadMarshaller marshaller,
            IMcpLogger logger,
            McpSettings settings)
        {
            _app = app;
            _marshaller = marshaller;
            _logger = logger;
            _settings = settings ?? new McpSettings();
        }

        public JObject AskUser(JObject request)
        {
            var args = ToolArgumentValidator.RequireObject(request);
            var question = ToolArgumentValidator.RequireString(args, "question");
            var options = ReadOptions(args);
            var allowFreeText = ToolArgumentValidator.OptionalBool(args, "allow_free_text")
                                ?? options.Count == 0;
            var timeout = ClampTimeout(ToolArgumentValidator.OptionalInt(args, "timeout_seconds")
                                       ?? _settings.InteractionTimeoutSeconds);
            var details = ToolArgumentValidator.OptionalString(args, "details");
            var title = ToolArgumentValidator.OptionalString(args, "title")
                        ?? "Excel MCP - 需要你的回答";
            var promptId = Guid.NewGuid().ToString("N").Substring(0, 12);

            if (_settings.IsAutoInteraction)
            {
                var autoAnswer = !string.IsNullOrWhiteSpace(_settings.AutoAnswer)
                    ? _settings.AutoAnswer.Trim()
                    : options.FirstOrDefault() ?? string.Empty;
                var autoIndex = options.FindIndex(o =>
                    string.Equals(o, autoAnswer, StringComparison.OrdinalIgnoreCase));
                _logger.Info($"ask_user(auto)：{question} => {autoAnswer}");
                return new JObject
                {
                    ["prompt_id"] = promptId,
                    ["question"] = question,
                    ["answer"] = autoAnswer,
                    ["selected_index"] = autoIndex,
                    ["free_text"] = (string)null,
                    ["answered_by"] = "auto",
                    ["timed_out"] = false,
                };
            }

            _logger.Info($"ask_user(dialog)：{question}");
            PromptResult result;
            lock (_dialogGate)
            {
                result = _marshaller.Invoke(() => ShowPrompt(
                    title,
                    question,
                    details,
                    options,
                    allowFreeText,
                    allowSession: false,
                    timeoutSeconds: timeout,
                    defaultIndex: options.Count > 0 ? 0 : -1,
                    enterConfirms: true,
                    okText: "提交",
                    cancelText: "取消"));
            }

            string answeredBy;
            if (result.TimedOut)
            {
                answeredBy = "timeout";
            }
            else if (result.Cancelled)
            {
                answeredBy = "cancelled";
            }
            else
            {
                answeredBy = "user";
            }

            var answer = result.TimedOut || result.Cancelled
                ? null
                : result.Answer(options, allowFreeText);

            return new JObject
            {
                ["prompt_id"] = promptId,
                ["question"] = question,
                ["answer"] = answer,
                ["selected_index"] = result.SelectedIndex,
                ["free_text"] = result.FreeText,
                ["answered_by"] = answeredBy,
                ["timed_out"] = result.TimedOut,
            };
        }

        public JObject NotifyUser(string message, string level, int seconds)
        {
            if (string.IsNullOrWhiteSpace(message))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "message 不能为空");
            }

            var normalizedLevel = string.IsNullOrWhiteSpace(level) ? "info" : level.Trim().ToLowerInvariant();
            if (normalizedLevel != "info" && normalizedLevel != "warn" && normalizedLevel != "error")
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "level 必须是 info/warn/error");
            }

            if (seconds < 1 || seconds > 300)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "seconds 必须在 1-300 之间");
            }

            var prefix = normalizedLevel == "error" ? "[错误] " : normalizedLevel == "warn" ? "[提示] " : "";
            var statusText = prefix + message.Trim();
            _marshaller.Invoke(() =>
            {
                try
                {
                    _app.StatusBar = statusText;
                    _currentStatus = statusText;
                }
                catch (Exception ex)
                {
                    _logger.Warn($"设置状态栏失败：{ex.Message}");
                }
            });

            lock (_timerSync)
            {
                _statusTimer?.Dispose();
                _statusTimer = new System.Threading.Timer(_ =>
                {
                    try
                    {
                        _marshaller.Invoke(() =>
                        {
                            if (_currentStatus == statusText)
                            {
                                _app.StatusBar = false;
                                _currentStatus = null;
                            }
                        });
                    }
                    catch
                    {
                        // Excel may be closing.
                    }
                }, null, seconds * 1000, System.Threading.Timeout.Infinite);
            }

            _logger.Info($"notify_user({normalizedLevel})：{message}");
            return new JObject
            {
                ["message"] = message,
                ["level"] = normalizedLevel,
                ["seconds"] = seconds,
            };
        }

        public bool RequestApproval(ITool tool, JObject arguments)
        {
            if (tool == null)
            {
                return false;
            }

            lock (_approvalSync)
            {
                if (_approvedTools.Contains(tool.Name))
                {
                    return true;
                }
            }

            if (_settings.IsAutoInteraction)
            {
                var approved = _settings.AutoApproveDestructive;
                _logger.Info($"auto 审批（{tool.Name}）：{(approved ? "允许" : "拒绝")}");
                return approved;
            }

            var details = BuildApprovalDetails(tool, arguments);
            var question = $"AI 请求执行「{tool.Name}」，该操作可能会修改或删除工作簿内容。是否允许？";
            _logger.Info($"请求用户审批：{tool.Name}");

            PromptResult result;
            lock (_dialogGate)
            {
                result = _marshaller.Invoke(() => ShowPrompt(
                    "Excel MCP - 需要你批准操作",
                    question,
                    details,
                    new List<string> { "允许", "拒绝" },
                    allowFreeText: false,
                    allowSession: true,
                    timeoutSeconds: ClampTimeout(_settings.InteractionTimeoutSeconds),
                    defaultIndex: 1,
                    enterConfirms: false,
                    okText: "允许",
                    cancelText: "拒绝"));
            }

            if (result.TimedOut || result.Cancelled)
            {
                _logger.Warn($"审批超时/取消：{tool.Name}");
                return false;
            }

            if (result.SelectedIndex != 0)
            {
                _logger.Info($"用户拒绝：{tool.Name}");
                return false;
            }

            if (result.AllowSession)
            {
                lock (_approvalSync)
                {
                    _approvedTools.Add(tool.Name);
                }

                _logger.Info($"本次会话已批准工具：{tool.Name}");
            }

            return true;
        }

        public void Dispose()
        {
            lock (_timerSync)
            {
                _statusTimer?.Dispose();
                _statusTimer = null;
            }
        }

        private PromptResult ShowPrompt(
            string title,
            string question,
            string details,
            IList<string> options,
            bool allowFreeText,
            bool allowSession,
            int timeoutSeconds,
            int defaultIndex,
            bool enterConfirms,
            string okText,
            string cancelText)
        {
            using (var form = new PromptForm(
                       title,
                       question,
                       details,
                       options,
                       allowFreeText,
                       allowSession,
                       timeoutSeconds,
                       defaultIndex,
                       enterConfirms,
                       okText,
                       cancelText))
            {
                try
                {
                    var handle = new IntPtr(_app.Hwnd);
                    if (handle != IntPtr.Zero)
                    {
                        form.ShowDialog(new WindowOwner(handle));
                    }
                    else
                    {
                        form.ShowDialog();
                    }
                }
                catch (Exception ex)
                {
                    _logger.Warn($"显示协作对话框失败，按取消处理：{ex.Message}");
                    form.Result.Cancelled = true;
                }

                return form.Result;
            }
        }

        private static List<string> ReadOptions(JObject args)
        {
            var array = ToolArgumentValidator.OptionalArray(args, "options");
            var result = new List<string>();
            if (array == null)
            {
                return result;
            }

            foreach (var item in array)
            {
                if (item.Type != JTokenType.String)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "options 的元素必须是字符串");
                }

                var text = item.Value<string>();
                if (!string.IsNullOrWhiteSpace(text))
                {
                    result.Add(text.Trim());
                }
            }

            if (result.Count > 20)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "options 最多 20 项");
            }

            return result;
        }

        private static int ClampTimeout(int seconds)
        {
            if (seconds < 5) return 5;
            if (seconds > 3600) return 3600;
            return seconds;
        }

        private static string BuildApprovalDetails(ITool tool, JObject arguments)
        {
            var argsText = arguments == null ? "(无)" : arguments.ToString(Formatting.Indented);
            if (argsText.Length > 2000)
            {
                argsText = argsText.Substring(0, 2000) + "\n...（已截断）";
            }

            return
                $"工具：{tool.Name}\n" +
                $"分组：{tool.Group}\n" +
                $"说明：{tool.Summary}\n" +
                $"只读：{(tool.IsReadOnly ? "是" : "否")}    破坏性：{(tool.IsDestructive ? "是" : "否")}\n\n" +
                $"参数：\n{argsText}";
        }

        private sealed class WindowOwner : IWin32Window
        {
            public WindowOwner(IntPtr handle)
            {
                Handle = handle;
            }

            public IntPtr Handle { get; }
        }
    }
}
