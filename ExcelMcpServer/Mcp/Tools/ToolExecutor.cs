using System;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Services;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>
    /// Single execution path for all tools (direct tools/call and gateway calls).
    /// Enforces the human approval gate before executing destructive/write tools.
    /// </summary>
    public sealed class ToolExecutor
    {
        private readonly ToolRegistry _registry;
        private readonly IInteractionService _interaction;
        private readonly McpSettings _settings;
        private readonly IMcpLogger _logger;

        public ToolExecutor(
            ToolRegistry registry,
            IInteractionService interaction,
            McpSettings settings,
            IMcpLogger logger)
        {
            _registry = registry;
            _interaction = interaction;
            _settings = settings ?? new McpSettings();
            _logger = logger;
        }

        public JObject Execute(ITool tool, JObject arguments)
        {
            if (tool == null)
            {
                throw new McpToolException(McpErrorCodes.ToolNotFound, "未知工具");
            }

            if (RequiresApproval(tool))
            {
                var approved = _interaction.RequestApproval(tool, arguments);
                if (!approved)
                {
                    _logger?.Warn($"用户拒绝了工具 {tool.Name}");
                    throw new McpToolException(McpErrorCodes.UserDenied,
                        $"用户拒绝了操作：{tool.Name}。如确需执行，请先征得用户同意后重试。");
                }
            }

            try
            {
                return tool.Execute(arguments ?? new JObject());
            }
            catch (McpToolException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _logger?.Error($"工具 {tool.Name} 抛出未预期异常", ex);
                throw new McpToolException(McpErrorCodes.InternalError,
                    $"工具 {tool.Name} 执行失败：{ex.Message}");
            }
        }

        public JObject ExecuteByName(string name, JObject arguments)
        {
            var tool = _registry.Find(name);
            if (tool == null)
            {
                throw new McpToolException(McpErrorCodes.ToolNotFound, $"未知工具：{name}");
            }

            return Execute(tool, arguments);
        }

        private bool RequiresApproval(ITool tool)
        {
            // Collaboration/gateway tools drive the human interaction itself;
            // asking for approval here would recurse.
            if (string.Equals(tool.Group, "gateway", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(tool.Group, "collab", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            var mode = _settings.ApprovalMode ?? McpSettings.ApprovalDestructive;
            if (string.Equals(mode, McpSettings.ApprovalNone, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (string.Equals(mode, McpSettings.ApprovalAll, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (string.Equals(mode, McpSettings.ApprovalWrites, StringComparison.OrdinalIgnoreCase))
            {
                return !tool.IsReadOnly;
            }

            return tool.IsDestructive;
        }
    }
}
