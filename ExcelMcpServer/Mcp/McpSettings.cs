using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Newtonsoft.Json;
using ExcelMcpServer.Logging;

namespace ExcelMcpServer.Mcp
{
    /// <summary>
    /// Runtime configuration loaded from mcp.config.json next to the add-in.
    /// The server always binds to the loopback interface only.
    /// </summary>
    public sealed class McpSettings
    {
        public const string DefaultHost = "127.0.0.1";
        public const int DefaultPort = 5102;
        public const string ConfigFileName = "mcp.config.json";

        public const string ExposureGateway = "gateway";
        public const string ExposureGroups = "groups";
        public const string ExposureAll = "all";

        public const string InteractionDialog = "dialog";
        public const string InteractionAuto = "auto";

        public const string ApprovalNone = "none";
        public const string ApprovalDestructive = "destructive";
        public const string ApprovalWrites = "writes";
        public const string ApprovalAll = "all";

        public string Host { get; set; } = DefaultHost;

        public int Port { get; set; } = DefaultPort;

        public string LogDirectory { get; set; }

        /// <summary>gateway (default) | groups | all</summary>
        public string ExposureMode { get; set; } = ExposureGateway;

        /// <summary>Groups exposed in "groups" mode (and unlocked initially in gateway mode).</summary>
        public List<string> EnabledToolGroups { get; set; } = new List<string> { "core" };

        /// <summary>dialog (default) | auto</summary>
        public string InteractionMode { get; set; } = InteractionDialog;

        /// <summary>none | destructive (default) | writes | all</summary>
        public string ApprovalMode { get; set; } = ApprovalDestructive;

        public int InteractionTimeoutSeconds { get; set; } = 300;

        /// <summary>Answer returned by ask_user in auto mode.</summary>
        public string AutoAnswer { get; set; }

        /// <summary>Whether destructive tools are auto-approved in auto mode.</summary>
        public bool AutoApproveDestructive { get; set; }

        /// <summary>Maximum number of calls accepted by call_tools.</summary>
        public int MaxToolCallsPerBatch { get; set; } = 20;

        public bool IsAutoInteraction =>
            string.Equals(InteractionMode, InteractionAuto, StringComparison.OrdinalIgnoreCase);

        public string GetHostForListening()
        {
            return DefaultHost;
        }

        public static McpSettings Load(string configDirectory, IMcpLogger logger)
        {
            var settings = new McpSettings();
            var configPath = Path.Combine(configDirectory, ConfigFileName);
            try
            {
                if (!File.Exists(configPath))
                {
                    File.WriteAllText(configPath, JsonConvert.SerializeObject(settings, Formatting.Indented));
                    logger?.Info($"已生成默认配置文件：{configPath}");
                    return settings;
                }

                var parsed = JsonConvert.DeserializeObject<McpSettings>(File.ReadAllText(configPath));
                if (parsed != null)
                {
                    settings = parsed;
                }
            }
            catch (Exception ex)
            {
                logger?.Warn($"读取配置文件失败，使用默认配置：{ex.Message}");
                return new McpSettings();
            }

            if (settings.EnabledToolGroups == null)
            {
                settings.EnabledToolGroups = new List<string> { "core" };
            }
            else
            {
                settings.EnabledToolGroups = settings.EnabledToolGroups
                    .Where(g => !string.IsNullOrWhiteSpace(g))
                    .Select(g => g.Trim())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();
                if (settings.EnabledToolGroups.Count == 0)
                {
                    settings.EnabledToolGroups.Add("core");
                }
            }

            if (settings.Port < 1 || settings.Port > 65535)
            {
                logger?.Warn($"配置的端口 {settings.Port} 非法，回退到默认端口 {DefaultPort}");
                settings.Port = DefaultPort;
            }

            if (string.IsNullOrWhiteSpace(settings.Host))
            {
                settings.Host = DefaultHost;
            }

            settings.ExposureMode = NormalizeExposure(settings.ExposureMode, logger);

            if (!string.Equals(settings.InteractionMode, InteractionAuto, StringComparison.OrdinalIgnoreCase))
            {
                settings.InteractionMode = InteractionDialog;
            }
            else
            {
                settings.InteractionMode = InteractionAuto;
            }

            settings.ApprovalMode = NormalizeApproval(settings.ApprovalMode, logger);

            if (settings.InteractionTimeoutSeconds < 10 || settings.InteractionTimeoutSeconds > 3600)
            {
                logger?.Warn($"InteractionTimeoutSeconds={settings.InteractionTimeoutSeconds} 非法，回退到 300");
                settings.InteractionTimeoutSeconds = 300;
            }

            if (settings.MaxToolCallsPerBatch < 1 || settings.MaxToolCallsPerBatch > 100)
            {
                settings.MaxToolCallsPerBatch = 20;
            }

            return settings;
        }

        private static string NormalizeExposure(string value, IMcpLogger logger)
        {
            if (string.Equals(value, ExposureAll, StringComparison.OrdinalIgnoreCase)) return ExposureAll;
            if (string.Equals(value, ExposureGroups, StringComparison.OrdinalIgnoreCase)) return ExposureGroups;
            if (string.Equals(value, ExposureGateway, StringComparison.OrdinalIgnoreCase)) return ExposureGateway;
            logger?.Warn($"ExposureMode='{value}' 非法，回退到 gateway");
            return ExposureGateway;
        }

        private static string NormalizeApproval(string value, IMcpLogger logger)
        {
            if (string.Equals(value, ApprovalNone, StringComparison.OrdinalIgnoreCase)) return ApprovalNone;
            if (string.Equals(value, ApprovalDestructive, StringComparison.OrdinalIgnoreCase)) return ApprovalDestructive;
            if (string.Equals(value, ApprovalWrites, StringComparison.OrdinalIgnoreCase)) return ApprovalWrites;
            if (string.Equals(value, ApprovalAll, StringComparison.OrdinalIgnoreCase)) return ApprovalAll;
            logger?.Warn($"ApprovalMode='{value}' 非法，回退到 destructive");
            return ApprovalDestructive;
        }
    }
}
