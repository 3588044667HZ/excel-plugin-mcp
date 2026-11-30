using System;
using System.Windows.Forms;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Interaction;
using ExcelMcpServer.Mcp.Protocol;
using ExcelMcpServer.Mcp.Server;
using ExcelMcpServer.Mcp.Threading;
using ExcelMcpServer.Mcp.Tools;
using ExcelMcpServer.Services;

namespace ExcelMcpServer
{
    /// <summary>
    /// VSTO add-in entry point.
    ///
    /// Startup runs on the Excel UI thread:
    ///   logger -> settings -> UI thread marshaller -> interaction/service/registry
    ///   -> protocol -> Kestrel.
    /// Shutdown stops Kestrel and releases the marshaller.
    /// </summary>
    public partial class ThisAddIn
    {
        private FileMcpLogger _logger;
        private McpHttpHost _httpHost;
        private OfficeThreadMarshaller _marshaller;
        private InteractionService _interaction;

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                _logger = new FileMcpLogger();

                var settings = McpSettings.Load(AppDomain.CurrentDomain.BaseDirectory, _logger);

                _marshaller = OfficeThreadMarshaller.Install(_logger);
                _interaction = new InteractionService(Application, _marshaller, _logger, settings);

                var service = new ExcelService(Application, _marshaller, _logger, _interaction);
                var registry = new ToolRegistry(service, _logger, settings);
                var executor = new ToolExecutor(registry, _interaction, settings, _logger);
                registry.AttachExecutor(executor);

                var handler = new McpProtocolProcessor(registry, executor, _logger, settings);
                _httpHost = new McpHttpHost(settings, _logger, handler, registry);
                _httpHost.Start();

                _logger.Info(
                    $"工具已注册 {registry.Count} 个，tools/list 暴露 {registry.VisibleCount} 个" +
                    $"（模式：{settings.ExposureMode}）");
                _logger.Info($"ExcelMcpServer 已就绪：http://{settings.GetHostForListening()}:{settings.Port}/mcp");
            }
            catch (Exception ex)
            {
                _logger?.Error("ExcelMcpServer 启动失败", ex);
                MessageBox.Show(
                    "ExcelMcpServer MCP 服务器启动失败：\n" + ex.Message,
                    "ExcelMcpServer",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                _httpHost?.Stop();
                _interaction?.Dispose();
                _marshaller?.Dispose();
                _logger?.Info("ExcelMcpServer 已关闭");
            }
            catch (Exception ex)
            {
                _logger?.Error("ExcelMcpServer 关闭异常", ex);
            }
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }

        #endregion
    }
}
