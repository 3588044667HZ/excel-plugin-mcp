using System;
using System.Net;
using Microsoft.AspNetCore.Hosting;
using Microsoft.Extensions.DependencyInjection;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp.Protocol;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Mcp.Server
{
    /// <summary>
    /// Owns the self-hosted Kestrel instance. Start is called on the Excel UI thread;
    /// Kestrel runs on the thread pool and never blocks the UI.
    /// </summary>
    public sealed class McpHttpHost : IDisposable
    {
        private readonly McpSettings _settings;
        private readonly IMcpLogger _logger;
        private readonly IMcpRequestHandler _handler;
        private readonly ToolRegistry _toolRegistry;
        private IWebHost _host;

        public McpHttpHost(
            McpSettings settings,
            IMcpLogger logger,
            IMcpRequestHandler handler,
            ToolRegistry toolRegistry)
        {
            _settings = settings;
            _logger = logger;
            _handler = handler;
            _toolRegistry = toolRegistry;
        }

        public bool IsRunning => _host != null;

        public void Start()
        {
            if (_host != null)
            {
                return;
            }

            var builder = new WebHostBuilder()
                .UseKestrel(options =>
                {
                    options.Listen(IPAddress.Loopback, _settings.Port);
                    options.Limits.MaxRequestBodySize = 1024 * 1024;
                })
                .UseStartup<Startup>()
                .ConfigureServices(services =>
                {
                    services.AddSingleton(_settings);
                    services.AddSingleton<IMcpLogger>(_logger);
                    services.AddSingleton<IMcpRequestHandler>(_handler);
                    services.AddSingleton(_toolRegistry);
                });

            _host = builder.Build();
            _host.Start();

            var host = _settings.GetHostForListening();
            _logger.Info($"HTTP 服务已启动，监听 http://{host}:{_settings.Port}/mcp");
        }

        public void Stop()
        {
            if (_host == null)
            {
                return;
            }

            try
            {
                _host.StopAsync().GetAwaiter().GetResult();
                _logger.Info("HTTP 服务已停止");
            }
            catch (Exception ex)
            {
                _logger.Warn($"停止 HTTP 服务时发生异常：{ex.Message}");
            }
            finally
            {
                _host.Dispose();
                _host = null;
            }
        }

        public void Dispose() => Stop();
    }
}
