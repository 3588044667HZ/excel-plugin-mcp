using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Http;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Logging;
using ExcelMcpServer.Mcp.Protocol;

namespace ExcelMcpServer.Mcp.Server
{
    /// <summary>
    /// MCP Streamable HTTP transport:
    ///   POST /mcp (and /) — JSON-RPC request; single SSE event if the client accepts text/event-stream
    ///   GET  /health      — "ok", no auth
    /// Notifications return 202 with an empty body.
    /// Security: loopback bind, Host allowlist, Origin rejected, Content-Type required.
    /// </summary>
    public sealed class McpHttpMiddleware
    {
        private readonly RequestDelegate _next;
        private readonly IMcpRequestHandler _handler;
        private readonly IMcpLogger _logger;
        private readonly McpSettings _settings;

        public McpHttpMiddleware(
            RequestDelegate next,
            IMcpRequestHandler handler,
            IMcpLogger logger,
            McpSettings settings)
        {
            _next = next;
            _handler = handler;
            _logger = logger;
            _settings = settings;
        }

        public async Task Invoke(HttpContext context)
        {
            var path = context.Request.Path.Value ?? string.Empty;

            if (string.Equals(path, "/health", StringComparison.OrdinalIgnoreCase))
            {
                context.Response.ContentType = "text/plain; charset=utf-8";
                await context.Response.WriteAsync("ok");
                return;
            }

            if (!string.Equals(path, "/mcp", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(path, "/", StringComparison.OrdinalIgnoreCase))
            {
                context.Response.StatusCode = StatusCodes.Status404NotFound;
                await context.Response.WriteAsync("{\"error\":\"not_found\"}");
                return;
            }

            if (!HttpMethods.IsPost(context.Request.Method))
            {
                context.Response.StatusCode = StatusCodes.Status405MethodNotAllowed;
                await context.Response.WriteAsync("{\"error\":\"method_not_allowed\"}");
                return;
            }

            if (!IsHostAllowed(context))
            {
                await Reject(context, StatusCodes.Status403Forbidden, "forbidden_host", "Host 不在白名单");
                return;
            }

            if (context.Request.Headers.ContainsKey("Origin"))
            {
                await Reject(context, StatusCodes.Status403Forbidden, "forbidden_origin", "携带 Origin 头");
                return;
            }

            if (!IsJsonContentType(context.Request.ContentType))
            {
                await Reject(context, StatusCodes.Status415UnsupportedMediaType, "unsupported_media_type", "Content-Type 必须是 application/json");
                return;
            }

            string rawBody;
            try
            {
                using (var reader = new StreamReader(context.Request.Body, Encoding.UTF8))
                {
                    rawBody = await reader.ReadToEndAsync();
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"读取请求体失败：{ex.Message}");
                context.Response.StatusCode = StatusCodes.Status400BadRequest;
                await context.Response.WriteAsync("{\"error\":\"bad_request\"}");
                return;
            }

            _logger.Info($"收到请求：{context.Connection.RemoteIpAddress}:{context.Connection.RemotePort} -> {path}，长度 {rawBody?.Length ?? 0}");

            var stopwatch = Stopwatch.StartNew();
            JToken response;
            try
            {
                response = _handler.Process(rawBody);
            }
            catch (Exception ex)
            {
                stopwatch.Stop();
                _logger.Error("处理 MCP 请求时抛出未预期异常", ex);
                response = new JObject
                {
                    ["jsonrpc"] = "2.0",
                    ["id"] = null,
                    ["error"] = new JObject
                    {
                        ["code"] = -32603,
                        ["message"] = "服务器内部错误",
                    },
                };
            }

            stopwatch.Stop();
            _logger.Info($"请求处理完成，耗时 {stopwatch.ElapsedMilliseconds} ms");

            if (response == null)
            {
                context.Response.StatusCode = StatusCodes.Status202Accepted;
                return;
            }

            var json = response.ToString(Formatting.None);
            var accept = context.Request.Headers["Accept"].ToString() ?? string.Empty;
            if (accept.IndexOf("text/event-stream", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                context.Response.ContentType = "text/event-stream; charset=utf-8";
                context.Response.Headers["Cache-Control"] = "no-cache";
                var sb = new StringBuilder();
                sb.Append("event: message\n");
                sb.Append("data: ").Append(json).Append("\n\n");
                await context.Response.WriteAsync(sb.ToString());
            }
            else
            {
                context.Response.ContentType = "application/json; charset=utf-8";
                await context.Response.WriteAsync(json);
            }
        }

        private async Task Reject(HttpContext context, int statusCode, string errorCode, string reason)
        {
            _logger.Warn($"拒绝请求：{context.Connection.RemoteIpAddress}:{context.Connection.RemotePort} -> {context.Request.Path}，原因：{reason}（{errorCode}）");
            context.Response.StatusCode = statusCode;
            context.Response.ContentType = "application/json; charset=utf-8";
            await context.Response.WriteAsync(
                new JObject { ["error"] = errorCode, ["message"] = reason }.ToString(Formatting.None));
        }

        private bool IsHostAllowed(HttpContext context)
        {
            var host = context.Request.Host.Value ?? string.Empty;
            var port = _settings.Port;
            return string.Equals(host, $"127.0.0.1:{port}", StringComparison.OrdinalIgnoreCase)
                || string.Equals(host, $"localhost:{port}", StringComparison.OrdinalIgnoreCase);
        }

        private bool IsJsonContentType(string contentType)
        {
            if (string.IsNullOrWhiteSpace(contentType))
            {
                return false;
            }

            var mediaType = contentType.Split(';')[0].Trim();
            return string.Equals(mediaType, "application/json", StringComparison.OrdinalIgnoreCase);
        }
    }
}
