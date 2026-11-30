using Newtonsoft.Json.Linq;

namespace ExcelMcpServer.Mcp.Protocol
{
    /// <summary>
    /// Processes a raw JSON-RPC body and returns the response token,
    /// or null for notifications (HTTP 202 with no body).
    /// </summary>
    public interface IMcpRequestHandler
    {
        JToken Process(string rawBody);
    }
}
