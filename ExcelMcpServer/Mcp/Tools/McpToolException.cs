using System;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>
    /// Expected business failure carrying a stable error code.
    /// The MCP layer converts it into an isError result (not a JSON-RPC error).
    /// </summary>
    public sealed class McpToolException : Exception
    {
        public McpToolException(string code, string message) : base(message)
        {
            Code = code;
        }

        public string Code { get; }
    }
}
