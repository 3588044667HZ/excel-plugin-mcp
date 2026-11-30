using Newtonsoft.Json.Linq;
using ExcelMcpServer.Mcp;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>
    /// MCP tool abstraction. Tools are discovered by reflection at startup,
    /// grouped for progressive disclosure, and executed by ToolExecutor.
    /// </summary>
    public interface ITool
    {
        string Name { get; }

        /// <summary>gateway/collab/workbook/worksheet/range/data/format/table/chart/pivot/image/comment/page</summary>
        string Group { get; }

        /// <summary>One-line summary used by list_tool_groups.</summary>
        string Summary { get; }

        /// <summary>Full description used by describe_tools and tools/list.</summary>
        string Description { get; }

        JObject InputSchema { get; }

        bool IsReadOnly { get; }

        bool IsDestructive { get; }

        JObject Execute(JObject arguments);
    }

    /// <summary>Injected into gateway tools that need to look up other tools.</summary>
    public interface IRegistryAware
    {
        ToolRegistry Registry { set; }
    }

    /// <summary>Injected into gateway tools that must execute other tools through the approval gate.</summary>
    public interface IExecutorAware
    {
        ToolExecutor Executor { set; }
    }

    /// <summary>Injected into tools that need runtime configuration.</summary>
    public interface ISettingsAware
    {
        McpSettings Settings { set; }
    }
}
