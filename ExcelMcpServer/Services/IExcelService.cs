using Newtonsoft.Json.Linq;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    /// <summary>
    /// Excel object-model service contract. Additional methods are declared
    /// in partial interface files grouped by feature (WorkbookService.cs, ...).
    /// </summary>
    public partial interface IExcelService
    {
        IInteractionService Interaction { get; }
    }

    /// <summary>
    /// Human-in-the-loop operations exposed to collaboration tools.
    /// </summary>
    public interface IInteractionService
    {
        JObject AskUser(JObject request);

        JObject NotifyUser(string message, string level, int seconds);

        bool RequestApproval(ITool tool, JObject arguments);
    }
}
