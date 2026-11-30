namespace ExcelMcpServer.Logging
{
    /// <summary>
    /// Minimal logger abstraction. Excel has no console, so the default implementation
    /// appends to a rotating file under %APPDATA%\ExcelMcpServer\Logs.
    /// </summary>
    public interface IMcpLogger
    {
        void Debug(string message);

        void Info(string message);

        void Warn(string message);

        void Error(string message, System.Exception exception = null);
    }
}
