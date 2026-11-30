namespace ExcelMcpServer.Mcp
{
    /// <summary>
    /// Business error codes returned in the MCP isError result.
    /// </summary>
    public static class McpErrorCodes
    {
        public const string WorkbookNotOpen = "WORKBOOK_NOT_OPEN";
        public const string WorkbookNotFound = "WORKBOOK_NOT_FOUND";
        public const string WorksheetNotFound = "WORKSHEET_NOT_FOUND";
        public const string RangeInvalid = "RANGE_INVALID";
        public const string TableNotFound = "TABLE_NOT_FOUND";
        public const string ChartNotFound = "CHART_NOT_FOUND";
        public const string PivotNotFound = "PIVOT_NOT_FOUND";
        public const string ShapeNotFound = "SHAPE_NOT_FOUND";
        public const string CommentNotFound = "COMMENT_NOT_FOUND";
        public const string NameNotFound = "NAME_NOT_FOUND";
        public const string FileNotFound = "FILE_NOT_FOUND";
        public const string InvalidParams = "INVALID_PARAMS";
        public const string UnsupportedType = "UNSUPPORTED_TYPE";
        public const string OperationFailed = "OPERATION_FAILED";
        public const string InternalError = "INTERNAL_ERROR";
        public const string UserDenied = "USER_DENIED";
        public const string ToolNotFound = "TOOL_NOT_FOUND";
        public const string SheetProtected = "SHEET_PROTECTED";
        public const string WorkbookProtected = "WORKBOOK_PROTECTED";
    }
}
