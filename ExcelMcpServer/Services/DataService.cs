using System;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject SortRange(string sheet, string address, JArray keys, bool header, bool matchCase);

        JObject FilterRange(string sheet, string address, int field, string criteria1, string validationOperator, string criteria2, bool visibleDropdown);

        JObject ClearFilter(string sheet, bool remove);

        JObject RemoveDuplicates(string sheet, string address, JArray columns, string header);

        JObject TextToColumns(string sheet, string address, JArray delimiters, string otherChar, bool consecutive, string destination);

        JObject DataValidation(
            string action,
            string sheet,
            string address,
            string type,
            string validationOperator,
            string formula1,
            string formula2,
            string listSource,
            bool ignoreBlank,
            bool inCellDropdown,
            string errorTitle,
            string errorMessage,
            string inputTitle,
            string inputMessage);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject SortRange(string sheet, string address, JArray keys, bool header, bool matchCase)
        {
            return WithSuspended(() =>
            {
                if (keys == null || keys.Count == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "keys 不能为空");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var columnCount = Convert.ToInt32(range.Columns.Count);
                var normalizedKeys = new JArray();
                dynamic worksheet = range.Worksheet;
                dynamic sort = worksheet.Sort;

                try
                {
                    sort.SortFields.Clear();
                    foreach (var token in keys)
                    {
                        var key = token as JObject;
                        if (key == null)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams, "keys 的元素必须是对象");
                        }

                        var column = ToolArgumentValidator.RequireInt(key, "column", 1);
                        if (column > columnCount)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                $"排序列 {column} 超出区域列数 {columnCount}");
                        }

                        var order = ToolArgumentValidator.OptionalEnum(key, "order", "asc", "asc", "desc");
                        var dataOption = ToolArgumentValidator.OptionalEnum(key, "data_option", "text", "text", "number", "date");
                        var orderValue = string.Equals(order, "desc", StringComparison.OrdinalIgnoreCase)
                            ? Excel.XlSortOrder.xlDescending
                            : Excel.XlSortOrder.xlAscending;
                        var dataOptionValue = string.Equals(dataOption, "number", StringComparison.OrdinalIgnoreCase)
                            ? Excel.XlSortDataOption.xlSortTextAsNumbers
                            : Excel.XlSortDataOption.xlSortNormal;

                        dynamic columns = range.Columns;
                        dynamic keyRange = columns[column, Type.Missing];
                        sort.SortFields.Add(
                            keyRange,
                            Excel.XlSortOn.xlSortOnValues,
                            orderValue,
                            Type.Missing,
                            dataOptionValue);

                        normalizedKeys.Add(new JObject
                        {
                            ["column"] = column,
                            ["order"] = order,
                            ["data_option"] = dataOption,
                        });
                    }

                    sort.SetRange(range);
                    sort.Header = header ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo;
                    sort.MatchCase = matchCase;
                    sort.Apply();
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "排序失败：" + ex.Message);
                }
                finally
                {
                    try
                    {
                        sort.SortFields.Clear();
                    }
                    catch
                    {
                        // Ignore cleanup failures.
                    }
                }

                return new JObject
                {
                    ["sorted"] = true,
                    ["keys"] = normalizedKeys,
                    ["header"] = header,
                };
            });
        }

        public JObject FilterRange(
            string sheet,
            string address,
            int field,
            string criteria1,
            string validationOperator,
            string criteria2,
            bool visibleDropdown)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var columnCount = Convert.ToInt32(range.Columns.Count);
                if (field < 1 || field > columnCount)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"field={field} 超出区域列数（1-{columnCount}）");
                }

                var operation = string.IsNullOrWhiteSpace(validationOperator)
                    ? "equals"
                    : validationOperator.Trim().ToLowerInvariant();
                string effectiveCriteria1;

                switch (operation)
                {
                    case "notequals":
                        effectiveCriteria1 = "<>" + criteria1;
                        break;
                    case "contains":
                        effectiveCriteria1 = "*" + criteria1 + "*";
                        break;
                    case "notcontains":
                        effectiveCriteria1 = "<>*" + criteria1 + "*";
                        break;
                    case "beginswith":
                        effectiveCriteria1 = criteria1 + "*";
                        break;
                    case "endswith":
                        effectiveCriteria1 = "*" + criteria1;
                        break;
                    case "greater":
                        effectiveCriteria1 = EnsureComparisonCriteria(criteria1, ">");
                        break;
                    case "greaterequal":
                        effectiveCriteria1 = EnsureComparisonCriteria(criteria1, ">=");
                        break;
                    case "less":
                        effectiveCriteria1 = EnsureComparisonCriteria(criteria1, "<");
                        break;
                    case "lessequal":
                        effectiveCriteria1 = EnsureComparisonCriteria(criteria1, "<=");
                        break;
                    case "between":
                        effectiveCriteria1 = EnsureComparisonCriteria(criteria1, ">=");
                        if (string.IsNullOrWhiteSpace(criteria2))
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "operator=between 时必须提供 criteria2");
                        }
                        break;
                    default:
                        operation = "equals";
                        effectiveCriteria1 = criteria1;
                        break;
                }

                object criteria2Argument = Type.Missing;
                string effectiveCriteria2 = null;
                if (operation == "between")
                {
                    effectiveCriteria2 = EnsureComparisonCriteria(criteria2, "<=");
                    criteria2Argument = effectiveCriteria2;
                }

                try
                {
                    dynamic dynRange = range;
                    dynRange.AutoFilter(
                        field,
                        effectiveCriteria1,
                        Excel.XlAutoFilterOperator.xlAnd,
                        criteria2Argument,
                        visibleDropdown);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "筛选失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["field"] = field,
                    ["criteria1"] = effectiveCriteria1,
                    ["operator"] = operation,
                    ["criteria2"] = effectiveCriteria2 == null ? JValue.CreateNull() : new JValue(effectiveCriteria2),
                    ["visible_dropdown"] = visibleDropdown,
                    ["filtered"] = true,
                };
            });
        }

        public JObject ClearFilter(string sheet, bool remove)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var worksheet = GetWorksheet(workbook, sheet, null);
                var wasFiltering = Convert.ToBoolean(worksheet.AutoFilterMode);

                if (wasFiltering)
                {
                    try
                    {
                        worksheet.ShowAllData();
                    }
                    catch
                    {
                        // Ignore: the filter may already be clear.
                    }

                    if (remove)
                    {
                        worksheet.AutoFilterMode = false;
                    }
                }

                return new JObject
                {
                    ["sheet"] = worksheet.Name,
                    ["cleared"] = wasFiltering,
                    ["removed"] = remove,
                };
            });
        }

        public JObject RemoveDuplicates(string sheet, string address, JArray columns, string header)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var columnCount = Convert.ToInt32(range.Columns.Count);
                var normalizedHeader = string.IsNullOrWhiteSpace(header) ? "guess" : header.Trim().ToLowerInvariant();
                var headerValue = normalizedHeader == "yes"
                    ? Excel.XlYesNoGuess.xlYes
                    : normalizedHeader == "no"
                        ? Excel.XlYesNoGuess.xlNo
                        : Excel.XlYesNoGuess.xlGuess;
                if (normalizedHeader != "yes" && normalizedHeader != "no")
                {
                    normalizedHeader = "guess";
                }

                object columnsArgument = Type.Missing;
                var echoedColumns = new JArray();
                if (columns != null && columns.Count > 0)
                {
                    var indexes = new object[columns.Count];
                    for (var i = 0; i < columns.Count; i++)
                    {
                        var token = columns[i];
                        int column;
                        if (token.Type == JTokenType.Integer)
                        {
                            column = token.Value<int>();
                        }
                        else if (token.Type == JTokenType.Float)
                        {
                            var number = token.Value<double>();
                            if (Math.Abs(number - Math.Round(number)) > 0.0001)
                            {
                                throw new McpToolException(McpErrorCodes.InvalidParams,
                                    "columns 的元素必须是整数");
                            }

                            column = (int)Math.Round(number);
                        }
                        else
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "columns 的元素必须是整数");
                        }

                        if (column < 1 || column > columnCount)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                $"去重列 {column} 超出区域列数（1-{columnCount}）");
                        }

                        indexes[i] = column;
                        echoedColumns.Add(column);
                    }

                    columnsArgument = indexes;
                }

                try
                {
                    dynamic dynRange = range;
                    dynRange.RemoveDuplicates(columnsArgument, headerValue);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "删除重复项失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["columns"] = echoedColumns,
                    ["header"] = normalizedHeader,
                    ["removed"] = true,
                };
            });
        }

        public JObject TextToColumns(
            string sheet,
            string address,
            JArray delimiters,
            string otherChar,
            bool consecutive,
            string destination)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);
                var hasTab = false;
                var hasSemicolon = false;
                var hasComma = false;
                var hasSpace = false;
                var echoedDelimiters = new JArray();

                if (delimiters != null)
                {
                    foreach (var token in delimiters)
                    {
                        if (token.Type != JTokenType.String)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "delimiters 的元素必须是字符串");
                        }

                        var name = token.Value<string>().Trim().ToLowerInvariant();
                        switch (name)
                        {
                            case "tab":
                                hasTab = true;
                                break;
                            case "semicolon":
                                hasSemicolon = true;
                                break;
                            case "comma":
                                hasComma = true;
                                break;
                            case "space":
                                hasSpace = true;
                                break;
                            default:
                                throw new McpToolException(McpErrorCodes.InvalidParams,
                                    $"不支持的分隔符：{name}（可选 tab/semicolon/comma/space）");
                        }

                        echoedDelimiters.Add(name);
                    }
                }

                var hasOther = !string.IsNullOrEmpty(otherChar);
                if (!hasTab && !hasSemicolon && !hasComma && !hasSpace && !hasOther)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "至少提供一个分隔符（delimiters 或 other_char）");
                }

                object destinationArgument = Type.Missing;
                if (!string.IsNullOrWhiteSpace(destination))
                {
                    var destinationText = destination.Trim();
                    destinationArgument = destinationText.IndexOf('!') >= 0
                        ? ResolveRange(workbook, null, null, destinationText, false)
                        : ResolveRange(workbook, SheetNameOf(range), null, destinationText, false);
                }

                try
                {
                    dynamic dynRange = range;
                    dynRange.TextToColumns(
                        destinationArgument,
                        Excel.XlTextParsingType.xlDelimited,
                        Excel.XlTextQualifier.xlTextQualifierDoubleQuote,
                        consecutive,
                        hasTab,
                        hasSemicolon,
                        hasComma,
                        hasSpace,
                        hasOther,
                        hasOther ? (object)otherChar : Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "分列失败：" + ex.Message);
                }

                return new JObject
                {
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["delimiters"] = echoedDelimiters,
                    ["other_char"] = hasOther ? otherChar : null,
                    ["consecutive"] = consecutive,
                    ["destination"] = string.IsNullOrWhiteSpace(destination) ? null : destination.Trim(),
                    ["split"] = true,
                };
            });
        }

        public JObject DataValidation(
            string action,
            string sheet,
            string address,
            string type,
            string validationOperator,
            string formula1,
            string formula2,
            string listSource,
            bool ignoreBlank,
            bool inCellDropdown,
            string errorTitle,
            string errorMessage,
            string inputTitle,
            string inputMessage)
        {
            var normalizedAction = string.IsNullOrWhiteSpace(action)
                ? "set"
                : action.Trim().ToLowerInvariant();

            if (normalizedAction == "get")
            {
                return Invoke(() =>
                {
                    var workbook = GetActiveWorkbookOrThrow();
                    var range = ResolveRange(workbook, sheet, null, address, false);
                    try
                    {
                        dynamic validation = range.Validation;
                        var typeValue = Convert.ToInt32(validation.Type);
                        if (typeValue == 0)
                        {
                            return new JObject
                            {
                                ["action"] = "get",
                                ["sheet"] = SheetNameOf(range),
                                ["address"] = RangeAddress(range),
                                ["has_validation"] = false,
                                ["type"] = "none",
                            };
                        }

                        return new JObject
                        {
                            ["action"] = "get",
                            ["sheet"] = SheetNameOf(range),
                            ["address"] = RangeAddress(range),
                            ["has_validation"] = true,
                            ["type"] = MapValidationTypeName(typeValue),
                            ["operator"] = MapValidationOperatorName(Convert.ToInt32(validation.Operator)),
                            ["formula1"] = SafeValue(() => validation.Formula1),
                            ["formula2"] = SafeValue(() => validation.Formula2),
                            ["ignore_blank"] = SafeValue(() => validation.IgnoreBlank),
                            ["in_cell_dropdown"] = SafeValue(() => validation.InCellDropdown),
                            ["error"] = new JObject
                            {
                                ["show"] = SafeValue(() => validation.ShowError),
                                ["title"] = SafeValue(() => validation.ErrorTitle),
                                ["message"] = SafeValue(() => validation.ErrorMessage),
                            },
                            ["input"] = new JObject
                            {
                                ["show"] = SafeValue(() => validation.ShowInput),
                                ["title"] = SafeValue(() => validation.InputTitle),
                                ["message"] = SafeValue(() => validation.InputMessage),
                            },
                        };
                    }
                    catch (Exception ex)
                    {
                        return new JObject
                        {
                            ["action"] = "get",
                            ["sheet"] = SheetNameOf(range),
                            ["address"] = RangeAddress(range),
                            ["has_validation"] = false,
                            ["type"] = "none",
                            ["message"] = ex.Message,
                        };
                    }
                });
            }

            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var range = ResolveRange(workbook, sheet, null, address, false);

                if (normalizedAction == "clear")
                {
                    try
                    {
                        dynamic validation = range.Validation;
                        validation.Delete();
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed, "清除数据验证失败：" + ex.Message);
                    }

                    return new JObject
                    {
                        ["action"] = "clear",
                        ["sheet"] = SheetNameOf(range),
                        ["address"] = RangeAddress(range),
                        ["cleared"] = true,
                    };
                }

                var normalizedType = string.IsNullOrWhiteSpace(type) ? "list" : type.Trim().ToLowerInvariant();
                var normalizedOperator = string.IsNullOrWhiteSpace(validationOperator)
                    ? "between"
                    : validationOperator.Trim().ToLowerInvariant();
                var typeValue = MapValidationType(normalizedType);
                var operatorValue = MapValidationOperator(normalizedOperator);
                var effectiveFormula1 = formula1;
                if (normalizedType == "list" && !string.IsNullOrWhiteSpace(listSource))
                {
                    effectiveFormula1 = BuildValidationListFormula(listSource);
                }

                object formula1Argument = string.IsNullOrWhiteSpace(effectiveFormula1)
                    ? Type.Missing
                    : (object)effectiveFormula1;
                object formula2Argument = string.IsNullOrWhiteSpace(formula2)
                    ? Type.Missing
                    : (object)formula2;

                try
                {
                    dynamic validation = range.Validation;
                    validation.Delete();
                    validation.Add(
                        typeValue,
                        Excel.XlDVAlertStyle.xlValidAlertStop,
                        operatorValue,
                        formula1Argument,
                        formula2Argument);

                    validation.IgnoreBlank = ignoreBlank;
                    if (normalizedType == "list")
                    {
                        validation.InCellDropdown = inCellDropdown;
                    }

                    if (!string.IsNullOrWhiteSpace(errorTitle))
                    {
                        validation.ErrorTitle = errorTitle;
                        validation.ShowError = true;
                    }

                    if (!string.IsNullOrWhiteSpace(errorMessage))
                    {
                        validation.ErrorMessage = errorMessage;
                        validation.ShowError = true;
                    }

                    if (!string.IsNullOrWhiteSpace(inputTitle))
                    {
                        validation.InputTitle = inputTitle;
                        validation.ShowInput = true;
                    }

                    if (!string.IsNullOrWhiteSpace(inputMessage))
                    {
                        validation.InputMessage = inputMessage;
                        validation.ShowInput = true;
                    }
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed, "设置数据验证失败：" + ex.Message);
                }

                return new JObject
                {
                    ["action"] = "set",
                    ["sheet"] = SheetNameOf(range),
                    ["address"] = RangeAddress(range),
                    ["type"] = normalizedType,
                    ["operator"] = normalizedOperator,
                    ["formula1"] = string.IsNullOrWhiteSpace(effectiveFormula1) ? null : effectiveFormula1,
                    ["formula2"] = string.IsNullOrWhiteSpace(formula2) ? null : formula2,
                    ["ignore_blank"] = ignoreBlank,
                    ["in_cell_dropdown"] = normalizedType == "list"
                        ? (JToken)new JValue(inCellDropdown)
                        : JValue.CreateNull(),
                    ["applied"] = true,
                };
            });
        }

        private static string EnsureComparisonCriteria(string criteria, string prefix)
        {
            var text = (criteria ?? string.Empty).Trim();
            if (text.StartsWith(">", StringComparison.Ordinal) ||
                text.StartsWith("<", StringComparison.Ordinal) ||
                text.StartsWith("=", StringComparison.Ordinal))
            {
                return text;
            }

            return prefix + text;
        }

        private static Excel.XlDVType MapValidationType(string type)
        {
            switch ((type ?? "list").ToLowerInvariant())
            {
                case "list":
                    return Excel.XlDVType.xlValidateList;
                case "whole":
                    return Excel.XlDVType.xlValidateWholeNumber;
                case "decimal":
                    return Excel.XlDVType.xlValidateDecimal;
                case "date":
                    return Excel.XlDVType.xlValidateDate;
                case "time":
                    return Excel.XlDVType.xlValidateTime;
                case "textlength":
                    return Excel.XlDVType.xlValidateTextLength;
                case "custom":
                    return Excel.XlDVType.xlValidateCustom;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"不支持的验证类型：{type}（可选 list/whole/decimal/date/time/textLength/custom）");
            }
        }

        private static Excel.XlFormatConditionOperator MapValidationOperator(string validationOperator)
        {
            switch ((validationOperator ?? "between").ToLowerInvariant())
            {
                case "between":
                    return Excel.XlFormatConditionOperator.xlBetween;
                case "equal":
                    return Excel.XlFormatConditionOperator.xlEqual;
                case "notequal":
                    return Excel.XlFormatConditionOperator.xlNotEqual;
                case "greater":
                    return Excel.XlFormatConditionOperator.xlGreater;
                case "less":
                    return Excel.XlFormatConditionOperator.xlLess;
                case "greaterequal":
                    return Excel.XlFormatConditionOperator.xlGreaterEqual;
                case "lessequal":
                    return Excel.XlFormatConditionOperator.xlLessEqual;
                default:
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"不支持的验证操作符：{validationOperator}");
            }
        }

        private static string MapValidationTypeName(int type)
        {
            switch (type)
            {
                case 0:
                    return "none";
                case 1:
                    return "whole";
                case 2:
                    return "decimal";
                case 3:
                    return "list";
                case 4:
                    return "date";
                case 5:
                    return "time";
                case 6:
                    return "textLength";
                case 7:
                    return "custom";
                default:
                    return "unknown";
            }
        }

        private static string MapValidationOperatorName(int validationOperator)
        {
            switch (validationOperator)
            {
                case 1:
                    return "between";
                case 2:
                    return "notBetween";
                case 3:
                    return "equal";
                case 4:
                    return "notEqual";
                case 5:
                    return "greater";
                case 6:
                    return "less";
                case 7:
                    return "greaterEqual";
                case 8:
                    return "lessEqual";
                default:
                    return "unknown";
            }
        }

        private static string BuildValidationListFormula(string listSource)
        {
            var text = (listSource ?? string.Empty).Trim();
            if (text.Length == 0)
            {
                return text;
            }

            if (text.StartsWith("=", StringComparison.Ordinal))
            {
                return text;
            }

            // Range reference (A1:A5, Sheet1!A1:A5, $A$1:$A$5) -> prefix "=".
            var looksLikeRange = text.IndexOf('!') >= 0 ||
                                 text.IndexOf(':') >= 0 ||
                                 text.StartsWith("$", StringComparison.Ordinal);
            if (looksLikeRange)
            {
                return "=" + text;
            }

            // Literal list: Excel accepts "是,否" (no leading "=" and no quotes).
            // Normalize the Chinese comma to ASCII so Excel parses the list items.
            return text.Replace('，', ',').Replace('；', ',');
        }
    }
}
