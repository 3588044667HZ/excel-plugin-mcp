using System;
using System.IO;
using Newtonsoft.Json.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelMcpServer.Mcp;
using ExcelMcpServer.Mcp.Tools;

namespace ExcelMcpServer.Services
{
    public partial interface IExcelService
    {
        JObject GetActiveWorkbookInfo();

        JObject ListWorkbooks();

        JObject NewWorkbook(string templatePath);

        JObject OpenWorkbook(string path, bool readOnly, string password, bool? updateLinks);

        JObject ActivateWorkbook(string name, int? index);

        JObject CloseWorkbook(string name, int? index, bool saveChanges, string path);

        JObject SaveWorkbook(string name, int? index, string path);

        JObject BackupWorkbook(string name, int? index, string path);

        JObject ExportWorkbookPdf(string path, int? fromPage, int? toPage, bool openAfter);

        JObject GetWorkbookProperties();

        JObject SetWorkbookProperties(JObject builtin, JObject custom);

        JObject SetWorkbookProtection(string action, string password, bool structure, bool windows);

        JObject CalculateWorkbook(string mode, bool full);
    }

    public sealed partial class ExcelService : IExcelService
    {
        public JObject GetActiveWorkbookInfo()
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var info = BuildWorkbookInfo(workbook);
                try
                {
                    if (_app.Selection is Excel.Range selection)
                    {
                        var selectionAddress = RangeAddress(selection);
                        info["selection"] = selectionAddress;
                        info["selection_address"] = selectionAddress;
                        info["selection_sheet"] = SheetNameOf(selection);
                    }
                }
                catch
                {
                    info["selection"] = null;
                }

                return info;
            });
        }

        public JObject ListWorkbooks()
        {
            return Invoke(() =>
            {
                var workbooks = _app.Workbooks;
                var count = workbooks.Count;
                Excel.Workbook active = null;
                try
                {
                    active = _app.ActiveWorkbook;
                }
                catch
                {
                    active = null;
                }

                var items = new JArray();
                for (var i = 1; i <= count; i++)
                {
                    var workbook = workbooks[i];
                    items.Add(new JObject
                    {
                        ["index"] = i,
                        ["name"] = workbook.Name,
                        ["full_name"] = workbook.FullName,
                        ["path"] = workbook.Path,
                        ["saved"] = workbook.Saved,
                        ["read_only"] = workbook.ReadOnly,
                        ["active"] = active != null &&
                                     string.Equals(active.Name, workbook.Name, StringComparison.OrdinalIgnoreCase),
                    });
                }

                return new JObject
                {
                    ["count"] = count,
                    ["workbooks"] = items,
                };
            });
        }

        public JObject NewWorkbook(string templatePath)
        {
            Excel.Workbook createdWorkbook = null;
            var info = WithSuspended(() =>
            {
                string fullTemplatePath = null;
                if (!string.IsNullOrWhiteSpace(templatePath))
                {
                    fullTemplatePath = Path.GetFullPath(templatePath);
                    EnsureFileExists(fullTemplatePath, "template_path");
                }

                try
                {
                    createdWorkbook = string.IsNullOrWhiteSpace(templatePath)
                        ? _app.Workbooks.Add(Type.Missing)
                        : _app.Workbooks.Add(fullTemplatePath);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "新建工作簿失败：" + ex.Message);
                }

                createdWorkbook.Activate();
                var createdInfo = BuildWorkbookInfo(createdWorkbook);
                if (!string.IsNullOrWhiteSpace(templatePath))
                {
                    createdInfo["template_path"] = templatePath;
                }

                return createdInfo;
            });

            Invoke(() => BringExcelToFront(createdWorkbook));
            return info;
        }

        public JObject OpenWorkbook(string path, bool readOnly, string password, bool? updateLinks)
        {
            Excel.Workbook openedWorkbook = null;
            var info = WithSuspended(() =>
            {
                var fullPath = Path.GetFullPath(path);
                EnsureFileExists(fullPath, "path");

                object updateLinksArg = updateLinks.HasValue ? (object)(updateLinks.Value ? 3 : 0) : 0;
                object passwordArg = string.IsNullOrEmpty(password) ? Type.Missing : password;

                try
                {
                    dynamic app = _app;
                    openedWorkbook = app.Workbooks.Open(
                        fullPath,
                        updateLinksArg,
                        readOnly,
                        Type.Missing,
                        passwordArg,
                        Type.Missing,
                        true,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "打开工作簿失败：" + ex.Message);
                }

                openedWorkbook.Activate();
                return BuildWorkbookInfo(openedWorkbook);
            });

            Invoke(() => BringExcelToFront(openedWorkbook));
            return info;
        }

        public JObject ActivateWorkbook(string name, int? index)
        {
            return WithSuspended(() =>
            {
                if (string.IsNullOrWhiteSpace(name) && !index.HasValue)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "activate_workbook 需要 name 或 index");
                }

                var workbook = GetWorkbook(name, index);
                try
                {
                    workbook.Activate();
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "激活工作簿失败：" + ex.Message);
                }

                return BuildWorkbookInfo(workbook);
            });
        }

        public JObject CloseWorkbook(string name, int? index, bool saveChanges, string path)
        {
            return WithSuspended(() =>
            {
                var workbook = GetWorkbook(name, index);
                var workbookName = workbook.Name;
                dynamic dynWorkbook = workbook;

                if (saveChanges && !string.IsNullOrWhiteSpace(path))
                {
                    var fullPath = Path.GetFullPath(path);
                    EnsureDirectoryFor(fullPath);
                    SaveWorkbookAs(workbook, fullPath);
                    dynWorkbook.Close(false);
                    return new JObject
                    {
                        ["closed"] = true,
                        ["name"] = workbookName,
                        ["saved_path"] = fullPath,
                    };
                }

                if (saveChanges && string.IsNullOrWhiteSpace(workbook.Path))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "未保存工作簿需要 path 才能保存后关闭");
                }

                try
                {
                    dynWorkbook.Close(saveChanges);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "关闭工作簿失败：" + ex.Message);
                }

                return new JObject
                {
                    ["closed"] = true,
                    ["name"] = workbookName,
                    ["saved"] = saveChanges,
                };
            });
        }

        public JObject SaveWorkbook(string name, int? index, string path)
        {
            return WithSuspended(() =>
            {
                var workbook = GetWorkbook(name, index);
                string savedPath;

                if (!string.IsNullOrWhiteSpace(path))
                {
                    savedPath = Path.GetFullPath(path);
                    EnsureDirectoryFor(savedPath);
                    SaveWorkbookAs(workbook, savedPath);
                }
                else
                {
                    if (string.IsNullOrWhiteSpace(workbook.Path))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "未保存工作簿需要 path（另存为路径）");
                    }

                    try
                    {
                        workbook.Save();
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "保存工作簿失败：" + ex.Message);
                    }

                    savedPath = workbook.FullName;
                }

                var info = BuildWorkbookInfo(workbook);
                info["saved_path"] = savedPath;
                info["saved"] = workbook.Saved;
                return info;
            });
        }

        public JObject BackupWorkbook(string name, int? index, string path)
        {
            return Invoke(() =>
            {
                var workbook = GetWorkbook(name, index);
                string backupPath;
                if (string.IsNullOrWhiteSpace(path))
                {
                    var baseName = Path.GetFileNameWithoutExtension(workbook.Name);
                    var extension = Path.GetExtension(workbook.Name);
                    if (string.IsNullOrWhiteSpace(extension))
                    {
                        extension = ".xlsx";
                    }

                    var stamp = DateTime.Now.ToString("yyyyMMddHHmmss");
                    backupPath = Path.Combine(Path.GetTempPath(), baseName + "." + stamp + extension);
                }
                else
                {
                    backupPath = Path.GetFullPath(path);
                }

                EnsureDirectoryFor(backupPath);
                var workbookPath = Convert.ToString(workbook.Path);
                var method = string.IsNullOrWhiteSpace(workbookPath) ? "save_copy_as" : "file_copy";

                try
                {
                    if (method == "save_copy_as")
                    {
                        dynamic dynWorkbook = workbook;
                        dynWorkbook.SaveCopyAs(backupPath);
                    }
                    else
                    {
                        var fullName = Path.GetFullPath(workbook.FullName);
                        if (string.Equals(fullName, backupPath, StringComparison.OrdinalIgnoreCase))
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "备份路径不能与工作簿自身路径相同");
                        }

                        File.Copy(workbook.FullName, backupPath, true);
                    }
                }
                catch (McpToolException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "备份工作簿失败：" + ex.Message);
                }

                var fileInfo = new FileInfo(backupPath);
                return new JObject
                {
                    ["backup_path"] = backupPath,
                    ["bytes"] = fileInfo.Exists ? fileInfo.Length : 0,
                    ["workbook"] = workbook.Name,
                    ["method"] = method,
                };
            });
        }

        public JObject ExportWorkbookPdf(string path, int? fromPage, int? toPage, bool openAfter)
        {
            return Invoke(() =>
            {
                if (fromPage.HasValue && toPage.HasValue && fromPage.Value > toPage.Value)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "from_page 不能大于 to_page");
                }

                var workbook = GetActiveWorkbookOrThrow();
                var fullPath = Path.GetFullPath(path);
                EnsureDirectoryFor(fullPath);

                object from = fromPage.HasValue ? (object)fromPage.Value : Type.Missing;
                object to = toPage.HasValue ? (object)toPage.Value : Type.Missing;

                try
                {
                    dynamic dynWorkbook = workbook;
                    dynWorkbook.ExportAsFixedFormat(
                        Excel.XlFixedFormatType.xlTypePDF,
                        fullPath,
                        Type.Missing,
                        true,
                        false,
                        from,
                        to,
                        openAfter,
                        Type.Missing);
                }
                catch (Exception ex)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "导出工作簿 PDF 失败：" + ex.Message);
                }

                var fileInfo = new FileInfo(fullPath);
                return new JObject
                {
                    ["path"] = fullPath,
                    ["size"] = fileInfo.Exists ? fileInfo.Length : 0,
                    ["from_page"] = fromPage,
                    ["to_page"] = toPage,
                    ["open_after"] = openAfter,
                };
            });
        }

        public JObject GetWorkbookProperties()
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                return BuildWorkbookPropertiesInfo(workbook);
            });
        }

        public JObject SetWorkbookProperties(JObject builtin, JObject custom)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var warnings = new JArray();

                if (builtin != null)
                {
                    foreach (var pair in builtin.Properties())
                    {
                        var propertyName = pair.Name;
                        try
                        {
                            dynamic properties = workbook.BuiltinDocumentProperties;
                            dynamic property = properties[propertyName];
                            property.Value = ToPropertyValue(pair.Value);
                        }
                        catch (Exception ex)
                        {
                            warnings.Add($"{propertyName}: {ex.Message}");
                        }
                    }
                }

                if (custom != null)
                {
                    object properties = null;
                    try
                    {
                        properties = workbook.CustomDocumentProperties;
                    }
                    catch (Exception ex)
                    {
                        warnings.Add("custom: " + ex.Message);
                    }

                    if (properties != null)
                    {
                        foreach (var pair in custom.Properties())
                        {
                            var propertyName = pair.Name;
                            var value = ToPropertyValue(pair.Value);
                            try
                            {
                                dynamic collection = properties;
                                dynamic existing = null;
                                try
                                {
                                    existing = collection[propertyName];
                                }
                                catch
                                {
                                    existing = null;
                                }

                                if (existing != null)
                                {
                                    existing.Value = value;
                                }
                                else
                                {
                                    collection.Add(propertyName, false, 4, value);
                                }
                            }
                            catch (Exception ex)
                            {
                                warnings.Add($"{propertyName}: {ex.Message}");
                            }
                        }
                    }
                }

                var result = BuildWorkbookPropertiesInfo(workbook);
                result["warnings"] = warnings;
                return result;
            });
        }

        public JObject SetWorkbookProtection(string action, string password, bool structure, bool windows)
        {
            return WithSuspended(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var normalized = (action ?? string.Empty).Trim().ToLowerInvariant();
                object passwordArg = string.IsNullOrEmpty(password) ? Type.Missing : password;
                dynamic dynWorkbook = workbook;

                if (normalized == "protect")
                {
                    try
                    {
                        dynWorkbook.Protect(passwordArg, structure, windows);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "保护工作簿失败：" + ex.Message);
                    }
                }
                else if (normalized == "unprotect")
                {
                    try
                    {
                        dynWorkbook.Unprotect(passwordArg);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "取消工作簿保护失败（密码可能不正确）：" + ex.Message);
                    }
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "action 必须是 protect 或 unprotect");
                }

                return BuildWorkbookProtectionInfo(workbook, normalized);
            });
        }

        public JObject CalculateWorkbook(string mode, bool full)
        {
            return Invoke(() =>
            {
                var workbook = GetActiveWorkbookOrThrow();
                var normalized = (mode ?? string.Empty).Trim().ToLowerInvariant();
                switch (normalized)
                {
                    case "":
                        break;
                    case "automatic":
                        _app.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
                        break;
                    case "manual":
                        _app.Calculation = Excel.XlCalculation.xlCalculationManual;
                        break;
                    case "semiautomatic":
                        _app.Calculation = Excel.XlCalculation.xlCalculationSemiautomatic;
                        break;
                    default:
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "mode 必须是 automatic/manual/semiautomatic");
                }

                if (full)
                {
                    _app.CalculateFull();
                }
                else
                {
                    _app.Calculate();
                }

                return new JObject
                {
                    ["workbook"] = workbook.Name,
                    ["calculation_mode"] = DescribeCalculation(_app.Calculation),
                    ["calculated"] = true,
                    ["full"] = full,
                };
            });
        }

        private void SaveWorkbookAs(Excel.Workbook workbook, string path)
        {
            try
            {
                dynamic dynWorkbook = workbook;
                dynWorkbook.SaveAs(
                    path,
                    FileFormatFromPath(path),
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Excel.XlSaveAsAccessMode.xlNoChange,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing);
            }
            catch (McpToolException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new McpToolException(McpErrorCodes.OperationFailed,
                    "保存工作簿失败：" + ex.Message);
            }
        }

        private JObject BuildWorkbookPropertiesInfo(Excel.Workbook workbook)
        {
            var builtin = new JObject();
            var builtinNames = new[]
            {
                "Title", "Author", "Subject", "Keywords", "Comments",
                "Category", "Company", "Manager", "LastAuthor", "Created", "Modified",
            };

            foreach (var propertyName in builtinNames)
            {
                try
                {
                    dynamic properties = workbook.BuiltinDocumentProperties;
                    dynamic property = properties[propertyName];
                    builtin[propertyName] = ToJToken(property.Value);
                }
                catch
                {
                    builtin[propertyName] = JValue.CreateNull();
                }
            }

            var custom = new JObject();
            try
            {
                dynamic properties = workbook.CustomDocumentProperties;
                var count = Convert.ToInt32(properties.Count);
                for (var i = 1; i <= count; i++)
                {
                    try
                    {
                        dynamic property = properties[i];
                        var propertyName = Convert.ToString(property.Name);
                        if (string.IsNullOrWhiteSpace(propertyName))
                        {
                            continue;
                        }

                        custom[propertyName] = ToJToken(property.Value);
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }

            return new JObject
            {
                ["workbook"] = workbook.Name,
                ["builtin"] = builtin,
                ["custom"] = custom,
            };
        }

        private static object ToPropertyValue(JToken token)
        {
            if (token == null || token.Type == JTokenType.Null || token.Type == JTokenType.Undefined)
            {
                return string.Empty;
            }

            var value = ToCellValue(token);
            return value ?? string.Empty;
        }

        private JObject BuildWorkbookProtectionInfo(Excel.Workbook workbook, string action)
        {
            var protectStructure = false;
            var protectWindows = false;
            try
            {
                dynamic dynWorkbook = workbook;
                protectStructure = Convert.ToBoolean(dynWorkbook.ProtectStructure);
                protectWindows = Convert.ToBoolean(dynWorkbook.ProtectWindows);
            }
            catch
            {
            }

            return new JObject
            {
                ["workbook"] = workbook.Name,
                ["action"] = action,
                ["protect_structure"] = protectStructure,
                ["protect_windows"] = protectWindows,
                ["is_protected"] = protectStructure || protectWindows,
            };
        }

        private static string DescribeCalculation(Excel.XlCalculation calculation)
        {
            switch (calculation)
            {
                case Excel.XlCalculation.xlCalculationAutomatic:
                    return "automatic";
                case Excel.XlCalculation.xlCalculationManual:
                    return "manual";
                case Excel.XlCalculation.xlCalculationSemiautomatic:
                    return "semiautomatic";
                default:
                    return calculation.ToString();
            }
        }
    }
}
