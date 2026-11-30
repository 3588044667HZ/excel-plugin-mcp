using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Newtonsoft.Json.Linq;
using ExcelMcpServer.Mcp;

namespace ExcelMcpServer.Mcp.Tools
{
    /// <summary>
    /// Runtime argument validation that mirrors the JSON schemas but never trusts
    /// the client. All failures raise INVALID_PARAMS before touching COM.
    /// </summary>
    public static class ToolArgumentValidator
    {
        public static JObject RequireObject(JToken arguments)
        {
            var obj = arguments as JObject;
            if (obj == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "参数必须是 JSON 对象（arguments）");
            }

            return obj;
        }

        public static int RequireInt(JObject args, string name, int? min = null, int? max = null)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"缺少必填参数：{name}");
            }

            int value;
            if (token.Type == JTokenType.Integer)
            {
                value = token.Value<int>();
            }
            else if (token.Type == JTokenType.Float)
            {
                var d = token.Value<double>();
                if (Math.Abs(d - Math.Round(d)) > 0.0001)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是整数");
                }

                value = (int)Math.Round(d);
            }
            else
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是整数");
            }

            if (min.HasValue && value < min.Value)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能小于 {min.Value}");
            }

            if (max.HasValue && value > max.Value)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能大于 {max.Value}");
            }

            return value;
        }

        public static int? OptionalInt(JObject args, string name, int? min = null, int? max = null)
        {
            if (args[name] == null || args[name].Type == JTokenType.Null)
            {
                return null;
            }

            return RequireInt(args, name, min, max);
        }

        public static string RequireString(JObject args, string name)
        {
            var value = OptionalString(args, name);
            if (string.IsNullOrEmpty(value))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"缺少必填参数：{name}");
            }

            return value;
        }

        public static string OptionalString(JObject args, string name)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type != JTokenType.String)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是字符串");
            }

            return token.Value<string>().Trim();
        }

        public static string RequireEnum(JObject args, string name, params string[] allowed)
        {
            var value = RequireString(args, name);
            return NormalizeEnum(value, name, allowed);
        }

        public static string OptionalEnum(JObject args, string name, string fallback, params string[] allowed)
        {
            var value = OptionalString(args, name);
            return value == null ? fallback : NormalizeEnum(value, name, allowed);
        }

        public static bool RequireBool(JObject args, string name)
        {
            var value = OptionalBool(args, name);
            if (!value.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"缺少必填参数：{name}");
            }

            return value.Value;
        }

        public static bool? OptionalBool(JObject args, string name)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type != JTokenType.Boolean)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是布尔值");
            }

            return token.Value<bool>();
        }

        public static double RequireDouble(JObject args, string name, double? min = null, double? max = null)
        {
            var value = OptionalDouble(args, name, min, max);
            if (!value.HasValue)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"缺少必填参数：{name}");
            }

            return value.Value;
        }

        public static double? OptionalDouble(JObject args, string name, double? min = null, double? max = null)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            double value;
            if (token.Type == JTokenType.Integer || token.Type == JTokenType.Float)
            {
                value = token.Value<double>();
            }
            else
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是数值");
            }

            if (min.HasValue && value < min.Value)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能小于 {min.Value}");
            }

            if (max.HasValue && value > max.Value)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能大于 {max.Value}");
            }

            return value;
        }

        public static JArray RequireArray(JObject args, string name)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"缺少必填参数：{name}");
            }

            var array = token as JArray;
            if (array == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是数组");
            }

            return array;
        }

        public static JArray OptionalArray(JObject args, string name)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            var array = token as JArray;
            if (array == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是数组");
            }

            return array;
        }

        public static List<string> RequireStringArray(JObject args, string name)
        {
            var array = RequireArray(args, name);
            var result = new List<string>();
            foreach (var item in array)
            {
                if (item.Type != JTokenType.String)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 的元素必须是字符串");
                }

                var text = item.Value<string>();
                if (!string.IsNullOrWhiteSpace(text))
                {
                    result.Add(text.Trim());
                }
            }

            if (result.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能为空");
            }

            return result;
        }

        public static List<string> OptionalStringArray(JObject args, string name)
        {
            var array = OptionalArray(args, name);
            if (array == null)
            {
                return null;
            }

            var result = new List<string>();
            foreach (var item in array)
            {
                if (item.Type != JTokenType.String)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 的元素必须是字符串");
                }

                var text = item.Value<string>();
                if (!string.IsNullOrWhiteSpace(text))
                {
                    result.Add(text.Trim());
                }
            }

            return result;
        }

        public static List<int> OptionalIntArray(JObject args, string name)
        {
            var array = OptionalArray(args, name);
            if (array == null)
            {
                return null;
            }

            var result = new List<int>();
            foreach (var item in array)
            {
                if (item.Type == JTokenType.Integer)
                {
                    result.Add(item.Value<int>());
                }
                else if (item.Type == JTokenType.Float)
                {
                    var d = item.Value<double>();
                    if (Math.Abs(d - Math.Round(d)) > 0.0001)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 的元素必须是整数");
                    }

                    result.Add((int)Math.Round(d));
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 的元素必须是整数");
                }
            }

            return result;
        }

        /// <summary>
        /// Validates a 2D array of values. Rows must be non-empty and rectangular.
        /// </summary>
        public static JArray RequireMatrix(JObject args, string name)
        {
            var array = RequireArray(args, name);
            if (array.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 不能为空");
            }

            var width = -1;
            foreach (var rowToken in array)
            {
                var row = rowToken as JArray;
                if (row == null || row.Count == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是非空的二维数组");
                }

                if (width < 0)
                {
                    width = row.Count;
                }
                else if (row.Count != width)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 的行长度必须一致");
                }
            }

            return array;
        }

        public static JObject OptionalObject(JObject args, string name)
        {
            var token = args[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            var obj = token as JObject;
            if (obj == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"参数 {name} 必须是对象");
            }

            return obj;
        }

        private static string NormalizeEnum(string value, string name, string[] allowed)
        {
            var match = allowed.FirstOrDefault(a => string.Equals(a, value, StringComparison.OrdinalIgnoreCase));
            if (match == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"参数 {name}='{value}' 非法，可选值：{string.Join("/", allowed)}");
            }

            return match.ToLowerInvariant();
        }

        public static string Invariant(object value)
        {
            return Convert.ToString(value, CultureInfo.InvariantCulture);
        }
    }
}
