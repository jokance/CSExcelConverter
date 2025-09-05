using System.Text;
using CSExcelConverter.Models;

namespace CSExcelConverter.Services
{
    public class CodeGenerator
    {
        public void GenerateDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir = "client", string serverDir = "server")
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            var className = GetClassNameFromFileName(fileName);

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className);
            }

            if (clientCode.Length > 0)
            {
                var clientPath = Path.Combine(outputPath, clientDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                File.WriteAllText(clientPath, clientCode.ToString());
            }

            if (serverCode.Length > 0)
            {
                var serverPath = Path.Combine(outputPath, serverDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(serverPath)!);
                File.WriteAllText(serverPath, serverCode.ToString());
            }
        }

        public void GenerateConstCode(string fileName, List<ConstData> constants,
            ExportTarget target, string outputPath, string clientDir = "client", string serverDir = "server")
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            var className = GetClassNameFromFileName(fileName);

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateConstCodeForTarget(clientCode, constants, ExportTarget.Client, className);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateConstCodeForTarget(serverCode, constants, ExportTarget.Server, className);
            }

            if (clientCode.Length > 0)
            {
                var clientPath = Path.Combine(outputPath, clientDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                File.WriteAllText(clientPath, clientCode.ToString());
            }

            if (serverCode.Length > 0)
            {
                var serverPath = Path.Combine(outputPath, serverDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(serverPath)!);
                File.WriteAllText(serverPath, serverCode.ToString());
            }
        }

        public void GenerateMulDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, Dictionary<object, Dictionary<object, Dictionary<string, object?>>>> sheetData,
            ExportTarget target, string outputPath, string clientDir = "client", string serverDir = "server")
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            var className = GetClassNameFromFileName(fileName);

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateMulDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateMulDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className);
            }

            if (clientCode.Length > 0)
            {
                var clientPath = Path.Combine(outputPath, clientDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                File.WriteAllText(clientPath, clientCode.ToString());
            }

            if (serverCode.Length > 0)
            {
                var serverPath = Path.Combine(outputPath, serverDir, fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(serverPath)!);
                File.WriteAllText(serverPath, serverCode.ToString());
            }
        }

        private void GenerateDictCodeForTarget(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget targetSide, string className)
        {
            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            // 生成字段名常量
            GenerateFieldConstants(code, mappings, sheetColumns, targetSide);
            code.AppendLine();

            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) ||
                    !sheetData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = sheetData[mapping.SheetName];
                var variableName = mapping.VariableName ?? mapping.SheetName.ToUpper();

                var filteredColumns = columns.Where(c =>
                    c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

                if (!filteredColumns.Any())
                    continue;

                var keyType = string.IsNullOrEmpty(columns[0].BaseType) ? columns[0].Type : columns[0].BaseType;
                code.AppendLine($"        public static readonly Dictionary<{GetCSharpType(keyType)}, Dictionary<string, object>> {variableName} = new()");
                code.AppendLine("        {");

                foreach (var row in data)
                {
                    var keyValue = row[columns[0].Name];
                    if (keyValue == null) continue;

                    code.AppendLine($"            [{FormatValue(keyValue, keyType)}] = new Dictionary<string, object>");
                    code.AppendLine("            {");

                    foreach (var column in filteredColumns.Skip(1))
                    {
                        if (row.TryGetValue(column.Name, out var value) && !IsEmptyValue(value))
                        {
                            var fieldConstant = GetFieldConstantName(column.Name);
                            var valueType = string.IsNullOrEmpty(column.BaseType) ? column.Type : column.BaseType;
                            code.AppendLine($"                [{fieldConstant}] = {FormatValue(value, valueType)},");
                        }
                    }

                    code.AppendLine("            },");
                }

                code.AppendLine("        };");
                code.AppendLine();
            }

            code.AppendLine("    }");
            code.AppendLine("}");
        }

        private void GenerateConstCodeForTarget(StringBuilder code, List<ConstData> constants, ExportTarget targetSide, string className)
        {
            var filteredConstants = constants.Where(c =>
                c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

            if (!filteredConstants.Any())
                return;

            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            foreach (var constant in filteredConstants)
            {
                var constantName = ToConstantCase(constant.Name);
                code.AppendLine($"        public static readonly {GetCSharpType(constant.Type)} {constantName} = {FormatValue(constant.Value, constant.Type)};");
            }

            code.AppendLine("    }");
            code.AppendLine("}");
        }

        private void GenerateMulDictCodeForTarget(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, Dictionary<object, Dictionary<object, Dictionary<string, object?>>>> sheetData,
            ExportTarget targetSide, string className)
        {
            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            // 生成字段名常量
            GenerateMulDictFieldConstants(code, mappings, sheetColumns, targetSide);
            code.AppendLine();

            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) ||
                    !sheetData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = sheetData[mapping.SheetName];
                var variableName = mapping.VariableName ?? mapping.SheetName.ToUpper();

                var filteredColumns = columns.Where(c =>
                    c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

                if (filteredColumns.Count < 2)
                    continue;

                var primaryKeyType = GetCSharpType(string.IsNullOrEmpty(columns[0].BaseType) ? columns[0].Type : columns[0].BaseType);
                var secondaryKeyType = GetCSharpType(string.IsNullOrEmpty(columns[1].BaseType) ? columns[1].Type : columns[1].BaseType);

                code.AppendLine($"        public static readonly Dictionary<{primaryKeyType}, Dictionary<{secondaryKeyType}, Dictionary<string, object>>> {variableName} = new()");
                code.AppendLine("        {");

                foreach (var primaryKvp in data)
                {
                    var primaryKey = primaryKvp.Key;
                    var secondaryData = primaryKvp.Value;

                    var primaryType = string.IsNullOrEmpty(columns[0].BaseType) ? columns[0].Type : columns[0].BaseType;
                    code.AppendLine($"            [{FormatValue(primaryKey, primaryType)}] = new Dictionary<{secondaryKeyType}, Dictionary<string, object>>");
                    code.AppendLine("            {");

                    foreach (var secondaryKvp in secondaryData)
                    {
                        var secondaryKey = secondaryKvp.Key;
                        var rowData = secondaryKvp.Value;

                        var secondaryType = string.IsNullOrEmpty(columns[1].BaseType) ? columns[1].Type : columns[1].BaseType;
                        code.AppendLine($"                [{FormatValue(secondaryKey, secondaryType)}] = new Dictionary<string, object>");
                        code.AppendLine("                {");

                        foreach (var column in filteredColumns.Skip(2))
                        {
                            if (rowData.TryGetValue(column.Name, out var value) && !IsEmptyValue(value))
                            {
                                var fieldConstant = GetFieldConstantName(column.Name);
                                var valueType = string.IsNullOrEmpty(column.BaseType) ? column.Type : column.BaseType;
                                code.AppendLine($"                    [{fieldConstant}] = {FormatValue(value, valueType)},");
                            }
                        }

                        code.AppendLine("                },");
                    }

                    code.AppendLine("            },");
                }

                code.AppendLine("        };");
                code.AppendLine();
            }

            code.AppendLine("    }");
            code.AppendLine("}");
        }

        private void GenerateMulDictFieldConstants(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns, ExportTarget targetSide)
        {
            var allFieldNames = new HashSet<string>();

            // 收集所有字段名（跳过前两列：主键和子键）
            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var filteredColumns = columns.Where(c =>
                    c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

                foreach (var column in filteredColumns.Skip(2)) // 跳过前两列（主键和子键）
                {
                    allFieldNames.Add(column.Name);
                }
            }

            if (allFieldNames.Any())
            {
                code.AppendLine("        // 字段名常量");
                foreach (var fieldName in allFieldNames.OrderBy(x => x))
                {
                    var constantName = GetFieldConstantName(fieldName);
                    code.AppendLine($"        public const string {constantName} = \"{fieldName}\";");
                }
            }
        }

        private string GetCSharpType(string type)
        {
            var lowerType = type.ToLower();

            // 处理dict(keyType:valueType)格式
            if (lowerType.StartsWith("dict(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                var colonIndex = FindTopLevelColon(innerType);
                if (colonIndex > 0)
                {
                    var keyType = innerType.Substring(0, colonIndex).Trim();
                    var valueType = innerType.Substring(colonIndex + 1).Trim();
                    var keyTypeCSharp = GetCSharpType(keyType);
                    var valueTypeCSharp = GetCSharpType(valueType);
                    return $"Dictionary<{keyTypeCSharp}, {valueTypeCSharp}>";
                }
                return "Dictionary<string, object>"; // 默认fallback
            }

            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                return innerType switch
                {
                    "int" => "ImmutableArray<int>",
                    "float" => "ImmutableArray<float>",
                    "double" => "ImmutableArray<double>",
                    "bool" => "ImmutableArray<bool>",
                    _ => "ImmutableArray<string>"
                };
            }

            return lowerType switch
            {
                "int" => "int",
                "float" => "float",
                "double" => "double",
                "bool" => "bool",
                "list" => "ImmutableArray<string>", // 向后兼容
                _ => "string"
            };
        }

        private string FormatValue(object? value, string type)
        {
            if (value == null)
                return "null";

            var lowerType = type.ToLower();

            // 处理dict(keyType:valueType)格式
            if (lowerType.StartsWith("dict(") && lowerType.EndsWith(")"))
            {
                var dict = (Dictionary<object, object>)value;
                var innerType = lowerType.Substring(5, lowerType.Length - 6);
                var colonIndex = FindTopLevelColon(innerType);
                
                string keyType = "string";
                string valueType = "string";
                
                if (colonIndex > 0)
                {
                    keyType = innerType.Substring(0, colonIndex).Trim();
                    valueType = innerType.Substring(colonIndex + 1).Trim();
                }
                
                return FormatDict(dict, keyType, valueType);
            }

            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                return innerType switch
                {
                    "int" => FormatArrayOfType((int[])value, "int"),
                    "float" => FormatArrayOfType((float[])value, "float"),
                    "double" => FormatArrayOfType((double[])value, "double"),
                    "bool" => FormatArrayOfType((bool[])value, "bool"),
                    _ => FormatArray((string[])value)
                };
            }

            return lowerType switch
            {
                "int" => value.ToString() ?? "0",
                "float" => $"{value}f",
                "double" => $"{value}d",
                "bool" => value.ToString()?.ToLower() ?? "false",
                "list" => FormatArray((string[])value), // 向后兼容
                _ => $"\"{value}\""
            };
        }

        private string FormatArray(string[] array)
        {
            var items = array.Select(item => $"\"{item}\"");
            return $"ImmutableArray.Create({string.Join(", ", items)})";
        }

        private string FormatArrayOfType<T>(T[] array, string typeName)
        {
            var items = array.Select(item => typeName switch
            {
                "int" => item?.ToString() ?? "0",
                "float" => $"{item}f",
                "double" => $"{item}d",
                "bool" => item?.ToString()?.ToLower() ?? "false",
                _ => $"\"{item}\""
            });

            return $"ImmutableArray.Create({string.Join(", ", items)})";
        }

        private string GetClassNameFromFileName(string fileName)
        {
            // 移除文件扩展名
            var nameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);

            // 转换为PascalCase类名
            var className = ToPascalCase(nameWithoutExtension);

            // 确保类名有效
            if (string.IsNullOrEmpty(className) || !char.IsLetter(className[0]))
            {
                className = "Config" + className;
            }

            return className;
        }

        private string ToPascalCase(string input)
        {
            if (string.IsNullOrEmpty(input))
                return "ConfigData";

            // 如果输入已经是有效的类名格式（第一个字符是大写字母），直接返回
            if (char.IsUpper(input[0]) && input.All(c => char.IsLetterOrDigit(c)))
            {
                return input;
            }

            var parts = input.Split(new[] { '_', '-', ' ', '.' }, StringSplitOptions.RemoveEmptyEntries);

            // 如果没有分隔符，直接处理整个字符串
            if (parts.Length == 1)
            {
                var part = parts[0];
                return char.ToUpper(part[0]) + (part.Length > 1 ? part.Substring(1) : "");
            }

            var result = "";
            foreach (var part in parts)
            {
                if (string.IsNullOrEmpty(part)) continue;

                // 首字母大写，其余小写
                result += char.ToUpper(part[0]) + (part.Length > 1 ? part.Substring(1).ToLower() : "");
            }

            return string.IsNullOrEmpty(result) ? "ConfigData" : result;
        }

        private string ToConstantCase(string input)
        {
            if (string.IsNullOrEmpty(input))
                return "CONSTANT";

            // 简单地将所有字母转换为大写，保留其他字符
            return input.ToUpper();
        }

        private void GenerateFieldConstants(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns, ExportTarget targetSide)
        {
            var allFieldNames = new HashSet<string>();

            // 收集所有字段名
            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var filteredColumns = columns.Where(c =>
                    c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

                foreach (var column in filteredColumns.Skip(1)) // 跳过第一列（主键）
                {
                    allFieldNames.Add(column.Name);
                }
            }

            if (allFieldNames.Any())
            {
                code.AppendLine("        // 字段名常量");
                foreach (var fieldName in allFieldNames.OrderBy(x => x))
                {
                    var constantName = GetFieldConstantName(fieldName);
                    code.AppendLine($"        public const string {constantName} = \"{fieldName}\";");
                }
            }
        }

        private string GetFieldConstantName(string fieldName)
        {
            if (string.IsNullOrEmpty(fieldName))
                return "FIELD";

            // 转换为常量命名格式：FIELD_NAME
            var constantName = fieldName.ToUpper();

            // 如果字段名包含特殊字符，转换为下划线
            constantName = System.Text.RegularExpressions.Regex.Replace(constantName, @"[^A-Z0-9]", "_");

            // 确保以字母开头
            if (!char.IsLetter(constantName[0]))
            {
                constantName = "FIELD_" + constantName;
            }

            return constantName;
        }

        private bool IsEmptyValue(object? value)
        {
            if (value == null)
                return true;

            if (value is string stringValue)
                return string.IsNullOrEmpty(stringValue);

            if (value is System.Collections.IList listValue)
                return listValue.Count == 0;

            return false;
        }

        private string FormatDict(Dictionary<object, object> dict, string keyType, string valueType)
        {
            if (dict.Count == 0)
            {
                var keyTypeCSharp = GetCSharpType(keyType);
                var valueTypeCSharp = GetCSharpType(valueType);
                return $"new Dictionary<{keyTypeCSharp}, {valueTypeCSharp}>()";
            }
            
            var keyTypeCSharpFormatted = GetCSharpType(keyType);
            var valueTypeCSharpFormatted = GetCSharpType(valueType);
            var pairs = new List<string>();
            
            foreach (var kvp in dict)
            {
                var formattedKey = FormatValue(kvp.Key, keyType);
                var formattedValue = FormatValue(kvp.Value, valueType);
                pairs.Add($"[{formattedKey}] = {formattedValue}");
            }
            
            return $"new Dictionary<{keyTypeCSharpFormatted}, {valueTypeCSharpFormatted}> {{ {string.Join(", ", pairs)} }}";
        }

        private int FindTopLevelColon(string input)
        {
            int depth = 0;
            for (int i = 0; i < input.Length; i++)
            {
                char c = input[i];
                if (c == '(' || c == '<')
                    depth++;
                else if (c == ')' || c == '>')
                    depth--;
                else if (c == ':' && depth == 0)
                    return i;
            }
            return -1; // 没有找到顶级冒号
        }
    }
}