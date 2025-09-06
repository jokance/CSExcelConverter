using System.Text;
using CSExcelConverter.Models;

namespace CSExcelConverter.Services
{
    public class CodeGenerator
    {
        private readonly PostProcessManager _postProcessManager;
        private TextIdManager? _textIdManager;

        public CodeGenerator()
        {
            _postProcessManager = new PostProcessManager();
        }

        public void SetTextIdManager(TextIdManager textIdManager)
        {
            _textIdManager = textIdManager;
        }
        public void GenerateDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir = "client", string serverDir = "server",
            ExportConfig? config = null, GlobalConfig? globalConfig = null)
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            var className = GetClassNameFromFileName(fileName);

            // Determine localization mode (use config-specific or global default)
            var localizationMode = config?.LocalizationMode ?? globalConfig?.DefaultLocalizationMode ?? LocalizationMode.Direct;
            
            // Check if localization is enabled
            if (localizationMode == LocalizationMode.TextId && HasLocalizedColumns(sheetColumns))
            {
                GenerateTextIdDictCode(fileName, mappings, sheetColumns, sheetData, target, outputPath, clientDir, serverDir, globalConfig);
            }
            else if (localizationMode == LocalizationMode.Embedded && HasLocalizedColumns(sheetColumns))
            {
                GenerateEmbeddedLocalizedDictCode(fileName, mappings, sheetColumns, sheetData, target, outputPath, clientDir, serverDir, globalConfig);
            }
            else
            {
                // Standard non-localized export
                if (target == ExportTarget.Client || target == ExportTarget.Both)
                {
                    GenerateDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className, fileName);
                }

                if (target == ExportTarget.Server || target == ExportTarget.Both)
                {
                    GenerateDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className, fileName);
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
            ExportTarget targetSide, string className, string fileName)
        {
            // 尝试获取后处理器
            var postProcessor = _postProcessManager.GetPostProcessor(fileName);
            var processedData = sheetData;
            var additionalMembers = new List<string>();
            var additionalUsings = new List<string>();

            // 如果存在后处理器，则进行后处理
            if (postProcessor != null)
            {
                try
                {
                    Console.WriteLine($"应用后处理器: {fileName}");
                    var processResult = postProcessor.ProcessDictData(className, sheetData, targetSide);
                    
                    if (processResult.ProcessedData is Dictionary<string, List<Dictionary<string, object?>>> newData)
                    {
                        processedData = newData;
                    }
                    
                    additionalMembers = processResult.AdditionalMembers;
                    additionalUsings = processResult.AdditionalUsings;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"后处理器执行失败: {ex.Message}");
                }
            }

            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            
            // 添加额外的using语句
            foreach (var usingStatement in additionalUsings)
            {
                code.AppendLine($"using {usingStatement};");
            }
            
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            // 生成字段名常量（包括后处理器添加的字段）
            GenerateFieldConstants(code, mappings, sheetColumns, processedData, targetSide);
            code.AppendLine();

            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) ||
                    !processedData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = processedData[mapping.SheetName];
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

                    // 先处理原始列
                    foreach (var column in filteredColumns.Skip(1))
                    {
                        if (row.TryGetValue(column.Name, out var value) && !IsEmptyValue(value))
                        {
                            var fieldConstant = GetFieldConstantName(column.Name);
                            var valueType = string.IsNullOrEmpty(column.BaseType) ? column.Type : column.BaseType;
                            code.AppendLine($"                [{fieldConstant}] = {FormatValue(value, valueType)},");
                        }
                    }
                    
                    // 然后处理后处理器添加的字段（不在原始列定义中）
                    var originalColumnNames = new HashSet<string>(filteredColumns.Select(c => c.Name));
                    foreach (var kvp in row)
                    {
                        if (!originalColumnNames.Contains(kvp.Key) && !IsEmptyValue(kvp.Value))
                        {
                            var fieldConstant = GetFieldConstantName(kvp.Key);
                            var formattedValue = FormatValue(kvp.Value, InferType(kvp.Value));
                            code.AppendLine($"                [{fieldConstant}] = {formattedValue},");
                        }
                    }

                    code.AppendLine("            },");
                }

                code.AppendLine("        };");
                code.AppendLine();
            }

            // 添加额外的类成员（传统方式）
            foreach (var member in additionalMembers)
            {
                code.AppendLine(member);
            }

            // 添加额外的字段（字典方式）
            if (postProcessor != null)
            {
                try
                {
                    var processResult = postProcessor.ProcessDictData(className, sheetData, targetSide);
                    GenerateAdditionalFields(code, processResult.AdditionalFields);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"生成额外字段失败: {ex.Message}");
                }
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

            // 处理refer(...)格式 - refer类型在生成C#代码时使用引用的基础类型，默认为string
            if (lowerType.StartsWith("refer(") && lowerType.EndsWith(")"))
            {
                return "string"; // refer类型默认为string，可以后续扩展为自动检测引用类型
            }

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

            // 处理refer(...)格式 - refer类型在生成值时作为string处理
            if (lowerType.StartsWith("refer(") && lowerType.EndsWith(")"))
            {
                return $"\"{value}\"";
            }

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
            Dictionary<string, List<DictColumn>> sheetColumns, Dictionary<string, List<Dictionary<string, object?>>> processedData, ExportTarget targetSide)
        {
            var allFieldNames = new HashSet<string>();

            // 收集所有字段名（包括原始列和后处理器添加的字段）
            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var filteredColumns = columns.Where(c =>
                    c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

                // 添加原始列字段
                foreach (var column in filteredColumns.Skip(1)) // 跳过第一列（主键）
                {
                    allFieldNames.Add(column.Name);
                }
                
                // 添加后处理器字段
                if (processedData.ContainsKey(mapping.SheetName))
                {
                    var originalColumnNames = new HashSet<string>(columns.Select(c => c.Name));
                    foreach (var row in processedData[mapping.SheetName])
                    {
                        foreach (var fieldName in row.Keys)
                        {
                            if (!originalColumnNames.Contains(fieldName))
                            {
                                allFieldNames.Add(fieldName);
                            }
                        }
                    }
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

        /// <summary>
        /// 根据值推断数据类型
        /// </summary>
        /// <param name="value">要推断类型的值</param>
        /// <returns>推断出的类型字符串</returns>
        private string InferType(object? value)
        {
            return value switch
            {
                null => "string",
                int => "int",
                float => "float",
                double => "double",
                bool => "bool",
                string => "string",
                _ => "string" // 默认为字符串类型
            };
        }

        /// <summary>
        /// 格式化字段值（专门用于AdditionalField）
        /// </summary>
        /// <param name="value">字段值</param>
        /// <param name="fieldType">字段类型</param>
        /// <returns>格式化后的值</returns>
        private string FormatValueForField(object? value, string fieldType)
        {
            if (value == null)
                return "null";

            // 处理ImmutableArray类型
            if (fieldType.StartsWith("ImmutableArray<"))
            {
                if (value is Array array)
                {
                    var elementType = ExtractGenericType(fieldType);
                    var items = new List<string>();
                    
                    foreach (var item in array)
                    {
                        items.Add(FormatValue(item, elementType));
                    }
                    
                    return $"ImmutableArray.Create({string.Join(", ", items)})";
                }
            }
            
            // 其他类型使用原有的FormatValue方法
            return FormatValue(value, fieldType);
        }

        /// <summary>
        /// 提取泛型类型参数
        /// </summary>
        /// <param name="genericType">泛型类型字符串，如"ImmutableArray&lt;string&gt;"</param>
        /// <returns>类型参数，如"string"</returns>
        private string ExtractGenericType(string genericType)
        {
            var start = genericType.IndexOf('<');
            var end = genericType.LastIndexOf('>');
            
            if (start > 0 && end > start)
            {
                return genericType.Substring(start + 1, end - start - 1);
            }
            
            return "object";
        }

        /// <summary>
        /// 生成额外的字段成员
        /// </summary>
        /// <param name="code">代码StringBuilder</param>
        /// <param name="additionalFields">额外字段字典</param>
        private void GenerateAdditionalFields(StringBuilder code, Dictionary<string, AdditionalField> additionalFields)
        {
            if (!additionalFields.Any())
                return;

            code.AppendLine();
            code.AppendLine("        // 后处理添加的字段");

            foreach (var kvp in additionalFields.OrderBy(x => x.Key))
            {
                var fieldName = kvp.Key;
                var field = kvp.Value;

                // 添加注释
                if (!string.IsNullOrEmpty(field.Comment))
                {
                    code.AppendLine($"        /// <summary>");
                    code.AppendLine($"        /// {field.Comment}");
                    code.AppendLine($"        /// </summary>");
                }

                // 生成字段声明
                var modifier = field.IsConstant ? "const" : (field.IsReadOnly ? "static readonly" : "static");
                var formattedValue = FormatValueForField(field.Value, field.Type);
                
                code.AppendLine($"        public {modifier} {field.Type} {fieldName} = {formattedValue};");
            }
        }

        private bool HasLocalizedColumns(Dictionary<string, List<DictColumn>> sheetColumns)
        {
            return sheetColumns.Values.Any(columns => columns.Any(c => c.IsLocalized));
        }

        private void GenerateTextIdDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir, string serverDir, GlobalConfig? globalConfig)
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();
            var className = GetClassNameFromFileName(fileName);

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateTextIdDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className, fileName);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateTextIdDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className, fileName);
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

            // Generate localization files
            GenerateLocalizationFiles(mappings, sheetColumns, sheetData, outputPath, globalConfig);
        }

        private void GenerateTextIdDictCodeForTarget(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget targetSide, string className, string fileName)
        {
            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            code.AppendLine("using CSExcelConverter.Models;");
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) || !sheetData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = sheetData[mapping.SheetName];
                var variableName = mapping.VariableName ?? mapping.SheetName.ToUpper();

                var filteredColumns = columns.Where(c => c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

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
                        if (row.ContainsKey(column.Name))
                        {
                            var value = row[column.Name];
                            if (!IsEmptyValue(value))
                            {
                                if (column.IsLocalized && value is string textValue)
                                {
                                    // Generate text ID for localized text
                                    var textId = GenerateTextId(textValue, $"{mapping.SheetName}.{column.Name}", mapping.SheetName, column.Name, GetRowIndex(row, data));
                                    code.AppendLine($"                [\"{column.Name}\"] = \"{textId}\", // {textValue}");
                                }
                                else
                                {
                                    code.AppendLine($"                [\"{column.Name}\"] = {FormatValue(value, column.BaseType)},");
                                }
                            }
                        }
                    }

                    code.AppendLine("            },");
                }

                code.AppendLine("        };");
                code.AppendLine();
            }

            // Add localization helper methods
            code.AppendLine("        /// <summary>");
            code.AppendLine("        /// 获取本地化文本，如果找不到翻译则返回文本ID");
            code.AppendLine("        /// </summary>");
            code.AppendLine("        public static string GetText(string textId, params object[] args)");
            code.AppendLine("        {");
            code.AppendLine("            return LocalizationService.Instance.GetText(textId, textId, args);");
            code.AppendLine("        }");
            code.AppendLine();

            code.AppendLine("        /// <summary>");
            code.AppendLine("        /// 获取本地化文本，指定默认文本");
            code.AppendLine("        /// </summary>");
            code.AppendLine("        public static string GetText(string textId, string defaultText, params object[] args)");
            code.AppendLine("        {");
            code.AppendLine("            return LocalizationService.Instance.GetText(textId, defaultText, args);");
            code.AppendLine("        }");

            code.AppendLine("    }");
            code.AppendLine("}");
        }

        private string GenerateTextId(string originalText, string context, string sheetName, string columnName, int rowIndex)
        {
            if (_textIdManager == null)
            {
                // Fallback: create simple text ID if manager is not available
                return $"{sheetName}_{columnName}_{rowIndex}".ToUpper();
            }

            return _textIdManager.GetOrCreateTextId(originalText, context, sheetName, columnName, rowIndex);
        }

        private int GetRowIndex(Dictionary<string, object?> row, List<Dictionary<string, object?>> allData)
        {
            return allData.IndexOf(row) + 5; // +5 because Excel data starts from row 5
        }

        private void GenerateLocalizationFiles(List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            string outputPath, GlobalConfig? globalConfig)
        {
            if (_textIdManager == null || globalConfig == null)
                return;

            var supportedLanguages = globalConfig.GetSupportedLanguagesList();
            if (!supportedLanguages.Any())
                return;

            // Export text ID mapping
            _textIdManager.ExportTextIdMap();

            // Generate translation templates for each language
            foreach (var language in supportedLanguages)
            {
                _textIdManager.GenerateTranslationTemplate(language);
            }

            Console.WriteLine($"已生成 {supportedLanguages.Count} 个语言的翻译模板: {string.Join(", ", supportedLanguages)}");
        }

        private void GenerateEmbeddedLocalizedDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir, string serverDir, GlobalConfig? globalConfig)
        {
            if (globalConfig == null)
                return;

            var languages = globalConfig.GetSupportedLanguagesList();
            var className = GetClassNameFromFileName(fileName);

            // This method is for the old embedded localization mode
            // For now, default to unified mode for embedded localization
            GenerateUnifiedLocalizedCode(fileName, mappings, sheetColumns, sheetData, target, outputPath, clientDir, serverDir, className, languages);
        }

        private List<string> ParseLanguageList(string locales)
        {
            return locales.Split(',', StringSplitOptions.RemoveEmptyEntries)
                         .Select(l => l.Trim())
                         .Where(l => !string.IsNullOrEmpty(l))
                         .ToList();
        }

        private void GenerateUnifiedLocalizedCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir, string serverDir, 
            string className, List<string> languages)
        {
            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateLocalizedDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className, fileName, languages, true);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateLocalizedDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className, fileName, languages, true);
            }

            // Write unified files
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

        private void GenerateSeparatedLocalizedCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir, string serverDir,
            string className, List<string> languages)
        {
            // Generate separate file for each language
            foreach (var language in languages)
            {
                var clientCode = new StringBuilder();
                var serverCode = new StringBuilder();

                if (target == ExportTarget.Client || target == ExportTarget.Both)
                {
                    GenerateLocalizedDictCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, $"{className}_{language.ToUpper()}", fileName, new List<string> { language }, false);
                }

                if (target == ExportTarget.Server || target == ExportTarget.Both)
                {
                    GenerateLocalizedDictCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, $"{className}_{language.ToUpper()}", fileName, new List<string> { language }, false);
                }

                var baseFileName = Path.GetFileNameWithoutExtension(fileName);
                var extension = Path.GetExtension(fileName);
                var localizedFileName = $"{baseFileName}_{language.ToUpper()}{extension}";

                if (clientCode.Length > 0)
                {
                    var clientPath = Path.Combine(outputPath, clientDir, localizedFileName);
                    Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                    File.WriteAllText(clientPath, clientCode.ToString());
                }

                if (serverCode.Length > 0)
                {
                    var serverPath = Path.Combine(outputPath, serverDir, localizedFileName);
                    Directory.CreateDirectory(Path.GetDirectoryName(serverPath)!);
                    File.WriteAllText(serverPath, serverCode.ToString());
                }
            }
        }

        private void GenerateFallbackLocalizedCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath, string clientDir, string serverDir,
            string className, List<string> languages)
        {
            var primaryLanguage = languages.First();
            var fallbackLanguages = languages.Skip(1).ToList();

            var clientCode = new StringBuilder();
            var serverCode = new StringBuilder();

            if (target == ExportTarget.Client || target == ExportTarget.Both)
            {
                GenerateFallbackLocalizedCodeForTarget(clientCode, mappings, sheetColumns, sheetData, ExportTarget.Client, className, fileName, primaryLanguage, fallbackLanguages);
            }

            if (target == ExportTarget.Server || target == ExportTarget.Both)
            {
                GenerateFallbackLocalizedCodeForTarget(serverCode, mappings, sheetColumns, sheetData, ExportTarget.Server, className, fileName, primaryLanguage, fallbackLanguages);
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

        private void GenerateLocalizedDictCodeForTarget(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget targetSide, string className, string fileName, List<string> languages, bool includeAllLanguages)
        {
            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) || !sheetData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = sheetData[mapping.SheetName];
                var variableName = mapping.VariableName ?? mapping.SheetName.ToUpper();

                var filteredColumns = columns.Where(c => c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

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
                        if (row.ContainsKey(column.Name))
                        {
                            var value = row[column.Name];
                            if (!IsEmptyValue(value))
                            {
                                if (column.IsLocalized && value is Dictionary<string, string> localizedValue)
                                {
                                    if (includeAllLanguages)
                                    {
                                        code.AppendLine($"                [\"{column.Name}\"] = {FormatLocalizedValue(localizedValue, languages)},");
                                    }
                                    else
                                    {
                                        var singleLanguage = languages.First();
                                        var text = localizedValue.GetValueOrDefault(singleLanguage, "");
                                        code.AppendLine($"                [\"{column.Name}\"] = \"{text}\",");
                                    }
                                }
                                else
                                {
                                    code.AppendLine($"                [\"{column.Name}\"] = {FormatValue(value, column.BaseType)},");
                                }
                            }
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

        private void GenerateFallbackLocalizedCodeForTarget(StringBuilder code, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget targetSide, string className, string fileName, string primaryLanguage, List<string> fallbackLanguages)
        {
            code.AppendLine("using System.Collections.Generic;");
            code.AppendLine("using System.Collections.Immutable;");
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");
            code.AppendLine($"        public const string PRIMARY_LANGUAGE = \"{primaryLanguage}\";");
            code.AppendLine($"        public static readonly ImmutableArray<string> FALLBACK_LANGUAGES = ImmutableArray.Create({string.Join(", ", fallbackLanguages.Select(l => $"\"{l}\""))});");
            code.AppendLine();

            // Add helper method for getting localized text
            code.AppendLine("        public static string GetLocalizedText(Dictionary<string, string> localizedData, string? preferredLanguage = null)");
            code.AppendLine("        {");
            code.AppendLine("            var language = preferredLanguage ?? PRIMARY_LANGUAGE;");
            code.AppendLine("            if (localizedData.TryGetValue(language, out var text) && !string.IsNullOrEmpty(text))");
            code.AppendLine("                return text;");
            code.AppendLine();
            code.AppendLine("            foreach (var fallbackLang in FALLBACK_LANGUAGES)");
            code.AppendLine("            {");
            code.AppendLine("                if (localizedData.TryGetValue(fallbackLang, out var fallbackText) && !string.IsNullOrEmpty(fallbackText))");
            code.AppendLine("                    return fallbackText;");
            code.AppendLine("            }");
            code.AppendLine();
            code.AppendLine("            return localizedData.Values.FirstOrDefault(v => !string.IsNullOrEmpty(v)) ?? \"\";");
            code.AppendLine("        }");
            code.AppendLine();

            // Generate data with localized dictionaries
            foreach (var mapping in mappings)
            {
                if (!sheetColumns.ContainsKey(mapping.SheetName) || !sheetData.ContainsKey(mapping.SheetName))
                    continue;

                var columns = sheetColumns[mapping.SheetName];
                var data = sheetData[mapping.SheetName];
                var variableName = mapping.VariableName ?? mapping.SheetName.ToUpper();

                var filteredColumns = columns.Where(c => c.Target == targetSide || c.Target == ExportTarget.Both).ToList();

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
                        if (row.ContainsKey(column.Name))
                        {
                            var value = row[column.Name];
                            if (!IsEmptyValue(value))
                            {
                                if (column.IsLocalized && value is Dictionary<string, string> localizedValue)
                                {
                                    code.AppendLine($"                [\"{column.Name}\"] = {FormatLocalizedValue(localizedValue, new List<string> { primaryLanguage }.Concat(fallbackLanguages).ToList())},");
                                }
                                else
                                {
                                    code.AppendLine($"                [\"{column.Name}\"] = {FormatValue(value, column.BaseType)},");
                                }
                            }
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

        private string FormatLocalizedValue(Dictionary<string, string> localizedValue, List<string> languages)
        {
            var pairs = new List<string>();
            foreach (var lang in languages)
            {
                if (localizedValue.TryGetValue(lang, out var text) && !string.IsNullOrEmpty(text))
                {
                    pairs.Add($"[\"{lang}\"] = \"{text}\"");
                }
            }
            return $"new Dictionary<string, string> {{ {string.Join(", ", pairs)} }}";
        }
    }
}