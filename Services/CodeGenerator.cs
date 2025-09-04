using System.Text;
using CSExcelConverter.Models;

namespace CSExcelConverter.Services
{
    public class CodeGenerator
    {
        public void GenerateDictCode(string fileName, List<SheetMapping> mappings,
            Dictionary<string, List<DictColumn>> sheetColumns,
            Dictionary<string, List<Dictionary<string, object?>>> sheetData,
            ExportTarget target, string outputPath)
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
                var clientPath = Path.Combine(outputPath, "client", fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                File.WriteAllText(clientPath, clientCode.ToString());
            }

            if (serverCode.Length > 0)
            {
                var serverPath = Path.Combine(outputPath, "server", fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(serverPath)!);
                File.WriteAllText(serverPath, serverCode.ToString());
            }
        }

        public void GenerateConstCode(string fileName, List<ConstData> constants,
            ExportTarget target, string outputPath)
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
                var clientPath = Path.Combine(outputPath, "client", fileName);
                Directory.CreateDirectory(Path.GetDirectoryName(clientPath)!);
                File.WriteAllText(clientPath, clientCode.ToString());
            }

            if (serverCode.Length > 0)
            {
                var serverPath = Path.Combine(outputPath, "server", fileName);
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
            code.AppendLine();
            code.AppendLine("namespace GameConfig");
            code.AppendLine("{");
            code.AppendLine($"    public static class {className}");
            code.AppendLine("    {");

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

                code.AppendLine($"        public static readonly Dictionary<{GetCSharpType(columns[0].Type)}, Dictionary<string, object>> {variableName} = new()");
                code.AppendLine("        {");

                foreach (var row in data)
                {
                    var keyValue = row[columns[0].Name];
                    if (keyValue == null) continue;

                    code.AppendLine($"            [{FormatValue(keyValue, columns[0].Type)}] = new Dictionary<string, object>");
                    code.AppendLine("            {");

                    foreach (var column in filteredColumns.Skip(1))
                    {
                        if (row.TryGetValue(column.Name, out var value))
                        {
                            code.AppendLine($"                [\"{column.Name}\"] = {FormatValue(value, column.Type)},");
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

        private string GetCSharpType(string type)
        {
            return type.ToLower() switch
            {
                "int" => "int",
                "float" => "float",
                "double" => "double",
                "bool" => "bool",
                "list" => "List<string>",
                _ => "string"
            };
        }

        private string FormatValue(object? value, string type)
        {
            if (value == null)
                return "null";

            return type.ToLower() switch
            {
                "int" => value.ToString() ?? "0",
                "float" => $"{value}f",
                "double" => $"{value}d",
                "bool" => value.ToString()?.ToLower() ?? "false",
                "list" => FormatList((List<string>)value),
                _ => $"\"{value}\""
            };
        }

        private string FormatList(List<string> list)
        {
            var items = list.Select(item => $"\"{item}\"");
            return $"new List<string> {{ {string.Join(", ", items)} }}";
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
    }
}