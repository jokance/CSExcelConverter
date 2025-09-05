using OfficeOpenXml;
using CSExcelConverter.Models;
using System.Text.RegularExpressions;

namespace CSExcelConverter.Services
{
    public class ExcelReader
    {
        public ExcelReader()
        {

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }

        public List<ExportConfig> ReadExportConfigs(string excelPath)
        {
            var configs = new List<ExportConfig>();

            using var package = new ExcelPackage(new FileInfo(excelPath));
            var settingSheet = package.Workbook.Worksheets["#Setting"];

            if (settingSheet == null)
            {
                throw new InvalidOperationException("找不到#Setting工作表");
            }

            for (int row = 2; row <= settingSheet.Dimension?.Rows; row++)
            {
                var targetValue = settingSheet.Cells[row, 1].Text?.Trim();
                var modeValue = settingSheet.Cells[row, 2].Text?.Trim();
                var mappingValue = settingSheet.Cells[row, 3].Text?.Trim();
                var fileNameValue = settingSheet.Cells[row, 4].Text?.Trim();
                var extraParamsValue = settingSheet.Cells[row, 5].Text?.Trim();

                if (string.IsNullOrEmpty(targetValue) || string.IsNullOrEmpty(modeValue))
                    continue;

                var config = new ExportConfig
                {
                    Target = ParseExportTarget(targetValue),
                    Mode = ParseExportMode(modeValue),
                    SheetMappings = mappingValue ?? string.Empty,
                    FileName = fileNameValue ?? string.Empty,
                    ExtraParams = string.IsNullOrEmpty(extraParamsValue) ? null : extraParamsValue
                };

                configs.Add(config);
            }

            return configs;
        }

        public List<SheetMapping> ParseSheetMappings(string mappingText, ExportMode mode)
        {
            var mappings = new List<SheetMapping>();
            if (string.IsNullOrEmpty(mappingText))
                return mappings;

            var parts = mappingText.Split(',', StringSplitOptions.RemoveEmptyEntries);
            foreach (var part in parts)
            {
                var trimmedPart = part.Trim();
                if (mode == ExportMode.Dict && trimmedPart.Contains('='))
                {
                    var equalIndex = trimmedPart.IndexOf('=');
                    var sheetName = trimmedPart.Substring(0, equalIndex).Trim();
                    var variableName = trimmedPart.Substring(equalIndex + 1).Trim();
                    mappings.Add(new SheetMapping { SheetName = sheetName, VariableName = variableName });
                }
                else
                {
                    mappings.Add(new SheetMapping { SheetName = trimmedPart, VariableName = null });
                }
            }

            return mappings;
        }

        public List<DictColumn> ReadDictColumns(ExcelWorksheet sheet)
        {
            var columns = new List<DictColumn>();
            if (sheet.Dimension == null || sheet.Dimension.Columns < 1)
                return columns;

            for (int col = 1; col <= sheet.Dimension.Columns; col++)
            {
                var descCell = sheet.Cells[1, col].Text?.Trim();
                var nameCell = sheet.Cells[2, col].Text?.Trim();
                var typeCell = sheet.Cells[3, col].Text?.Trim();
                var targetCell = sheet.Cells[4, col].Text?.Trim();

                if (string.IsNullOrEmpty(nameCell))
                    break;

                // 跳过第一行以#开头的列
                if (!string.IsNullOrEmpty(descCell) && descCell.StartsWith("#"))
                    continue;

                var (baseType, isUnique) = ParseTypeWithModifiers(typeCell ?? "string");
                
                var column = new DictColumn
                {
                    Name = nameCell,
                    Type = typeCell ?? "string",
                    BaseType = baseType,
                    IsUnique = isUnique,
                    Target = ParseExportTarget(targetCell ?? "cs"),
                    ExcelColumnIndex = col
                };

                columns.Add(column);
            }

            return columns;
        }

        public List<Dictionary<string, object?>> ReadDictData(ExcelWorksheet sheet, List<DictColumn> columns)
        {
            var data = new List<Dictionary<string, object?>>();
            if (sheet.Dimension == null || sheet.Dimension.Rows < 5)
                return data;

            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }

            for (int row = 5; row <= sheet.Dimension.Rows; row++)
            {
                var rowData = new Dictionary<string, object?>();
                bool hasData = false;

                for (int col = 0; col < columns.Count; col++)
                {
                    var column = columns[col];
                    var cellValue = sheet.Cells[row, column.ExcelColumnIndex].Text?.Trim();

                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        hasData = true;
                        var convertedValue = ConvertValue(cellValue, column.BaseType);
                        rowData[column.Name] = convertedValue;

                        if (column.IsUnique && convertedValue != null)
                        {
                            if (uniqueTrackers[column.Name].Contains(convertedValue))
                            {
                                throw new InvalidOperationException($"字段 '{column.Name}' 在第 {row} 行存在重复值: {convertedValue}");
                            }
                            uniqueTrackers[column.Name].Add(convertedValue);
                        }
                    }
                    else
                    {
                        rowData[column.Name] = GetDefaultValue(column.BaseType);
                    }
                }

                if (hasData)
                {
                    data.Add(rowData);
                }
            }

            return data;
        }

        public Dictionary<object, Dictionary<object, Dictionary<string, object?>>> ReadMulDictData(ExcelWorksheet sheet, List<DictColumn> columns)
        {
            var data = new Dictionary<object, Dictionary<object, Dictionary<string, object?>>>();
            if (sheet.Dimension == null || sheet.Dimension.Rows < 5 || columns.Count < 2)
                return data;

            var primaryKeyColumn = columns[0];
            var secondaryKeyColumn = columns[1];

            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }

            for (int row = 5; row <= sheet.Dimension.Rows; row++)
            {
                var primaryKeyValue = sheet.Cells[row, primaryKeyColumn.ExcelColumnIndex].Text?.Trim();
                var secondaryKeyValue = sheet.Cells[row, secondaryKeyColumn.ExcelColumnIndex].Text?.Trim();

                if (string.IsNullOrEmpty(primaryKeyValue) || string.IsNullOrEmpty(secondaryKeyValue))
                    continue;

                var convertedPrimaryKey = ConvertValue(primaryKeyValue, primaryKeyColumn.BaseType);
                var convertedSecondaryKey = ConvertValue(secondaryKeyValue, secondaryKeyColumn.BaseType);

                if (convertedPrimaryKey == null || convertedSecondaryKey == null)
                    continue;

                if (primaryKeyColumn.IsUnique && convertedPrimaryKey != null)
                {
                    if (uniqueTrackers[primaryKeyColumn.Name].Contains(convertedPrimaryKey))
                    {
                        throw new InvalidOperationException($"字段 '{primaryKeyColumn.Name}' 在第 {row} 行存在重复值: {convertedPrimaryKey}");
                    }
                    uniqueTrackers[primaryKeyColumn.Name].Add(convertedPrimaryKey);
                }

                if (secondaryKeyColumn.IsUnique && convertedSecondaryKey != null)
                {
                    if (uniqueTrackers[secondaryKeyColumn.Name].Contains(convertedSecondaryKey))
                    {
                        throw new InvalidOperationException($"字段 '{secondaryKeyColumn.Name}' 在第 {row} 行存在重复值: {convertedSecondaryKey}");
                    }
                    uniqueTrackers[secondaryKeyColumn.Name].Add(convertedSecondaryKey);
                }

                var rowData = new Dictionary<string, object?>();
                bool hasData = false;

                for (int col = 2; col < columns.Count; col++)
                {
                    var column = columns[col];
                    var cellValue = sheet.Cells[row, column.ExcelColumnIndex].Text?.Trim();

                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        hasData = true;
                        var convertedValue = ConvertValue(cellValue, column.BaseType);
                        rowData[column.Name] = convertedValue;

                        if (column.IsUnique && convertedValue != null)
                        {
                            if (uniqueTrackers[column.Name].Contains(convertedValue))
                            {
                                throw new InvalidOperationException($"字段 '{column.Name}' 在第 {row} 行存在重复值: {convertedValue}");
                            }
                            uniqueTrackers[column.Name].Add(convertedValue);
                        }
                    }
                }

                if (hasData)
                {
                    if (!data.ContainsKey(convertedPrimaryKey))
                    {
                        data[convertedPrimaryKey] = new Dictionary<object, Dictionary<string, object?>>();
                    }
                    data[convertedPrimaryKey][convertedSecondaryKey] = rowData;
                }
            }

            return data;
        }

        public List<ConstData> ReadConstData(ExcelWorksheet sheet)
        {
            var constants = new List<ConstData>();
            if (sheet.Dimension == null || sheet.Dimension.Rows < 2)
                return constants;

            for (int row = 2; row <= sheet.Dimension.Rows; row++)
            {
                var nameCell = sheet.Cells[row, 1].Text?.Trim();
                var targetCell = sheet.Cells[row, 2].Text?.Trim();
                var typeCell = sheet.Cells[row, 3].Text?.Trim();
                var valueCell = sheet.Cells[row, 4].Text?.Trim();

                if (string.IsNullOrEmpty(nameCell) || string.IsNullOrEmpty(valueCell))
                    continue;

                var constData = new ConstData
                {
                    Name = nameCell,
                    Target = ParseExportTarget(targetCell ?? "cs"),
                    Type = typeCell ?? "string",
                    Value = ConvertValue(valueCell, typeCell ?? "string")
                };

                constants.Add(constData);
            }

            return constants;
        }

        private ExportTarget ParseExportTarget(string target)
        {
            return target.ToLower() switch
            {
                "c" => ExportTarget.Client,
                "s" => ExportTarget.Server,
                "cs" => ExportTarget.Both,
                _ => ExportTarget.Both
            };
        }

        private ExportMode ParseExportMode(string mode)
        {
            return mode.ToLower() switch
            {
                "dict" => ExportMode.Dict,
                "const" => ExportMode.Const,
                "mul_dict" => ExportMode.MulDict,
                _ => ExportMode.Dict
            };
        }

        private object? ConvertValue(string value, string type)
        {
            var lowerType = type.ToLower();
            
            // 处理dict(keyType:valueType)格式
            if (lowerType.StartsWith("dict(") && lowerType.EndsWith(")"))
            {
                return ParseDictValue(value, lowerType);
            }
            
            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                var items = value.Split(',', StringSplitOptions.RemoveEmptyEntries)
                                 .Select(s => s.Trim())
                                 .Where(s => !string.IsNullOrEmpty(s));
                
                return innerType switch
                {
                    "int" => items.Select(s => int.TryParse(s, out var intVal) ? intVal : 0).ToArray(),
                    "float" => items.Select(s => float.TryParse(s, out var floatVal) ? floatVal : 0f).ToArray(),
                    "double" => items.Select(s => double.TryParse(s, out var doubleVal) ? doubleVal : 0d).ToArray(),
                    "bool" => items.Select(s => ConvertToBool(s)).ToArray(),
                    _ => items.ToArray()
                };
            }
            
            return lowerType switch
            {
                "int" => int.TryParse(value, out var intVal) ? intVal : 0,
                "float" => float.TryParse(value, out var floatVal) ? floatVal : 0f,
                "double" => double.TryParse(value, out var doubleVal) ? doubleVal : 0d,
                "bool" => ConvertToBool(value),
                "list" => value.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(s => s.Trim()).ToArray(), // 向后兼容
                _ => value
            };
        }

        private bool ConvertToBool(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return false;
                
            var trimmed = value.Trim();
            
            // 支持 0/1
            if (trimmed == "0")
                return false;
            if (trimmed == "1")
                return true;
            
            // 支持 true/false (不区分大小写)
            if (bool.TryParse(trimmed, out var boolVal))
                return boolVal;
                
            // 默认为false
            return false;
        }

        private object? GetDefaultValue(string type)
        {
            var lowerType = type.ToLower();
            
            // 处理dict(keyType:valueType)格式
            if (lowerType.StartsWith("dict(") && lowerType.EndsWith(")"))
            {
                return new Dictionary<object, object>();
            }
            
            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                return innerType switch
                {
                    "int" => new int[0],
                    "float" => new float[0],
                    "double" => new double[0],
                    "bool" => new bool[0],
                    _ => new string[0]
                };
            }
            
            return lowerType switch
            {
                "int" => 0,
                "float" => 0f,
                "double" => 0d,
                "bool" => false,
                "list" => new string[0], // 向后兼容
                _ => string.Empty
            };
        }

        private object ParseDictValue(string value, string dictType)
        {
            // 提取字典类型信息
            var innerType = dictType.Substring(5, dictType.Length - 6); // dict(...) -> ...
            var colonIndex = FindTopLevelColonInExcelReader(innerType);
            
            string keyType = "string";
            string valueType = "string";
            
            if (colonIndex > 0)
            {
                keyType = innerType.Substring(0, colonIndex).Trim();
                valueType = innerType.Substring(colonIndex + 1).Trim();
            }
            
            // 解析JSON格式的字典值 {"key1":value1,"key2":value2}
            try
            {
                var dict = new Dictionary<object, object>();
                
                // 简化的JSON解析 - 移除外层大括号
                var content = value.Trim();
                if (content.StartsWith("{") && content.EndsWith("}"))
                {
                    content = content.Substring(1, content.Length - 2).Trim();
                }
                
                if (string.IsNullOrEmpty(content))
                    return dict;
                
                // 分割键值对
                var pairs = SplitDictPairs(content);
                foreach (var pair in pairs)
                {
                    var colonPos = FindTopLevelColonInExcelReader(pair);
                    if (colonPos > 0)
                    {
                        var keyStr = pair.Substring(0, colonPos).Trim().Trim('"');
                        var valueStr = pair.Substring(colonPos + 1).Trim().Trim('"');
                        
                        var convertedKey = ConvertValue(keyStr, keyType);
                        var convertedValue = ConvertValue(valueStr, valueType);
                        
                        if (convertedKey != null)
                            dict[convertedKey] = convertedValue;
                    }
                }
                
                return dict;
            }
            catch
            {
                return new Dictionary<object, object>();
            }
        }

        private List<string> SplitDictPairs(string content)
        {
            var pairs = new List<string>();
            var current = "";
            int depth = 0;
            bool inQuotes = false;
            
            for (int i = 0; i < content.Length; i++)
            {
                char c = content[i];
                
                if (c == '"' && (i == 0 || content[i - 1] != '\\'))
                    inQuotes = !inQuotes;
                else if (!inQuotes)
                {
                    if (c == '{' || c == '(')
                        depth++;
                    else if (c == '}' || c == ')')
                        depth--;
                    else if (c == ',' && depth == 0)
                    {
                        pairs.Add(current.Trim());
                        current = "";
                        continue;
                    }
                }
                
                current += c;
            }
            
            if (!string.IsNullOrEmpty(current))
                pairs.Add(current.Trim());
                
            return pairs;
        }

        private int FindTopLevelColonInExcelReader(string input)
        {
            int depth = 0;
            bool inQuotes = false;
            
            for (int i = 0; i < input.Length; i++)
            {
                char c = input[i];
                
                if (c == '"' && (i == 0 || input[i - 1] != '\\'))
                    inQuotes = !inQuotes;
                else if (!inQuotes)
                {
                    if (c == '(' || c == '<' || c == '{')
                        depth++;
                    else if (c == ')' || c == '>' || c == '}')
                        depth--;
                    else if (c == ':' && depth == 0)
                        return i;
                }
            }
            return -1;
        }

        private (string baseType, bool isUnique) ParseTypeWithModifiers(string type)
        {
            if (string.IsNullOrEmpty(type))
                return ("string", false);

            var hashIndex = type.IndexOf('#');
            if (hashIndex == -1)
                return (type, false);

            var baseType = type.Substring(0, hashIndex);
            var modifiers = type.Substring(hashIndex + 1).ToLower();
            var isUnique = modifiers.Contains("unique");

            return (baseType, isUnique);
        }
    }
}