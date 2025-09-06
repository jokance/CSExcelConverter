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
                var sourcesValue = settingSheet.Cells[row, 6].Text?.Trim();

                if (string.IsNullOrEmpty(targetValue) || string.IsNullOrEmpty(modeValue))
                    continue;

                var localizationModeValue = settingSheet.Cells[row, 7].Text?.Trim();

                var config = new ExportConfig
                {
                    Target = ParseExportTarget(targetValue),
                    Mode = ParseExportMode(modeValue),
                    SheetMappings = mappingValue ?? string.Empty,
                    FileName = fileNameValue ?? string.Empty,
                    ExtraParams = string.IsNullOrEmpty(extraParamsValue) ? null : extraParamsValue,
                    Sources = string.IsNullOrEmpty(sourcesValue) ? null : sourcesValue,
                    LocalizationMode = string.IsNullOrEmpty(localizationModeValue) ? null : ParseLocalizationMode(localizationModeValue)
                };

                configs.Add(config);
            }

            return configs;
        }

        public List<string> ParseSources(string? sourcesText)
        {
            var sources = new List<string>();
            if (string.IsNullOrEmpty(sourcesText))
                return sources;

            var parts = sourcesText.Split(',', StringSplitOptions.RemoveEmptyEntries);
            foreach (var part in parts)
            {
                var trimmedPart = part.Trim();
                if (!string.IsNullOrEmpty(trimmedPart))
                {
                    sources.Add(trimmedPart);
                }
            }

            return sources;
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

                var (baseType, isUnique, referenceInfo, isLocalized, primaryLanguage) = ParseTypeWithModifiers(typeCell ?? "string");
                
                var column = new DictColumn
                {
                    Name = nameCell,
                    Type = typeCell ?? "string",
                    BaseType = baseType,
                    IsUnique = isUnique,
                    Target = ParseExportTarget(targetCell ?? "cs"),
                    ExcelColumnIndex = col,
                    ReferenceInfo = referenceInfo,
                    IsLocalized = isLocalized,
                    PrimaryLanguage = primaryLanguage
                };

                columns.Add(column);
            }

            return columns;
        }

        public List<Dictionary<string, object?>> ReadMultipleSourcesDictData(string baseExcelPath, List<string> sourceFiles, string sheetName, List<DictColumn> columns, ExcelWorksheet? currentSheet = null)
        {
            var allData = new List<Dictionary<string, object?>>();
            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            
            // 初始化唯一性跟踪器
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }

            // 首先读取当前Excel文件中的数据（如果存在）
            if (currentSheet != null)
            {
                Console.WriteLine($"读取当前文件中的工作表: {sheetName}");
                var currentData = ReadDictDataFromSheet(currentSheet, columns, uniqueTrackers, null);
                allData.AddRange(currentData);
                Console.WriteLine($"  - 从当前文件读取了 {currentData.Count} 行数据");
            }

            var baseDirectory = Path.GetDirectoryName(baseExcelPath) ?? "";
            
            foreach (var sourceFile in sourceFiles)
            {
                var sourceFilePath = Path.Combine(baseDirectory, sourceFile);
                
                if (!File.Exists(sourceFilePath))
                {
                    Console.WriteLine($"警告: 源文件 '{sourceFilePath}' 不存在，跳过");
                    continue;
                }

                Console.WriteLine($"读取源文件: {sourceFile}");
                
                using var package = new ExcelPackage(new FileInfo(sourceFilePath));
                var sheet = package.Workbook.Worksheets[sheetName];
                
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 在文件 '{sourceFile}' 中找不到工作表 '{sheetName}'，跳过");
                    continue;
                }

                var fileData = ReadDictDataFromSheet(sheet, columns, uniqueTrackers, null);
                allData.AddRange(fileData);
                
                Console.WriteLine($"  - 从 {sourceFile} 读取了 {fileData.Count} 行数据");
            }

            Console.WriteLine($"总共合并了 {allData.Count} 行数据");
            return allData;
        }

        public List<Dictionary<string, object?>> ReadDictData(ExcelWorksheet sheet, List<DictColumn> columns, string excelFilePath = "", string? excelRootDirectory = null)
        {
            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }
            
            // 对于包含引用的列，先构建引用数据缓存
            var referenceCache = BuildReferenceCache(columns, sheet, excelFilePath, excelRootDirectory);
            
            // 缓存构建后，更新包含引用的列的BaseType
            foreach (var column in columns.Where(c => c.ReferenceInfo != null))
            {
                if (column.ReferenceInfo != null)
                {
                    column.BaseType = column.ReferenceInfo.ReferencedType;
                    Console.WriteLine($"检测到引用类型: {column.Name} -> {column.BaseType}");
                }
            }
            
            return ReadDictDataFromSheet(sheet, columns, uniqueTrackers, referenceCache);
        }

        private List<Dictionary<string, object?>> ReadDictDataFromSheet(ExcelWorksheet sheet, List<DictColumn> columns, Dictionary<string, HashSet<object>> uniqueTrackers, Dictionary<string, HashSet<object>>? referenceCache = null)
        {
            var data = new List<Dictionary<string, object?>>();
            if (sheet.Dimension == null || sheet.Dimension.Rows < 5)
                return data;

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

                        // 验证引用
                        if (column.ReferenceInfo != null && referenceCache != null)
                        {
                            var cacheKey = $"{column.ReferenceInfo.ExcelFileName}.{column.ReferenceInfo.SheetName}.{column.ReferenceInfo.ColumnName}";
                            if (referenceCache.TryGetValue(cacheKey, out var validValues))
                            {
                                if (!validValues.Contains(cellValue))
                                {
                                    throw new InvalidOperationException($"字段 '{column.Name}' 在第 {row} 行存在无效引用值: {cellValue}，请检查 {column.ReferenceInfo.ExcelFileName}#{column.ReferenceInfo.SheetName}.{column.ReferenceInfo.ColumnName}");
                                }
                            }
                        }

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

        public Dictionary<object, Dictionary<object, Dictionary<string, object?>>> ReadMultipleSourcesMulDictData(string baseExcelPath, List<string> sourceFiles, string sheetName, List<DictColumn> columns, ExcelWorksheet? currentSheet = null)
        {
            var allData = new Dictionary<object, Dictionary<object, Dictionary<string, object?>>>();
            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            
            // 初始化唯一性跟踪器
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }

            // 首先读取当前Excel文件中的数据（如果存在）
            if (currentSheet != null)
            {
                Console.WriteLine($"读取当前文件中的工作表: {sheetName}");
                var currentData = ReadMulDictDataFromSheet(currentSheet, columns, uniqueTrackers);
                
                // 合并当前文件的数据
                foreach (var primaryKey in currentData.Keys)
                {
                    if (!allData.ContainsKey(primaryKey))
                    {
                        allData[primaryKey] = new Dictionary<object, Dictionary<string, object?>>();
                    }
                    
                    foreach (var secondaryKey in currentData[primaryKey].Keys)
                    {
                        allData[primaryKey][secondaryKey] = currentData[primaryKey][secondaryKey];
                    }
                }
                
                Console.WriteLine($"  - 从当前文件读取了 {currentData.Count} 个主键的数据");
            }

            var baseDirectory = Path.GetDirectoryName(baseExcelPath) ?? "";
            
            foreach (var sourceFile in sourceFiles)
            {
                var sourceFilePath = Path.Combine(baseDirectory, sourceFile);
                
                if (!File.Exists(sourceFilePath))
                {
                    Console.WriteLine($"警告: 源文件 '{sourceFilePath}' 不存在，跳过");
                    continue;
                }

                Console.WriteLine($"读取源文件: {sourceFile}");
                
                using var package = new ExcelPackage(new FileInfo(sourceFilePath));
                var sheet = package.Workbook.Worksheets[sheetName];
                
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 在文件 '{sourceFile}' 中找不到工作表 '{sheetName}'，跳过");
                    continue;
                }

                var fileData = ReadMulDictDataFromSheet(sheet, columns, uniqueTrackers);
                
                // 合并数据
                foreach (var primaryKey in fileData.Keys)
                {
                    if (!allData.ContainsKey(primaryKey))
                    {
                        allData[primaryKey] = new Dictionary<object, Dictionary<string, object?>>();
                    }
                    
                    foreach (var secondaryKey in fileData[primaryKey].Keys)
                    {
                        allData[primaryKey][secondaryKey] = fileData[primaryKey][secondaryKey];
                    }
                }
                
                Console.WriteLine($"  - 从 {sourceFile} 读取了 {fileData.Count} 个主键的数据");
            }

            Console.WriteLine($"总共合并了 {allData.Count} 个主键的数据");
            return allData;
        }

        public Dictionary<object, Dictionary<object, Dictionary<string, object?>>> ReadMulDictData(ExcelWorksheet sheet, List<DictColumn> columns)
        {
            var uniqueTrackers = new Dictionary<string, HashSet<object>>();
            foreach (var column in columns.Where(c => c.IsUnique))
            {
                uniqueTrackers[column.Name] = new HashSet<object>();
            }
            
            return ReadMulDictDataFromSheet(sheet, columns, uniqueTrackers);
        }

        private Dictionary<object, Dictionary<object, Dictionary<string, object?>>> ReadMulDictDataFromSheet(ExcelWorksheet sheet, List<DictColumn> columns, Dictionary<string, HashSet<object>> uniqueTrackers)
        {
            var data = new Dictionary<object, Dictionary<object, Dictionary<string, object?>>>();
            if (sheet.Dimension == null || sheet.Dimension.Rows < 5 || columns.Count < 2)
                return data;

            var primaryKeyColumn = columns[0];
            var secondaryKeyColumn = columns[1];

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

        public List<ConstData> ReadMultipleSourcesConstData(string baseExcelPath, List<string> sourceFiles, string sheetName, ExcelWorksheet? currentSheet = null)
        {
            var allConstants = new List<ConstData>();
            
            // 首先读取当前Excel文件中的数据（如果存在）
            if (currentSheet != null)
            {
                Console.WriteLine($"读取当前文件中的工作表: {sheetName}");
                var currentConstants = ReadConstData(currentSheet);
                allConstants.AddRange(currentConstants);
                Console.WriteLine($"  - 从当前文件读取了 {currentConstants.Count} 个常量");
            }
            
            var baseDirectory = Path.GetDirectoryName(baseExcelPath) ?? "";
            
            foreach (var sourceFile in sourceFiles)
            {
                var sourceFilePath = Path.Combine(baseDirectory, sourceFile);
                
                if (!File.Exists(sourceFilePath))
                {
                    Console.WriteLine($"警告: 源文件 '{sourceFilePath}' 不存在，跳过");
                    continue;
                }

                Console.WriteLine($"读取源文件: {sourceFile}");
                
                using var package = new ExcelPackage(new FileInfo(sourceFilePath));
                var sheet = package.Workbook.Worksheets[sheetName];
                
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 在文件 '{sourceFile}' 中找不到工作表 '{sheetName}'，跳过");
                    continue;
                }

                var fileConstants = ReadConstData(sheet);
                allConstants.AddRange(fileConstants);
                
                Console.WriteLine($"  - 从 {sourceFile} 读取了 {fileConstants.Count} 个常量");
            }

            Console.WriteLine($"总共合并了 {allConstants.Count} 个常量");
            return allConstants;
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

        private LocalizationMode ParseLocalizationMode(string? mode)
        {
            if (string.IsNullOrEmpty(mode))
                return LocalizationMode.TextId;

            return mode.ToLower() switch
            {
                "textid" => LocalizationMode.TextId,
                "direct" => LocalizationMode.Direct,
                "embedded" => LocalizationMode.Embedded,
                _ => LocalizationMode.TextId
            };
        }

        private object? ConvertValue(string value, string type)
        {
            var lowerType = type.ToLower();
            
            // 处理i18n类型
            if (lowerType.StartsWith("i18n(") && lowerType.EndsWith(")"))
            {
                return ParseI18nValue(value, lowerType);
            }
            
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

        private object ParseI18nValue(string value, string i18nType)
        {
            // 解析JSON格式的多语言字符串 {"en":"Hello","zh":"你好","ja":"こんにちは"}
            try
            {
                var languageDict = new Dictionary<string, string>();
                
                // 简化的JSON解析 - 移除外层大括号
                var content = value.Trim();
                if (content.StartsWith("{") && content.EndsWith("}"))
                {
                    content = content.Substring(1, content.Length - 2).Trim();
                }
                
                if (string.IsNullOrEmpty(content))
                    return languageDict;
                
                // 分割语言键值对
                var pairs = SplitDictPairs(content);
                foreach (var pair in pairs)
                {
                    var colonPos = FindTopLevelColonInExcelReader(pair);
                    if (colonPos > 0)
                    {
                        var langCode = pair.Substring(0, colonPos).Trim().Trim('"');
                        var text = pair.Substring(colonPos + 1).Trim().Trim('"');
                        
                        if (!string.IsNullOrEmpty(langCode) && !string.IsNullOrEmpty(text))
                        {
                            languageDict[langCode] = text;
                        }
                    }
                }
                
                return languageDict;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"警告: 解析多语言字符串失败: {value}, 错误: {ex.Message}");
                return new Dictionary<string, string>();
            }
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

        private (string baseType, bool isUnique, ReferenceInfo? referenceInfo, bool isLocalized, string primaryLanguage) ParseTypeWithModifiers(string type)
        {
            if (string.IsNullOrEmpty(type))
                return ("string", false, null, false, "en");

            var lowerType = type.ToLower();

            // 检查是否是 text 类型（新的本地化文本类型）
            if (lowerType == "text" || lowerType.StartsWith("text("))
            {
                var primaryLanguage = "en"; // 默认主语言
                if (lowerType.StartsWith("text(") && lowerType.EndsWith(")"))
                {
                    // 解析 text(zh) 格式的主语言设置
                    var langMatch = System.Text.RegularExpressions.Regex.Match(lowerType, @"^text\(([^)]+)\)$");
                    if (langMatch.Success)
                    {
                        primaryLanguage = langMatch.Groups[1].Value.Trim();
                    }
                }
                return ("string", false, null, true, primaryLanguage);
            }

            // 检查是否是 i18n 类型（保留嵌入式多语言支持）
            if (lowerType.StartsWith("i18n(") && lowerType.EndsWith(")"))
            {
                return ("ImmutableDictionary<string, string>", false, null, true, "embedded");
            }

            // 检查是否是 refer 类型
            if (lowerType.StartsWith("refer(") && lowerType.EndsWith(")"))
            {
                var referenceInfo = ParseReferenceType(type);
                if (referenceInfo != null)
                {
                    return (referenceInfo.ReferencedType, false, referenceInfo, false, "en");
                }
            }

            var hashIndex = type.IndexOf('#');
            if (hashIndex == -1)
                return (type, false, null, false, "en");

            var baseType = type.Substring(0, hashIndex);
            var modifiers = type.Substring(hashIndex + 1).ToLower();
            var isUnique = modifiers.Contains("unique");

            return (baseType, isUnique, null, false, "en");
        }

        private List<string> ParseI18nType(string type)
        {
            // 解析 i18n(en,zh,ja) 格式
            var languages = new List<string>();
            var match = Regex.Match(type, @"^i18n\(([^)]+)\)$", RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                Console.WriteLine($"警告: i18n 类型格式无效: {type}，正确格式为 i18n(en,zh,ja)");
                return languages;
            }

            var languagesStr = match.Groups[1].Value;
            var parts = languagesStr.Split(',', StringSplitOptions.RemoveEmptyEntries);
            foreach (var part in parts)
            {
                var trimmedPart = part.Trim();
                if (!string.IsNullOrEmpty(trimmedPart))
                {
                    languages.Add(trimmedPart);
                }
            }

            return languages;
        }

        private ReferenceInfo? ParseReferenceType(string type)
        {
            // 解析 refer(npc.NPC.type_id) 格式
            var match = Regex.Match(type, @"^refer\(([^.]+)\.([^.]+)\.([^)]+)\)$", RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                Console.WriteLine($"警告: refer 类型格式无效: {type}，正确格式为 refer(file.sheet.column)");
                return null;
            }

            var excelFile = match.Groups[1].Value;
            var sheetName = match.Groups[2].Value;
            var columnName = match.Groups[3].Value;

            // 添加 .xlsx 扩展名（如果没有）
            if (!excelFile.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                excelFile += ".xlsx";
            }

            return new ReferenceInfo
            {
                ExcelFileName = excelFile,
                SheetName = sheetName,
                ColumnName = columnName,
                ReferencedType = "string" // 默认引用类型，可以后续优化为自动检测
            };
        }

        private Dictionary<string, HashSet<object>> BuildReferenceCache(List<DictColumn> columns, ExcelWorksheet currentSheet, string currentExcelPath, string? excelRootDirectory = null)
        {
            var referenceCache = new Dictionary<string, HashSet<object>>();
            
            foreach (var column in columns.Where(c => c.ReferenceInfo != null))
            {
                var refInfo = column.ReferenceInfo!;
                var cacheKey = $"{refInfo.ExcelFileName}.{refInfo.SheetName}.{refInfo.ColumnName}";
                
                if (referenceCache.ContainsKey(cacheKey))
                    continue; // 已经构建过缓存
                
                var validValues = new HashSet<object>();
                
                try
                {
                    ExcelWorksheet? targetSheet = null;
                    
                    // 如果是同一个工作簿，直接获取工作表
                    var currentFileName = string.IsNullOrEmpty(currentExcelPath) ? "" : Path.GetFileName(currentExcelPath);
                    if (!string.IsNullOrEmpty(currentFileName) && refInfo.ExcelFileName.Equals(currentFileName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetSheet = currentSheet.Workbook.Worksheets[refInfo.SheetName];
                        if (targetSheet != null)
                        {
                            // 读取引用表的列头，找到目标列的索引
                            var columnIndex = FindColumnIndex(targetSheet, refInfo.ColumnName);
                            if (columnIndex > 0)
                            {
                                // 获取被引用列的类型信息（从第3行类型定义行读取）
                                var typeCell = targetSheet.Cells[3, columnIndex].Text?.Trim();
                                if (!string.IsNullOrEmpty(typeCell))
                                {
                                    var (baseType, _, _, _, _) = ParseTypeWithModifiers(typeCell);
                                    refInfo.ReferencedType = baseType; // 更新引用的实际类型
                                }

                                // 读取所有有效值
                                for (int row = 5; row <= (targetSheet.Dimension?.Rows ?? 0); row++)
                                {
                                    var cellValue = targetSheet.Cells[row, columnIndex].Text?.Trim();
                                    if (!string.IsNullOrEmpty(cellValue))
                                    {
                                        validValues.Add(cellValue);
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        // 尝试打开引用的Excel文件，支持多种查找路径
                        string? refFilePath = null;
                        
                        // 1. 优先在ExcelRootDirectory中查找（支持子目录递归搜索）
                        if (!string.IsNullOrEmpty(excelRootDirectory) && Directory.Exists(excelRootDirectory))
                        {
                            refFilePath = FindExcelFileInDirectory(excelRootDirectory, refInfo.ExcelFileName);
                        }
                        
                        // 2. 在当前Excel文件的目录中查找
                        if (refFilePath == null)
                        {
                            var currentDir = string.IsNullOrEmpty(currentExcelPath) ? Directory.GetCurrentDirectory() : Path.GetDirectoryName(currentExcelPath) ?? "";
                            var candidatePath = Path.Combine(currentDir, refInfo.ExcelFileName);
                            if (File.Exists(candidatePath))
                            {
                                refFilePath = candidatePath;
                            }
                        }
                        
                        // 3. 在当前工作目录中查找
                        if (refFilePath == null)
                        {
                            var candidatePath = Path.Combine(Directory.GetCurrentDirectory(), refInfo.ExcelFileName);
                            if (File.Exists(candidatePath))
                            {
                                refFilePath = candidatePath;
                            }
                        }
                        
                        if (!string.IsNullOrEmpty(refFilePath))
                        {
                            using var refPackage = new ExcelPackage(new FileInfo(refFilePath));
                            targetSheet = refPackage.Workbook.Worksheets[refInfo.SheetName];
                            
                            if (targetSheet != null)
                            {
                                // 读取引用表的列头，找到目标列的索引
                                var columnIndex = FindColumnIndex(targetSheet, refInfo.ColumnName);
                                if (columnIndex > 0)
                                {
                                    // 获取被引用列的类型信息（从第3行类型定义行读取）
                                    var typeCell = targetSheet.Cells[3, columnIndex].Text?.Trim();
                                    if (!string.IsNullOrEmpty(typeCell))
                                    {
                                        var (baseType, _, _, _, _) = ParseTypeWithModifiers(typeCell);
                                        refInfo.ReferencedType = baseType; // 更新引用的实际类型
                                    }

                                    // 读取所有有效值
                                    for (int row = 5; row <= (targetSheet.Dimension?.Rows ?? 0); row++)
                                    {
                                        var cellValue = targetSheet.Cells[row, columnIndex].Text?.Trim();
                                        if (!string.IsNullOrEmpty(cellValue))
                                        {
                                            validValues.Add(cellValue);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    
                    if (validValues.Count == 0)
                    {
                        Console.WriteLine($"警告: 无法找到引用的工作表或数据 {refInfo.ExcelFileName}#{refInfo.SheetName}.{refInfo.ColumnName}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"警告: 构建引用缓存失败 {cacheKey}: {ex.Message}");
                }
                
                referenceCache[cacheKey] = validValues;
                Console.WriteLine($"构建引用缓存: {cacheKey}，共 {validValues.Count} 个有效值");
            }
            
            return referenceCache;
        }

        private int FindColumnIndex(ExcelWorksheet sheet, string columnName)
        {
            if (sheet.Dimension == null)
                return -1;
                
            // 在第2行（字段名行）查找列名
            for (int col = 1; col <= sheet.Dimension.Columns; col++)
            {
                var cellValue = sheet.Cells[2, col].Text?.Trim();
                if (string.Equals(cellValue, columnName, StringComparison.OrdinalIgnoreCase))
                {
                    return col;
                }
            }
            
            return -1;
        }

        private string? FindExcelFileInDirectory(string rootDirectory, string fileName)
        {
            try
            {
                // 首先在根目录中查找
                var directPath = Path.Combine(rootDirectory, fileName);
                if (File.Exists(directPath))
                {
                    return directPath;
                }

                // 递归搜索子目录
                var foundPath = Directory.GetFiles(rootDirectory, fileName, SearchOption.AllDirectories).FirstOrDefault();
                if (!string.IsNullOrEmpty(foundPath))
                {
                    Console.WriteLine($"在子目录中找到引用文件: {Path.GetRelativePath(rootDirectory, foundPath)}");
                    return foundPath;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"搜索Excel文件时出错 {fileName} in {rootDirectory}: {ex.Message}");
            }

            return null;
        }
    }
}