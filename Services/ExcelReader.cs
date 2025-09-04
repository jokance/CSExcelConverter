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

                var column = new DictColumn
                {
                    Name = nameCell,
                    Type = typeCell ?? "string",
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
                        rowData[column.Name] = ConvertValue(cellValue, column.Type);
                    }
                    else
                    {
                        rowData[column.Name] = GetDefaultValue(column.Type);
                    }
                }

                if (hasData)
                {
                    data.Add(rowData);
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
                _ => ExportMode.Dict
            };
        }

        private object? ConvertValue(string value, string type)
        {
            var lowerType = type.ToLower();
            
            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                var items = value.Split(',', StringSplitOptions.RemoveEmptyEntries)
                                 .Select(s => s.Trim())
                                 .Where(s => !string.IsNullOrEmpty(s));
                
                return innerType switch
                {
                    "int" => items.Select(s => int.TryParse(s, out var intVal) ? intVal : 0).ToList(),
                    "float" => items.Select(s => float.TryParse(s, out var floatVal) ? floatVal : 0f).ToList(),
                    "double" => items.Select(s => double.TryParse(s, out var doubleVal) ? doubleVal : 0d).ToList(),
                    "bool" => items.Select(s => ConvertToBool(s)).ToList(),
                    _ => items.ToList()
                };
            }
            
            return lowerType switch
            {
                "int" => int.TryParse(value, out var intVal) ? intVal : 0,
                "float" => float.TryParse(value, out var floatVal) ? floatVal : 0f,
                "double" => double.TryParse(value, out var doubleVal) ? doubleVal : 0d,
                "bool" => ConvertToBool(value),
                "list" => value.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(s => s.Trim()).ToList(), // 向后兼容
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
            
            // 处理list(type)格式
            if (lowerType.StartsWith("list(") && lowerType.EndsWith(")"))
            {
                var innerType = lowerType.Substring(5, lowerType.Length - 6); // 提取括号内的类型
                return innerType switch
                {
                    "int" => new List<int>(),
                    "float" => new List<float>(),
                    "double" => new List<double>(),
                    "bool" => new List<bool>(),
                    _ => new List<string>()
                };
            }
            
            return lowerType switch
            {
                "int" => 0,
                "float" => 0f,
                "double" => 0d,
                "bool" => false,
                "list" => new List<string>(), // 向后兼容
                _ => string.Empty
            };
        }
    }
}