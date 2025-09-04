using CSExcelConverter.Models;
using CSExcelConverter.Services;
using OfficeOpenXml;

namespace CSExcelConverter
{
    public static class CommandLineProcessor
    {
        public static void ProcessCommandLine(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("用法: CSExcelConverter <Excel文件路径> [输出目录] [客户端子目录] [服务端子目录]");
                Console.WriteLine("示例: CSExcelConverter config.xlsx ./output client server");
                return;
            }

            string excelPath = args[0];
            var globalConfig = new Models.GlobalConfig();
            
            if (args.Length > 1) globalConfig.BaseOutputPath = args[1];
            if (args.Length > 2) globalConfig.ClientSubDirectory = args[2];
            if (args.Length > 3) globalConfig.ServerSubDirectory = args[3];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"错误: Excel文件 '{excelPath}' 不存在");
                return;
            }

            try
            {
                Console.WriteLine($"开始处理Excel文件: {excelPath}");
                
                var excelReader = new ExcelReader();
                var codeGenerator = new CodeGenerator();
                
                var configs = excelReader.ReadExportConfigs(excelPath);
                Console.WriteLine($"找到 {configs.Count} 个导出配置");

                using var package = new ExcelPackage(new FileInfo(excelPath));

                foreach (var config in configs)
                {
                    Console.WriteLine($"处理配置: {config.Mode} 模式, 目标: {config.Target}, 文件: {config.FileName}");
                    
                    var mappings = excelReader.ParseSheetMappings(config.SheetMappings, config.Mode);
                    
                    if (config.Mode == ExportMode.Dict)
                    {
                        ProcessDictMode(package, excelReader, codeGenerator, config, mappings, globalConfig);
                    }
                    else if (config.Mode == ExportMode.Const)
                    {
                        ProcessConstMode(package, excelReader, codeGenerator, config, mappings, globalConfig);
                    }
                    else if (config.Mode == ExportMode.MulDict)
                    {
                        ProcessMulDictMode(package, excelReader, codeGenerator, config, mappings, globalConfig);
                    }
                }

                Console.WriteLine("Excel导出完成!");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"错误: {ex.Message}");
                Console.WriteLine($"堆栈跟踪: {ex.StackTrace}");
            }
        }

        private static void ProcessDictMode(ExcelPackage package, ExcelReader excelReader, 
            CodeGenerator codeGenerator, ExportConfig config, List<SheetMapping> mappings, Models.GlobalConfig globalConfig)
        {
            var sheetColumns = new Dictionary<string, List<DictColumn>>();
            var sheetData = new Dictionary<string, List<Dictionary<string, object?>>>();

            foreach (var mapping in mappings)
            {
                var sheet = package.Workbook.Worksheets[mapping.SheetName];
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 找不到工作表 '{mapping.SheetName}'");
                    continue;
                }

                Console.WriteLine($"读取Dict工作表: {mapping.SheetName}");
                
                var columns = excelReader.ReadDictColumns(sheet);
                var data = excelReader.ReadDictData(sheet, columns);
                
                sheetColumns[mapping.SheetName] = columns;
                sheetData[mapping.SheetName] = data;
                
                Console.WriteLine($"  - 列数: {columns.Count}, 数据行数: {data.Count}");
            }

            if (sheetColumns.Any())
            {
                codeGenerator.GenerateDictCode(config.FileName, mappings, sheetColumns, 
                    sheetData, config.Target, globalConfig.BaseOutputPath, 
                    globalConfig.ClientSubDirectory, globalConfig.ServerSubDirectory);
                Console.WriteLine($"Dict代码已生成: {config.FileName}");
            }
        }

        private static void ProcessConstMode(ExcelPackage package, ExcelReader excelReader,
            CodeGenerator codeGenerator, ExportConfig config, List<SheetMapping> mappings, Models.GlobalConfig globalConfig)
        {
            var allConstants = new List<ConstData>();

            foreach (var mapping in mappings)
            {
                var sheet = package.Workbook.Worksheets[mapping.SheetName];
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 找不到工作表 '{mapping.SheetName}'");
                    continue;
                }

                Console.WriteLine($"读取Const工作表: {mapping.SheetName}");
                
                var constants = excelReader.ReadConstData(sheet);
                allConstants.AddRange(constants);
                
                Console.WriteLine($"  - 常量数: {constants.Count}");
            }

            if (allConstants.Any())
            {
                codeGenerator.GenerateConstCode(config.FileName, allConstants, config.Target, globalConfig.BaseOutputPath,
                    globalConfig.ClientSubDirectory, globalConfig.ServerSubDirectory);
                Console.WriteLine($"Const代码已生成: {config.FileName}");
            }
        }

        private static void ProcessMulDictMode(ExcelPackage package, ExcelReader excelReader,
            CodeGenerator codeGenerator, ExportConfig config, List<SheetMapping> mappings, Models.GlobalConfig globalConfig)
        {
            var sheetColumns = new Dictionary<string, List<DictColumn>>();
            var sheetData = new Dictionary<string, Dictionary<object, Dictionary<object, Dictionary<string, object?>>>>();

            foreach (var mapping in mappings)
            {
                var sheet = package.Workbook.Worksheets[mapping.SheetName];
                if (sheet == null)
                {
                    Console.WriteLine($"警告: 找不到工作表 '{mapping.SheetName}'");
                    continue;
                }

                Console.WriteLine($"读取MulDict工作表: {mapping.SheetName}");
                
                var columns = excelReader.ReadDictColumns(sheet);
                var data = excelReader.ReadMulDictData(sheet, columns);
                
                sheetColumns[mapping.SheetName] = columns;
                sheetData[mapping.SheetName] = data;
                
                Console.WriteLine($"  - 列数: {columns.Count}, 主键数: {data.Count}");
            }

            if (sheetColumns.Any())
            {
                codeGenerator.GenerateMulDictCode(config.FileName, mappings, sheetColumns, 
                    sheetData, config.Target, globalConfig.BaseOutputPath, 
                    globalConfig.ClientSubDirectory, globalConfig.ServerSubDirectory);
                Console.WriteLine($"MulDict代码已生成: {config.FileName}");
            }
        }
    }
}