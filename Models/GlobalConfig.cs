namespace CSExcelConverter.Models
{
    public class GlobalConfig
    {
        public string ExcelRootDirectory { get; set; } = "./Excel";
        public string BaseOutputPath { get; set; } = "./output";
        public string ClientSubDirectory { get; set; } = "client";
        public string ServerSubDirectory { get; set; } = "server";

        public string GetClientOutputPath()
        {
            return Path.Combine(BaseOutputPath, ClientSubDirectory);
        }

        public string GetServerOutputPath()
        {
            return Path.Combine(BaseOutputPath, ServerSubDirectory);
        }

        public string GetExcelFilePath(string fileName)
        {
            return Path.Combine(ExcelRootDirectory, fileName);
        }
    }
}