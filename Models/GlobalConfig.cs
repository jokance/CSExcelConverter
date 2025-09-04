namespace CSExcelConverter.Models
{
    public class GlobalConfig
    {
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
    }
}