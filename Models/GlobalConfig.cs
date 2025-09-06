namespace CSExcelConverter.Models
{
    public class GlobalConfig
    {
        public string ExcelRootDirectory { get; set; } = "./Excel";
        public string BaseOutputPath { get; set; } = "./output";
        public string ClientSubDirectory { get; set; } = "client";
        public string ServerSubDirectory { get; set; } = "server";
        
        // 全局本地化配置
        public string? SupportedLanguages { get; set; } // 例如: "en,zh,ja,fr"
        public LocalizationMode DefaultLocalizationMode { get; set; } = LocalizationMode.TextId;
        public string PrimaryLanguage { get; set; } = "en";
        public string LocalizationOutputPath { get; set; } = "Localization";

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

        public string GetLocalizationOutputPath()
        {
            return Path.Combine(BaseOutputPath, LocalizationOutputPath);
        }

        public List<string> GetSupportedLanguagesList()
        {
            if (string.IsNullOrEmpty(SupportedLanguages))
                return new List<string>();

            return SupportedLanguages.Split(',', StringSplitOptions.RemoveEmptyEntries)
                                    .Select(l => l.Trim())
                                    .Where(l => !string.IsNullOrEmpty(l))
                                    .ToList();
        }
    }
}