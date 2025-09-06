using System.Collections.Concurrent;
using System.Text.Json;

namespace CSExcelConverter.Models
{
    /// <summary>
    /// 运行时本地化服务，提供文本翻译功能
    /// </summary>
    public class LocalizationService
    {
        private static LocalizationService? _instance;
        private static readonly object _lock = new object();

        private readonly ConcurrentDictionary<string, Dictionary<string, string>> _translations = new();
        private string _currentLanguage = "en";
        private string _fallbackLanguage = "en";
        private bool _isInitialized = false;

        /// <summary>
        /// 获取本地化服务单例实例
        /// </summary>
        public static LocalizationService Instance
        {
            get
            {
                if (_instance == null)
                {
                    lock (_lock)
                    {
                        _instance ??= new LocalizationService();
                    }
                }
                return _instance;
            }
        }

        /// <summary>
        /// 当前语言
        /// </summary>
        public string CurrentLanguage
        {
            get => _currentLanguage;
            set
            {
                if (_currentLanguage != value)
                {
                    _currentLanguage = value;
                    OnLanguageChanged?.Invoke(value);
                }
            }
        }

        /// <summary>
        /// 回退语言
        /// </summary>
        public string FallbackLanguage
        {
            get => _fallbackLanguage;
            set => _fallbackLanguage = value;
        }

        /// <summary>
        /// 是否已初始化
        /// </summary>
        public bool IsInitialized => _isInitialized;

        /// <summary>
        /// 支持的语言列表
        /// </summary>
        public IReadOnlyCollection<string> SupportedLanguages => _translations.Keys.ToArray();

        /// <summary>
        /// 语言改变事件
        /// </summary>
        public event Action<string>? OnLanguageChanged;

        /// <summary>
        /// 初始化本地化服务
        /// </summary>
        /// <param name="localizationPath">本地化文件目录路径</param>
        /// <param name="defaultLanguage">默认语言</param>
        /// <param name="fallbackLanguage">回退语言</param>
        public void Initialize(string localizationPath, string defaultLanguage = "en", string fallbackLanguage = "en")
        {
            _currentLanguage = defaultLanguage;
            _fallbackLanguage = fallbackLanguage;
            
            LoadTranslations(localizationPath);
            _isInitialized = true;
            
            Console.WriteLine($"本地化服务已初始化，支持 {SupportedLanguages.Count} 种语言: {string.Join(", ", SupportedLanguages)}");
        }

        /// <summary>
        /// 从目录加载翻译文件
        /// </summary>
        private void LoadTranslations(string localizationPath)
        {
            if (!Directory.Exists(localizationPath))
            {
                Console.WriteLine($"本地化目录不存在: {localizationPath}");
                return;
            }

            var translationFiles = Directory.GetFiles(localizationPath, "Translations_*.json");
            
            foreach (var file in translationFiles)
            {
                try
                {
                    var fileName = Path.GetFileNameWithoutExtension(file);
                    var languageCode = fileName.Replace("Translations_", "").ToLower();
                    
                    LoadTranslationFile(file, languageCode);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"加载翻译文件失败 {file}: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// 加载单个翻译文件
        /// </summary>
        private void LoadTranslationFile(string filePath, string languageCode)
        {
            var jsonContent = File.ReadAllText(filePath);
            using var document = JsonDocument.Parse(jsonContent);
            
            var translations = new Dictionary<string, string>();
            
            foreach (var property in document.RootElement.EnumerateObject())
            {
                // 跳过元数据
                if (property.Name.StartsWith("$"))
                    continue;
                    
                var textId = property.Name;
                string translation = "";
                
                if (property.Value.ValueKind == JsonValueKind.String)
                {
                    // 简单字符串格式
                    translation = property.Value.GetString() ?? "";
                }
                else if (property.Value.ValueKind == JsonValueKind.Object)
                {
                    // 复杂对象格式，提取translation字段
                    if (property.Value.TryGetProperty("translation", out var translationElement))
                    {
                        translation = translationElement.GetString() ?? "";
                    }
                }
                
                if (!string.IsNullOrEmpty(translation))
                {
                    translations[textId] = translation;
                }
            }
            
            _translations[languageCode] = translations;
            Console.WriteLine($"已加载 {languageCode} 语言翻译: {translations.Count} 个条目");
        }

        /// <summary>
        /// 获取本地化文本
        /// </summary>
        /// <param name="textId">文本ID</param>
        /// <param name="defaultText">默认文本（通常是原始文本）</param>
        /// <param name="args">格式化参数</param>
        /// <returns>本地化后的文本</returns>
        public string GetText(string textId, string defaultText = "", params object[] args)
        {
            if (!_isInitialized)
            {
                Console.WriteLine("警告: 本地化服务未初始化，返回默认文本");
                return string.IsNullOrEmpty(defaultText) ? textId : defaultText;
            }

            var text = GetRawText(textId, defaultText);
            
            // 如果有格式化参数，应用格式化
            if (args?.Length > 0)
            {
                try
                {
                    text = string.Format(text, args);
                }
                catch (FormatException ex)
                {
                    Console.WriteLine($"文本格式化失败 {textId}: {ex.Message}");
                    // 格式化失败时返回原文本
                }
            }
            
            return text;
        }

        /// <summary>
        /// 获取原始文本（不进行格式化）
        /// </summary>
        private string GetRawText(string textId, string defaultText)
        {
            // 尝试当前语言
            if (_translations.TryGetValue(_currentLanguage, out var currentTranslations) &&
                currentTranslations.TryGetValue(textId, out var currentText) &&
                !string.IsNullOrEmpty(currentText))
            {
                return currentText;
            }

            // 尝试回退语言
            if (_currentLanguage != _fallbackLanguage &&
                _translations.TryGetValue(_fallbackLanguage, out var fallbackTranslations) &&
                fallbackTranslations.TryGetValue(textId, out var fallbackText) &&
                !string.IsNullOrEmpty(fallbackText))
            {
                return fallbackText;
            }

            // 返回默认文本或文本ID
            return string.IsNullOrEmpty(defaultText) ? textId : defaultText;
        }

        /// <summary>
        /// 批量获取文本
        /// </summary>
        public Dictionary<string, string> GetTexts(IEnumerable<string> textIds, string language = "")
        {
            var targetLanguage = string.IsNullOrEmpty(language) ? _currentLanguage : language;
            var result = new Dictionary<string, string>();
            
            foreach (var textId in textIds)
            {
                result[textId] = GetText(textId);
            }
            
            return result;
        }

        /// <summary>
        /// 检查文本ID是否存在翻译
        /// </summary>
        public bool HasTranslation(string textId, string language = "")
        {
            var targetLanguage = string.IsNullOrEmpty(language) ? _currentLanguage : language;
            
            return _translations.TryGetValue(targetLanguage, out var translations) &&
                   translations.ContainsKey(textId) &&
                   !string.IsNullOrEmpty(translations[textId]);
        }

        /// <summary>
        /// 获取翻译统计信息
        /// </summary>
        public LocalizationStats GetStats()
        {
            var allTextIds = new HashSet<string>();
            foreach (var translations in _translations.Values)
            {
                foreach (var textId in translations.Keys)
                {
                    allTextIds.Add(textId);
                }
            }

            var languageStats = new Dictionary<string, int>();
            foreach (var lang in _translations.Keys)
            {
                languageStats[lang] = _translations[lang].Count;
            }

            return new LocalizationStats
            {
                TotalTextIds = allTextIds.Count,
                SupportedLanguages = SupportedLanguages.ToArray(),
                TranslationCounts = languageStats,
                CurrentLanguage = _currentLanguage,
                FallbackLanguage = _fallbackLanguage
            };
        }

        /// <summary>
        /// 重新加载翻译
        /// </summary>
        public void Reload(string localizationPath)
        {
            _translations.Clear();
            LoadTranslations(localizationPath);
            OnLanguageChanged?.Invoke(_currentLanguage);
        }

        /// <summary>
        /// 添加运行时翻译
        /// </summary>
        public void AddTranslation(string language, string textId, string translation)
        {
            if (!_translations.TryGetValue(language, out var translations))
            {
                translations = new Dictionary<string, string>();
                _translations[language] = translations;
            }
            
            translations[textId] = translation;
        }
    }

    /// <summary>
    /// 本地化统计信息
    /// </summary>
    public class LocalizationStats
    {
        public int TotalTextIds { get; set; }
        public string[] SupportedLanguages { get; set; } = Array.Empty<string>();
        public Dictionary<string, int> TranslationCounts { get; set; } = new();
        public string CurrentLanguage { get; set; } = "";
        public string FallbackLanguage { get; set; } = "";
    }

    /// <summary>
    /// 本地化扩展方法
    /// </summary>
    public static class LocalizationExtensions
    {
        /// <summary>
        /// 字符串本地化扩展方法
        /// </summary>
        /// <param name="textId">文本ID</param>
        /// <param name="defaultText">默认文本</param>
        /// <param name="args">格式化参数</param>
        /// <returns>本地化文本</returns>
        public static string Localize(this string textId, string defaultText = "", params object[] args)
        {
            return LocalizationService.Instance.GetText(textId, defaultText, args);
        }

        /// <summary>
        /// 检查是否有翻译
        /// </summary>
        public static bool HasTranslation(this string textId, string language = "")
        {
            return LocalizationService.Instance.HasTranslation(textId, language);
        }
    }
}