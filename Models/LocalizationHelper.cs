using System.Collections.Immutable;

namespace CSExcelConverter.Models
{
    /// <summary>
    /// 本地化辅助类，提供多语言字符串的处理和访问方法
    /// </summary>
    public static class LocalizationHelper
    {
        /// <summary>
        /// 获取本地化文本，支持回退机制
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <param name="preferredLanguage">首选语言</param>
        /// <param name="fallbackLanguages">回退语言列表</param>
        /// <returns>本地化文本</returns>
        public static string GetLocalizedText(Dictionary<string, string> localizedData, 
            string preferredLanguage, IEnumerable<string>? fallbackLanguages = null)
        {
            if (localizedData == null || localizedData.Count == 0)
                return "";

            // 尝试首选语言
            if (localizedData.TryGetValue(preferredLanguage, out var text) && !string.IsNullOrEmpty(text))
                return text;

            // 尝试回退语言
            if (fallbackLanguages != null)
            {
                foreach (var fallbackLang in fallbackLanguages)
                {
                    if (localizedData.TryGetValue(fallbackLang, out var fallbackText) && !string.IsNullOrEmpty(fallbackText))
                        return fallbackText;
                }
            }

            // 返回任意非空值
            return localizedData.Values.FirstOrDefault(v => !string.IsNullOrEmpty(v)) ?? "";
        }

        /// <summary>
        /// 获取本地化文本，使用预定义的语言优先级
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <param name="languagePriority">语言优先级列表</param>
        /// <returns>本地化文本</returns>
        public static string GetLocalizedText(Dictionary<string, string> localizedData, 
            IEnumerable<string> languagePriority)
        {
            if (localizedData == null || localizedData.Count == 0)
                return "";

            foreach (var language in languagePriority)
            {
                if (localizedData.TryGetValue(language, out var text) && !string.IsNullOrEmpty(text))
                    return text;
            }

            // 返回任意非空值
            return localizedData.Values.FirstOrDefault(v => !string.IsNullOrEmpty(v)) ?? "";
        }

        /// <summary>
        /// 检查本地化数据是否包含指定语言
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <param name="language">语言代码</param>
        /// <returns>是否包含指定语言</returns>
        public static bool HasLanguage(Dictionary<string, string> localizedData, string language)
        {
            return localizedData?.ContainsKey(language) == true && 
                   !string.IsNullOrEmpty(localizedData[language]);
        }

        /// <summary>
        /// 获取本地化数据中可用的语言列表
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <returns>可用语言列表</returns>
        public static ImmutableArray<string> GetAvailableLanguages(Dictionary<string, string> localizedData)
        {
            if (localizedData == null)
                return ImmutableArray<string>.Empty;

            return localizedData.Where(kvp => !string.IsNullOrEmpty(kvp.Value))
                               .Select(kvp => kvp.Key)
                               .ToImmutableArray();
        }

        /// <summary>
        /// 验证本地化数据的完整性
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <param name="requiredLanguages">必需的语言列表</param>
        /// <returns>验证结果和缺失的语言</returns>
        public static (bool IsValid, ImmutableArray<string> MissingLanguages) ValidateCompleteness(
            Dictionary<string, string> localizedData, IEnumerable<string> requiredLanguages)
        {
            if (localizedData == null)
            {
                return (false, requiredLanguages.ToImmutableArray());
            }

            var missingLanguages = requiredLanguages
                .Where(lang => !HasLanguage(localizedData, lang))
                .ToImmutableArray();

            return (missingLanguages.Length == 0, missingLanguages);
        }

        /// <summary>
        /// 格式化本地化数据为可读字符串（调试用）
        /// </summary>
        /// <param name="localizedData">本地化数据字典</param>
        /// <returns>格式化的字符串</returns>
        public static string FormatForDebug(Dictionary<string, string> localizedData)
        {
            if (localizedData == null || localizedData.Count == 0)
                return "[Empty]";

            var items = localizedData
                .Where(kvp => !string.IsNullOrEmpty(kvp.Value))
                .Select(kvp => $"{kvp.Key}: \"{kvp.Value}\"");

            return $"{{ {string.Join(", ", items)} }}";
        }

        /// <summary>
        /// 创建本地化数据字典的构建器
        /// </summary>
        /// <returns>本地化数据构建器</returns>
        public static LocalizationDataBuilder CreateBuilder()
        {
            return new LocalizationDataBuilder();
        }
    }

    /// <summary>
    /// 本地化数据构建器，用于便捷地创建多语言数据
    /// </summary>
    public class LocalizationDataBuilder
    {
        private readonly Dictionary<string, string> _data = new();

        /// <summary>
        /// 添加语言文本
        /// </summary>
        /// <param name="language">语言代码</param>
        /// <param name="text">文本内容</param>
        /// <returns>构建器实例</returns>
        public LocalizationDataBuilder Add(string language, string text)
        {
            if (!string.IsNullOrEmpty(language) && !string.IsNullOrEmpty(text))
            {
                _data[language] = text;
            }
            return this;
        }

        /// <summary>
        /// 批量添加语言文本
        /// </summary>
        /// <param name="languageTexts">语言文本字典</param>
        /// <returns>构建器实例</returns>
        public LocalizationDataBuilder AddRange(Dictionary<string, string> languageTexts)
        {
            if (languageTexts != null)
            {
                foreach (var kvp in languageTexts)
                {
                    Add(kvp.Key, kvp.Value);
                }
            }
            return this;
        }

        /// <summary>
        /// 构建本地化数据字典
        /// </summary>
        /// <returns>本地化数据字典</returns>
        public Dictionary<string, string> Build()
        {
            return new Dictionary<string, string>(_data);
        }

        /// <summary>
        /// 构建不可变的本地化数据字典
        /// </summary>
        /// <returns>不可变的本地化数据字典</returns>
        public ImmutableDictionary<string, string> BuildImmutable()
        {
            return _data.ToImmutableDictionary();
        }
    }
}