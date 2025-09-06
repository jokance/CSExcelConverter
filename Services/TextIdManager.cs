using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using CSExcelConverter.Models;

namespace CSExcelConverter.Services
{
    /// <summary>
    /// 文本ID管理器，负责生成和管理本地化文本ID
    /// </summary>
    public class TextIdManager
    {
        private readonly Dictionary<string, TextIdEntry> _textIdMap = new();
        private readonly Dictionary<string, string> _textToIdMap = new();
        private readonly Dictionary<string, string> _hashToTextMap = new(); // 用于检测hash冲突
        private readonly string _outputPath;

        public TextIdManager(string outputPath)
        {
            _outputPath = outputPath;
            LoadExistingTextIds();
        }

        /// <summary>
        /// 为文本生成或获取文本ID
        /// </summary>
        /// <param name="originalText">原始文本</param>
        /// <param name="context">上下文信息（sheet.column）</param>
        /// <param name="sheetName">工作表名</param>
        /// <param name="columnName">列名</param>
        /// <param name="rowIndex">行索引</param>
        /// <returns>文本ID</returns>
        public string GetOrCreateTextId(string originalText, string context, string sheetName, string columnName, int rowIndex)
        {
            if (string.IsNullOrEmpty(originalText))
                return "";

            // 解析文本，检查是否有后缀标识
            var (baseText, suffix) = ParseTextWithSuffix(originalText);
            
            // 使用完整文本（包括后缀）生成hash作为TextId
            var textId = GenerateHashTextId(originalText);
            
            // 如果已存在该textId，直接返回
            if (_textIdMap.ContainsKey(textId))
            {
                return textId;
            }

            // 存储映射关系
            var entry = new TextIdEntry
            {
                TextId = textId,
                OriginalText = baseText, // 存储基础文本（不含后缀）
                Context = context,
                SheetName = sheetName,
                ColumnName = columnName,
                RowIndex = rowIndex
            };

            // 如果有后缀，添加到上下文信息中
            if (!string.IsNullOrEmpty(suffix))
            {
                entry.Context += $" (suffix: {suffix})";
            }

            _textIdMap[textId] = entry;
            _textToIdMap[originalText] = textId; // 使用完整文本作为键

            return textId;
        }

        /// <summary>
        /// 解析文本，分离基础文本和后缀标识
        /// </summary>
        /// <param name="text">输入文本，如 "apple#company"</param>
        /// <returns>基础文本和后缀</returns>
        private (string baseText, string suffix) ParseTextWithSuffix(string text)
        {
            var hashIndex = text.LastIndexOf('#');
            if (hashIndex > 0 && hashIndex < text.Length - 1)
            {
                var baseText = text.Substring(0, hashIndex);
                var suffix = text.Substring(hashIndex + 1);
                return (baseText, suffix);
            }
            return (text, "");
        }

        /// <summary>
        /// 使用hash生成文本ID，带冲突检测和处理
        /// </summary>
        /// <param name="text">完整文本（包括后缀标识）</param>
        /// <returns>基于hash的文本ID</returns>
        private string GenerateHashTextId(string text)
        {
            using var sha256 = SHA256.Create();
            var hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(text));
            
            // 从8位开始尝试，如果冲突则逐步增加长度
            for (int length = 8; length <= 16; length += 2)
            {
                var textId = "T" + Convert.ToHexString(hashBytes).Substring(0, length);
                
                // 检查是否存在冲突
                if (!_hashToTextMap.ContainsKey(textId))
                {
                    // 无冲突，记录映射关系
                    _hashToTextMap[textId] = text;
                    return textId;
                }
                
                // 检查是否是相同文本（不算冲突）
                if (_hashToTextMap[textId] == text)
                {
                    return textId;
                }
                
                // 发现冲突，记录日志并尝试更长的hash
                Console.WriteLine($"警告: TextId冲突检测 - '{text}' 与 '{_hashToTextMap[textId]}' 产生相同的{length}位hash: {textId}");
            }
            
            // 如果16位仍然冲突，使用完整hash（极低概率）
            var fullTextId = "T" + Convert.ToHexString(hashBytes);
            Console.WriteLine($"警告: 使用完整hash避免冲突 - 文本: '{text}', TextId: {fullTextId}");
            _hashToTextMap[fullTextId] = text;
            return fullTextId;
        }

        /// <summary>
        /// 导出文本ID映射表
        /// </summary>
        public void ExportTextIdMap(string fileName = "TextIds.json")
        {
            var filePath = Path.Combine(_outputPath, fileName);
            Directory.CreateDirectory(Path.GetDirectoryName(filePath)!);
            
            var exportData = new
            {
                GeneratedTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                TotalEntries = _textIdMap.Count,
                Entries = _textIdMap.Values.OrderBy(e => e.TextId).ToArray()
            };

            var options = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            File.WriteAllText(filePath, JsonSerializer.Serialize(exportData, options));
            Console.WriteLine($"文本ID映射表已导出: {filePath} (共 {_textIdMap.Count} 个条目)");
        }

        /// <summary>
        /// 生成翻译表模板
        /// </summary>
        public void GenerateTranslationTemplate(string language, string fileName = "")
        {
            if (string.IsNullOrEmpty(fileName))
            {
                fileName = $"Translations_{language.ToUpper()}.json";
            }

            var filePath = Path.Combine(_outputPath, "Localization", fileName);
            Directory.CreateDirectory(Path.GetDirectoryName(filePath)!);

            var translationTemplate = new Dictionary<string, object>
            {
                ["$meta"] = new
                {
                    Language = language,
                    GeneratedTime = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    TotalEntries = _textIdMap.Count,
                    Instructions = new[]
                    {
                        "请将右侧的原文翻译为对应的目标语言",
                        "保持占位符 {0}, {1} 等不变",
                        "如果不需要翻译某个条目，可以删除该行或设置为空字符串"
                    }
                }
            };

            foreach (var entry in _textIdMap.Values.OrderBy(e => e.TextId))
            {
                translationTemplate[entry.TextId] = new
                {
                    original = entry.OriginalText,
                    translation = "", // 待翻译
                    context = $"{entry.SheetName}.{entry.ColumnName}",
                    note = $"Row {entry.RowIndex}"
                };
            }

            var options = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            File.WriteAllText(filePath, JsonSerializer.Serialize(translationTemplate, options));
            Console.WriteLine($"翻译模板已生成: {filePath} (语言: {language})");
        }

        /// <summary>
        /// 加载已存在的文本ID映射
        /// </summary>
        private void LoadExistingTextIds()
        {
            var filePath = Path.Combine(_outputPath, "TextIds.json");
            
            if (!File.Exists(filePath))
                return;

            try
            {
                var jsonContent = File.ReadAllText(filePath);
                using var document = JsonDocument.Parse(jsonContent);
                
                if (document.RootElement.TryGetProperty("Entries", out var entriesElement))
                {
                    foreach (var entryElement in entriesElement.EnumerateArray())
                    {
                        if (entryElement.TryGetProperty("TextId", out var textIdElement) &&
                            entryElement.TryGetProperty("OriginalText", out var originalTextElement) &&
                            entryElement.TryGetProperty("Context", out var contextElement))
                        {
                            var textId = textIdElement.GetString() ?? "";
                            var originalText = originalTextElement.GetString() ?? "";
                            var context = contextElement.GetString() ?? "";

                            if (!string.IsNullOrEmpty(textId) && !string.IsNullOrEmpty(originalText))
                            {
                                var entry = new TextIdEntry
                                {
                                    TextId = textId,
                                    OriginalText = originalText,
                                    Context = context,
                                    SheetName = entryElement.TryGetProperty("SheetName", out var sheetElement) ? sheetElement.GetString() ?? "" : "",
                                    ColumnName = entryElement.TryGetProperty("ColumnName", out var columnElement) ? columnElement.GetString() ?? "" : "",
                                    RowIndex = entryElement.TryGetProperty("RowIndex", out var rowElement) ? rowElement.GetInt32() : 0
                                };

                                _textIdMap[textId] = entry;
                                _textToIdMap[originalText] = textId;
                                _hashToTextMap[textId] = originalText;
                            }
                        }
                    }
                }

                Console.WriteLine($"已加载 {_textIdMap.Count} 个现有文本ID映射");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"加载文本ID映射失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 获取所有文本ID条目
        /// </summary>
        public IReadOnlyDictionary<string, TextIdEntry> GetAllEntries()
        {
            return _textIdMap;
        }

        /// <summary>
        /// 获取hash冲突统计信息
        /// </summary>
        public void ReportHashStatistics()
        {
            var lengthGroups = _hashToTextMap.Keys.GroupBy(id => id.Length).OrderBy(g => g.Key);
            Console.WriteLine("TextId长度分布:");
            
            foreach (var group in lengthGroups)
            {
                var hashLength = group.Key - 1; // 减去前缀'T'
                Console.WriteLine($"  {hashLength}位hash: {group.Count()} 个TextId");
            }

            var totalEntries = _textIdMap.Count;
            Console.WriteLine($"总计: {totalEntries} 个唯一文本ID");

            // 检查是否有使用了较长hash的情况（可能发生过冲突）
            var longHashCount = _hashToTextMap.Keys.Count(id => id.Length > 9); // 超过8位hash的
            if (longHashCount > 0)
            {
                Console.WriteLine($"警告: {longHashCount} 个TextId使用了扩展长度（可能发生过冲突）");
            }
        }

        /// <summary>
        /// 清理未使用的文本ID
        /// </summary>
        public void CleanupUnusedIds(HashSet<string> usedIds)
        {
            var unusedIds = _textIdMap.Keys.Where(id => !usedIds.Contains(id)).ToList();
            
            foreach (var unusedId in unusedIds)
            {
                if (_textIdMap.TryGetValue(unusedId, out var entry))
                {
                    _textIdMap.Remove(unusedId);
                    _textToIdMap.Remove(entry.OriginalText);
                    _hashToTextMap.Remove(unusedId);
                }
            }

            if (unusedIds.Any())
            {
                Console.WriteLine($"已清理 {unusedIds.Count} 个未使用的文本ID");
            }
        }
    }
}