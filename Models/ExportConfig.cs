namespace CSExcelConverter.Models
{
    public enum ExportTarget
    {
        Client,
        Server,
        Both
    }

    public enum ExportMode
    {
        Dict,
        Const,
        MulDict
    }

    public enum LocalizationMode
    {
        TextId,        // 生成文本ID，运行时查找翻译
        Direct,        // 直接使用原文本（无本地化）
        Embedded       // 嵌入式多语言（保留原方案作为选项）
    }

    public class ExportConfig
    {
        public ExportTarget Target { get; set; }
        public ExportMode Mode { get; set; }
        public string SheetMappings { get; set; } = string.Empty;
        public string FileName { get; set; } = string.Empty;
        public string? ExtraParams { get; set; }
        public string? Sources { get; set; }
        public LocalizationMode? LocalizationMode { get; set; } // null表示使用全局默认值
    }

    public class SheetMapping
    {
        public string SheetName { get; set; } = string.Empty;
        public string? VariableName { get; set; }
    }

    public class DictColumn
    {
        public string Name { get; set; } = string.Empty;
        public string Type { get; set; } = string.Empty;
        public ExportTarget Target { get; set; }
        public object? Value { get; set; }
        public int ExcelColumnIndex { get; set; }
        public bool IsUnique { get; set; } = false;
        public string BaseType { get; set; } = string.Empty;
        public ReferenceInfo? ReferenceInfo { get; set; }
        public bool IsLocalized { get; set; } = false;
        public string PrimaryLanguage { get; set; } = "en";  // 主语言代码
        public string? TextIdPrefix { get; set; }  // 文本ID前缀
    }

    public class ReferenceInfo
    {
        public string ExcelFileName { get; set; } = string.Empty;
        public string SheetName { get; set; } = string.Empty;
        public string ColumnName { get; set; } = string.Empty;
        public string ReferencedType { get; set; } = string.Empty;
    }

    public class ConstData
    {
        public string Name { get; set; } = string.Empty;
        public ExportTarget Target { get; set; }
        public string Type { get; set; } = string.Empty;
        public object Value { get; set; } = null!;
    }

    public class TextIdEntry
    {
        public string TextId { get; set; } = string.Empty;
        public string OriginalText { get; set; } = string.Empty;
        public string Context { get; set; } = string.Empty;  // 上下文信息
        public string SheetName { get; set; } = string.Empty;
        public string ColumnName { get; set; } = string.Empty;
        public int RowIndex { get; set; }
    }

    public class LocalizationTable
    {
        public string Language { get; set; } = string.Empty;
        public Dictionary<string, string> Translations { get; set; } = new Dictionary<string, string>();
    }
}