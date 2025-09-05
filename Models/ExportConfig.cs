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

    public class ExportConfig
    {
        public ExportTarget Target { get; set; }
        public ExportMode Mode { get; set; }
        public string SheetMappings { get; set; } = string.Empty;
        public string FileName { get; set; } = string.Empty;
        public string? ExtraParams { get; set; }
        public string? Sources { get; set; }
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
}