using System.Collections.Generic;

namespace CSExcelConverter.Models
{
    /// <summary>
    /// 后处理接口，允许用户自定义导出数据的后处理逻辑
    /// </summary>
    public interface IPostProcessor
    {
        /// <summary>
        /// 对Dict模式的数据进行后处理
        /// </summary>
        /// <param name="className">类名</param>
        /// <param name="data">原始数据字典</param>
        /// <param name="target">导出目标</param>
        /// <returns>后处理结果，包含修改后的数据和额外的类成员</returns>
        PostProcessResult ProcessDictData(string className, Dictionary<string, List<Dictionary<string, object?>>> data, ExportTarget target);

        /// <summary>
        /// 对Const模式的数据进行后处理
        /// </summary>
        /// <param name="className">类名</param>
        /// <param name="constants">原始常量列表</param>
        /// <param name="target">导出目标</param>
        /// <returns>后处理结果，包含修改后的常量和额外的类成员</returns>
        PostProcessResult ProcessConstData(string className, List<ConstData> constants, ExportTarget target);

        /// <summary>
        /// 对MulDict模式的数据进行后处理
        /// </summary>
        /// <param name="className">类名</param>
        /// <param name="data">原始多层字典数据</param>
        /// <param name="target">导出目标</param>
        /// <returns>后处理结果，包含修改后的数据和额外的类成员</returns>
        PostProcessResult ProcessMulDictData(string className, Dictionary<string, Dictionary<object, Dictionary<object, Dictionary<string, object?>>>> data, ExportTarget target);
    }

    /// <summary>
    /// 后处理结果
    /// </summary>
    public class PostProcessResult
    {
        /// <summary>
        /// 修改后的数据（对应不同模式的数据类型）
        /// </summary>
        public object? ProcessedData { get; set; }

        /// <summary>
        /// 额外的类成员代码（传统方式，逐行代码）
        /// </summary>
        public List<string> AdditionalMembers { get; set; } = new List<string>();

        /// <summary>
        /// 额外的静态字段（通过字典方式定义，key为变量名，value为变量值和类型信息）
        /// </summary>
        public Dictionary<string, AdditionalField> AdditionalFields { get; set; } = new Dictionary<string, AdditionalField>();

        /// <summary>
        /// 额外的using语句
        /// </summary>
        public List<string> AdditionalUsings { get; set; } = new List<string>();
    }

    /// <summary>
    /// 额外字段定义
    /// </summary>
    public class AdditionalField
    {
        /// <summary>
        /// 字段类型（如 "int", "string", "ImmutableArray&lt;int&gt;"）
        /// </summary>
        public string Type { get; set; } = string.Empty;

        /// <summary>
        /// 字段值
        /// </summary>
        public object? Value { get; set; }

        /// <summary>
        /// 是否为只读字段（默认true）
        /// </summary>
        public bool IsReadOnly { get; set; } = true;

        /// <summary>
        /// 是否为常量（const，默认false）
        /// </summary>
        public bool IsConstant { get; set; } = false;

        /// <summary>
        /// 字段注释
        /// </summary>
        public string? Comment { get; set; }
    }
}