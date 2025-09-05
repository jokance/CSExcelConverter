using System.Collections.Generic;
using System.Collections.Immutable;
using CSExcelConverter.Models;

namespace CSExcelConverter.PostProcess
{
    /// <summary>
    /// TestItems 数据后处理器示例
    /// </summary>
    public class TestItems_PostProcess : IPostProcessor
    {
        public PostProcessResult ProcessDictData(string className, Dictionary<string, List<Dictionary<string, object?>>> data, ExportTarget target)
        {
            var result = new PostProcessResult();
            
            // 克隆原始数据以避免修改原数据
            var processedData = CloneDictData(data);
            
            // 示例1: 为所有物品添加一个 isExpensive 字段
            foreach (var sheetData in processedData.Values)
            {
                foreach (var row in sheetData)
                {
                    // 基于价格判断是否昂贵 (假设价格字段存在)
                    if (row.ContainsKey("price") && row["price"] is int price)
                    {
                        row["isExpensive"] = price > 100;
                    }
                    
                    // 添加一个示例字段
                    row["processedBy"] = "PostProcessor";
                }
            }
            
            result.ProcessedData = processedData;
            
            // 方式1: 使用字典方式添加额外字段（推荐）
            result.AdditionalFields["IS_EXPENSIVE"] = new AdditionalField
            {
                Type = "string",
                Value = "isExpensive",
                IsConstant = true,
                Comment = "是否昂贵物品字段名"
            };
            
            result.AdditionalFields["PROCESSED_BY"] = new AdditionalField
            {
                Type = "string", 
                Value = "processedBy",
                IsConstant = true,
                Comment = "处理者字段名"
            };
            
            result.AdditionalFields["EXPENSIVE_THRESHOLD"] = new AdditionalField
            {
                Type = "int",
                Value = 100,
                IsConstant = true,
                Comment = "昂贵物品价格阈值"
            };
            
            result.AdditionalFields["ALL_ITEM_NAMES"] = new AdditionalField
            {
                Type = "ImmutableArray<string>",
                Value = new string[] { "魔法剑", "龙鳞盾", "治愈药水", "精灵戒指", "普通靴子" },
                IsReadOnly = true,
                Comment = "所有物品名称列表"
            };
            
            // 方式2: 传统方式添加复杂方法
            result.AdditionalMembers.Add("        /// <summary>");
            result.AdditionalMembers.Add("        /// 检查指定物品是否昂贵");
            result.AdditionalMembers.Add("        /// </summary>");
            result.AdditionalMembers.Add("        public static bool IsExpensiveItem(int itemId)");
            result.AdditionalMembers.Add("        {");
            result.AdditionalMembers.Add("            if (ITEMS.TryGetValue(itemId, out var itemData))");
            result.AdditionalMembers.Add("            {");
            result.AdditionalMembers.Add("                return itemData.ContainsKey(IS_EXPENSIVE) && (bool)itemData[IS_EXPENSIVE];");
            result.AdditionalMembers.Add("            }");
            result.AdditionalMembers.Add("            return false;");
            result.AdditionalMembers.Add("        }");
            
            return result;
        }

        public PostProcessResult ProcessConstData(string className, List<ConstData> constants, ExportTarget target)
        {
            var result = new PostProcessResult();
            result.ProcessedData = constants;
            return result;
        }

        public PostProcessResult ProcessMulDictData(string className, Dictionary<string, Dictionary<object, Dictionary<object, Dictionary<string, object?>>>> data, ExportTarget target)
        {
            var result = new PostProcessResult();
            result.ProcessedData = data;
            return result;
        }

        // 辅助方法：深度克隆Dict数据
        private Dictionary<string, List<Dictionary<string, object?>>> CloneDictData(
            Dictionary<string, List<Dictionary<string, object?>>> original)
        {
            var clone = new Dictionary<string, List<Dictionary<string, object?>>>();
            
            foreach (var sheetKvp in original)
            {
                var sheetClone = new List<Dictionary<string, object?>>();
                
                foreach (var row in sheetKvp.Value)
                {
                    var rowClone = new Dictionary<string, object?>(row);
                    sheetClone.Add(rowClone);
                }
                
                clone[sheetKvp.Key] = sheetClone;
            }
            
            return clone;
        }
    }
}