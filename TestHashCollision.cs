using System;
using CSExcelConverter.Services;

namespace CSExcelConverter
{
    public static class TestHashCollision
    {
        public static void RunTest()
        {
            Console.WriteLine("=== TextId Hash冲突检测测试 ===");
            
            var textIdManager = new TextIdManager("./test_output");
            
            // 测试正常情况
            Console.WriteLine("\n1. 测试正常TextId生成:");
            var id1 = textIdManager.GetOrCreateTextId("Hello World", "test.field1", "TestSheet", "name", 1);
            var id2 = textIdManager.GetOrCreateTextId("Hello World", "test.field1", "TestSheet", "name", 1); // 相同文本
            var id3 = textIdManager.GetOrCreateTextId("Goodbye World", "test.field2", "TestSheet", "desc", 2);
            
            Console.WriteLine($"  'Hello World' -> {id1}");
            Console.WriteLine($"  'Hello World' (重复) -> {id2}");
            Console.WriteLine($"  'Goodbye World' -> {id3}");
            Console.WriteLine($"  相同文本生成相同ID: {id1 == id2}");
            
            // 测试后缀标识
            Console.WriteLine("\n2. 测试后缀标识功能:");
            var id4 = textIdManager.GetOrCreateTextId("apple", "test.field3", "TestSheet", "item", 3);
            var id5 = textIdManager.GetOrCreateTextId("apple#company", "test.field4", "TestSheet", "item", 4);
            var id6 = textIdManager.GetOrCreateTextId("apple#fruit", "test.field5", "TestSheet", "item", 5);
            
            Console.WriteLine($"  'apple' -> {id4}");
            Console.WriteLine($"  'apple#company' -> {id5}");
            Console.WriteLine($"  'apple#fruit' -> {id6}");
            Console.WriteLine($"  后缀产生不同ID: {id4 != id5 && id5 != id6}");
            
            // 测试大量文本以增加冲突概率
            Console.WriteLine("\n3. 测试大量文本生成 (检测潜在冲突):");
            for (int i = 0; i < 100; i++)
            {
                var text = $"test_text_{i:D3}";
                var textId = textIdManager.GetOrCreateTextId(text, $"test.field{i}", "TestSheet", "data", i + 10);
                if (i < 5) // 只显示前5个
                {
                    Console.WriteLine($"  '{text}' -> {textId}");
                }
            }
            
            // 显示统计信息
            Console.WriteLine("\n4. 统计信息:");
            textIdManager.ReportHashStatistics();
            
            // 导出TextId映射表
            Console.WriteLine("\n5. 导出TextId映射表:");
            textIdManager.ExportTextIdMap();
            
            Console.WriteLine("\n=== 测试完成 ===");
        }
    }
}