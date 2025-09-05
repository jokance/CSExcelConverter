using System.Reflection;
using CSExcelConverter.Models;

namespace CSExcelConverter.Services
{
    /// <summary>
    /// 后处理管理器，负责加载和执行后处理器
    /// </summary>
    public class PostProcessManager
    {
        private readonly string _postProcessDir;

        public PostProcessManager(string postProcessDir = "PostProcess")
        {
            _postProcessDir = postProcessDir;
        }

        /// <summary>
        /// 尝试获取指定文件名的后处理器
        /// </summary>
        /// <param name="fileName">导出文件名（如 InfoNpc.cs）</param>
        /// <returns>后处理器实例，如果不存在则返回null</returns>
        public IPostProcessor? GetPostProcessor(string fileName)
        {
            try
            {
                // 从文件名提取类名（去掉.cs扩展名）
                var className = Path.GetFileNameWithoutExtension(fileName);
                var postProcessorName = $"{className}_PostProcess";
                var postProcessorFile = Path.Combine(_postProcessDir, $"{postProcessorName}.cs");

                // 检查后处理文件是否存在
                if (!File.Exists(postProcessorFile))
                {
                    return null;
                }

                // 编译并加载后处理器
                return CompileAndLoadPostProcessor(postProcessorFile, postProcessorName);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"加载后处理器失败: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 编译并加载后处理器
        /// </summary>
        /// <param name="filePath">后处理器文件路径</param>
        /// <param name="className">后处理器类名</param>
        /// <returns>后处理器实例</returns>
        private IPostProcessor? CompileAndLoadPostProcessor(string filePath, string className)
        {
            try
            {
                // 读取后处理器源代码
                var sourceCode = File.ReadAllText(filePath);

                // 使用Roslyn编译器编译源代码
                var compilation = CreateCompilation(sourceCode, className);
                
                using var memoryStream = new MemoryStream();
                var result = compilation.Emit(memoryStream);

                if (!result.Success)
                {
                    Console.WriteLine($"编译后处理器失败:");
                    foreach (var diagnostic in result.Diagnostics)
                    {
                        Console.WriteLine($"  {diagnostic}");
                    }
                    return null;
                }

                // 加载编译后的程序集
                memoryStream.Seek(0, SeekOrigin.Begin);
                var assembly = Assembly.Load(memoryStream.ToArray());

                // 查找后处理器类型
                var fullClassName = $"CSExcelConverter.PostProcess.{className}";
                var postProcessorType = assembly.GetType(fullClassName);

                if (postProcessorType == null)
                {
                    Console.WriteLine($"未找到后处理器类型: {fullClassName}");
                    return null;
                }

                // 创建后处理器实例
                var instance = Activator.CreateInstance(postProcessorType) as IPostProcessor;
                return instance;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"编译和加载后处理器失败: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 创建编译配置
        /// </summary>
        /// <param name="sourceCode">源代码</param>
        /// <param name="assemblyName">程序集名称</param>
        /// <returns>编译配置</returns>
        private Microsoft.CodeAnalysis.CSharp.CSharpCompilation CreateCompilation(string sourceCode, string assemblyName)
        {
            var syntaxTree = Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree.ParseText(sourceCode);

            // 获取引用的程序集
            var references = new List<Microsoft.CodeAnalysis.MetadataReference>
            {
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(typeof(object).Assembly.Location),
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(typeof(Console).Assembly.Location),
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(typeof(System.Collections.Generic.Dictionary<,>).Assembly.Location),
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(typeof(System.Collections.Immutable.ImmutableArray<>).Assembly.Location),
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(typeof(IPostProcessor).Assembly.Location),
                Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(Assembly.GetExecutingAssembly().Location)
            };

            // 添加.NET运行时引用
            var runtimeDirectory = Path.GetDirectoryName(typeof(object).Assembly.Location)!;
            references.Add(Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(Path.Combine(runtimeDirectory, "System.Runtime.dll")));
            references.Add(Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(Path.Combine(runtimeDirectory, "System.Collections.dll")));

            return Microsoft.CodeAnalysis.CSharp.CSharpCompilation.Create(
                assemblyName,
                new[] { syntaxTree },
                references,
                new Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions(
                    Microsoft.CodeAnalysis.OutputKind.DynamicallyLinkedLibrary));
        }
    }
}