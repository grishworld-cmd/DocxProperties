#if NETFRAMEWORK
using System.Reflection;
using System.Runtime.Versioning;

[assembly: TargetFramework(".NETFramework,Version=v4.8", FrameworkDisplayName = ".NET Framework 4.8")]
[assembly: AssemblyTitle("DOCX / PDF 属性工具")]
[assembly: AssemblyDescription("在本地编辑 DOCX 属性和清除 PDF 文档元数据")]
[assembly: AssemblyProduct("DOCX / PDF 属性工具")]
[assembly: AssemblyCompany("连云港经纬复合新材料有限公司")]
[assembly: AssemblyVersion("1.1.3.0")]
[assembly: AssemblyFileVersion("1.1.3.0")]

namespace System.Runtime.CompilerServices
{
    // The compiler uses this marker for positional records. It does not need a runtime implementation.
    internal static class IsExternalInit { }
}
#endif
