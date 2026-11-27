#if NETFRAMEWORK
using System.Reflection;
using System.Runtime.Versioning;

[assembly: TargetFramework(".NETFramework,Version=v4.8", FrameworkDisplayName = ".NET Framework 4.8")]
[assembly: AssemblyTitle("DOCX 属性工具")]
[assembly: AssemblyDescription("在本地随机设置 DOCX 人员和文件时间")]
[assembly: AssemblyProduct("DOCX 属性工具")]
[assembly: AssemblyCompany("『陶陶』")]
[assembly: AssemblyVersion("1.0.5.0")]
[assembly: AssemblyFileVersion("1.0.5.0")]

namespace System.Runtime.CompilerServices
{
    // The compiler uses this marker for positional records. It does not need a runtime implementation.
    internal static class IsExternalInit { }
}
#endif
