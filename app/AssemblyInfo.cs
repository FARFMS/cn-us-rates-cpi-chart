// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// AssemblyInfo.cs — exe 文件属性（右键→属性→详细信息），改名「观澜」用
// （docs/REQUIREMENTS.md §7，2026-12-03）：
//   AssemblyProduct   → 产品名称 = 观澜
//   AssemblyTitle    → 文件说明 = 观澜 · 中美利率与 CPI 四曲线
//   OriginalFilename / InternalName 由 csc 按输出文件名（观澜.exe）自动写入。
// 版本号（docs/REQUIREMENTS.md §8，2026-12-03）：文件版本与产品版本 1.1.0.0，
// 与程序内「观澜 1.1」（--dump-state 的 exe 字段、HttpFetch.UserAgent）一致。
// 此前「不设版本号特性、保持 0.0.0.0」的做法（改名轮的临时约定）自本轮起废止。
using System.Reflection;

[assembly: AssemblyTitle("观澜 · 中美利率与 CPI 四曲线")]
[assembly: AssemblyDescription("1990 年至今中美利率与 CPI 月度四曲线")]
[assembly: AssemblyProduct("观澜")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]
[assembly: AssemblyInformationalVersion("1.1.0.0")]
