// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// AssemblyInfo.cs — exe 文件属性（右键→属性→详细信息），改名「观澜」用
// （docs/REQUIREMENTS.md §7，2026-12-03）：
//   AssemblyProduct   → 产品名称 = 观澜
//   AssemblyTitle    → 文件说明 = 观澜 · 中美利率与 CPI 四曲线
//   OriginalFilename / InternalName 由 csc 按输出文件名（观澜.exe）自动写入。
// 版本号：1.1.0.0 → 1.2.0.0（docs/REQUIREMENTS.md §11 S7，2026-12-07：新增深证成指
// 曲线与缩放比例；自 §11 起每次更新同步升版本号）。三个版本特性同设，与程序内
// 「观澜 1.2」（--dump-state 的 exe 字段）一致。注：HttpFetch.UserAgent
// （app/OnlineUpdate.cs）的版本串留给下一批联网更新一并同步。
using System.Reflection;

[assembly: AssemblyTitle("观澜 · 中美利率与 CPI 四曲线")]
[assembly: AssemblyDescription("1990 年至今中美利率与 CPI 月度四曲线（1.2 起含深证成指日线）")]
[assembly: AssemblyProduct("观澜")]
[assembly: AssemblyVersion("1.2.0.0")]
[assembly: AssemblyFileVersion("1.2.0.0")]
[assembly: AssemblyInformationalVersion("1.2.0.0")]
