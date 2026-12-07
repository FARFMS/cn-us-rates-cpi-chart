// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// OnlineUpdate.cs — 第 2 段：联网更新（接第 1 段在 DataModel.cs 留下的接入点）。
// 通道（REQUIREMENTS §6 B6）：先向 api.github.com 查公共快照仓库 FARFMS/cn-us-rates-cpi-data
// 的 main 最新提交号（40 位十六进制），再按提交号从 cdn.jsdelivr.net 取 data.csv 与
// meta.json（按提交号取立即生效、响应带 immutable 缓存头；按分支名取会被 CDN 缓存约
// 12 小时，仅在查提交号失败时退回）。两者都失败就保持现状。
// §11 第 3 段（2026-12-07）：同一提交号下另取 sz_index_daily.csv 与 sz_meta.json
// （深证成指日线，REQUIREMENTS §11 S3；契约见 docs/DATA_SOURCES_SZ.md 与
// scripts/build_snapshot.py）。指数部分与月度部分**各自独立**校验、各自决定采纳与
// 落盘（A3）：任一部分失败不影响另一部分——月度部分失败而指数校验通过时指数照常
// 采纳，反之亦然。指数校验（A2，任何一项不过即拒收并保留现有数据）：
//   (a) sz_meta.json 可解析且 schema=1、rows 为正整数、first/last_date 为合法日期且
//       first 不晚于 last、data_sha256 为 64 位十六进制；ok=false（来源方那一轮主备
//       源都没取到、文件沿用上一版）不拒收，状态如实说明（A4）；
//   (b) 下载 CSV 字节的 sha256 == data_sha256；
//   (c) CSV 通过 IndexSeries.Parse（表头逐字 date,close、日期严格递增、收盘 >0；带
//       BOM 的文件被表头校验拒绝——M6）；
//   (d) 行数 == rows、首行日期 == first_date、末行日期 == last_date；
//   (e) 末日不回退：新指数末日早于本机当前生效末日（内置与本机已下载且校验通过的
//       文件二者中较新者）就拒收；相等视为已是最新；
//   (f) 大小上限沿用 HttpFetch.MaxResponseBytes（2MB）。
// 该提交号下没有指数文件（404）不算失败：如实提示快照暂不含深证成指数据，四条
// 月度曲线照常更新（A5）。
// 安全与稳健：只访问上述两个固定 HTTPS 主机（--test-endpoint 测试钩子只接受 127.0.0.1，
// 见 Program.cs）；TLS 证书正常校验（无任何绕过回调）；不执行下载到的任何内容；单个
// 响应 ≤2MB；连接+响应头 15 秒、响应流读取 10 秒超时；请求头只带程序名与版本；不读写
// 注册表、不改系统代理、不出现任何账号/密钥/token。
// 校验（任何一项不过即拒绝该份快照并保留原数据）：表头逐字一致；每行 5 列；月份为
// YYYY-MM 且严格递增无重复；数值列要么为空要么是可解析的有限数；行数 ≥2；meta.json
// 可解析且其中的 data_sha256 与 data.csv 字节的 sha256 一致；新快照 last_month 不早于
// 当前在用数据的最后月份（防取到旧快照或被回退）。重叠月份的数值以快照为准（官方
// 修订属正常，由 DataStore.Remerge 的覆盖顺序天然实现）。
// 落盘：数据目录下 online_data.csv / online_meta.json（月度）与 online_sz_index.csv /
// online_sz_meta.json（指数，A6：独立文件、同风格命名），写盘前先建数据目录——§8 C1，
// 幂等且保持懒创建：不联网、不补录的运行不建空目录，只在确定要写盘的此刻建），
// 先写 .tmp 临时文件再替换；启动时坏文件（校验不过的落盘残留）直接忽略并继续用
// 内置数据（月度与指数各自独立判定，A7）。写不进去（含目录建不出来）时状态行如实
// 说明并保留现有数据，数据目录完整路径与系统原因经悬停状态行与 --dump-state 的
// update_detail / index.update_detail 可查（§8 C2/U4 同口径）。
// 状态文字按失败原因分类（S4）：网络不可达 / 超时 / 接口拒绝（已退回分支名时如实
// 说明“可能略有延迟”）/ 内容校验不过 / 已是最新（正常态）/ 某来源未取到（数据照常
// 使用，写明是哪一家）。指数部分的状态文字另起一句（A3 措辞示例：深证成指已更新到
// 某日、深证成指本次未能更新：原因，已保留现有数据（截至某日））。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;

namespace CnUs
{
    /// <summary>严格 UTF-8 解码（含 BOM 剥离），供 data.csv / meta.json 共用。</summary>
    internal static class TextUtil
    {
        public static string DecodeUtf8(byte[] bytes)
        {
            if (bytes == null) return null;
            try { return new UTF8Encoding(false, true).GetString(bytes); }
            catch (DecoderFallbackException) { return null; }
        }
        public static string StripBom(string s)
        {
            if (s != null && s.Length > 0 && s[0] == '\uFEFF') return s.Substring(1);
            return s;
        }
    }

    /// <summary>极简 JSON 解析（meta.json 专用）：对象/数组/字符串/数字/布尔/null。
    /// 不支持的语法一律抛 FormatException——meta.json 由我们自己的脚本生成，语法子集足够。</summary>
    internal static class MiniJson
    {
        /// <summary>递归深度上限（第 2 轮·独审建议项）：正常 meta.json / sz_meta.json
        /// 的嵌套深度 ≤ 3（根对象 → fetch 对象 → 标量）；深于此的构造内容按坏内容
        /// 拒收（FormatException → 调用方 reason 如实），不再让递归爆栈（StackOverflow
        /// 不可捕获，进程会直接终止——独审 chk_sz_deepnest 实测）。月度与指数两条
        /// meta 解析路径共用本解析器，同一上限同时生效。</summary>
        public const int MaxDepth = 64;

        public static object Parse(string s)
        {
            if (s == null) throw new FormatException("JSON 为空");
            int i = 0;
            int depth = 0;
            object v = ParseValue(s, ref i, ref depth);
            SkipWs(s, ref i);
            if (i != s.Length) throw new FormatException("JSON 末尾有多余字符");
            return v;
        }

        private static void SkipWs(string s, ref int i)
        {
            while (i < s.Length)
            {
                char c = s[i];
                if (c == ' ' || c == '\t' || c == '\n' || c == '\r') i++;
                else break;
            }
        }

        private static object ParseValue(string s, ref int i, ref int depth)
        {
            SkipWs(s, ref i);
            if (i >= s.Length) throw new FormatException("JSON 意外结束");
            char c = s[i];
            if (c == '{') return ParseObject(s, ref i, ref depth);
            if (c == '[') return ParseArray(s, ref i, ref depth);
            if (c == '"') return ParseString(s, ref i);
            if (c == 't') { Expect(s, ref i, "true"); return true; }
            if (c == 'f') { Expect(s, ref i, "false"); return false; }
            if (c == 'n') { Expect(s, ref i, "null"); return null; }
            return ParseNumber(s, ref i);
        }

        private static void Expect(string s, ref int i, string word)
        {
            if (string.CompareOrdinal(s, i, word, 0, word.Length) != 0)
                throw new FormatException("JSON 字面量不合法: " + Snippet(s, i));
            i += word.Length;
        }

        private static string Snippet(string s, int i)
        {
            int len = Math.Min(12, s.Length - i);
            return len <= 0 ? "（结尾）" : s.Substring(i, len);
        }

        private static Dictionary<string, object> ParseObject(string s, ref int i, ref int depth)
        {
            if (++depth > MaxDepth)
                throw new FormatException("JSON 嵌套超过 " + MaxDepth + " 层（疑似构造内容）");
            Dictionary<string, object> m = new Dictionary<string, object>();
            i++; // '{'
            SkipWs(s, ref i);
            if (i < s.Length && s[i] == '}') { i++; depth--; return m; }
            while (true)
            {
                SkipWs(s, ref i);
                if (i >= s.Length || s[i] != '"') throw new FormatException("JSON 对象键应为字符串: " + Snippet(s, i));
                string key = ParseString(s, ref i);
                SkipWs(s, ref i);
                if (i >= s.Length || s[i] != ':') throw new FormatException("JSON 缺少冒号: " + Snippet(s, i));
                i++;
                m[key] = ParseValue(s, ref i, ref depth);
                SkipWs(s, ref i);
                if (i >= s.Length) throw new FormatException("JSON 对象意外结束");
                if (s[i] == ',') { i++; continue; }
                if (s[i] == '}') { i++; depth--; return m; }
                throw new FormatException("JSON 对象缺少分隔符: " + Snippet(s, i));
            }
        }

        private static List<object> ParseArray(string s, ref int i, ref int depth)
        {
            if (++depth > MaxDepth)
                throw new FormatException("JSON 嵌套超过 " + MaxDepth + " 层（疑似构造内容）");
            List<object> l = new List<object>();
            i++; // '['
            SkipWs(s, ref i);
            if (i < s.Length && s[i] == ']') { i++; depth--; return l; }
            while (true)
            {
                l.Add(ParseValue(s, ref i, ref depth));
                SkipWs(s, ref i);
                if (i >= s.Length) throw new FormatException("JSON 数组意外结束");
                if (s[i] == ',') { i++; continue; }
                if (s[i] == ']') { i++; depth--; return l; }
                throw new FormatException("JSON 数组缺少分隔符: " + Snippet(s, i));
            }
        }

        private static string ParseString(string s, ref int i)
        {
            i++; // '"'
            StringBuilder b = new StringBuilder();
            while (i < s.Length)
            {
                char c = s[i];
                if (c == '"') { i++; return b.ToString(); }
                if (c == '\\')
                {
                    i++;
                    if (i >= s.Length) throw new FormatException("JSON 转义意外结束");
                    char e = s[i];
                    if (e == 'u')
                    {
                        if (i + 4 >= s.Length) throw new FormatException("JSON \\u 转义不完整");
                        int code = int.Parse(s.Substring(i + 1, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                        b.Append((char)code);
                        i += 5;
                    }
                    else
                    {
                        switch (e)
                        {
                            case '"': b.Append('"'); break;
                            case '\\': b.Append('\\'); break;
                            case '/': b.Append('/'); break;
                            case 'b': b.Append('\b'); break;
                            case 'f': b.Append('\f'); break;
                            case 'n': b.Append('\n'); break;
                            case 'r': b.Append('\r'); break;
                            case 't': b.Append('\t'); break;
                            default: throw new FormatException("JSON 不支持的转义: \\" + e);
                        }
                        i++;
                    }
                }
                else { b.Append(c); i++; }
            }
            throw new FormatException("JSON 字符串未闭合");
        }

        private static double ParseNumber(string s, ref int i)
        {
            int start = i;
            while (i < s.Length)
            {
                char c = s[i];
                bool ok = char.IsDigit(c) || c == '.' || c == 'e' || c == 'E' || c == '-' || c == '+';
                if (!ok) break;
                i++;
            }
            string t = s.Substring(start, i - start);
            double d;
            if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                throw new FormatException("JSON 数字不合法: " + t);
            return d;
        }
    }

    /// <summary>网络取数失败：Category ∈ unreachable（连不上/解析失败）/ timeout / http / too_large。</summary>
    internal sealed class NetFetchException : Exception
    {
        public readonly string Category;
        public NetFetchException(string category, string message) : base(message) { Category = category; }
    }

    /// <summary>固定主机的 HTTPS GET（或测试端点的 HTTP GET）。响应上限 2MB；双超时 +
    /// 整体预算截止（deadline，独审 M-4：慢滴流响应也不能无限拖）。</summary>
    internal static class HttpFetch
    {
        public const string UserAgent = "CnUsRatesCPIChart/1.2.1";   // 只带程序名与版本，不带本机信息（A10：随 §11.9 修复批同步 1.2.1）
        public const int MaxResponseBytes = 2 * 1024 * 1024;       // 单响应上限 2MB
        public const int ResponseHeaderTimeoutMs = 15000;          // 连接+响应头（≥5s 连接 + 10s 读取预算）
        public const int StreamReadTimeoutMs = 10000;              // 响应流单次读

        static HttpFetch()
        {
            // 独审 M-8：显式兜底允许 TLS 1.2（.NET 4.8 默认已含，只抬高不下调；
            // 进程级全局设置，static 构造器线程安全，失败不致命——OS 默认仍会协商）
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; }
            catch { }
        }

        /// <summary>GET 一个 URL。startTick 为预算起点的 Environment.TickCount（0=不限）：
        /// 请求发出前与响应流读取中途都会检查；用差值比较（TickCount - startTick）而非
        /// 绝对时刻比较，回绕点（约 24.9 天）附近也不会失效（N-3）。</summary>
        public static byte[] Get(string url, string accept, int startTick)
        {
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
            HttpWebResponse resp = null;
            try
            {
                if (startTick != 0 && Environment.TickCount - startTick >= OnlineDataProvider.TotalBudgetMs)
                    throw new NetFetchException("budget", "联网检查总时长超限");
                req.Method = "GET";
                req.UserAgent = UserAgent;
                req.Accept = accept;
                req.Timeout = ResponseHeaderTimeoutMs;
                req.ReadWriteTimeout = StreamReadTimeoutMs;
                req.AllowAutoRedirect = false;   // 只允许两个固定主机，不接受任何跳转
                req.KeepAlive = false;
                resp = req.GetResponse() as HttpWebResponse;
                if (resp == null) throw new NetFetchException("unreachable", "无 HTTP 响应");
                int code = (int)resp.StatusCode;
                if (code != 200)
                {
                    string desc = resp.StatusDescription;
                    resp.Close();
                    resp = null;
                    throw new NetFetchException("http", "HTTP " + code + (desc == null ? "" : " " + desc.Trim()));
                }
                using (Stream s = resp.GetResponseStream())
                {
                    MemoryStream ms = new MemoryStream();
                    byte[] buf = new byte[8192];
                    int n;
                    while ((n = s.Read(buf, 0, buf.Length)) > 0)
                    {
                        ms.Write(buf, 0, n);
                        if (ms.Length > MaxResponseBytes)
                            throw new NetFetchException("too_large", "响应超过 2MB 上限");
                        if (startTick != 0 && Environment.TickCount - startTick >= OnlineDataProvider.TotalBudgetMs)
                            throw new NetFetchException("budget", "联网检查总时长超限");   // 慢滴流兜底（回绕安全）
                    }
                    return ms.ToArray();
                }
            }
            catch (NetFetchException)
            {
                throw;
            }
            catch (WebException ex)
            {
                HttpWebResponse hr = ex.Response as HttpWebResponse;
                if (hr != null)
                {
                    int code = (int)hr.StatusCode;
                    string desc = hr.StatusDescription;
                    hr.Close();
                    throw new NetFetchException("http", "HTTP " + code + (desc == null ? "" : " " + desc.Trim()));
                }
                if (ex.Status == WebExceptionStatus.Timeout || ex.Status == WebExceptionStatus.RequestCanceled)
                    throw new NetFetchException("timeout", "连接或读取超时");
                // NameResolutionFailure / ConnectFailure / SecureChannelFailure / ReceiveFailure …
                throw new NetFetchException("unreachable", "网络不可达（" + ex.Status + "）");
            }
            catch (Exception ex)
            {
                throw new NetFetchException("unreachable", ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (resp != null) resp.Close();
            }
        }
    }

    /// <summary>meta.json 的强类型读法（契约见 scripts/build_snapshot.py）。</summary>
    internal sealed class OnlineMeta
    {
        public int Schema;
        public string GeneratedAt;
        public string SourceCommit;
        public int Rows;
        public string LastMonth;
        public string DataSha256;
        public bool CnOk;
        public bool UsOk;
        public List<string> Notes = new List<string>();

        public static bool TryParse(byte[] bytes, out OnlineMeta meta, out string reason)
        {
            meta = null;
            reason = null;
            string text = TextUtil.StripBom(TextUtil.DecodeUtf8(bytes));
            if (text == null) { reason = "meta.json 不是合法 UTF-8"; return false; }
            try
            {
                Dictionary<string, object> root = MiniJson.Parse(text) as Dictionary<string, object>;
                if (root == null) { reason = "meta.json 根应为对象"; return false; }
                OnlineMeta m = new OnlineMeta();
                m.Schema = GetInt(root, "schema");
                if (m.Schema != 1) { reason = "schema 应为 1，实际 " + m.Schema; return false; }
                m.GeneratedAt = GetStr(root, "generated_at");
                m.SourceCommit = GetStr(root, "source_commit");
                m.Rows = GetInt(root, "rows");
                m.LastMonth = GetStr(root, "last_month");
                m.DataSha256 = GetStr(root, "data_sha256");
                if (m.GeneratedAt == null || m.GeneratedAt.Length == 0) { reason = "generated_at 缺失"; return false; }
                if (m.SourceCommit == null || m.SourceCommit.Length == 0) { reason = "source_commit 缺失"; return false; }
                if (m.Rows <= 0) { reason = "rows 缺失或非正"; return false; }
                if (!MonthUtil.IsStrictYm(m.LastMonth)) { reason = "last_month 应为 YYYY-MM，实际 " + m.LastMonth; return false; }
                if (m.DataSha256 == null || m.DataSha256.Length != 64 || !IsHex(m.DataSha256))
                { reason = "data_sha256 应为 64 位十六进制"; return false; }
                Dictionary<string, object> fetch = null;
                if (root.ContainsKey("fetch")) fetch = root["fetch"] as Dictionary<string, object>;
                if (fetch == null) { reason = "fetch 缺失或不是对象"; return false; }
                m.CnOk = GetBool(fetch, "cn_ok");
                m.UsOk = GetBool(fetch, "us_ok");
                List<object> notes = null;
                if (root.ContainsKey("notes")) notes = root["notes"] as List<object>;
                if (notes == null) { reason = "notes 缺失或不是数组"; return false; }
                foreach (object o in notes)
                {
                    string str = o as string;
                    if (str != null) m.Notes.Add(str);
                }
                meta = m;
                return true;
            }
            catch (Exception ex)
            {
                reason = "meta.json 解析失败: " + ex.Message;
                return false;
            }
        }

        private static string GetStr(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            string s = m[key] as string;
            if (s == null) throw new FormatException(key + " 应为字符串");
            return s;
        }
        private static int GetInt(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            double d;
            if (m[key] is double) d = (double)m[key];
            else throw new FormatException(key + " 应为数字");
            // V-1（第 2 轮·独审重要项，与 SzMeta.GetInt 同规则）：非整数（8735.9）、
            // 超出 Int32 范围、NaN/Infinity 一律拒收；整数值的小数写法（8735.0）接受。
            if (double.IsNaN(d) || d != Math.Floor(d))
                throw new FormatException(key + " 应为整数（当前值非整数）: " + d);
            if (d > int.MaxValue || d < int.MinValue)
                throw new FormatException(key + " 超出 32 位整数范围: " + d);
            return (int)d;
        }
        private static bool GetBool(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            if (m[key] is bool) return (bool)m[key];
            throw new FormatException(key + " 应为布尔");
        }
        private static bool IsHex(string s)
        {
            foreach (char c in s)
                if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F'))) return false;
            return true;
        }
    }

    /// <summary>sz_meta.json 的强类型读法（契约见 scripts/build_snapshot.py 的
    /// build_sz_section：键序 schema/ok/source/fetched_at/rows/first_date/last_date/
    /// data_sha256/note——exe 侧按键取值，不校验键序）。ok=false 表示来源方那一轮
    /// 主备源都没取到、文件沿用上一版（A4）——数据本身仍有效，校验照常、状态如实
    /// 带一句来源方本轮未取到新数据。</summary>
    internal sealed class SzMeta
    {
        public int Schema;
        public bool Ok;
        public string Source;
        public string FetchedAt;
        public int Rows;
        public string FirstDate;
        public string LastDate;
        public string DataSha256;
        public string Note;

        public static bool TryParse(byte[] bytes, out SzMeta meta, out string reason)
        {
            meta = null;
            reason = null;
            string text = TextUtil.StripBom(TextUtil.DecodeUtf8(bytes));
            if (text == null) { reason = "sz_meta.json 不是合法 UTF-8"; return false; }
            try
            {
                Dictionary<string, object> root = MiniJson.Parse(text) as Dictionary<string, object>;
                if (root == null) { reason = "sz_meta.json 根应为对象"; return false; }
                SzMeta m = new SzMeta();
                m.Schema = GetInt(root, "schema");
                if (m.Schema != 1) { reason = "schema 应为 1，实际 " + m.Schema; return false; }
                m.Ok = GetBool(root, "ok");
                m.Source = GetStrOrNull(root, "source");
                m.FetchedAt = GetStrOrNull(root, "fetched_at");
                m.Rows = GetInt(root, "rows");
                if (m.Rows <= 0) { reason = "rows 应为正整数，实际 " + m.Rows; return false; }
                m.FirstDate = GetStr(root, "first_date");
                m.LastDate = GetStr(root, "last_date");
                int firstKey, lastKey;
                if (!TryDateKey(m.FirstDate, out firstKey))
                { reason = "first_date 应为合法 YYYY-MM-DD，实际 " + m.FirstDate; return false; }
                if (!TryDateKey(m.LastDate, out lastKey))
                { reason = "last_date 应为合法 YYYY-MM-DD，实际 " + m.LastDate; return false; }
                if (firstKey > lastKey) { reason = "first_date 晚于 last_date"; return false; }
                m.DataSha256 = GetStr(root, "data_sha256");
                if (m.DataSha256 == null || m.DataSha256.Length != 64 || !IsHex(m.DataSha256))
                { reason = "data_sha256 应为 64 位十六进制"; return false; }
                m.Note = GetStrOrNull(root, "note");
                meta = m;
                return true;
            }
            catch (Exception ex)
            {
                reason = "sz_meta.json 解析失败: " + ex.Message;
                return false;
            }
        }

        /// <summary>严格 "yyyy-MM-DD"（真实日历日期）→ int yyyyMMdd；失败 false。</summary>
        internal static bool TryDateKey(string s, out int key)
        {
            key = 0;
            DateTime dt;
            if (!DateTime.TryParseExact(s == null ? "" : s.Trim(), "yyyy-MM-dd",
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) return false;
            key = dt.Year * 10000 + dt.Month * 100 + dt.Day;
            return true;
        }

        private static string GetStr(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            string s = m[key] as string;
            if (s == null) throw new FormatException(key + " 应为字符串");
            return s;
        }
        private static string GetStrOrNull(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) return null;
            return m[key] as string;   // 信息性字段（source/fetched_at/note）：缺失不拒收
        }
        private static int GetInt(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            double d;
            if (m[key] is double) d = (double)m[key];
            else throw new FormatException(key + " 应为数字");
            // V-1（第 2 轮·独审重要项）：整数语义的数——小数部分非零（8735.9）或
            // 超出 Int32 范围（1e12）一律拒收，原因如实可定位（此前 (int) 截断把
            // 8735.9 当 8735 接受）。整数值的小数写法（8735.0）接受：JSON 只有一
            // 种数字类型，8735.0 数值上就是整数（个别 JSON 工具默认写 .0），转换
            // 精确。NaN/Infinity 同被拒。月度与指数两条 meta 的 GetInt 同规则。
            if (double.IsNaN(d) || d != Math.Floor(d))
                throw new FormatException(key + " 应为整数（当前值非整数）: " + d);
            if (d > int.MaxValue || d < int.MinValue)
                throw new FormatException(key + " 超出 32 位整数范围: " + d);
            return (int)d;
        }
        private static bool GetBool(Dictionary<string, object> m, string key)
        {
            if (!m.ContainsKey(key)) throw new FormatException(key + " 缺失");
            if (m[key] is bool) return (bool)m[key];
            throw new FormatException(key + " 应为布尔");
        }
        private static bool IsHex(string s)
        {
            foreach (char c in s)
                if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F'))) return false;
            return true;
        }
    }

    /// <summary>data.csv 的逐项校验与解析（校验不过不产生任何行）。
    /// 独审 M-6：除严格递增外，还校验逐月连续（无跳月）、首月不早于内置首月（不写死
    /// 1990-01，随内置数据取）、末月不晚于“当前月 + 容差”（拒绝未来月）。</summary>
    internal static class SnapshotCsv
    {
        public const string Header = "month,cn_rate,cn_cpi,us_ff,us_cpi";
        /// <summary>未来月容差：快照生成于 GitHub Actions（UTC），与本机时钟可能有小差；
        /// 官方月度数据不可能发布未来月，超过当前月 2 个月即判损坏。</summary>
        public const int FutureMonthTolerance = 2;

        public static bool TryParse(byte[] bytes, List<MonthRow> rows, int minKey, int maxKey, out string reason)
        {
            rows.Clear();
            reason = null;
            string text = TextUtil.StripBom(TextUtil.DecodeUtf8(bytes));
            if (text == null) { reason = "data.csv 不是合法 UTF-8"; return false; }
            string[] rawLines = text.Split('\n');
            List<string> lines = new List<string>(rawLines.Length);
            foreach (string raw in rawLines) lines.Add(raw.TrimEnd('\r'));
            while (lines.Count > 0 && lines[lines.Count - 1].Length == 0) lines.RemoveAt(lines.Count - 1);
            if (lines.Count < 3) { reason = "行数不足（表头 + 至少 2 行数据，实际 " + lines.Count + " 行）"; return false; }
            if (!string.Equals(lines[0], Header, StringComparison.Ordinal))
            { reason = "表头不一致: " + lines[0]; return false; }
            int prevKey = int.MinValue;
            for (int li = 1; li < lines.Count; li++)
            {
                string line = lines[li];
                if (line.Length == 0) { reason = "第 " + (li + 1) + " 行为空行"; return false; }
                string[] p = line.Split(',');
                if (p.Length != 5) { reason = "第 " + (li + 1) + " 行应为 5 列，实际 " + p.Length; return false; }
                if (!MonthUtil.IsStrictYm(p[0]))
                { reason = "第 " + (li + 1) + " 行月份应为 YYYY-MM，实际 " + p[0]; return false; }
                int key = MonthUtil.KeyOf(p[0]);
                if (key <= prevKey)
                {
                    reason = "月份不是严格递增（" + MonthUtil.Text(prevKey) + " 之后出现 " + p[0] + "）";
                    return false;
                }
                if (prevKey != int.MinValue && key != prevKey + 1)
                {
                    reason = "月份不连续（" + MonthUtil.Text(prevKey) + " 之后跳到 " + p[0] + "，中间缺月）";
                    return false;
                }
                if (li == 1 && key < minKey)
                {
                    reason = "首月 " + p[0] + " 早于内置数据首月 " + MonthUtil.Text(minKey);
                    return false;
                }
                if (li == lines.Count - 1 && key > maxKey)
                {
                    reason = "末月 " + p[0] + " 晚于当前月容差上限 " + MonthUtil.Text(maxKey) + "（未来月）";
                    return false;
                }
                prevKey = key;
                MonthRow r = new MonthRow();
                r.MonthKey = key;
                if (!Assign(p[1], r, 0, li, out reason)) return false;
                if (!Assign(p[2], r, 1, li, out reason)) return false;
                if (!Assign(p[3], r, 2, li, out reason)) return false;
                if (!Assign(p[4], r, 3, li, out reason)) return false;
                rows.Add(r);
            }
            return true;
        }

        private static bool Assign(string cell, MonthRow r, int si, int li, out string reason)
        {
            reason = null;
            string t = cell == null ? "" : cell.Trim();
            if (t.Length == 0) return true;    // 空 = 官方未发布
            double d;
            if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out d)
                || double.IsNaN(d) || double.IsInfinity(d))
            {
                reason = "第 " + (li + 1) + " 行数值不可解析: " + cell;
                return false;
            }
            r.Set(si, d);
            return true;
        }
    }

    /// <summary>
    /// 联网数据提供者：启动时读 <数据目录>\online_data.csv + online_meta.json（坏文件忽略，
    /// 继续用内置数据）；FetchLatest() 联网取新快照，校验通过才落盘并采纳。
    /// §11 第 3 段：同一提交号下另取 sz_index_daily.csv + sz_meta.json（深证成指日线），
    /// 独立校验、独立落盘（online_sz_index.csv / online_sz_meta.json）、独立状态
    /// （SzLastStatus 系列）；已采纳的指数经 SzSeries 交给 MainForm 整对象替换。
    /// 线程模型：FetchLatest 在后台线程调用，结束时通过 LastStatus/GetRows()/SzSeries
    /// 把结果交回 UI 线程（MainForm 经 DataStore.UpdateOnline 重新合并、指数整对象替换）。
    /// 字段只在 FetchLatest 末尾被后台线程写入，UI 侧在取回后读取——引用赋值原子，
    /// 实际读取发生在 Invoke 之后。
    /// </summary>
    internal sealed class OnlineDataProvider : IDataProvider
    {
        public const string RepoSlug = "FARFMS/cn-us-rates-cpi-data";
        public const string DataFileName = "online_data.csv";
        public const string MetaFileName = "online_meta.json";
        /// <summary>快照仓库里的指数两件套文件名（§11 S1；docs/DATA_SOURCES_SZ.md）。</summary>
        public const string SzSnapshotDataName = "sz_index_daily.csv";
        public const string SzSnapshotMetaName = "sz_meta.json";
        /// <summary>本机落盘的指数两件套（A6：独立文件，与 online_data.csv /
        /// online_meta.json 同风格命名；只更新指数时不改写月度文件，反之亦然）。</summary>
        public const string SzDataFileName = "online_sz_index.csv";
        public const string SzMetaFileName = "online_sz_meta.json";
        public const string DefaultApiBase = "https://api.github.com";
        public const string DefaultCdnBase = "https://cdn.jsdelivr.net";
        /// <summary>独审 M-4：单次 FetchLatest 的整体时长预算（含全部请求与响应流）。</summary>
        public const int TotalBudgetMs = 45000;

        private readonly string _dir;
        private readonly string _apiBase;
        private readonly string _cdnBase;
        private List<MonthRow> _rows = new List<MonthRow>();
        private OnlineMeta _meta;

        // ---- §11 第 3 段：深证成指联网部分（独立于月度）----
        /// <summary>已采纳的已下载指数（null = 本机无可用已下载版：未下载过、校验不过
        /// 或末日早于内置）。启动时由 LoadFromDisk 填、更新成功时由 RunSzPart 替换。</summary>
        private IndexSeries _szSeries;
        private SzMeta _szMeta;
        /// <summary>内置日线（防回退基线与回退数据；懒加载一次，失败不致命）。</summary>
        private IndexSeries _builtinIndex;

        public string Name { get { return "online"; } }
        public List<MonthRow> GetRows() { return _rows; }
        public OnlineMeta Meta { get { return _meta; } }
        public string LastStatus { get; private set; }
        public string LastStatusKind { get; private set; }
        /// <summary>最近一次指数部分的更新状态原文（null = 本会话尚未联网过）。</summary>
        public string SzLastStatus { get; private set; }
        /// <summary>指数部分最近一次结果的分类（与月度同词表 + 指数专属两类）：
        /// updated / uptodate / stale（末日回退）/ truncated（首部/行数护栏·疑似
        /// 截断，第 2 轮）/ bad_content / error / unreachable / timeout / http /
        /// missing（该提交号下没有指数文件，A5，不算失败）。</summary>
        public string SzLastStatusKind { get; private set; }
        /// <summary>启动时已落盘指数两件套校验不过的原因（null = 文件缺失或全部
        /// 通过；A7：不弹模态框，经 --dump-state 的 index.downloaded.reason 可查）。</summary>
        public string SzLocalCorruptReason;
        /// <summary>§11 A6（与 U4 同口径）：指数部分最近一次「落盘失败」的可定位
        /// 详情——数据目录完整路径 + 系统原因 + 未能写入的文件；null = 无此类失败。
        /// 界面悬停状态行与 --dump-state 的 index.update_detail 都从这里取。</summary>
        public string SzLastErrorDetail;
        /// <summary>启动时本机指数两件套是否都在（两文件齐全才算，缺一即视为未下载）。</summary>
        public bool SzFileExists;
        /// <summary>已采纳的已下载指数（null = 无可用已下载版；MainForm 据此决定用
        /// 已下载还是内置——A8 生效规则）。</summary>
        public IndexSeries SzSeries { get { return _szSeries; } }
        public SzMeta SzMeta { get { return _szMeta; } }
        /// <summary>已采纳的指数 CSV **原始字节**的 sha256（第 2 轮·独审专项裁决：
        /// dump 的 index.csv_sha256 一律描述当前生效序列——已下载生效时用本值，
        /// 内置生效时 MainForm 直接用内置资源的 CsvSha256）。更新采纳与启动读盘
        /// 两处赋值，reset 清空。</summary>
        public string SzCsvSha256;
        /// <summary>指数部分最近一次结果是否属「应警示」类（拒收/写不进/网络失败；
        /// 缺文件（A5）与成功/已是最新/ok=false 沿用上一版（A4）都不警示）。</summary>
        public bool SzStatusWarn
        {
            get
            {
                string k = SzLastStatusKind;
                return k == "stale" || k == "truncated" || k == "bad_content" || k == "error"
                    || k == "unreachable" || k == "timeout" || k == "http";
            }
        }
        /// <summary>独审 M-5：启动时已落盘快照校验不过的原因（null = 正常）。</summary>
        public string LocalCorruptReason;
        /// <summary>独审 I-1①：用户已执行「恢复内置数据」——删除了落盘快照并清空在线层；
        /// 本次会话的启动自动检查跳过（手动「更新数据」不受限，取回新快照即自动复位）。</summary>
        public bool Discarded;
        /// <summary>§8 C2：最近一次「落盘失败」（含目录建不出来）的可定位详情——数据
        /// 目录完整路径 + 系统原因；null = 无此类失败（成功、网络失败、内容校验失败等
        /// 都不设）。界面悬停状态行（MainForm.UpdateStatusTip）与 --dump-state 的
        /// update_detail 字段都从这里取。</summary>
        public string LastErrorDetail;
        public string DataFilePath { get { return Path.Combine(_dir, DataFileName); } }
        public string MetaFilePath { get { return Path.Combine(_dir, MetaFileName); } }
        public string SzDataFilePath { get { return Path.Combine(_dir, SzDataFileName); } }
        public string SzMetaFilePath { get { return Path.Combine(_dir, SzMetaFileName); } }

        public OnlineDataProvider(string dataDir, string testEndpoint)
        {
            _dir = dataDir;
            if (testEndpoint != null) { _apiBase = testEndpoint; _cdnBase = testEndpoint; }
            else { _apiBase = DefaultApiBase; _cdnBase = DefaultCdnBase; }
            LoadFromDisk();
        }

        private string ShaUrl
        {
            get { return _apiBase + "/repos/" + RepoSlug + "/commits/main"; }
        }
        private string CdnFileUrl(string refName, string file)
        {
            return _cdnBase + "/gh/" + RepoSlug + "@" + refName + "/" + file;
        }

        /// <summary>启动时读已落盘的快照（月度与指数各自独立，A3/A7）；任何校验不过 →
        /// 视为无快照（继续用内置数据），并把原因分别记入 LocalCorruptReason /
        /// SzLocalCorruptReason 供状态行与 --dump-state 说明（独审 M-5：不再静默）。</summary>
        private void LoadFromDisk()
        {
            _rows = new List<MonthRow>();
            _meta = null;
            LocalCorruptReason = null;
            _szSeries = null;
            _szMeta = null;
            SzCsvSha256 = null;
            SzLocalCorruptReason = null;
            SzLastErrorDetail = null;
            SzLastStatus = null;
            SzLastStatusKind = null;
            SzFileExists = File.Exists(SzDataFilePath) && File.Exists(SzMetaFilePath);
            LoadMonthlyFromDisk();
            LoadSzFromDisk();
        }

        private void LoadMonthlyFromDisk()
        {
            try
            {
                if (!File.Exists(DataFilePath) || !File.Exists(MetaFilePath)) return;   // 文件缺失=正常态
                byte[] data = File.ReadAllBytes(DataFilePath);
                byte[] metaBytes = File.ReadAllBytes(MetaFilePath);
                int minKey, maxKey;
                SnapshotBounds(out minKey, out maxKey);
                List<MonthRow> rows = new List<MonthRow>();
                string reason;
                if (!SnapshotCsv.TryParse(data, rows, minKey, maxKey, out reason))
                {
                    LocalCorruptReason = "data.csv 校验未通过（" + reason + "）";
                    return;
                }
                OnlineMeta meta;
                if (!OnlineMeta.TryParse(metaBytes, out meta, out reason))
                {
                    LocalCorruptReason = "meta.json 校验未通过（" + reason + "）";
                    return;
                }
                if (!string.Equals(Sha256Hex(data), meta.DataSha256, StringComparison.OrdinalIgnoreCase))
                {
                    LocalCorruptReason = "data_sha256 与 data.csv 实际 sha256 不一致";
                    return;
                }
                _rows = rows;
                _meta = meta;
            }
            catch (Exception ex)   // 文件级失败（占用/编码/磁盘）：保留为无快照，记录原因
            {
                LocalCorruptReason = "读取失败（" + ex.GetType().Name + ": " + ex.Message + "）";
            }
        }

        /// <summary>启动时读本机已下载的指数两件套（A7）：按 A2 的 (a)(b)(c)(d) 校验 +
        /// 末日不早于内置末日；不过 → 忽略并回退内置数据，原因记入
        /// SzLocalCorruptReason（进 --dump-state，不弹模态框）。月度文件缺失/损坏
        /// 不影响它，反之亦然（A3）。</summary>
        private void LoadSzFromDisk()
        {
            try
            {
                if (!SzFileExists) return;                 // 文件缺失=正常态（从未下载过）
                byte[] szData = File.ReadAllBytes(SzDataFilePath);
                byte[] szMetaBytes = File.ReadAllBytes(SzMetaFilePath);
                IndexSeries sz;
                SzMeta meta;
                string reason;
                if (!TryValidateSz(szData, szMetaBytes, out sz, out meta, out reason))
                {
                    SzLocalCorruptReason = reason;
                    return;
                }
                IndexSeries builtin = BuiltinIndex;
                if (builtin != null && builtin.Loaded
                    && sz.Dates[sz.Count - 1] < builtin.Dates[builtin.Count - 1])
                {
                    // A7：已下载版比内置旧（例如用户换了新版 exe 而没联网）→ 忽略，
                    // 回退内置；原因如实记录
                    SzLocalCorruptReason = "已下载数据末日 " + IndexSeries.DateText(sz.Dates[sz.Count - 1])
                        + " 早于内置数据末日 " + IndexSeries.DateText(builtin.Dates[builtin.Count - 1]);
                    return;
                }
                _szSeries = sz;
                _szMeta = meta;
                SzCsvSha256 = Sha256Hex(szData);   // 生效序列字节 sha（dump 的 csv_sha256 用）
            }
            catch (Exception ex)   // 文件级失败（占用/编码/磁盘）：视为无已下载版
            {
                SzLocalCorruptReason = "读取失败（" + ex.GetType().Name + ": " + ex.Message + "）";
            }
        }

        /// <summary>内置日线（懒加载一次；加载失败返回带 Error 的空序列——不致命，
        /// 防回退基线退化为「只用已下载版」）。</summary>
        private IndexSeries BuiltinIndex
        {
            get
            {
                if (_builtinIndex == null) _builtinIndex = IndexSeries.LoadEmbedded();
                return _builtinIndex;
            }
        }

        /// <summary>A2 的指数内容校验（下载与启动读盘共用同一份）：(a) sz_meta.json
        /// 可解析且字段合法（SzMeta.TryParse）；(b) CSV 字节的 sha256 ==
        /// meta.data_sha256；(c) CSV 严格 UTF-8 解码后通过 IndexSeries.Parse（表头
        /// 逐字/日期严格递增/收盘 &gt;0；带 BOM 的文件被表头校验拒绝——M6）；
        /// (d) 行数 == meta.rows、首行日期 == first_date、末行日期 == last_date。
        /// 末日回退检查（e）由调用方按各自基线另行判断：下载侧基线 = 内置与本机已
        /// 下载二者中较新者（ComputeSzBaseline），启动侧基线 = 内置末日。</summary>
        private static bool TryValidateSz(byte[] csvBytes, byte[] metaBytes,
            out IndexSeries series, out SzMeta meta, out string reason)
        {
            series = null;
            meta = null;
            reason = null;
            if (!SzMeta.TryParse(metaBytes, out meta, out reason)) return false;
            // (b) sha256 对下载/落盘的原始字节计算（字节级）
            if (!string.Equals(Sha256Hex(csvBytes), meta.DataSha256, StringComparison.OrdinalIgnoreCase))
            { reason = "data_sha256 与 sz_index_daily.csv 实际 sha256 不一致"; return false; }
            // (c) 严格 UTF-8 解码（不剥 BOM——表头逐字校验会拒收带 BOM 的文件，M6）
            string text = TextUtil.DecodeUtf8(csvBytes);
            if (text == null) { reason = "sz_index_daily.csv 不是合法 UTF-8"; return false; }
            IndexSeries s;
            try { s = IndexSeries.Parse(text); }
            catch (FormatException ex) { reason = ex.Message; return false; }
            // (d) 行数与首末日
            if (s.Count != meta.Rows)
            { reason = "meta.rows=" + meta.Rows + " 与实际数据行数 " + s.Count + " 不一致"; return false; }
            string first = IndexSeries.DateText(s.Dates[0]);
            if (!string.Equals(first, meta.FirstDate, StringComparison.Ordinal))
            { reason = "数据首行 " + first + " 与 meta.first_date " + meta.FirstDate + " 不一致"; return false; }
            string last = IndexSeries.DateText(s.Dates[s.Count - 1]);
            if (!string.Equals(last, meta.LastDate, StringComparison.Ordinal))
            { reason = "数据末行 " + last + " 与 meta.last_date " + meta.LastDate + " 不一致"; return false; }
            series = s;
            return true;
        }

        /// <summary>A2(e) 防回退基线：内置数据末日与本机已下载（且校验通过）的末日
        /// 二者中较新的那个。都不可用时返回 int.MinValue（此时不做回退判定）。</summary>
        private int ComputeSzBaseline()
        {
            int best = int.MinValue;
            IndexSeries b = BuiltinIndex;
            if (b != null && b.Loaded) best = b.Dates[b.Count - 1];
            if (_szSeries != null && _szSeries.Loaded)
            {
                int d = _szSeries.Dates[_szSeries.Count - 1];
                if (d > best) best = d;
            }
            return best;
        }

        /// <summary>首部/行数护栏的基线（第 2 轮·独审建议项，控制器契约文本）：内置
        /// 序列与本机已下载且校验通过的序列二者中——首日取较早、行数取较多；没有
        /// 已下载文件、或它没通过校验时，基线就是内置序列。返回 false 表示无可用
        /// 基线（内置资源缺失），此时不做护栏判定（与 ComputeSzBaseline 的兜底同
        /// 思路）。只用于联网取回路径；启动读盘路径维持 A7 的末日门槛。</summary>
        private bool ComputeSzGuardBaseline(out int firstDate, out int rows)
        {
            firstDate = 0;
            rows = 0;
            IndexSeries b = BuiltinIndex;
            if (b == null || !b.Loaded) return false;
            firstDate = b.Dates[0];
            rows = b.Count;
            if (_szSeries != null && _szSeries.Loaded)
            {
                if (_szSeries.Dates[0] < firstDate) firstDate = _szSeries.Dates[0];
                if (_szSeries.Count > rows) rows = _szSeries.Count;
            }
            return true;
        }

        /// <summary>本机当前生效的指数末日文本（状态行「已保留现有数据（截至 …）」用；
        /// 无任何可用数据时为 "—"）。</summary>
        private string EffectiveIndexLastText()
        {
            int last = ComputeSzBaseline();
            return last > 0 ? IndexSeries.DateText(last) : "—";
        }

        /// <summary>快照月份上下界（独审 M-6）：下界=内置数据首月（不写死 1990-01），
        /// 上界=当前月+容差（拒绝未来月）。</summary>
        private static void SnapshotBounds(out int minKey, out int maxKey)
        {
            List<MonthRow> b = new BuiltInDataProvider().GetRows();
            minKey = (b.Count > 0) ? b[0].MonthKey : MonthUtil.Key(1990, 1);
            maxKey = MonthUtil.KeyOf(DateTime.Now) + SnapshotCsv.FutureMonthTolerance;
        }

        /// <summary>独审 I-1①：「恢复内置数据」用——删除落盘快照两文件与临时残留、
        /// 清空内存在线层（调用方随后 DataStore.ClearOnline() 重新合并回纯内置）。
        /// §11 A8：指数两件套同时删除、内存在线层清空——指数同样恢复为内置（与
        /// 四条曲线语义一致；之后手动「更新数据」仍可重新取回）。</summary>
        public void DiscardSnapshot()
        {
            try
            {
                TryDelete(DataFilePath);
                TryDelete(MetaFilePath);
                TryDelete(DataFilePath + ".tmp");
                TryDelete(MetaFilePath + ".tmp");
                TryDelete(SzDataFilePath);
                TryDelete(SzMetaFilePath);
                TryDelete(SzDataFilePath + ".tmp");
                TryDelete(SzMetaFilePath + ".tmp");
            }
            catch { }
            _rows = new List<MonthRow>();
            _meta = null;
            _szSeries = null;
            _szMeta = null;
            SzCsvSha256 = null;
            SzFileExists = false;
            LocalCorruptReason = null;
            SzLocalCorruptReason = null;
            LastStatus = null;
            LastStatusKind = null;
            SzLastStatus = null;
            SzLastStatusKind = null;
            LastErrorDetail = null;
            SzLastErrorDetail = null;
            Discarded = true;
        }

        private static string Sha256Hex(byte[] bytes)
        {
            using (SHA256 h = SHA256.Create())
                return BitConverter.ToString(h.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
        }

        /// <summary>当前在用数据的最后月份（防回退基线）：已采纳快照的 last_month 与内置数据
        /// 的最后一个有值月份取较大者。不含用户补录——补录的“未来月”不应挡住官方快照。</summary>
        private int ComputeBaselineKey()
        {
            int best = int.MinValue;
            if (_meta != null && MonthUtil.IsStrictYm(_meta.LastMonth))
            {
                int k = MonthUtil.KeyOf(_meta.LastMonth);
                if (k > best) best = k;
            }
            List<MonthRow> b = new BuiltInDataProvider().GetRows();
            for (int i = b.Count - 1; i >= 0; i--)
            {
                if (b[i].CNRate.HasValue || b[i].CNCPI.HasValue || b[i].USFF.HasValue || b[i].USCPI.HasValue)
                {
                    if (b[i].MonthKey > best) best = b[i].MonthKey;
                    break;
                }
            }
            return best;
        }

        /// <summary>查最新提交号。返回 40 位小写十六进制；失败返回 null 且 failNote 带原因
        /// （超时 / HTTP 403 限额 / 格式不对等——此时调用方退回按 @main 取）。</summary>
        private string QuerySha(out string failNote, int startTick)
        {
            failNote = null;
            try
            {
                byte[] body = HttpFetch.Get(ShaUrl, "application/vnd.github.3.sha", startTick);
                if (body == null || body.Length == 0 || body.Length > 128) { failNote = "提交号响应异常"; return null; }
                string t = Encoding.UTF8.GetString(body).Trim();
                if (t.Length != 40) { failNote = "提交号长度应为 40，实际 " + t.Length; return null; }
                foreach (char c in t)
                {
                    bool hex = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                    if (!hex) { failNote = "提交号含非十六进制字符"; return null; }
                }
                return t.ToLowerInvariant();
            }
            catch (NetFetchException ex)
            {
                failNote = ex.Message;
                return null;
            }
        }

        /// <summary>按引用取 data.csv + meta.json 两个字节串；任一失败返回 null（err 带原因）。</summary>
        private byte[][] FetchPair(string refName, out NetFetchException err, int startTick)
        {
            err = null;
            byte[] data;
            try { data = HttpFetch.Get(CdnFileUrl(refName, "data.csv"), "*/*", startTick); }
            catch (NetFetchException ex) { err = ex; return null; }
            byte[] meta;
            try { meta = HttpFetch.Get(CdnFileUrl(refName, "meta.json"), "*/*", startTick); }
            catch (NetFetchException ex) { err = ex; return null; }
            return new byte[][] { data, meta };
        }

        /// <summary>联网取最新快照（月度两件套 + 指数两件套）。返回 true = **月度部分**
        /// 可用（已落盘并采纳，含“已是最新”）——MainForm 据此重新合并月度数据；
        /// false = 月度部分保持现状（status 说明属于哪一类原因）。指数部分的结果
        /// 独立记录在 SzLastStatus / SzLastStatusKind / SzSeries（A3：指数失败不
        /// 影响月度，月度失败也不影响指数）。不抛异常、不破坏已有数据。</summary>
        public bool FetchLatest(out string status)
        {
            try
            {
                return FetchCore(out status);
            }
            catch (Exception ex)
            {
                status = "更新失败：发生未预期错误（" + ex.GetType().Name + "），已保留现有数据，可稍后重试。";
                return Finish(false, "error", status);
            }
        }

        private bool Finish(bool ok, string kind, string status)
        {
            LastStatus = status;
            LastStatusKind = kind;
            return ok;
        }

        private bool FetchCore(out string status)
        {
            LastErrorDetail = null;   // §8 C2：每次取数前清空上次的「落盘失败」详情
            SzLastErrorDetail = null; // §11 A6：指数部分的落盘失败详情同理
            SzLastStatus = null;
            SzLastStatusKind = null;
            int baseline = ComputeBaselineKey();
            // 独审 M-4 + N-3：整体时长预算起点（查询提交号 + 取两件套 + 响应流全部计入；
            // 每个请求发出前与流读取中途都做差值检查，回绕安全）
            int startTick = Environment.TickCount;

            // 1) 查提交号（失败只降级：改按 @main 取，不算失败；@main 会被 CDN 缓存
            //    约 12 小时，状态里如实说明“可能略有延迟”）
            string shaFail;
            string sha = QuerySha(out shaFail, startTick);
            string refName = (sha != null) ? sha : "main";

            // 2) 按引用取数：月度两件套与指数两件套各取各的（A3 独立性——任一部分
            //    网络失败，另一部分照常校验、采纳与落盘；提交号可用时只取 @提交号
            //    ——那是最新内容，查询失败时直接按 @main 取）
            NetFetchException err;
            byte[][] pair = FetchPair(refName, out err, startTick);
            SzFetchOutcome szFetch = FetchSzPair(refName, startTick);

            // 3) 月度部分：校验、采纳、落盘（O1–O18 既有行为逐字保留，仅由
            //    「就地 return」改为记结果后统一收口）
            bool monOk;
            string monKind, monStatus;
            if (pair == null)
            {
                monOk = false;
                monKind = KindOfNetError(err);
                monStatus = DescribeNetError(err);
            }
            else
            {
                monOk = AdoptMonthly(pair[0], pair[1], baseline, sha, shaFail, out monKind, out monStatus);
            }

            // 4) 指数部分：独立校验、采纳、落盘（§11 S3 / X5）——任何一步失败都不
            //    影响上面月度部分的结果
            RunSzPart(szFetch);

            // 5) 收口：状态文字分部分如实说明（A3）；返回值与 status_kind 仍以月度
            //    部分为准（MainForm 的数据合并看返回值；指数部分结果经 SzLastStatus
            //    系列单独交给界面与 --dump-state）
            if (SzLastStatus != null && SzLastStatus.Length > 0)
                status = CombineStatusText(monStatus, SzLastStatus);
            else
                status = monStatus;
            LastStatus = status;
            LastStatusKind = monKind;
            return monOk;
        }

        /// <summary>两部分状态文字的分部连接（A3：月度一句、指数一句，用「；」衔接）。</summary>
        private static string CombineStatusText(string monthly, string sz)
        {
            if (monthly == null || monthly.Length == 0) return sz;
            if (sz == null || sz.Length == 0) return monthly;
            return monthly + "；" + sz;
        }

        /// <summary>月度部分：逐项校验 → 落盘 → 采纳（O1–O18 既有逻辑与文案逐字
        /// 保留；返回 ok + kind + status——不再就地 return，供 FetchCore 收口）。</summary>
        private bool AdoptMonthly(byte[] dataBytes, byte[] metaBytes, int baseline,
            string sha, string shaFail, out string kind, out string status)
        {
            // 3) 逐项校验（不过即拒绝，保留原数据）
            List<MonthRow> rows = new List<MonthRow>();
            string reason;
            int minKey, maxKey;
            SnapshotBounds(out minKey, out maxKey);
            if (!SnapshotCsv.TryParse(dataBytes, rows, minKey, maxKey, out reason))
            {
                status = "更新失败：快照内容校验未通过（" + reason + "），已保留现有数据，可稍后重试。";
                kind = "bad_content";
                return false;
            }
            OnlineMeta meta;
            if (!OnlineMeta.TryParse(metaBytes, out meta, out reason))
            {
                status = "更新失败：快照内容校验未通过（" + reason + "），已保留现有数据，可稍后重试。";
                kind = "bad_content";
                return false;
            }
            if (!string.Equals(Sha256Hex(dataBytes), meta.DataSha256, StringComparison.OrdinalIgnoreCase))
            {
                status = "更新失败：快照内容校验未通过（meta 的 data_sha256 与 data.csv 实际 sha256 不一致），已保留现有数据，可稍后重试。";
                kind = "bad_content";
                return false;
            }
            if (meta.Rows != rows.Count)
            {
                status = "更新失败：快照内容校验未通过（meta.rows=" + meta.Rows + " 与实际数据行数 " + rows.Count + " 不一致），已保留现有数据。";
                kind = "bad_content";
                return false;
            }
            string lastCsvMonth = MonthUtil.Text(rows[rows.Count - 1].MonthKey);
            if (!string.Equals(lastCsvMonth, meta.LastMonth, StringComparison.Ordinal))
            {
                status = "更新失败：快照内容校验未通过（data.csv 末行 " + lastCsvMonth + " 与 meta.last_month " + meta.LastMonth + " 不一致），已保留现有数据。";
                kind = "bad_content";
                return false;
            }
            int snapKey = rows[rows.Count - 1].MonthKey;
            if (snapKey < baseline)
            {
                status = "已忽略：取到的快照比当前数据旧（快照至 " + meta.LastMonth +
                    "，本地已至 " + MonthUtil.Text(baseline) + "），已保留现有数据，可稍后重试。";
                kind = "stale";
                return false;
            }

            // 4) 全部通过 → 落盘（先临时文件再替换）并采纳
            try
            {
                // §8 C1：写盘前先建数据目录（幂等，多级父目录一并创建）。此前全程序
                // 只有「保存手工补录」（DataModel.SaveUserRows）会建目录，所以全新
                // 电脑上「更新数据」/启动自动检查必然 DirectoryNotFoundException。仍保持
                // 懒创建（U5）：只在确定要写盘的此刻建，不联网、不补录的运行不留空
                // 目录；建不出来与写不进去同并入下面的「落盘失败」分支（U4）。
                Directory.CreateDirectory(_dir);
                AtomicWrite(DataFilePath, dataBytes);
                AtomicWrite(MetaFilePath, metaBytes);
            }
            catch (Exception ex)
            {
                // §8 C2：文案改说人话（新数据已取到、写不进本机的数据文件夹），kind
                // 仍为 error；完整路径与系统原因进 LastErrorDetail，供悬停状态行与
                // --dump-state 的 update_detail 定位（U4 的两处入口）。
                LastErrorDetail = "数据目录：" + _dir + "；系统原因：" + ex.GetType().Name + "：" + ex.Message;
                status = "更新失败：新数据已取到，但没能写入本机的数据文件夹（" + ex.GetType().Name + "），已保留现有数据。";
                kind = "error";
                return false;
            }
            _rows = rows;
            _meta = meta;
            Discarded = false;        // 重新采纳快照（I-1①：手动更新后「恢复内置」状态解除）
            LocalCorruptReason = null;

            bool newer = snapKey > baseline;
            StringBuilder b = new StringBuilder(256);
            if (newer) b.Append("已更新：数据截至 ").Append(meta.LastMonth);
            else b.Append("数据已是最新（截至 ").Append(meta.LastMonth).Append("）");
            b.Append(" · 快照生成于 ").Append(meta.GeneratedAt);
            if (sha == null)
                b.Append(" · 已取到公共快照（提交号查询受限：").Append(shaFail).Append("，可能略有延迟）");
            else
                b.Append(" · 来源：公共数据快照");
            if (!meta.CnOk) b.Append("；本次快照：中国数据源（人民银行/统计局）当时未取到，沿用既有数据");
            if (!meta.UsOk) b.Append("；本次快照：美国数据源（FRED/BLS）当时未取到，沿用既有数据");
            status = b.ToString();
            kind = newer ? "updated" : "uptodate";
            return true;
        }

        /// <summary>按引用取指数两件套。该提交号下没有指数文件（HTTP 404）不算失败
        /// （A5：快照暂不含深证成指数据）；其余网络失败算指数部分失败。</summary>
        private SzFetchOutcome FetchSzPair(string refName, int startTick)
        {
            SzFetchOutcome r = new SzFetchOutcome();
            byte[] data;
            try { data = HttpFetch.Get(CdnFileUrl(refName, SzSnapshotDataName), "*/*", startTick); }
            catch (NetFetchException ex)
            {
                if (IsHttpNotFound(ex)) { r.Missing = true; return r; }
                r.Err = ex;
                return r;
            }
            byte[] meta;
            try { meta = HttpFetch.Get(CdnFileUrl(refName, SzSnapshotMetaName), "*/*", startTick); }
            catch (NetFetchException ex)
            {
                if (IsHttpNotFound(ex)) { r.Missing = true; return r; }
                r.Err = ex;
                return r;
            }
            r.Data = data;
            r.Meta = meta;
            return r;
        }

        private static bool IsHttpNotFound(NetFetchException ex)
        {
            return ex != null && ex.Category == "http" && ex.Message != null
                && ex.Message.StartsWith("HTTP 404", StringComparison.Ordinal);
        }

        /// <summary>指数部分的取数结果（内部传递用）。</summary>
        private sealed class SzFetchOutcome
        {
            public bool Missing;              // 404：该提交号下没有指数文件
            public byte[] Data;               // sz_index_daily.csv 字节
            public byte[] Meta;               // sz_meta.json 字节
            public NetFetchException Err;     // 非 404 的网络失败
        }

        /// <summary>指数部分（§11 S3 联网更新 / X5）：独立于月度部分校验、采纳、落盘。
        /// 结果记入 SzLastStatus / SzLastStatusKind / SzLastErrorDetail（供状态行、
        /// 悬停详情与 --dump-state 的 index.update_* 字段）。</summary>
        private void RunSzPart(SzFetchOutcome fetch)
        {
            if (fetch.Missing)
            {
                // A5：该提交号下没有指数文件——不算失败，四条月度曲线照常；如实提示
                SzLastStatusKind = "missing";
                SzLastStatus = "深证成指：快照暂不含深证成指数据，已保留现有数据（截至 "
                    + EffectiveIndexLastText() + "）";
                return;
            }
            if (fetch.Err != null)
            {
                SzLastStatusKind = KindOfNetError(fetch.Err);
                SzLastStatus = "深证成指本次未能更新：" + DescribeSzNetError(fetch.Err)
                    + "，已保留现有数据（截至 " + EffectiveIndexLastText() + "），可稍后重试。";
                return;
            }
            IndexSeries series;
            SzMeta meta;
            string reason;
            if (!TryValidateSz(fetch.Data, fetch.Meta, out series, out meta, out reason))
            {
                SzLastStatusKind = "bad_content";
                SzLastStatus = "深证成指本次未能更新：内容校验未通过（" + reason + "），已保留现有数据（截至 "
                    + EffectiveIndexLastText() + "），可稍后重试。";
                return;
            }
            // (e) 末日回退：新指数的末日早于本机当前生效的指数末日（内置与本机已下载
            //     二者中较新者）就拒收；相等视为已是最新（照常采纳与落盘——官方修订
            //     通道，与月度「已是最新仍落盘」同语义）
            int newLast = series.Dates[series.Count - 1];
            int baselineSz = ComputeSzBaseline();
            if (newLast < baselineSz)
            {
                SzLastStatusKind = "stale";
                SzLastStatus = "深证成指本次未能更新：取到的数据比当前旧（快照至 "
                    + IndexSeries.DateText(newLast) + "，本地已至 " + IndexSeries.DateText(baselineSz)
                    + "），已保留现有数据（截至 " + EffectiveIndexLastText() + "）。";
                return;
            }
            // 首部/行数护栏（第 2 轮·独审建议项，与末日回退判定并列在同一处校验里；
            // 契约文本见 ComputeSzGuardBaseline）：联网取回的序列若首日晚于基线首日、
            // 或行数少于基线行数，视为疑似截断——拒收、保留现有数据、状态如实说明。
            // 判定顺序在末日回退之后：末日线回退是更强的拒收信号（sz_stale 既有语义
            // 不变）；末日相等时「已是最新、照常采纳落盘」的语义保持不变（快照与本地
            // 逐字节相同时首日/行数也与基线相等，护栏自然放行——O7 真实冒烟即此态）。
            int guardFirst, guardRows;
            bool guardOk = ComputeSzGuardBaseline(out guardFirst, out guardRows);
            if (guardOk
                && (series.Dates[0] > guardFirst || series.Count < guardRows))
            {
                SzLastStatusKind = "truncated";
                SzLastStatus = "深证成指本次未能更新：取到的数据疑似截断（"
                    + (series.Dates[0] > guardFirst
                        ? "首日 " + IndexSeries.DateText(series.Dates[0])
                          + " 晚于基线首日 " + IndexSeries.DateText(guardFirst)
                        : "行数 " + series.Count + " 少于基线行数 " + guardRows)
                    + "），已保留现有数据（截至 " + EffectiveIndexLastText() + "）。";
                return;
            }
            // 落盘（A6：与月度同口径——先建目录、.tmp 临时文件 + 替换；写失败现有文件
            // 不变、不留 .tmp，原因与完整路径进详情）
            try
            {
                Directory.CreateDirectory(_dir);
                AtomicWrite(SzDataFilePath, fetch.Data);
                AtomicWrite(SzMetaFilePath, fetch.Meta);
            }
            catch (Exception ex)
            {
                SzLastErrorDetail = "数据目录：" + _dir + "；系统原因：" + ex.GetType().Name + "："
                    + ex.Message + "；未能写入：" + SzDataFilePath + " 与 " + SzMetaFilePath;
                SzLastStatusKind = "error";
                SzLastStatus = "深证成指本次未能更新：新数据已取到，但没能写入本机的数据文件夹（"
                    + ex.GetType().Name + "），已保留现有数据。";
                return;
            }
            _szSeries = series;
            _szMeta = meta;
            SzCsvSha256 = Sha256Hex(fetch.Data);   // 生效序列字节 sha（dump 的 csv_sha256 用）
            SzLocalCorruptReason = null;
            SzFileExists = true;

            bool newer = newLast > baselineSz;
            StringBuilder b = new StringBuilder(128);
            if (newer) b.Append("深证成指已更新到 ").Append(IndexSeries.DateText(newLast));
            else b.Append("深证成指已是最新（截至 ").Append(IndexSeries.DateText(newLast)).Append("）");
            if (!meta.Ok)
                b.Append("（来源方本轮未取到新数据，沿用上一版）");   // A4：数据仍有效，如实带一句
            SzLastStatusKind = newer ? "updated" : "uptodate";
            SzLastStatus = b.ToString();
        }

        /// <summary>指数部分网络失败的短文案（嵌入「深证成指本次未能更新：…」句式；
        /// 与月度 DescribeNetError 同一分类，但更短——完整人话句在月度部分）。</summary>
        private static string DescribeSzNetError(NetFetchException err)
        {
            if (err == null) return "未知错误";
            switch (err.Category)
            {
                case "budget":   // N-1：总预算耗尽
                    return "本次联网检查总时长超限";
                case "timeout":
                    return "连接或读取超时";
                case "http":
                    return "快照地址不可用（" + err.Message + "）";
                case "too_large":
                    return "内容异常（响应超过 2MB 上限）";
                default:
                    return "无法连接网络（域名解析失败或网络不可达）";
            }
        }

        private static string KindOfNetError(NetFetchException err)
        {
            if (err == null) return "error";
            if (err.Category == "too_large") return "bad_content";
            if (err.Category == "budget") return "timeout";   // 预算耗尽归超时类，但文案分开（N-1）
            return err.Category;   // "unreachable" | "timeout" | "http"
        }

        private static string DescribeNetError(NetFetchException err)
        {
            if (err == null) return "更新失败：未知错误，已保留现有数据，可稍后重试。";
            switch (err.Category)
            {
                case "budget":   // N-1：总预算耗尽要有专属文案，不再被吞进“连接或读取超时”
                    return "更新失败：本次联网检查总时长超限（45 秒预算已用尽，网络过慢），已保留现有数据，可稍后点「更新数据」重试。";
                case "timeout":
                    return "更新失败：连接或读取超时，已保留现有数据，可稍后点「更新数据」重试。";
                case "http":
                    return "更新失败：快照尚未发布或地址不可用（" + err.Message + "），已保留现有数据，可稍后重试。";
                case "too_large":
                    return "更新失败：快照内容异常（响应超过 2MB 上限），已保留现有数据，可稍后重试。";
                default:
                    return "更新失败：无法连接网络（域名解析失败或网络不可达），已保留现有数据，恢复联网后可点「更新数据」重试。";
            }
        }

        /// <summary>先写 .tmp 再替换，避免留下写一半的坏文件（File.Replace 同卷原子）。</summary>
        private static void AtomicWrite(string path, byte[] bytes)
        {
            string tmp = path + ".tmp";
            File.WriteAllBytes(tmp, bytes);
            try
            {
                if (File.Exists(path)) File.Replace(tmp, path, null);
                else File.Move(tmp, path);
            }
            catch (IOException)
            {
                File.Copy(tmp, path, true);
                TryDelete(tmp);
            }
            catch (UnauthorizedAccessException)
            {
                File.Copy(tmp, path, true);
                TryDelete(tmp);
            }
        }
        private static void TryDelete(string p) { try { File.Delete(p); } catch { } }
    }
}
