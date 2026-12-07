// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// IndexSeries.cs — 深证成指（399001）日线序列：加载、共享校验、按日期二分查询。
// §11 离线部分（本批）：唯一来源是构建期由 scripts/build_exe.py 嵌入 exe 的
// data/raw/sz_index_399001_daily.csv（资源名 CnUs.SzIndexCsv，写法同 CnUs.BuiltinCsv）。
// §11 联网部分（下一批）：app/OnlineUpdate.cs 下载的 sz_index_daily.csv 将原样
// 复用 Parse() 的逐项校验（失败抛 FormatException，消息为可直接显示的中文原因）
// 与 CloseOnOrBefore()/IndexOnOrBefore() 的查询——届时只需把下载文本交给 Parse。
// 设计约束：加载失败不得影响启动（LoadEmbedded 不抛，降级为空序列 + Error 原因，
// 界面表现为无指数曲线、读数卡「—」、--dump-state 如实报告）。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;

namespace CnUs
{
    /// <summary>
    /// 深证成指日线：日期 int yyyyMMdd（严格递增）+ 收盘 double（原始点位，>0 且有限）。
    /// 纵轴显示值 = 收盘 × 缩放比例 k（k 的取值/文案见 UiUtil.cs 的 ScaleUtil）；
    /// 读数卡与悬停面板始终显示原始点位。
    /// </summary>
    internal sealed class IndexSeries
    {
        public const string Name = "深证成指";
        public const string ResourceName = "CnUs.SzIndexCsv";

        public int[] Dates = new int[0];     // yyyyMMdd，升序
        public double[] Closes = new double[0];
        /// <summary>加载/解析失败原因（null = 正常）。失败不抛：见文件头。</summary>
        public string Error;
        /// <summary>内置 CSV 的原始字节 sha256（LoadEmbedded 填；供 X1 整文件同一性断言）。</summary>
        public string CsvSha256;

        public int Count { get { return Dates.Length; } }
        public bool Loaded { get { return Dates.Length > 0 && Error == null; } }

        /// <summary>int yyyyMMdd → "yyyy-MM-dd"。</summary>
        public static string DateText(int dateInt)
        {
            return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}-{2:D2}",
                dateInt / 10000, dateInt / 100 % 100, dateInt % 100);
        }

        /// <summary>二分：不晚于 date 的最近一个交易日下标；全晚于 date 返回 -1。</summary>
        public int IndexOnOrBefore(int date)
        {
            int lo = 0, hi = Dates.Length;   // 找最后一个 Dates[i] <= date
            while (lo < hi)
            {
                int mid = (lo + hi) / 2;
                if (Dates[mid] <= date) lo = mid + 1; else hi = mid;
            }
            return lo - 1;
        }

        /// <summary>不晚于 date 的最近一个交易日收盘（无则 null）。</summary>
        public double? CloseOnOrBefore(int date)
        {
            int i = IndexOnOrBefore(date);
            if (i < 0) return null;
            return Closes[i];
        }

        /// <summary>不晚于 date 的最近一个交易日的日期 int（无则返回 date 本身）。
        /// 供悬停/读数取「该日或其前一交易日」。</summary>
        public int TradeDayOnOrBefore(int date)
        {
            int i = IndexOnOrBefore(date);
            if (i < 0) return date;
            return Dates[i];
        }

        // ------------------------------------------------------------ 日期工具

        /// <summary>严格 "yyyy-MM-DD"（10 位、真实日历日期）→ int yyyyMMdd。
        /// 供命令行 --index-date 校验（坏值抛 FormatException → 退出码 2）。</summary>
        public static int ParseDateInt(string s)
        {
            DateTime dt;
            if (!DateTime.TryParseExact(s == null ? "" : s.Trim(), "yyyy-MM-dd",
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                throw new FormatException("日期应为 YYYY-MM-DD（真实日历日期）: " + s);
            return dt.Year * 10000 + dt.Month * 100 + dt.Day;
        }

        // ------------------------------------------------------------ 加载与校验

        /// <summary>
        /// 从嵌入资源读内置日线（CnUs.SzIndexCsv）。不抛：资源缺失/校验失败时返回
        /// 空序列并填 Error（中文原因，可直接进 --dump-state/状态说明）。
        /// </summary>
        public static IndexSeries LoadEmbedded()
        {
            IndexSeries s = new IndexSeries();
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream st = asm.GetManifestResourceStream(ResourceName))
                {
                    if (st == null)
                    {
                        s.Error = "内置指数资源缺失: " + ResourceName;
                        return s;
                    }
                    using (MemoryStream ms = new MemoryStream())
                    {
                        byte[] buf = new byte[8192];
                        int n;
                        while ((n = st.Read(buf, 0, buf.Length)) > 0) ms.Write(buf, 0, n);
                        byte[] bytes = ms.ToArray();
                        using (System.Security.Cryptography.SHA256 sha =
                            System.Security.Cryptography.SHA256.Create())
                        {
                            byte[] h = sha.ComputeHash(bytes);
                            StringBuilder hx = new StringBuilder(h.Length * 2);
                            foreach (byte b in h) hx.Append(b.ToString("x2"));
                            s.CsvSha256 = hx.ToString();
                        }
                        string text = new UTF8Encoding(false, true).GetString(bytes);
                        IndexSeries parsed = Parse(text);
                        s.Dates = parsed.Dates;
                        s.Closes = parsed.Closes;
                        s.Error = parsed.Error;
                    }
                }
            }
            catch (Exception ex)
            {
                s.Dates = new int[0];
                s.Closes = new double[0];
                s.Error = "内置指数数据读取失败: " + ex.Message;
            }
            return s;
        }

        /// <summary>
        /// 解析并逐项校验日线 CSV（内置资源与下一批联网下载共用）。规则（§11 S1）：
        ///   表头逐字 "date,close"；每个数据行恰 2 列；日期合法 YYYY-MM-DD（真实
        ///   日历日期）；日期严格递增；收盘可解析、&gt;0 且有限；至少 2 行数据。
        /// 失败抛 FormatException——Message 为可直接显示的中文原因（含行号与原文片段）。
        /// 完全空白行跳过（与月度 CSV 的容错口径一致）。
        /// </summary>
        public static IndexSeries Parse(string text)
        {
            if (text == null) throw new FormatException("指数数据为空");
            string[] lines = text.Replace("\r\n", "\n").Split('\n');
            // 表头逐字（允许行尾 \r）
            string header = lines.Length > 0 ? lines[0].TrimEnd('\r') : "";
            if (header != "date,close")
                throw new FormatException("指数数据表头应为 date,close，实际: " + Snippet(header));

            List<int> dates = new List<int>();
            List<double> closes = new List<double>();
            int lineNo = 0;                     // 数据行序（不含表头）
            int prevDate = -1;
            for (int i = 1; i < lines.Length; i++)
            {
                string line = lines[i].TrimEnd('\r');
                if (line.Trim().Length == 0) continue;
                lineNo++;
                string[] p = line.Split(',');
                if (p.Length != 2)
                    throw new FormatException(string.Format(CultureInfo.InvariantCulture,
                        "指数数据第 {0} 行列数应为 2（date,close），实际 {1}: {2}",
                        lineNo, p.Length, Snippet(line)));
                int d = ParseYmd(p[0], lineNo);
                if (d <= prevDate)
                    throw new FormatException(string.Format(CultureInfo.InvariantCulture,
                        "指数数据第 {0} 行日期未严格递增（{1} 之后又出现 {2}）",
                        lineNo, DateText(prevDate), p[0].Trim()));
                double c;
                if (!double.TryParse(p[1].Trim(), NumberStyles.Float,
                        CultureInfo.InvariantCulture, out c) || double.IsNaN(c) || double.IsInfinity(c))
                    throw new FormatException(string.Format(CultureInfo.InvariantCulture,
                        "指数数据第 {0} 行收盘不可解析: {1}", lineNo, Snippet(p[1])));
                if (c <= 0.0)
                    throw new FormatException(string.Format(CultureInfo.InvariantCulture,
                        "指数数据第 {0} 行收盘应大于 0，实际 {1}", lineNo, p[1].Trim()));
                dates.Add(d);
                closes.Add(c);
                prevDate = d;
            }
            if (dates.Count < 2)
                throw new FormatException("指数数据至少需要 2 行，实际 " + dates.Count + " 行");

            IndexSeries s = new IndexSeries();
            s.Dates = dates.ToArray();
            s.Closes = closes.ToArray();
            return s;
        }

        private static int ParseYmd(string s, int lineNo)
        {
            DateTime dt;
            if (!DateTime.TryParseExact(s == null ? "" : s.Trim(), "yyyy-MM-dd",
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                throw new FormatException(string.Format(CultureInfo.InvariantCulture,
                    "指数数据第 {0} 行日期应为合法 YYYY-MM-DD，实际 {1}", lineNo, s));
            return dt.Year * 10000 + dt.Month * 100 + dt.Day;
        }

        private static string Snippet(string s)
        {
            string t = s == null ? "" : s.Trim();
            return t.Length <= 24 ? t : t.Substring(0, 24) + "…";
        }
    }
}
