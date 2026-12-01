// 作者：王洪峰 <wanghongfeng@mozihealthcare.cn>
// DataModel.cs — 数据层：月份行、数据提供者接口（内置 / 用户补录 / 联网占位）、
// 合并与查询。合并规则（非空字段覆盖）：内置 → 联网(第2段) → 用户补录。
// 第 2 段（联网更新）的接入点：OnlineDataProvider.FetchLatest()。
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;

namespace CnUs
{
    /// <summary>一个月 + 四个可空数值（null = 官方未发布 → 曲线断线，不画 0）。</summary>
    internal sealed class MonthRow
    {
        public int MonthKey;
        public double? CNRate;
        public double? CNCPI;
        public double? USFF;
        public double? USCPI;

        public double? Get(int si)
        {
            switch (si)
            {
                case 0: return CNRate;
                case 1: return CNCPI;
                case 2: return USFF;
                default: return USCPI;
            }
        }
        public void Set(int si, double? v)
        {
            switch (si)
            {
                case 0: CNRate = v; break;
                case 1: CNCPI = v; break;
                case 2: USFF = v; break;
                default: USCPI = v; break;
            }
        }
        public MonthRow Clone()
        {
            MonthRow r = new MonthRow();
            r.MonthKey = MonthKey; r.CNRate = CNRate; r.CNCPI = CNCPI; r.USFF = USFF; r.USCPI = USCPI;
            return r;
        }
    }

    /// <summary>
    /// 数据提供者抽象：内置（嵌入资源）/ 用户补录（本机文件）/ 联网结果（第 2 段）。
    /// 新增来源时实现本接口并交给 DataStore 合并即可。
    /// </summary>
    internal interface IDataProvider
    {
        string Name { get; }
        List<MonthRow> GetRows();
    }

    internal static class CsvNum
    {
        public static double? Parse(string s)
        {
            if (s == null) return null;
            s = s.Trim();
            if (s.Length == 0) return null;
            return double.Parse(s, CultureInfo.InvariantCulture);
        }
        public static string Text(double? v)
        {
            if (!v.HasValue) return "";
            return v.Value.ToString("R", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>内置数据：构建期由 scripts/build_exe.py 从 data/raw 生成、嵌入 exe 的 CSV。</summary>
    internal sealed class BuiltInDataProvider : IDataProvider
    {
        public const string ResourceName = "CnUs.BuiltinCsv";
        public string Name { get { return "builtin"; } }

        public List<MonthRow> GetRows()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream(ResourceName))
            {
                if (s == null) throw new InvalidOperationException("内置数据资源缺失: " + ResourceName);
                using (StreamReader rd = new StreamReader(s, Encoding.UTF8))
                {
                    List<MonthRow> rows = new List<MonthRow>();
                    string line = rd.ReadLine(); // header
                    while ((line = rd.ReadLine()) != null)
                    {
                        if (line.Trim().Length == 0) continue;
                        string[] p = line.Split(',');
                        MonthRow r = new MonthRow();
                        r.MonthKey = MonthUtil.KeyOf(p[0]);
                        r.CNRate = CsvNum.Parse(p.Length > 1 ? p[1] : null);
                        r.CNCPI = CsvNum.Parse(p.Length > 2 ? p[2] : null);
                        r.USFF = CsvNum.Parse(p.Length > 3 ? p[3] : null);
                        r.USCPI = CsvNum.Parse(p.Length > 4 ? p[4] : null);
                        rows.Add(r);
                    }
                    return rows;
                }
            }
        }
    }

    /// <summary>用户补录：&lt;数据目录&gt;\user_data.csv（默认 %LOCALAPPDATA%\中美利率与CPI四曲线）。</summary>
    internal sealed class UserDataProvider : IDataProvider
    {
        public const string FileName = "user_data.csv";
        private readonly string _dir;
        public UserDataProvider(string dir) { _dir = dir; }
        public string Name { get { return "user"; } }
        public string FilePath { get { return Path.Combine(_dir, FileName); } }

        public List<MonthRow> GetRows()
        {
            List<MonthRow> rows = new List<MonthRow>();
            if (!File.Exists(FilePath)) return rows;
            using (StreamReader rd = new StreamReader(FilePath, Encoding.UTF8))
            {
                string line = rd.ReadLine(); // header
                while ((line = rd.ReadLine()) != null)
                {
                    if (line.Trim().Length == 0) continue;
                    string[] p = line.Split(',');
                    MonthRow r = new MonthRow();
                    r.MonthKey = MonthUtil.KeyOf(p[0]);
                    r.CNRate = CsvNum.Parse(p.Length > 1 ? p[1] : null);
                    r.CNCPI = CsvNum.Parse(p.Length > 2 ? p[2] : null);
                    r.USFF = CsvNum.Parse(p.Length > 3 ? p[3] : null);
                    r.USCPI = CsvNum.Parse(p.Length > 4 ? p[4] : null);
                    rows.Add(r);
                }
            }
            return rows;
        }

        public void SaveUserRows(List<MonthRow> rows)
        {
            Directory.CreateDirectory(_dir);
            StringBuilder b = new StringBuilder();
            b.Append("month,cn_rate,cn_cpi,us_ff,us_cpi\r\n");
            foreach (MonthRow r in rows)
            {
                b.Append(MonthUtil.Text(r.MonthKey));
                b.Append(',').Append(CsvNum.Text(r.CNRate));
                b.Append(',').Append(CsvNum.Text(r.CNCPI));
                b.Append(',').Append(CsvNum.Text(r.USFF));
                b.Append(',').Append(CsvNum.Text(r.USCPI));
                b.Append("\r\n");
            }
            File.WriteAllText(FilePath, b.ToString(), Encoding.UTF8);
        }
    }

    /// <summary>
    /// 联网更新（第 2 段实现；本段为占位，「更新数据」按钮禁用）。
    ///
    /// 第 2 段接入点（接口已留好）：
    ///   1) 实现 FetchLatest()：向各发布机构取增量月份数据（人民银行/中国货币网 LPR、
    ///      国家统计局/IMF·IFS 中国CPI、FRED FEDFUNDS、BLS CPIAUCSL→同比），
    ///      落盘到 <数据目录>\online_data.csv 并在 GetRows() 返回；
    ///   2) MainForm._btnUpdate 接 FetchLatest()：启用按钮、启动时后台调用、
    ///      失败时按 S4 报「哪家来源、什么原因」。
    /// 合并顺序（DataStore.Remerge）：内置 → online → 用户补录（非空字段覆盖）。
    /// </summary>
    internal sealed class OnlineDataProvider : IDataProvider
    {
        public string Name { get { return "online"; } }
        public List<MonthRow> GetRows() { return new List<MonthRow>(); }

        public bool FetchLatest(out string statusMessage)
        {
            // 第 2 段：在这里联网取数。返回 false 且给出说明即「不破坏已有数据」。
            statusMessage = "联网更新将在第 2 段提供";
            return false;
        }
    }

    /// <summary>合并后的数据集：行、按系列的值数组、末点/点数/索引查询、补录行维护。</summary>
    internal sealed class DataStore
    {
        public static readonly string[] SeriesNames = new string[] { "中国利率", "中国CPI同比", "美国联邦基金利率", "美国CPI同比" };
        public static readonly bool[] SeriesIsRate = new bool[] { true, false, true, false };

        private readonly List<MonthRow> _builtin;
        private readonly List<MonthRow> _online;
        private readonly List<MonthRow> _user;
        private readonly UserDataProvider _userProvider;

        public List<MonthRow> Rows = new List<MonthRow>();
        public double?[][] Values = new double?[4][];

        public DataStore(IDataProvider builtin, UserDataProvider user, IDataProvider online)
        {
            _builtin = builtin.GetRows();
            _userProvider = user;
            _user = user.GetRows();
            _online = online.GetRows();
            Remerge();
        }

        private void Remerge()
        {
            Dictionary<int, MonthRow> m = new Dictionary<int, MonthRow>();
            foreach (MonthRow r in _builtin) m[r.MonthKey] = r.Clone();
            Overlay(m, _online);
            Overlay(m, _user);
            List<MonthRow> rows = new List<MonthRow>(m.Values);
            rows.Sort(delegate(MonthRow a, MonthRow b) { return a.MonthKey.CompareTo(b.MonthKey); });
            Rows = rows;
            Values = new double?[4][];
            for (int si = 0; si < 4; si++)
            {
                double?[] arr = new double?[rows.Count];
                for (int i = 0; i < rows.Count; i++) arr[i] = rows[i].Get(si);
                Values[si] = arr;
            }
        }

        private static void Overlay(Dictionary<int, MonthRow> m, List<MonthRow> list)
        {
            foreach (MonthRow r in list)
            {
                MonthRow dst;
                if (!m.TryGetValue(r.MonthKey, out dst))
                {
                    dst = new MonthRow();
                    dst.MonthKey = r.MonthKey;
                    m[r.MonthKey] = dst;
                }
                for (int si = 0; si < 4; si++)
                {
                    double? v = r.Get(si);
                    if (v.HasValue) dst.Set(si, v);
                }
            }
        }

        public int Count { get { return Rows.Count; } }
        public int FirstKey { get { return Rows[0].MonthKey; } }
        public int LastKey { get { return Rows[Rows.Count - 1].MonthKey; } }
        public int UserRowCount { get { return _user.Count; } }

        public List<int> UserMonthKeys
        {
            get
            {
                List<int> keys = new List<int>();
                foreach (MonthRow r in _user) keys.Add(r.MonthKey);
                return keys;
            }
        }

        /// <summary>最新日期：任一系列有值的最后一个月（同工作簿 计算!B7）。</summary>
        public int LastDataKey
        {
            get
            {
                for (int i = Rows.Count - 1; i >= 0; i--)
                    for (int si = 0; si < 4; si++)
                        if (Rows[i].Get(si).HasValue) return Rows[i].MonthKey;
                return FirstKey;
            }
        }

        public int PointCount(int si)
        {
            int n = 0;
            for (int i = 0; i < Rows.Count; i++) if (Rows[i].Get(si).HasValue) n++;
            return n;
        }
        public int LastValueIndex(int si)
        {
            for (int i = Rows.Count - 1; i >= 0; i--) if (Rows[i].Get(si).HasValue) return i;
            return -1;
        }

        public int IndexOfKey(int key)
        {
            int lo = 0, hi = Rows.Count - 1;
            while (lo <= hi)
            {
                int mid = (lo + hi) / 2;
                int k = Rows[mid].MonthKey;
                if (k == key) return mid;
                if (k < key) lo = mid + 1; else hi = mid - 1;
            }
            return -1;
        }
        public int IndexAtOrAfter(int key)
        {
            int lo = 0, hi = Rows.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) / 2;
                if (Rows[mid].MonthKey < key) lo = mid + 1; else hi = mid;
            }
            return lo;
        }
        public int IndexAtOrBefore(int key)
        {
            int i = IndexAtOrAfter(key);
            if (i < Rows.Count && Rows[i].MonthKey == key) return i;
            return i - 1;
        }

        public bool UserHasRow(int key)
        {
            foreach (MonthRow r in _user) if (r.MonthKey == key) return true;
            return false;
        }

        public bool AddUserRow(int key, double?[] vals)
        {
            MonthRow r = null;
            foreach (MonthRow u in _user) if (u.MonthKey == key) { r = u; break; }
            if (r == null)
            {
                r = new MonthRow();
                r.MonthKey = key;
                _user.Add(r);
            }
            for (int si = 0; si < 4; si++) if (vals.Length > si && vals[si].HasValue) r.Set(si, vals[si]);
            _user.Sort(delegate(MonthRow a, MonthRow b) { return a.MonthKey.CompareTo(b.MonthKey); });
            _userProvider.SaveUserRows(_user);
            Remerge();
            return true;
        }

        public bool DeleteUserRow(int key)
        {
            int removed = 0;
            for (int i = _user.Count - 1; i >= 0; i--)
                if (_user[i].MonthKey == key) { _user.RemoveAt(i); removed++; }
            if (removed > 0)
            {
                _userProvider.SaveUserRows(_user);
                Remerge();
            }
            return removed > 0;
        }

        public int ClearUserRows()
        {
            int n = _user.Count;
            _user.Clear();
            _userProvider.SaveUserRows(_user);
            Remerge();
            return n;
        }
    }
}
