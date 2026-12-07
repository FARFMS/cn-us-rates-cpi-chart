// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// UiUtil.cs — 设计令牌（docs/DESIGN.md 的 Windows 版取值）、字体、月份工具、
// 整洁刻度、JSON 输出与数值文案。
using System;
using System.Drawing;
using System.Globalization;
using System.Text;

namespace CnUs
{
    /// <summary>docs/DESIGN.md 的颜色与字体令牌：国家=色相，指标=线型。</summary>
    internal static class Theme
    {
        // 系列：中国暖 / 美国冷；利率实线 / CPI 虚线；深证成指紫（§11，细实线）
        public static readonly Color CNRate = Color.FromArgb(194, 65, 12);    // #C2410C
        public static readonly Color CNCPI = Color.FromArgb(183, 121, 31);   // #B7791F
        public static readonly Color USFF = Color.FromArgb(29, 78, 216);     // #1D4ED8
        public static readonly Color USCPI = Color.FromArgb(3, 105, 161);    // #0369A1
        public static readonly Color SzIndex = Color.FromArgb(124, 58, 237); // #7C3AED violet-600（§11 第五曲线）
        public static readonly Color[] SeriesColors = new Color[] { CNRate, CNCPI, USFF, USCPI, SzIndex };

        public static readonly Color InkTitle = Color.FromArgb(31, 41, 55);      // #1F2937
        public static readonly Color InkBody = Color.FromArgb(55, 65, 81);       // #374151
        public static readonly Color InkCaption = Color.FromArgb(107, 114, 128); // #6B7280
        public static readonly Color AxisText = Color.FromArgb(71, 85, 105);     // #475569
        public static readonly Color Grid = Color.FromArgb(229, 231, 235);       // #E5E7EB
        public static readonly Color AxisLine = Color.FromArgb(203, 213, 225);   // #CBD5E1
        public static readonly Color ZeroLine = Color.FromArgb(100, 116, 139);   // #64748B 零线（比网格深、比轴字浅）
        public static readonly Color Border = Color.FromArgb(226, 232, 240);     // #E2E8F0
        public static readonly Color ChartBg = Color.White;
        public static readonly Color HoverLine = Color.FromArgb(148, 163, 184);  // #94A3B8
        public static readonly Color Dim = Color.FromArgb(148, 163, 184);        // #94A3B8
        // 独审建议 c：状态行警示色（失败/降级类）。#B45309 为中性琥珀，与四个系列色
        // （#C2410C/#B7791F/#1D4ED8/#0369A1）均不重合，避免把“状态”误读为某个系列。
        // 注：docs/DESIGN.md 在本轮写域之外，令牌先落在本文件，未同步进设计文档。
        public static readonly Color Warning = Color.FromArgb(181, 83, 9);       // #B45309

        /// <summary>卡片底色：系列色 6% 混白（与工作簿 tint 一致）。</summary>
        public static Color Tint(Color c)
        {
            return Color.FromArgb(
                (int)Math.Round(c.R * 0.06 + 255 * 0.94),
                (int)Math.Round(c.G * 0.06 + 255 * 0.94),
                (int)Math.Round(c.B * 0.06 + 255 * 0.94));
        }

        public static Font Font(float pt) { return new Font("微软雅黑", pt, FontStyle.Regular, GraphicsUnit.Point); }
        public static Font FontBold(float pt) { return new Font("微软雅黑", pt, FontStyle.Bold, GraphicsUnit.Point); }
    }

    /// <summary>月份键：year*12+(month-1)，加减月=键加减。文本 "YYYY-MM"。</summary>
    internal static class MonthUtil
    {
        public static int Key(int year, int month) { return year * 12 + (month - 1); }
        public static int Year(int key) { return key / 12; }
        public static int Month(int key) { return key % 12 + 1; }
        public static string Text(int key)
        {
            return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", Year(key), Month(key));
        }
        // 接受 YYYY / YYYY-MM / YYYY-MM-DD（非 1 日按月对齐）
        public static int KeyOf(string s)
        {
            if (s == null) throw new FormatException("月份为空");
            string[] p = s.Trim().Split('-');
            if (p.Length < 1 || p[0].Trim().Length == 0) throw new FormatException("月份格式: " + s);
            int y = int.Parse(p[0].Trim(), CultureInfo.InvariantCulture);
            int m = 1;
            if (p.Length >= 2) m = int.Parse(p[1].Trim(), CultureInfo.InvariantCulture);
            if (p.Length >= 3) { int d = int.Parse(p[2].Trim(), CultureInfo.InvariantCulture); if (d < 1 || d > 31) throw new FormatException("日期不合法: " + s); }
            if (y < 1 || y > 9999 || m < 1 || m > 12) throw new FormatException("月份格式: " + s);
            return Key(y, m);
        }
        public static int KeyOf(DateTime dt) { return Key(dt.Year, dt.Month); }

        /// <summary>严格 YYYY-MM（长度 7、第 5 位是“-”、其余为数字、月份 01-12）。
        /// 供联网快照的月份列与 meta.last_month 校验（比 KeyOf 的宽格式更严）。</summary>
        public static bool IsStrictYm(string s)
        {
            if (s == null || s.Length != 7 || s[4] != '-') return false;
            for (int i = 0; i < 7; i++)
            {
                if (i == 4) continue;
                if (s[i] < '0' || s[i] > '9') return false;
            }
            int m = (s[5] - '0') * 10 + (s[6] - '0');
            return m >= 1 && m <= 12;
        }
    }

    /// <summary>纵轴整洁刻度步长（1 / 2 / 2.5 / 5 × 10^n）。</summary>
    internal static class NiceScale
    {
        public static double Step(double raw, int target)
        {
            if (raw <= 0 || double.IsNaN(raw)) return 1.0;
            double rough = raw / target;
            double mag = Math.Pow(10.0, Math.Floor(Math.Log10(rough)));
            double norm = rough / mag;
            double sn;
            if (norm <= 1.0) sn = 1.0;
            else if (norm <= 2.0) sn = 2.0;
            else if (norm <= 2.5) sn = 2.5;
            else if (norm <= 5.0) sn = 5.0;
            else sn = 10.0;
            return sn * mag;
        }
    }

    /// <summary>极简 JSON 输出（无第三方依赖）。</summary>
    internal static class Json
    {
        public static string Escape(string s)
        {
            if (s == null) return "";
            StringBuilder b = new StringBuilder();
            foreach (char c in s)
            {
                if (c == '"' || c == '\\') { b.Append('\\'); b.Append(c); }
                else if (c == '\n') b.Append("\\n");
                else if (c == '\r') b.Append("\\r");
                else if (c == '\t') b.Append("\\t");
                else if (c < ' ') b.Append(string.Format(CultureInfo.InvariantCulture, "\\u{0:x4}", (int)c));
                else b.Append(c);
            }
            return b.ToString();
        }
        public static string Q(string s) { return "\"" + Escape(s) + "\""; }
        public static string Str(double? v)
        {
            if (!v.HasValue || double.IsNaN(v.Value)) return "null";
            return v.Value.ToString("R", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>读数卡 / 悬停面板的数值文案：利率两位小数；CPI 一到两位（工作簿 0.00 / 0.0#）。</summary>
    internal static class ValueText
    {
        public static string Format(int seriesIndex, double? v)
        {
            if (!v.HasValue || double.IsNaN(v.Value)) return "—";
            double d = v.Value;
            if (DataStore.SeriesIsRate[seriesIndex]) return d.ToString("0.00", CultureInfo.InvariantCulture);
            double x10 = Math.Abs(d * 10.0 - Math.Round(d * 10.0));
            if (x10 < 1e-9) return d.ToString("0.0", CultureInfo.InvariantCulture);
            return d.ToString("0.00", CultureInfo.InvariantCulture);
        }

        /// <summary>深证成指原始点位文案（§11 S6）：千分位 + 2 位小数，如 10,701.06。</summary>
        public static string IndexPoints(double? v)
        {
            if (!v.HasValue || double.IsNaN(v.Value)) return "—";
            return v.Value.ToString("#,##0.00", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// 深证成指缩放比例 k（§11 S5）：取值范围 [1/10000, 1]、默认 1/1000。
    /// 「1/N」与小数两种写法共用一套解析（命令行 --index-scale 与界面下拉/手输同一路径）；
    /// 越界一律夹紧到边界；非法输入由调用方回退（不在这里夹）。Text() 同时供
    /// 下拉框回显与图例「深证成指 ×1/1000」使用。
    /// </summary>
    internal static class ScaleUtil
    {
        public const double Min = 1.0 / 10000.0;
        public const double Max = 1.0;
        public const double Default = 1.0 / 1000.0;
        public static readonly string[] QuickItems = new string[] { "1/1", "1/10", "1/100", "1/1000", "1/10000" };

        /// <summary>解析「1/N」（含 1/1，也接受 2/5 型正分数）或小数（如 0.0004、0.25）。
        /// 空串/非数字/0/负/NaN/Infinity 返回 false。</summary>
        public static bool TryParse(string text, out double k)
        {
            k = 0.0;
            if (text == null) return false;
            string t = text.Trim();
            if (t.Length == 0) return false;
            if (t.IndexOf('/') >= 0)
            {
                string[] p = t.Split('/');
                if (p.Length != 2) return false;
                double num, den;
                if (!double.TryParse(p[0].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out num)
                    || !double.TryParse(p[1].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out den))
                    return false;
                if (num <= 0.0 || den <= 0.0 || double.IsNaN(num) || double.IsNaN(den)
                    || double.IsInfinity(num) || double.IsInfinity(den))
                    return false;
                k = num / den;
            }
            else
            {
                if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out k))
                    return false;
            }
            if (double.IsNaN(k) || double.IsInfinity(k) || k <= 0.0) return false;
            return true;
        }

        /// <summary>越界夹紧到 [1/10000, 1]（§11 S5：超出的输入夹到边界）。</summary>
        public static double Clamp(double k)
        {
            if (double.IsNaN(k)) return Default;
            if (k < Min) return Min;
            if (k > Max) return Max;
            return k;
        }

        /// <summary>规范化文案：k=1 → "1/1"；1/k 为整数（±1e-9）→ "1/N"；
        /// 其余 → 不多于 6 位小数的小数（如 "0.000123"）。</summary>
        public static string Text(double k)
        {
            if (k >= Max - 1e-12) return "1/1";
            if (k <= Min + 1e-15) return "1/10000";
            double inv = 1.0 / k;
            double r = Math.Round(inv);
            if (r >= 1.0 && r < 1e9 && Math.Abs(inv - r) < 1e-9)
                return "1/" + ((long)r).ToString(CultureInfo.InvariantCulture);
            return k.ToString("0.0######", CultureInfo.InvariantCulture);
        }

        /// <summary>图例第 5 项文字：「深证成指 ×1/1000」（显示当前倍率）。</summary>
        public static string LegendText(double k)
        {
            return IndexSeries.Name + " ×" + Text(k);
        }
    }
}
