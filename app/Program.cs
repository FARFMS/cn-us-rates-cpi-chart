// 作者：王虹峰 <wanghongfeng@mozihealthcare.cn>
// Program.cs — 入口：命令行解析、数据装配（内置 → 联网快照 → 用户补录）、
// 无头模式（--dump-state / --screenshot，供自测）、交互模式（启动后台自动检查更新）。
// 联网更新：app/OnlineUpdate.cs（OnlineDataProvider）；测试钩子 --test-endpoint
// （只接受 http://127.0.0.1，离线自测用；不传时行为完全等于正式地址）。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace CnUs
{
    internal sealed class UsageException : Exception
    {
        public UsageException(string message) : base(message) { }
    }

    internal sealed class Options
    {
        public string Screenshot;
        public string View = "all";
        public string From;
        public string To;
        public string Hover;
        public List<string> Hidden = new List<string>();
        public string DataDir;
        public bool DumpState;
        public string Add;          // "YYYY-MM;v;v;v;v"（空段=留空）
        public string DeleteMonth;
        public bool ResetUserData;
        public string TestEndpoint; // --test-endpoint：只接受 http://127.0.0.1:端口（离线测试钩子）
        public bool UpdateNow;      // --update-now：立即联网检查一次（与「更新数据」按钮同一代码路径）
        public int Dpi;             // --dpi：测试用强制布局 DPI（0=跟随系统；96/144 等）
        public double ZoomFactor;   // --zoom：启动后以视图中心缩放（>1 放大；与滚轮同一路径）
        public int PanPixels;       // --pan：启动后按像素平移视图（>0=看更早月份；与拖动同一路径）
        public string IndexDate;    // §11 --index-date <YYYY-MM-DD>：回显该日或其最近交易日的收盘
        public string IndexScaleText; // §11 --index-scale <1|1/10000|0.0004|…>：无头设置缩放比例（规则同 UI）
        public bool IndexHidden;    // §11 --index-hidden：初始隐藏深证成指曲线

        private static readonly string[] ViewTokens = new string[] { "all", "10y", "5y", "3y", "1y", "2000", "custom" };

        public static string Usage()
        {
            return "观澜.exe [选项]\n" +
                "  --screenshot <png路径>            渲染主窗口并存为 PNG（不进入交互）\n" +
                "  --view <all|10y|5y|3y|1y|2000|custom>  初始区间预设\n" +
                "  --from <YYYY-MM>  --to <YYYY-MM>  自定义起止（接受 YYYY-MM-DD，按月对齐）\n" +
                "  --hover <YYYY-MM>                 悬停月份（配 --screenshot / --dump-state）\n" +
                "  --hidden <名称,名称,...>          初始隐藏的系列（中国利率 / 中国CPI同比 / 美国联邦基金利率 / 美国CPI同比）\n" +
                "  --index-date <YYYY-MM-DD>         查询深证成指：回显该日或其最近交易日的收盘（配 --dump-state）\n" +
                "  --index-scale <1|1/10|…|1/10000|0.0004>  深证成指缩放比例（解析与夹紧同界面；越界夹到 [1/10000,1]，非法回退默认）\n" +
                "  --index-hidden                    初始隐藏深证成指曲线\n" +
                "  --data-dir <目录>                 用户数据目录（默认 %LOCALAPPDATA%\\中美利率与CPI四曲线）\n" +
                "  --dump-state                      向 stdout 输出 JSON 状态，退出码 0\n" +
                "  --add <YYYY-MM;v;v;v;v>           补录一行（与「添加数据」按钮同一代码路径；空段=留空）\n" +
                "  --delete-month <YYYY-MM>          删除该月的补录行\n" +
                "  --reset-user-data                 清空全部补录行并删除联网快照，恢复内置数据\n" +
                "  --update-now                      启动时立即联网检查更新一次（与「更新数据」按钮同一代码路径）\n" +
                "  --test-endpoint <http://127.0.0.1:端口>  离线测试钩子：用本地服务代替 api.github.com / cdn.jsdelivr.net（仅 127.0.0.1，不传则用正式地址）\n" +
                "  --dpi <96|120|144|...>            测试钩子：强制布局按该 DPI 缩放（0/不传=跟随系统）\n" +
                "  --zoom <倍数>                     启动后以视图中心缩放（>1 放大；与滚轮缩放同一代码路径）\n" +
                "  --pan <像素>                      启动后按像素平移视图（>0 = 看更早月份；与拖动同一代码路径）";
        }

        public static Options Parse(string[] args)
        {
            Options o = new Options();
            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                bool needsVal = a == "--screenshot" || a == "--view" || a == "--from" || a == "--to"
                    || a == "--hover" || a == "--hidden" || a == "--data-dir" || a == "--add" || a == "--delete-month"
                    || a == "--test-endpoint" || a == "--dpi" || a == "--zoom" || a == "--pan"
                    || a == "--index-date" || a == "--index-scale";
                string val = null;
                if (needsVal)
                {
                    if (i + 1 >= args.Length) throw new UsageException(a + " 需要一个值");
                    val = args[++i];
                }
                if (a == "--dump-state") o.DumpState = true;
                else if (a == "--screenshot") o.Screenshot = val;
                else if (a == "--view")
                {
                    if (Array.IndexOf(ViewTokens, val) < 0)
                        throw new UsageException("--view 取值应为 " + string.Join("|", ViewTokens) + "，实际 " + val);
                    o.View = val;
                }
                else if (a == "--from") o.From = val;
                else if (a == "--to") o.To = val;
                else if (a == "--hover") o.Hover = val;
                else if (a == "--hidden")
                {
                    foreach (string name in val.Split(','))
                    {
                        string n = name.Trim();
                        if (n.Length == 0) continue;
                        if (Array.IndexOf(DataStore.SeriesNames, n) < 0)
                            throw new UsageException("--hidden 未知系列名: " + n + "（可用: " + string.Join(",", DataStore.SeriesNames) + "）");
                        if (!o.Hidden.Contains(n)) o.Hidden.Add(n);
                    }
                }
                else if (a == "--data-dir") o.DataDir = val;
                else if (a == "--add") o.Add = val;
                else if (a == "--delete-month") o.DeleteMonth = val;
                else if (a == "--reset-user-data") o.ResetUserData = true;
                else if (a == "--update-now") o.UpdateNow = true;
                else if (a == "--test-endpoint") o.TestEndpoint = CheckTestEndpoint(val);
                else if (a == "--dpi")
                {
                    int v;
                    if (!int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out v)
                        || v < 96 || v > 240)
                        throw new UsageException("--dpi 取值应为 96–240 的整数，实际 " + val);
                    o.Dpi = v;
                }
                else if (a == "--zoom")
                {
                    double v;
                    if (!double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out v)
                        || v <= 0.0 || v > 100.0)
                        throw new UsageException("--zoom 取值应为 (0,100] 的倍数，实际 " + val);
                    o.ZoomFactor = v;
                }
                else if (a == "--pan")
                {
                    int v;
                    if (!int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out v))
                        throw new UsageException("--pan 取值应为整数像素，实际 " + val);
                    o.PanPixels = v;
                }
                else if (a == "--index-date")
                {
                    // 严格 YYYY-MM-DD（真实日历日期）：坏值 → 退出码 2（与 --from 等同一口径）
                    Try(delegate { IndexSeries.ParseDateInt(val); }, "--index-date");
                    o.IndexDate = val;
                }
                else if (a == "--index-scale")
                {
                    o.IndexScaleText = val;   // 解析/夹紧在 MainForm.ApplyOptions（与 UI 同一路径），非法回退默认
                }
                else if (a == "--index-hidden") o.IndexHidden = true;
                else throw new UsageException("未知参数: " + a);
            }
            // 月份格式校验（坏值 → 退出码 2）
            Try(() => { if (o.From != null) MonthUtil.KeyOf(o.From); }, "--from");
            Try(() => { if (o.To != null) MonthUtil.KeyOf(o.To); }, "--to");
            Try(() => { if (o.Hover != null) MonthUtil.KeyOf(o.Hover); }, "--hover");
            Try(() => { if (o.DeleteMonth != null) MonthUtil.KeyOf(o.DeleteMonth); }, "--delete-month");
            Try(() => { if (o.Add != null) ParseAdd(o.Add); }, "--add");
            return o;
        }

        /// <summary>测试钩子只接受 http://127.0.0.1:端口 —— 防止被用来指向任意主机；
        /// 不传 --test-endpoint 时行为完全等于正式地址（两个固定 HTTPS 主机）。</summary>
        private static string CheckTestEndpoint(string val)
        {
            if (val == null || val.Trim().Length == 0)
                throw new UsageException("--test-endpoint 需要一个值");
            string t = val.Trim().TrimEnd('/');
            Uri u;
            try { u = new Uri(t); }
            catch (UriFormatException) { throw new UsageException("--test-endpoint 不是合法地址: " + val); }
            if (u.Scheme != Uri.UriSchemeHttp)
                throw new UsageException("--test-endpoint 只接受 http://127.0.0.1:端口 形式（离线测试钩子），实际 " + val);
            if (u.Host != "127.0.0.1")
                throw new UsageException("--test-endpoint 只接受 127.0.0.1 主机（离线测试钩子），实际 " + u.Host);
            if (u.UserInfo.Length > 0 || u.Query.Length > 0 || u.Fragment.Length > 0)
                throw new UsageException("--test-endpoint 只接受纯主机[:端口] 形式，实际 " + val);
            if (u.AbsolutePath != "/" && u.AbsolutePath.Length > 0)
                throw new UsageException("--test-endpoint 不接受路径后缀（离线测试钩子只支持主机[:端口]），实际 " + val);
            return t;
        }

        private static void Try(Action act, string arg)
        {
            try { act(); }
            catch (Exception ex) { throw new UsageException(arg + " 值不合法: " + ex.Message); }
        }

        public static void ParseAdd(string spec, out int key, out double?[] vals)
        {
            key = 0;
            vals = new double?[4];
            string[] p = spec.Split(';');
            if (p.Length != 5)
                throw new FormatException("应为 YYYY-MM;v1;v2;v3;v4（5 段，空段=留空），实际 " + spec);
            key = MonthUtil.KeyOf(p[0]);
            for (int si = 0; si < 4; si++)
            {
                string t = p[si + 1].Trim();
                if (t.Length == 0) { vals[si] = null; continue; }
                vals[si] = double.Parse(t, CultureInfo.InvariantCulture);
            }
        }

        public static void ParseAdd(string spec)
        {
            int key;
            double?[] vals;
            ParseAdd(spec, out key, out vals);
        }
    }

    internal static class Program
    {
        [STAThread]
        internal static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            Options o;
            try { o = Options.Parse(args); }
            catch (UsageException ex)
            {
                Console.Error.WriteLine("[用法] " + ex.Message);
                Console.Error.WriteLine(Options.Usage());
                return 2;
            }
            try { Console.OutputEncoding = Encoding.UTF8; }
            catch { }

            try
            {
                return Run(o);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("[错误] " + ex);
                return 1;
            }
        }

        private static int Run(Options o)
        {
            string dataDir = o.DataDir;
            if (dataDir == null)
                dataDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "中美利率与CPI四曲线");

            // 数据装配：内置（嵌入资源）→ 联网快照（已落盘的 online_data.csv，坏文件忽略
            // 并记录原因）→ 用户补录（本机文件）。
            // --reset-user-data（独审 I-1①）：与「恢复内置数据」按钮同一语义——连带删除
            // 落盘快照，数据真正回退内置（须在 DataStore 构造前执行）。
            // --update-now：无头模式（--dump-state / --screenshot）先同步取一次再输出状态
            // （测试契约）；交互模式（独审 M-3）不在窗口创建前同步取——并入启动后台自动
            // 检查，既不阻塞出窗、也不会双重取数。
            OnlineDataProvider online = new OnlineDataProvider(dataDir, o.TestEndpoint);
            if (o.ResetUserData) online.DiscardSnapshot();
            if (o.UpdateNow && (o.DumpState || o.Screenshot != null))
            {
                string updateStatus;
                online.FetchLatest(out updateStatus);   // 失败不抛：保持现状，状态文字留给 dump/状态行
            }
            UserDataProvider user = new UserDataProvider(dataDir);
            DataStore store = new DataStore(new BuiltInDataProvider(), user, online);

            // CLI 补录/删除/重置：走与界面按钮相同的 DataStore 路径并立即持久化
            if (o.Add != null)
            {
                int key;
                double?[] vals;
                Options.ParseAdd(o.Add, out key, out vals);
                store.AddUserRow(key, vals);
            }
            if (o.DeleteMonth != null) store.DeleteUserRow(MonthUtil.KeyOf(o.DeleteMonth));
            if (o.ResetUserData) store.ClearUserRows();

            MainForm form = new MainForm(store, user, online, dataDir, o.Dpi);
            form.ApplyOptions(o);

            // §11：--screenshot 与 --dump-state 可组合（先真实渲染截图，再输出状态）——
            // dump-state 因此带上 paint_ms（最近一次完整 OnPaint 的实测耗时），
            // 像素断言与性能取证一次运行完成。
            if (o.Screenshot != null)
            {
                string shotPath = Path.GetFullPath(o.Screenshot);
                Directory.CreateDirectory(Path.GetDirectoryName(shotPath));
                // 离屏显示再截图：窗口必须在显示状态下 WM_PRINT 才会绘制内容
                // （实测隐藏时画出来是空白），但若物理鼠标恰落在窗口内会触发真实
                // 悬停，把悬停面板画进截图（实测出现过）。故移到屏幕外 + 复位悬停。
                form.PrepareHeadlessShow();
                form.Show();
                Application.DoEvents();
                form.ClearTransientMouseState();
                // DrawToBitmap 会连非客户区（标题栏）一起画进位图——直接按客户区
                // 尺寸出图会把整窗内容下移约一个标题栏高度、裁掉底部脚注（实测）。
                // 先按整窗渲染，再按“客户区在窗口中的原点”裁剪出纯客户区图像。
                using (Bitmap full = new Bitmap(form.Width, form.Height))
                {
                    full.SetResolution(form.CurrentDpi, form.CurrentDpi);
                    form.DrawToBitmap(full, new Rectangle(0, 0, full.Width, full.Height));
                    Point clientScreen = form.PointToScreen(Point.Empty);
                    Point offset = new Point(clientScreen.X - form.Location.X, clientScreen.Y - form.Location.Y);
                    Rectangle clientRect = new Rectangle(offset.X, offset.Y,
                        form.ClientSize.Width, form.ClientSize.Height);
                    using (Bitmap bmp = full.Clone(clientRect, full.PixelFormat))
                    {
                        bmp.SetResolution(form.CurrentDpi, form.CurrentDpi);
                        bmp.Save(shotPath, ImageFormat.Png);
                    }
                }
                if (!o.DumpState)
                {
                    form.Close();
                    return 0;
                }
                // 组合模式（--screenshot + --dump-state）：继续走下面的状态输出；
                // 窗体由 dump 分支的 Dispose() 统一关闭
            }

            if (o.DumpState)
            {
                // 不依赖 Console.OutputEncoding（重定向时按系统代码页写，会变 GBK）：
                // 直接向 stdout 写 UTF-8 字节，保证测试端按 utf-8 读取。
                using (Stream stdout = Console.OpenStandardOutput())
                {
                    byte[] bytes = Encoding.UTF8.GetBytes(form.BuildDumpState());
                    stdout.Write(bytes, 0, bytes.Length);
                    stdout.Flush();
                }
                form.Dispose();
                return 0;
            }

            // 交互模式：启动后台自动检查更新（B2，不阻塞界面出现；无头模式不联网）。
            // --update-now 在交互模式下也走这一条（独审 M-3：不重复取数）。
            form.AutoCheckOnStartup = true;
            Application.Run(form);
            return 0;
        }
    }
}
