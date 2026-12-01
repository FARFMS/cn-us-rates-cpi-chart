// 作者：王洪峰 <wanghongfeng@mozihealthcare.cn>
// Program.cs — 入口：命令行解析、数据装配（内置 → 联网占位 → 用户补录）、
// 无头模式（--dump-state / --screenshot，供自测）、交互模式。
// 第 2 段（联网更新）接入点：OnlineDataProvider（app/DataModel.cs）。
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

        private static readonly string[] ViewTokens = new string[] { "all", "10y", "5y", "3y", "1y", "2000", "custom" };

        public static string Usage()
        {
            return "中美利率与CPI四曲线.exe [选项]\n" +
                "  --screenshot <png路径>            渲染主窗口并存为 PNG（不进入交互）\n" +
                "  --view <all|10y|5y|3y|1y|2000|custom>  初始区间预设\n" +
                "  --from <YYYY-MM>  --to <YYYY-MM>  自定义起止（接受 YYYY-MM-DD，按月对齐）\n" +
                "  --hover <YYYY-MM>                 悬停月份（配 --screenshot / --dump-state）\n" +
                "  --hidden <名称,名称,...>          初始隐藏的系列（中国利率 / 中国CPI同比 / 美国联邦基金利率 / 美国CPI同比）\n" +
                "  --data-dir <目录>                 用户数据目录（默认 %LOCALAPPDATA%\\中美利率与CPI四曲线）\n" +
                "  --dump-state                      向 stdout 输出 JSON 状态，退出码 0\n" +
                "  --add <YYYY-MM;v;v;v;v>           补录一行（与「添加数据」按钮同一代码路径；空段=留空）\n" +
                "  --delete-month <YYYY-MM>          删除该月的补录行\n" +
                "  --reset-user-data                 清空全部补录行，恢复内置数据";
        }

        public static Options Parse(string[] args)
        {
            Options o = new Options();
            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                bool needsVal = a == "--screenshot" || a == "--view" || a == "--from" || a == "--to"
                    || a == "--hover" || a == "--hidden" || a == "--data-dir" || a == "--add" || a == "--delete-month";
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

            // 数据装配：内置（嵌入资源）→ 联网（第 2 段占位）→ 用户补录（本机文件）
            UserDataProvider user = new UserDataProvider(dataDir);
            DataStore store = new DataStore(new BuiltInDataProvider(), user, new OnlineDataProvider());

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

            MainForm form = new MainForm(store, user, dataDir);
            form.ApplyOptions(o);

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
                form.Close();
                return 0;
            }

            Application.Run(form);
            return 0;
        }
    }
}
